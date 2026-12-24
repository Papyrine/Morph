/// <summary>
/// One path of a preset shape, worked out for a shape of a size: its contours in the unit square of the
/// shape's box, and how it is painted.
/// </summary>
sealed class PresetShapePath
{
    // How far a chord turns: a tenth of a pixel off the curve of a shape as wide as a slide.
    const double degreesPerChord = 3;
    const int curveChords = 24;

    // PowerPoint fills a 4472C4 can (2026-12-24) with 8FAADC and 294476 where it is lighter and darker, two
    // fifths of the way, and with 698ED0 and 375C9E where it is less so: 50 parts in 255.
    const double more = 0.4;
    const double less = 50 / 255.0;

    readonly double width;
    readonly double height;
    readonly double scaleX = 1;
    readonly double scaleY = 1;
    readonly Dictionary<string, double> names;
    List<(double X, double Y)> contour = [];

    public PresetShapePath(ReadOnlySpan<char> line, Dictionary<string, double> names, double width, double height)
    {
        this.names = names;
        this.width = width;
        this.height = height;

        if (line[0] == '[')
        {
            var end = line.IndexOf(']');
            foreach (var word in line[1..end].ToString().Split(' '))
            {
                switch (word)
                {
                    case "nofill":
                        Filled = false;
                        break;
                    case "nostroke":
                        Stroked = false;
                        break;
                    case "lighten":
                        Shade = more;
                        break;
                    case "lightenLess":
                        Shade = less;
                        break;
                    case "darken":
                        Shade = -more;
                        break;
                    case "darkenLess":
                        Shade = -less;
                        break;
                    default:
                        var by = word.IndexOf('x');
                        scaleX = width / int.Parse(word.AsSpan(0, by), CultureInfo.InvariantCulture);
                        scaleY = height / int.Parse(word.AsSpan(by + 1), CultureInfo.InvariantCulture);
                        break;
                }
            }

            line = line[(end + 2)..];
        }

        Read(line);
    }

    public bool Filled { get; } = true;

    public bool Stroked { get; } = true;

    /// <summary>How far the fill is taken towards white, or below zero towards black.</summary>
    public double Shade { get; }

    /// <summary>The contours that end where they began.</summary>
    public List<IReadOnlyList<(double X, double Y)>> Closed { get; } = [];

    /// <summary>The contours a stroke leaves open.</summary>
    public List<IReadOnlyList<(double X, double Y)>> Open { get; } = [];

    void Read(ReadOnlySpan<char> line)
    {
        var command = 'M';
        var points = new List<(double X, double Y)>(3);
        foreach (var range in line.Split(' '))
        {
            var token = line[range];
            if (token.Length == 1 &&
                char.IsAsciiLetter(token[0]) &&
                "MLCQAEeSGZ".Contains(token[0]))
            {
                command = token[0];
                if (command == 'Z')
                {
                    Finish(Closed);
                }

                continue;
            }

            var numbers = ShapeFormula.EvaluateList(token, names);
            switch (command)
            {
                case 'M':
                    Finish(Open);
                    contour.Add((numbers[0], numbers[1]));
                    break;
                case 'L':
                    Add(numbers[0], numbers[1]);
                    break;
                case 'C' or 'Q':
                    points.Add((numbers[0], numbers[1]));
                    if (points.Count == (command == 'C' ? 3 : 2))
                    {
                        Curve(points);
                        points.Clear();
                    }

                    break;
                case 'A':
                    Arc(numbers[0], numbers[1], numbers[2], numbers[3]);
                    break;
                case 'E' or 'e':
                    Finish(Open);
                    contour.Add((numbers[0] - numbers[2], numbers[1]));
                    Arc(numbers[2], numbers[3], 180, command == 'E' ? 360 : -360);
                    Finish(Closed);
                    break;
                case 'S':
                    Star(numbers);
                    break;
                case 'G':
                    Gear((int) numbers[0], numbers[1], numbers[2]);
                    break;
            }
        }

        Finish(Open);
    }

    void Add(double x, double y)
    {
        if (contour.Count == 0 ||
            contour[^1] != (x, y))
        {
            contour.Add((x, y));
        }
    }

    // Banks the contour in hand, scaled from the path's grid into the unit square.
    void Finish(List<IReadOnlyList<(double X, double Y)>> contours)
    {
        if (contour.Count > 1)
        {
            contours.Add([.. contour.Select(_ => (_.X * scaleX / width, _.Y * scaleY / height))]);
        }

        contour = [];
    }

    // An arc from the point in hand, which is where the ellipse of these radii lies in the start direction.
    void Arc(double radiusX, double radiusY, double start, double sweep)
    {
        var from = ShapeFormula.EllipseAngle(radiusX, radiusY, start);
        var turn = ShapeFormula.EllipseAngle(radiusX, radiusY, start + sweep) - from;
        var (x, y) = contour[^1];
        var first = ShapeFormula.Radians(from);
        var centerX = x - radiusX * Math.Cos(first);
        var centerY = y - radiusY * Math.Sin(first);

        var chords = Math.Max(8, (int) Math.Ceiling(Math.Abs(turn) / ChordDegrees(radiusX, radiusY)));
        for (var chord = 1; chord <= chords; chord++)
        {
            var angle = ShapeFormula.Radians(from + turn * chord / chords);
            Add(centerX + radiusX * Math.Cos(angle), centerY + radiusY * Math.Sin(angle));
        }
    }

    // A small corner needs fewer chords than an arc that is the shape: eight to a quarter turn are within a
    // thousandth of the shape at a quarter of its shorter side.
    double ChordDegrees(double radiusX, double radiusY)
    {
        var shorter = Math.Min(width, height);
        return radiusX * scaleX <= shorter / 4 && radiusY * scaleY <= shorter / 4 ? 90.0 / 8 : degreesPerChord;
    }

    void Curve(List<(double X, double Y)> points)
    {
        var start = contour[^1];
        for (var chord = 1; chord <= curveChords; chord++)
        {
            var along = chord / (double) curveChords;
            var back = 1 - along;
            if (points.Count == 2)
            {
                Add(
                    back * back * start.X + 2 * back * along * points[0].X + along * along * points[1].X,
                    back * back * start.Y + 2 * back * along * points[0].Y + along * along * points[1].Y);
            }
            else
            {
                Add(
                    back * back * back * start.X + 3 * back * back * along * points[0].X + 3 * back * along * along * points[1].X + along * along * along * points[2].X,
                    back * back * back * start.Y + 3 * back * back * along * points[0].Y + 3 * back * along * along * points[1].Y + along * along * along * points[2].Y);
            }
        }
    }

    // Points, centre, radii, and the share of the radii its inner corners stand at; without that it is a
    // polygon. The first point is at the top.
    void Star(double[] numbers)
    {
        var corners = (int) numbers[0] * (numbers.Length > 5 ? 2 : 1);
        for (var corner = 0; corner < corners; corner++)
        {
            var share = numbers.Length > 5 && corner % 2 == 1 ? numbers[5] : 1;
            var angle = 2 * Math.PI * corner / corners;
            contour.Add((
                numbers[1] + numbers[3] * share * Math.Sin(angle),
                numbers[2] - numbers[4] * share * Math.Cos(angle)));
        }

        Finish(Closed);
    }

    // Teeth stand on an ellipse as far in from the box as they are deep, one at the top: each as wide at its
    // foot as it is deep and tapered, and as wide at its end as it is deep less the taper.
    void Gear(int teeth, double depth, double taper)
    {
        var radiusX = width / 2 - depth;
        var radiusY = height / 2 - depth;
        var foot = Math.Atan2((depth + taper) / 2, Math.Min(radiusX, radiusY));
        for (var tooth = 0; tooth < teeth; tooth++)
        {
            var middle = 2 * Math.PI * tooth / teeth - Math.PI / 2;
            var (startX, startY) = Foot(middle - foot);
            var (endX, endY) = Foot(middle + foot);
            if (tooth == 0)
            {
                contour.Add((startX, startY));
            }
            else
            {
                Around(middle - foot);
            }

            var length = Math.Sqrt((endX - startX) * (endX - startX) + (endY - startY) * (endY - startY));
            if (length > 0)
            {
                var alongX = (endX - startX) / length;
                var alongY = (endY - startY) / length;
                Add(startX + alongX * taper + alongY * depth, startY + alongY * taper - alongX * depth);
                Add(endX - alongX * taper + alongY * depth, endY - alongY * taper - alongX * depth);
                Add(endX, endY);
            }
        }

        Around(2 * Math.PI - Math.PI / 2 - foot);
        Finish(Closed);

        (double X, double Y) Foot(double angle) =>
            (width / 2 + radiusX * Math.Cos(angle), height / 2 + radiusY * Math.Sin(angle));

        // Along the ellipse from the last tooth to the next one's foot
        void Around(double to)
        {
            var from = to - 2 * Math.PI / teeth + 2 * foot;
            for (var chord = 1; chord <= 8; chord++)
            {
                var (x, y) = Foot(from + (to - from) * chord / 8);
                Add(x, y);
            }
        }
    }
}
