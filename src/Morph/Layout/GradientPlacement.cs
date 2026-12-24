using System.Numerics;

/// <summary>
/// Where a shape's gradient stands, worked out once for every painter.
/// </summary>
/// <remarks>
/// Probed in PowerPoint 16 (2026-12-24) with grey ramps on shapes of several proportions, focuses on and off
/// centre and outside the shape, and two and three stops, measured pixel by pixel; the rules below leave a
/// mean error of 0.4 to 1.3 levels of 255.
/// <list type="bullet">
/// <item>Every gradient, a linear one too, runs over the bounds of the shape's OUTLINE, not over the box
/// the file gives the shape: a callout's reach to the end of its tail.</item>
/// <item>The focus is at Left / (Left + Right) of the way across <see cref="GradientFill.Focus"/>'s box and
/// so down it, Right held to what Left leaves of the box first.</item>
/// <item>A circle goes through the corners of the box, about its middle. A pixel's place along the
/// gradient is its distance from the focus over that of the circle beyond it on the same ray; how large
/// the focus rectangle is plays no part. The focus may stand outside the circle, as in the Office 2007
/// theme's background (80% above the slide), and the ray then runs to its far side.</item>
/// <item>A rectangle's place is the largest, over the four sides, of how far the pixel is beyond the focus
/// rectangle's side over how far the box's own is, and a side the focus rectangle reaches does not
/// count.</item>
/// <item>An outline's is the same with the outline's edges for sides and the outline itself, drawn in about
/// the focus, for the focus rectangle. <c>a:tileRect</c> plays no part in it.</item>
/// <item>A gradient over less than the shape is repeated to fill it, each repeat the mirror image of the one
/// next to it whatever <c>a:gradFill/@flip</c> says: a linear one along its line, a rectangle's across and
/// down by its box, and a circle's by the square round the circle, whose corners are the last stop. The focus
/// stays where it is on the shape, not on the box. With the box from 20 to 80% of the shape and the focus off
/// its middle, the mean error is 0.3 to 2.1 levels. Word 16's screen and Excel 16 draw the same; Word prints
/// a path's repeats unmirrored.</item>
/// </list>
/// </remarks>
static class GradientPlacement
{
    // How near the box's own sides an outline's bounds have to be to be them: a curve drawn as chords, and
    // the arithmetic of a preset's guides, leave a little
    const double snap = 1e-4;

    // How far past the shape a piece reaches, in points, so a smoothed edge is covered too
    const double shapeReach = 4;

    // A box of no width, as a mark on nothing has, still has a line to run along
    const double least = 0.01;

    // The length of a gradient that shows nothing but its first stop
    const double never = 1e4;

    // The most chords a circle is drawn as where no backend's radial gradient will do
    const int circleChords = 60;

    // The most pieces and the most stops a repeated gradient is drawn in. Finer than this it is as good as one
    // colour: PowerPoint itself fills a shape grey from a black to white box without a width.
    const int mostPieces = 5000;
    const int mostStops = 2000;

    /// <summary>
    /// The gradient of a shape in the box it is drawn in. It is in the coordinates that box is given in, so
    /// as the shape stands turned and flipped, or with <paramref name="unturned"/> as it stands before that,
    /// for a caller that has the output format turn the shape and its fill together.
    /// </summary>
    public static PlacedGradient Of(GradientFill gradient, FloatingShapeElement shape, double x, double y, double width, double height, bool unturned = false)
    {
        var turn = Turn(shape, x, y, width, height);
        var stand = gradient.TurnsWithShape ? Matrix3x2.Identity : turn;
        var contours = Contours(shape.FillOutline ?? shape.Subpaths);
        var edges = shape is {HasOwnEdges: true, Subpaths: not null} ? Contours(shape.Subpaths) : contours;
        var placed = Place(gradient, shape, Bounds(contours, x, y, width, height), edges, !stand.IsIdentity);
        if (gradient.TurnsWithShape)
        {
            return unturned ? placed : placed.Transformed(turn);
        }

        return unturned && Matrix3x2.Invert(turn, out var back) ? placed.Transformed(back) : placed;

        IReadOnlyList<IReadOnlyList<(double X, double Y)>> Contours(IReadOnlyList<IReadOnlyList<(double X, double Y)>>? subpaths) =>
            GradientPlacement.Contours(subpaths, shape.Preset, x, y, width, height)
                .Select(contour => (IReadOnlyList<(double X, double Y)>) contour
                    .Select(_ => (_.X * stand.M11 + _.Y * stand.M21 + stand.M31, _.X * stand.M12 + _.Y * stand.M22 + stand.M32))
                    .ToList())
                .ToList();
    }

    /// <summary>
    /// The gradient of a run of text over its box (<see cref="FillBox"/>).
    /// </summary>
    /// <remarks>
    /// Not a shape's: read off the brushes and pictures of Word 16's XPS (2026-12-24) for eight focuses, the
    /// focus is a point whatever the size of its rectangle, a circle is about the middle of that rectangle and
    /// as large as reaches the corner of the box furthest from there, and a gradient of the outline is one of
    /// the box.
    /// </remarks>
    public static PlacedGradient Of(GradientFill gradient, double x, double y, double width, double height)
    {
        width = Math.Max(width, least);
        height = Math.Max(height, least);
        if (gradient.Path is not { } path)
        {
            var (start, end) = gradient.Axis(x, y, width, height);
            return new PlacedLinearGradient(start, end, gradient.AllStops);
        }

        var focus = Held(gradient.Focus);
        var across = Share(focus.Left, focus.Right);
        var down = Share(focus.Top, focus.Bottom);
        if (path == GradientPath.Circle)
        {
            var middle = (X: (focus.Left + 1 - focus.Right) / 2, Y: (focus.Top + 1 - focus.Bottom) / 2);
            var reachAcross = Math.Max(Math.Abs(middle.X), Math.Abs(1 - middle.X)) * width;
            var reachDown = Math.Max(Math.Abs(middle.Y), Math.Abs(1 - middle.Y)) * height;
            var centre = (x + middle.X * width, y + middle.Y * height);
            var radius = Math.Sqrt(reachAcross * reachAcross + reachDown * reachDown);
            return new PlacedRadialGradient(centre, radius, Inside(centre, radius, (x + across * width, y + down * height)), Matrix3x2.Identity, gradient.AllStops);
        }

        // Letters reach out of their box: an f leans past its pen, and a script's tails under its line
        var box = (x, y, width, height);
        return Rectangle(gradient, new(across, down, 1 - across, 1 - down), box, box, Math.Max(width, height));
    }

    /// <summary>
    /// The gradient of a rule under or through text, which Word runs over the rule's own box: for a gradient
    /// straight down, the first colour is at the rule's top and the last at its foot. Null where it cannot be
    /// drawn in one piece, and the rule takes the text's one colour.
    /// </summary>
    public static PlacedGradient? OfRule(GradientFill? gradient, double x, double y, double width, double height)
    {
        if (gradient == null)
        {
            return null;
        }

        // On a box as flat as a rule the way out to its sides and the way out to its corners are one
        var placed = Of(gradient.Path == null ? gradient : gradient with
        {
            Path = GradientPath.Circle
        }, x, y, width, height);
        return placed is PlacedFanGradient ? null : placed;
    }

    /// <summary>What takes a shape's box to how the shape stands: its flips, then its rotation, about its middle.</summary>
    public static Matrix3x2 Turn(FloatingShapeElement shape, double x, double y, double width, double height) =>
        Turn(shape.RotationDegrees, shape.FlipHorizontal, shape.FlipVertical, x, y, width, height);

    static Matrix3x2 Turn(double rotationDegrees, bool flipHorizontal, bool flipVertical, double x, double y, double width, double height)
    {
        var centre = new Vector2((float) (x + width / 2), (float) (y + height / 2));
        var turn = Matrix3x2.Identity;
        if (flipHorizontal ||
            flipVertical)
        {
            turn = Matrix3x2.CreateScale(flipHorizontal ? -1 : 1, flipVertical ? -1 : 1, centre);
        }

        if (rotationDegrees != 0)
        {
            turn *= Matrix3x2.CreateRotation((float) (rotationDegrees * Math.PI / 180), centre);
        }

        return turn;
    }

    /// <summary>
    /// The page as a shape's <see cref="FloatingShapeElement.FillOutline"/>, for a shape filled with what the
    /// page's own background shows there: its gradient, which does not turn with the shape, then runs over
    /// the whole page and the shape is a window onto it.
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<(double X, double Y)>> PageOutline(double pageWidth, double pageHeight, double x, double y, double width, double height, double rotationDegrees, bool flipHorizontal, bool flipVertical)
    {
        Matrix3x2.Invert(Turn(rotationDegrees, flipHorizontal, flipVertical, x, y, width, height), out var back);
        return [[Unit(0, 0), Unit(pageWidth, 0), Unit(pageWidth, pageHeight), Unit(0, pageHeight)]];

        (double X, double Y) Unit(double pageX, double pageY) =>
            ((pageX * back.M11 + pageY * back.M21 + back.M31 - x) / width,
             (pageX * back.M12 + pageY * back.M22 + back.M32 - y) / height);
    }

    static PlacedGradient Place(
        GradientFill gradient,
        FloatingShapeElement shape,
        (double Left, double Top, double Width, double Height) bounds,
        IReadOnlyList<IReadOnlyList<(double X, double Y)>> edges,
        bool turned)
    {
        if (gradient.Path is not { } path)
        {
            var (left, top, width, height) = Tiled(bounds, gradient.Tile);
            var (start, end) = gradient.Axis(left, top, width, height);
            return gradient.Tile == default
                ? new PlacedLinearGradient(start, end, gradient.AllStops)
                : Repeated(gradient, start, end, bounds);
        }

        var focus = Held(gradient.Focus);
        var centre = (
            X: bounds.Left + Share(focus.Left, focus.Right) * bounds.Width,
            Y: bounds.Top + Share(focus.Top, focus.Bottom) * bounds.Height);

        // PowerPoint cannot draw a slide with a path over a box without a size at all
        var box = Tiled(bounds, gradient.Tile);
        if (box.Width <= 0 ||
            box.Height <= 0)
        {
            box = bounds;
        }

        if (path == GradientPath.Circle)
        {
            return Circle(gradient, centre, box, bounds);
        }

        if (path == GradientPath.Outline)
        {
            // How much of the outline, drawn in about the focus, the first stop fills
            var across = 1 - focus.Left - focus.Right;
            var down = 1 - focus.Top - focus.Bottom;
            if (shape is {Subpaths: null, FillOutline: null, Preset: PresetShape.Ellipse} &&
                !turned &&
                Math.Abs(across - down) < 1e-9 &&
                Ellipse(gradient, centre, bounds, across) is { } ellipse)
            {
                return ellipse;
            }

            if (shape is not {Subpaths: null, FillOutline: null, Preset: PresetShape.Rect} ||
                turned)
            {
                return Fan(gradient, centre, across, down, edges);
            }
        }

        if (path == GradientPath.Outline)
        {
            return Rectangle(gradient, focus, bounds, bounds, shapeReach);
        }

        var rectangle = Rectangle(gradient, focus, bounds, box, shapeReach);
        return rectangle is PlacedFanGradient fan && !Covers(box, bounds)
            ? Repeated(gradient, fan.Pieces, box, bounds)
            : rectangle;
    }

    /// <summary>
    /// A linear gradient carried on past both its ends, back and forth, for as far as the shape goes.
    /// </summary>
    static PlacedLinearGradient Repeated(GradientFill gradient, (double X, double Y) start, (double X, double Y) end, (double Left, double Top, double Width, double Height) bounds)
    {
        var across = end.X - start.X;
        var down = end.Y - start.Y;
        var square = across * across + down * down;
        if (square < 1e-6)
        {
            return Plain(gradient.Average(), start);
        }

        // Where the shape's corners stand along the gradient, whose own length is one
        var right = bounds.Left + bounds.Width;
        var bottom = bounds.Top + bounds.Height;
        double[] places = [Place(bounds.Left, bounds.Top), Place(right, bounds.Top), Place(right, bottom), Place(bounds.Left, bottom)];
        var first = Math.Min(Math.Floor(places.Min() + snap), 0);
        var last = Math.Max(Math.Ceiling(places.Max() - snap), 1);
        var stops = gradient.AllStops;
        var count = last - first;
        if (count <= 1)
        {
            return new(start, end, stops);
        }

        if (count * stops.Count > mostStops)
        {
            return Plain(gradient.Average(), start);
        }

        var repeated = new List<GradientStop>((int) count * stops.Count);
        for (var index = 0; index < count; index++)
        {
            // The one the box holds runs forwards, and those next to it back
            var forwards = (index + (long) first) % 2 == 0;
            repeated.AddRange(
                (forwards ? stops : stops.Reverse()).Select(_ => _ with
                {
                    Position = (index + (forwards ? _.Position : 1 - _.Position)) / count
                }));
        }

        return new(
            (start.X + across * first, start.Y + down * first),
            (start.X + across * last, start.Y + down * last),
            repeated);

        double Place(double x, double y) =>
            ((x - start.X) * across + (y - start.Y) * down) / square;
    }

    /// <summary>
    /// The pieces of a gradient over a box, mirrored across and down from there to fill the shape's bounds and
    /// a little past them. The pieces reach past the box, and are cut to it first.
    /// </summary>
    static PlacedGradient Repeated(
        GradientFill gradient,
        IReadOnlyList<GradientPiece> pieces,
        (double Left, double Top, double Width, double Height) box,
        (double Left, double Top, double Width, double Height) bounds)
    {
        var firstColumn = Math.Floor((bounds.Left - shapeReach - box.Left) / box.Width);
        var lastColumn = Math.Floor((bounds.Left + bounds.Width + shapeReach - box.Left) / box.Width);
        var firstRow = Math.Floor((bounds.Top - shapeReach - box.Top) / box.Height);
        var lastRow = Math.Floor((bounds.Top + bounds.Height + shapeReach - box.Top) / box.Height);
        if ((lastColumn - firstColumn + 1) * (lastRow - firstRow + 1) * pieces.Count > mostPieces)
        {
            return Plain(gradient.Average(), (bounds.Left, bounds.Top));
        }

        var repeated = new List<GradientPiece>();
        for (var row = (int) firstRow; row <= lastRow; row++)
        {
            for (var column = (int) firstColumn; column <= lastColumn; column++)
            {
                // What takes the box to this repeat of it, and what the shape shows of that taken back
                var backwards = column % 2 != 0;
                var upwards = row % 2 != 0;
                var acrossBy = backwards ? 2 * box.Left + (column + 1) * box.Width : column * box.Width;
                var downBy = upwards ? 2 * box.Top + (row + 1) * box.Height : row * box.Height;
                var (left, right) = Shown(bounds.Left - shapeReach, bounds.Left + bounds.Width + shapeReach, box.Left, box.Left + box.Width, backwards, acrossBy);
                var (top, bottom) = Shown(bounds.Top - shapeReach, bounds.Top + bounds.Height + shapeReach, box.Top, box.Top + box.Height, upwards, downBy);
                foreach (var piece in pieces)
                {
                    var outline = GroupFrameClipper.ClipContour(piece.Outline, left, top, right, bottom);
                    if (Math.Abs(ContourNesting.Area(outline)) > 1e-6)
                    {
                        repeated.Add(new([.. outline.Select(Move)], Move(piece.Start), Move(piece.End)));
                    }
                }

                (double X, double Y) Move((double X, double Y) point) =>
                    (backwards ? acrossBy - point.X : acrossBy + point.X, upwards ? downBy - point.Y : downBy + point.Y);
            }
        }

        return new PlacedFanGradient(repeated, gradient.AllStops);

        static (double Near, double Far) Shown(double from, double to, double near, double far, bool mirrored, double by) =>
            mirrored
                ? (Math.Max(near, by - to), Math.Min(far, by - from))
                : (Math.Max(near, from - by), Math.Min(far, to - by));
    }

    static bool Covers((double Left, double Top, double Width, double Height) box, (double Left, double Top, double Width, double Height) bounds) =>
        box.Left <= bounds.Left + bounds.Width * snap &&
        box.Top <= bounds.Top + bounds.Height * snap &&
        box.Left + box.Width >= bounds.Left + bounds.Width * (1 - snap) &&
        box.Top + box.Height >= bounds.Top + bounds.Height * (1 - snap);

    /// <summary>The focus rectangle, its far sides held to what the near ones leave of the box.</summary>
    static GradientBox Held(GradientBox focus) =>
        focus with
        {
            Right = Math.Min(focus.Right, 1 - focus.Left),
            Bottom = Math.Min(focus.Bottom, 1 - focus.Top)
        };

    static double Share(double near, double far) =>
        near + far == 0 ? 0 : near / (near + far);

    static (double Left, double Top, double Width, double Height) Tiled((double Left, double Top, double Width, double Height) bounds, GradientBox tile) =>
        (bounds.Left + tile.Left * bounds.Width,
         bounds.Top + tile.Top * bounds.Height,
         bounds.Width * (1 - tile.Left - tile.Right),
         bounds.Height * (1 - tile.Top - tile.Bottom));

    static PlacedGradient Circle(
        GradientFill gradient,
        (double X, double Y) focus,
        (double Left, double Top, double Width, double Height) box,
        (double Left, double Top, double Width, double Height) bounds)
    {
        var centre = (X: box.Left + box.Width / 2, Y: box.Top + box.Height / 2);
        var radius = Math.Sqrt(box.Width * box.Width + box.Height * box.Height) / 2;
        var across = focus.X - centre.X;
        var down = focus.Y - centre.Y;
        var distance = Math.Sqrt(across * across + down * down);
        var isInside = distance <= radius * 1.0001;
        var square = (Left: centre.X - radius, Top: centre.Y - radius, Width: 2 * radius, Height: 2 * radius);
        var covers = Covers(square, bounds);
        if (isInside &&
            covers)
        {
            return new PlacedRadialGradient(centre, radius, Inside(centre, radius, focus), Matrix3x2.Identity, gradient.AllStops);
        }

        // No backend's radial gradient runs from outside its circle to the far side of it, nor is repeated. No
        // chord strays further than a twentieth of a point.
        var chordCount = covers ? circleChords : (int) Math.Clamp(Math.Ceiling(Math.PI / Math.Acos(1 - Math.Min(0.05 / radius, 1))), 12, circleChords);
        var chords = new List<(double X, double Y)>(chordCount);
        for (var index = 0; index < chordCount; index++)
        {
            var angle = 2 * Math.PI * index / chordCount;
            chords.Add((centre.X + radius * Math.Cos(angle), centre.Y + radius * Math.Sin(angle)));
        }

        if (gradient.Tile == default)
        {
            return Fan(gradient, focus, 0, 0, [chords]);
        }

        // Behind them the last stop alone, for what of the square the chords leave
        var ground = new GradientPiece(
            [(square.Left, square.Top), (square.Left + square.Width, square.Top), (square.Left + square.Width, square.Top + square.Height), (square.Left, square.Top + square.Height)],
            (square.Left - 2, square.Top),
            (square.Left - 1, square.Top));
        var pieces = Pieces(focus, 0, 0, [chords], 4 * radius, nearSide: true);
        pieces.Insert(0, ground);
        return Repeated(gradient, pieces, square, bounds);
    }

    /// <summary>
    /// The ellipse as the circle it is stretched from. Null where the focus is outside it: only a corner of
    /// the box is, and the outline's edges say it then.
    /// </summary>
    static PlacedRadialGradient? Ellipse(GradientFill gradient, (double X, double Y) focus, (double Left, double Top, double Width, double Height) box, double inner)
    {
        if (box.Width <= 0 ||
            box.Height <= 0)
        {
            return null;
        }

        var stretch = Matrix3x2.CreateScale((float) (box.Width / 2), (float) (box.Height / 2)) *
                      Matrix3x2.CreateTranslation((float) (box.Left + box.Width / 2), (float) (box.Top + box.Height / 2));
        var across = (focus.X - box.Left) / box.Width * 2 - 1;
        var down = (focus.Y - box.Top) / box.Height * 2 - 1;
        if (across * across + down * down > 1)
        {
            return null;
        }

        var stops = gradient.AllStops;
        if (inner > 0)
        {
            stops = stops
                .Select(_ => _ with
                {
                    Position = inner + (1 - inner) * _.Position
                })
                .ToList();
        }

        return new((0, 0), 1, Inside((0, 0), 1, (across, down)), stretch, stops);
    }

    /// <summary>The focus, or where it is on the circle or as good as on it, a point just inside.</summary>
    static (double X, double Y) Inside((double X, double Y) centre, double radius, (double X, double Y) focus)
    {
        const double furthest = 0.999;
        var across = focus.X - centre.X;
        var down = focus.Y - centre.Y;
        var distance = Math.Sqrt(across * across + down * down);
        if (distance <= radius * furthest)
        {
            return focus;
        }

        var scale = radius * furthest / distance;
        return (centre.X + across * scale, centre.Y + down * scale);
    }

    static PlacedGradient Rectangle(GradientFill gradient, GradientBox focus, (double Left, double Top, double Width, double Height) bounds, (double Left, double Top, double Width, double Height) box, double reach)
    {
        var outer = (box.Left, box.Top, Right: box.Left + box.Width, Bottom: box.Top + box.Height);
        var inner = (
            Left: bounds.Left + focus.Left * bounds.Width,
            Top: bounds.Top + focus.Top * bounds.Height,
            Right: bounds.Left + (1 - focus.Right) * bounds.Width,
            Bottom: bounds.Top + (1 - focus.Bottom) * bounds.Height);
        var middle = (X: (inner.Left + inner.Right) / 2, Y: (inner.Top + inner.Bottom) / 2);

        // A side the focus rectangle reaches takes no part: the first stop runs out past it. The corners by it
        // are taken past the box, so the sides next to it have the whole of it
        var hasLeft = inner.Left - outer.Left > snap;
        var hasTop = inner.Top - outer.Top > snap;
        var hasRight = outer.Right - inner.Right > snap;
        var hasBottom = outer.Bottom - inner.Bottom > snap;
        var innerLeft = hasLeft ? inner.Left : Math.Min(inner.Left, outer.Left - reach);
        var innerTop = hasTop ? inner.Top : Math.Min(inner.Top, outer.Top - reach);
        var innerRight = hasRight ? inner.Right : Math.Max(inner.Right, outer.Right + reach);
        var innerBottom = hasBottom ? inner.Bottom : Math.Max(inner.Bottom, outer.Bottom + reach);

        var corners = new[]
        {
            Corner(innerLeft, innerTop, outer.Left, outer.Top, hasLeft, hasTop, reach),
            Corner(innerRight, innerTop, outer.Right, outer.Top, hasRight, hasTop, reach),
            Corner(innerRight, innerBottom, outer.Right, outer.Bottom, hasRight, hasBottom, reach),
            Corner(innerLeft, innerBottom, outer.Left, outer.Bottom, hasLeft, hasBottom, reach)
        };
        if (!hasLeft &&
            !hasTop &&
            !hasRight &&
            !hasBottom)
        {
            return Plain(gradient.AllStops[0], (bounds.Left, bounds.Top));
        }

        return new PlacedFanGradient(
            [
                Side(0, 1, (middle.X, innerTop), (middle.X, hasTop ? outer.Top : innerTop - never)),
                Side(1, 2, (innerRight, middle.Y), (hasRight ? outer.Right : innerRight + never, middle.Y)),
                Side(2, 3, (middle.X, innerBottom), (middle.X, hasBottom ? outer.Bottom : innerBottom + never)),
                Side(3, 0, (innerLeft, middle.Y), (hasLeft ? outer.Left : innerLeft - never, middle.Y))
            ],
            gradient.AllStops);

        GradientPiece Side(int from, int to, (double X, double Y) start, (double X, double Y) end) =>
            new([middle, corners[from].Inner, corners[from].Outer, corners[to].Outer, corners[to].Inner], start, end);
    }

    /// <summary>
    /// Where two sides of a rectangular gradient part: from the corner of the focus rectangle through the
    /// corner of the box and past it, or straight out where one of the two takes no part.
    /// </summary>
    static ((double X, double Y) Inner, (double X, double Y) Outer) Corner(double innerX, double innerY, double outerX, double outerY, bool hasX, bool hasY, double reach)
    {
        var across = outerX - innerX;
        var down = outerY - innerY;
        if (hasX &&
            hasY)
        {
            var further = 1 + Math.Max(reach / Math.Abs(across), reach / Math.Abs(down));
            return ((innerX, innerY), (innerX + across * further, innerY + down * further));
        }

        return ((innerX, innerY), (
            hasX ? outerX + Math.Sign(across) * reach : innerX,
            hasY ? outerY + Math.Sign(down) * reach : innerY));
    }

    /// <summary>
    /// The gradient out to each edge of the contours that the focus is inside of, from the same edge of the
    /// contours drawn in about the focus to <paramref name="across"/> and <paramref name="down"/> of their size.
    /// </summary>
    static PlacedGradient Fan(GradientFill gradient, (double X, double Y) focus, double across, double down, IReadOnlyList<IReadOnlyList<(double X, double Y)>> contours)
    {
        var pieces = Pieces(focus, across, down, contours, shapeReach, nearSide: false);
        return pieces.Count == 0 ? Plain(gradient.AllStops[0], focus) : new PlacedFanGradient(pieces, gradient.AllStops);
    }

    /// <summary>
    /// <see cref="Fan"/>'s pieces, which go on past the contours for <paramref name="past"/> points. With
    /// <paramref name="nearSide"/> a focus outside the contours has one out to each edge it sees from there as
    /// well, over those that run past it to the far side.
    /// </summary>
    static List<GradientPiece> Pieces(
        (double X, double Y) focus,
        double across,
        double down,
        IReadOnlyList<IReadOnlyList<(double X, double Y)>> contours,
        double past,
        bool nearSide)
    {
        var pieces = new List<GradientPiece>();
        var near = new List<GradientPiece>();
        foreach (var contour in contours)
        {
            var winding = Math.Sign(ContourNesting.Area(contour));
            for (var index = 0; index < contour.Count; index++)
            {
                var from = contour[index];
                var to = contour[(index + 1) % contour.Count];
                var length = Math.Sqrt((to.X - from.X) * (to.X - from.X) + (to.Y - from.Y) * (to.Y - from.Y));
                if (length < 1e-6)
                {
                    continue;
                }

                // Straight out across the edge, and how far beyond the focus the edge is that way
                var outX = (to.Y - from.Y) / length * winding;
                var outY = (from.X - to.X) / length * winding;
                var far = (from.X - focus.X) * outX + (from.Y - focus.Y) * outY;
                if (far < 1e-6)
                {
                    if (nearSide &&
                        far < -1e-6)
                    {
                        near.Add(new([focus, from, to], focus, (focus.X + outX * far, focus.Y + outY * far)));
                    }

                    continue;
                }

                var innerFrom = Drawn(from);
                var innerTo = Drawn(to);
                var middle = (X: (innerFrom.X + innerTo.X) / 2, Y: (innerFrom.Y + innerTo.Y) / 2);
                var inner = (middle.X - focus.X) * outX + (middle.Y - focus.Y) * outY;

                // Where the first stop fills the outline to its edge there is nothing to run
                var run = far - inner < 1e-6 ? never : far - inner;
                pieces.Add(new(
                    [focus, innerFrom, Beyond(from), Beyond(to), innerTo],
                    middle,
                    (middle.X + outX * run, middle.Y + outY * run)));
            }
        }

        pieces.AddRange(near);
        return pieces;

        (double X, double Y) Drawn((double X, double Y) point) =>
            (focus.X + (point.X - focus.X) * across, focus.Y + (point.Y - focus.Y) * down);

        (double X, double Y) Beyond((double X, double Y) point)
        {
            var distance = Math.Sqrt((point.X - focus.X) * (point.X - focus.X) + (point.Y - focus.Y) * (point.Y - focus.Y));
            var scale = 1 + past / Math.Max(distance, 1e-6);
            return (focus.X + (point.X - focus.X) * scale, focus.Y + (point.Y - focus.Y) * scale);
        }
    }

    // One colour and nothing else
    static PlacedLinearGradient Plain(GradientStop stop, (double X, double Y) at) =>
        new(at, (at.X + 1, at.Y), [stop]);

    static IReadOnlyList<IReadOnlyList<(double X, double Y)>> Contours(IReadOnlyList<IReadOnlyList<(double X, double Y)>>? subpaths, PresetShape preset, double x, double y, double width, double height)
    {
        if (subpaths != null)
        {
            return subpaths
                .Select(contour => (IReadOnlyList<(double X, double Y)>) contour
                    .Select(_ => (x + _.X * width, y + _.Y * height))
                    .ToList())
                .ToList();
        }

        if (preset != PresetShape.Ellipse)
        {
            return [[(x, y), (x + width, y), (x + width, y + height), (x, y + height)]];
        }

        const int points = 120;
        return
        [
            [
                .. Enumerable.Range(0, points)
                    .Select(_ => 2 * Math.PI * _ / points)
                    .Select(_ => (x + width * (0.5 + 0.5 * Math.Cos(_)), y + height * (0.5 + 0.5 * Math.Sin(_))))
            ]
        ];
    }

    static (double Left, double Top, double Width, double Height) Bounds(IReadOnlyList<IReadOnlyList<(double X, double Y)>> contours, double x, double y, double width, double height)
    {
        var points = contours.SelectMany(_ => _).ToList();
        if (points.Count == 0)
        {
            return (x, y, width, height);
        }

        var left = points.Min(_ => _.X);
        var top = points.Min(_ => _.Y);
        var right = points.Max(_ => _.X);
        var bottom = points.Max(_ => _.Y);

        // A shape that fills its box has the box's own numbers
        if (Math.Abs(left - x) <= width * snap &&
            Math.Abs(right - x - width) <= width * snap)
        {
            (left, right) = (x, x + width);
        }

        if (Math.Abs(top - y) <= height * snap &&
            Math.Abs(bottom - y - height) <= height * snap)
        {
            (top, bottom) = (y, y + height);
        }

        return (
            left,
            top,
            left == x && right == x + width ? width : right - left,
            top == y && bottom == y + height ? height : bottom - top);
    }
}
