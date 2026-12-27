using A = OfficeOpenXml.Drawing;

/// <summary>
/// What the parts of a chart are drawn in: what its file says of each and, for all that it leaves out, what the
/// chart's style has (<see cref="ChartStyle"/>). An outline that has a colour and no width, or a width and no
/// colour, has the other from the style, and one with a fill alone the style's outline (PowerPoint 16, Word 16 and
/// Excel 16, 2026-12-27).
/// </summary>
sealed partial class ChartReader
{
    // The style of the chart being read
    ChartStyle style = new(ChartStyle.Default, null, false);

    // How many places its series have in it, in whichever plot: one more than the last series' own, though the
    // file may have no series in some of them
    int seriesCount;

    // Whether it has more plots than one
    bool combined;

    // The number of the chart's style, which an Office 2010 file has twice: as c14:style, a hundred higher, for
    // those that can read it, and as c:style
    static int StyleNumber(OpenXmlElement chartSpace)
    {
        var newer = chartSpace
            .Elements()
            .Where(_ => _.LocalName == "AlternateContent")
            .SelectMany(_ => _.Descendants())
            .FirstOrDefault(_ => _.LocalName == "style");
        return Value(newer ?? Child(chartSpace, "style")) switch
        {
            > 100 and <= 148 and var high => (int) high - 100,
            >= 1 and <= 48 and var number => (int) number,
            _ => ChartStyle.Default
        };
    }

    // A series' place in the chart
    static int Place(OpenXmlElement ser, int position) =>
        Value(Child(ser, "idx")) is >= 0 and < int.MaxValue and var index ? (int) index : position;

    static bool HasLook(OpenXmlElement point) =>
        Child(point, "spPr") != null || Child(point, "marker") != null;

    // Whether a plot's bubbles are 3-D (c:bubble3D)
    static bool IsSpheres(OpenXmlElement? plot) =>
        plot?.Descendants().Any(_ => _.LocalName == "bubble3D" && On(_)) == true;

    // A series and its points in their looks. One that is a line has no fill, whatever the file says of one, and has
    // markers unless it is told to have none. Where the points' colours vary there are so many places for them, and
    // so many slices beyond.
    ChartSeries Dressed(ChartSeries series, OpenXmlElement ser, int position, ChartKind kind, bool isLine, int? places, int extra)
    {
        // Those of a bubble chart, which are given no outline however they are turned about (PowerPoint 16, 2026-12-27)
        var spheres = kind == ChartKind.Bubble && IsSpheres(ser.Parent);
        var number = Place(ser, position);
        var given = new Dictionary<int, OpenXmlElement>();
        foreach (var point in ser.Elements().Where(_ => _.LocalName == "dPt"))
        {
            if (Value(Child(point, "idx")) is >= 0 and var index)
            {
                given[(int) index] = point;
            }
        }

        var color = style.Color(number, seriesCount);
        var look = Look(null, color, number);
        var apart = given.Where(_ => HasLook(_.Value)).Select(_ => _.Key);
        if (places is { } count)
        {
            apart = apart.Concat(Enumerable.Range(0, count + extra));
        }

        var points = apart.Distinct().ToDictionary(_ => _, PointLook);
        for (var point = 0; point < series.Values.Count; point++)
        {
            var owner = given.GetValueOrDefault(point, ser);
            if (IsInverted(point, owner))
            {
                var turned = points.GetValueOrDefault(point, look);
                points[point] = spheres ? Inverted(turned, owner) with {Line = turned.Line} : Inverted(turned, owner);
            }
        }

        return series with
        {
            ColorHex = color,
            Fill = look.Fill,
            Line = look.Line,
            Marker = look.Marker,
            Points = points
        };

        // A bar under its axis, unless it is told not to be. A bubble of a size below 0 is whatever it is told
        // (PowerPoint 16, 2026-12-27).
        bool IsInverted(int point, OpenXmlElement owner) =>
            kind switch
            {
                ChartKind.Bar => series.Values[point] < 0 && (Child(owner, "invertIfNegative") is not { } inverts || On(inverts)),
                ChartKind.Bubble => series.BubbleSizes.ElementAtOrDefault(point) < 0,
                _ => false
            };

        ChartPoint PointLook(int point)
        {
            var own = given.GetValueOrDefault(point);
            if (places is not { } count)
            {
                return Look(own, color, number);
            }

            return Look(own, style.Color(point, count), Child(ser, "marker") == null ? point : number);
        }

        // A point's own shape properties have nothing of its series', but its marker has what it does not say
        ChartPoint Look(OpenXmlElement? point, string automatic, int symbol)
        {
            var properties = Child(point, "spPr") ?? Child(ser, "spPr");
            if (isLine)
            {
                return new(null, Outline(properties, style.Series(automatic)), Marker(Child(point, "marker"), Child(ser, "marker"), automatic, symbol));
            }

            return new(Filled(properties, new(automatic)), Outline(properties, style.Outline(automatic)), null);
        }
    }

    // A marker, or null for none. Its symbol, its size and its look can each be the point's own, its series' or the
    // style's.
    ChartMarker? Marker(OpenXmlElement? own, OpenXmlElement? shared, string color, int automatic)
    {
        var symbol = Attribute(Said("symbol"), "val");
        if (symbol is null or "auto")
        {
            symbol = ChartStyle.MarkerSymbol(automatic);
        }

        if (symbol is "none" or "picture")
        {
            return null;
        }

        var properties = Said("spPr");
        return new(
            symbol,
            Within(Said("size"), 0, 72) ?? style.MarkerSize,
            symbol is "x" or "plus" or "star" ? Paint(properties) : Filled(properties, new(color)),
            Outline(properties, style.MarkerOutline(color)));

        OpenXmlElement? Said(string name) =>
            Child(own, name) ?? Child(shared, name);
    }

    // A bar under its axis, or a bubble below 0, turned about: a colour becomes white, outlined where it was not, or
    // the colour the file has for it (c14:invertSolidFillFmt); a gradient runs the other way, and a pattern's two
    // colours change places. A picture stays as it is. The literal white is the same under any theme.
    ChartPoint Inverted(ChartPoint look, OpenXmlElement owner)
    {
        switch (look.Fill)
        {
            case null or {Picture: not null}:
                return look;
            case {Gradient: { } gradient}:
                return look with
                {
                    Fill = look.Fill with
                    {
                        Gradient = gradient.Reversed()
                    }
                };
            case {Pattern: { } pattern}:
                var inverted = pattern.Inverted();
                return look with
                {
                    Fill = new(inverted.Average())
                    {
                        Pattern = inverted
                    }
                };
        }

        if (InvertedColor(owner) is { } color)
        {
            return look with
            {
                Fill = new(color)
            };
        }

        return look with
        {
            Fill = new("FFFFFF"),
            Line = look.Line ?? style.InvertedOutline
        };
    }

    string? InvertedColor(OpenXmlElement owner)
    {
        var solid = Child(owner, "extLst")?
            .Descendants()
            .FirstOrDefault(_ => _.LocalName == "invertSolidFillFmt")?
            .Descendants()
            .FirstOrDefault(_ => _.LocalName == "solidFill");
        return solid switch
        {
            null => null,
            A.SolidFill known => ShapeParser.ExtractSolidFillColor(known, themeColors),

            // What is in an extension can be read as elements of no type
            _ => ShapeParser.ExtractSolidFillColor(new A.SolidFill(solid.OuterXml), themeColors)
        };
    }

    // A fill and an outline, each the file's or else the automatic one
    ChartFill Fill(OpenXmlElement? properties, ChartFill automatic, double width = ChartStroke.PlainWidth) =>
        new(Filled(properties, automatic.Fill), Outline(properties, automatic.Line, width));

    // What something is filled with; null where it is told to have no fill
    ChartPaint? Filled(OpenXmlElement? properties, ChartPaint? automatic) =>
        Child(properties, "noFill") != null ? null : Paint(properties) ?? automatic;

    // An outline, or a line that is one alone; null where it draws nothing. One painted with a gradient or a pattern
    // takes the one colour that stands for it. The width is what one has that says none and has no automatic one.
    ChartStroke? Outline(OpenXmlElement? properties, ChartStroke? automatic, double width = ChartStroke.PlainWidth)
    {
        if (Child(properties, "ln") is not { } line)
        {
            return automatic;
        }

        var paint = Paint(line);
        if (Child(line, "noFill") != null ||
            (paint?.ColorHex ?? automatic?.ColorHex) is not { } color)
        {
            return null;
        }

        // Up to 1584pt (ST_LineWidth)
        if (int.TryParse(Attribute(line, "w"), out var emus) &&
            emus is >= 0 and <= 20_116_800)
        {
            width = emus / OoxmlUnits.EmusPerPoint;
        }
        else if (automatic != null)
        {
            width = automatic.WidthPoints;
        }

        var cap = Attribute(line, "cap");
        return new(color, width, paint?.Alpha ?? 1, cap == null ? automatic is {RoundCap: true} : cap == "rnd", StrokeJoinReader.Of(line) ?? StrokeJoin.Round);
    }
}
