namespace Morph;

partial class RtfImport
{
    // Groups in groups, deeper than any drawing's
    const int maxShapes = 16;

    // What a drawing holds is deep in the markup as it is
    const int maxTablesInShape = 4;

    readonly Stack<RtfShape> shapes = new();

    // One in the text of another is not there in Word either
    bool StartShape(bool isGroup)
    {
        if (story.IsBox ||
            shapes.Count >= maxShapes ||
            shapes.TryPeek(out var above) && !above.IsGroup)
        {
            return false;
        }

        shapes.Push(new(isGroup));
        state = state with
        {
            Ending = RtfEnding.Shape
        };
        return true;
    }

    bool StartShapeText()
    {
        if (!shapes.TryPeek(out var shape) ||
            shape.IsGroup ||
            shape.Text != null)
        {
            return false;
        }

        var part = new DraftPart("txbxContent", story.Part);
        shape.Text = part.Markup;
        StartStory(
            new(part, story)
            {
                IsBox = true
            });
        return true;
    }

    // Where the shape stands, and how text goes round it
    bool FormatShape()
    {
        if (!reader.Word.StartsWith("shp", StringComparison.Ordinal))
        {
            return false;
        }

        if (!shapes.TryPeek(out var shape))
        {
            return true;
        }

        switch (reader.Word)
        {
            case "shpleft":
                shape.Left = Number;
                break;
            case "shptop":
                shape.Top = Number;
                break;
            case "shpright":
                shape.Right = Number;
                break;
            case "shpbottom":
                shape.Bottom = Number;
                break;
            case "shpbxpage":
                shape.Across = "page";
                break;
            case "shpbxmargin":
                shape.Across = "margin";
                break;
            case "shpbxcolumn":
                shape.Across = "column";
                break;
            case "shpbxignore":
                shape.IgnoresAcross = true;
                break;
            case "shpbypage":
                shape.Down = "page";
                break;
            case "shpbymargin":
                shape.Down = "margin";
                break;
            case "shpbypara":
                shape.Down = "paragraph";
                break;
            case "shpbyignore":
                shape.IgnoresDown = true;
                break;
            case "shpwr":
                shape.Wrap = Number;
                break;
            case "shpwrk":
                shape.Sides = Number;
                break;
            case "shpfblwtxt":
                shape.IsBehindText = IsOn;
                break;
            case "shpz":
                shape.Order = Math.Max(Number, 0);
                break;
        }

        return true;
    }

    // {\sp{\sn its name}{\sv its value}}, the value of a picture's the picture
    void ReadShapeProperty()
    {
        shapes.TryPeek(out var shape);
        var name = "";
        var depth = 1;
        while (depth > 0 &&
               reader.Read())
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    depth++;
                    break;
                case RtfToken.Close:
                    depth--;
                    break;
                case RtfToken.Word when reader.Word == "sn":
                    name = ReadText(state.TextFont, false).Trim();
                    depth--;
                    break;
                case RtfToken.Word when reader.Word == "pict":
                    if (ReadPictureData() is var (data, extension, _, _, _) &&
                        shape != null)
                    {
                        shape.Pictures[name] = draft.AddPicture(story.Part, data, extension);
                    }

                    depth--;
                    break;
                case RtfToken.Word when reader.Word == "sv" && name is not ("pib" or "fillBlip"):
                    var value = ReadText(state.TextFont, false).Trim();
                    shape?.Properties[name] = value;

                    depth--;
                    break;
            }
        }
    }

    void EndShape()
    {
        var shape = shapes.Pop();
        if (shape.Is("fHidden"))
        {
            return;
        }

        var turn = (shape.Number("rotation") / 65536d % 360 + 360) % 360;
        if (shapes.TryPeek(out var group))
        {
            var (left, top) = (shape.Number("relLeft"), shape.Number("relTop"));
            var member = GraphicOf(shape, turn, Upright(left, top, shape.Number("relRight") - left, shape.Number("relBottom") - top, turn), "wpg:grpSp");
            group.Members.Append(member);
            Count(member.Length);
            return;
        }

        var place = Upright(shape.Left, shape.Top, (long) shape.Right - shape.Left, (long) shape.Bottom - shape.Top, turn);
        place = (place.Left * emusToTwip, place.Top * emusToTwip, place.Width * emusToTwip, place.Height * emusToTwip);
        if (GraphicOf(shape, turn, place with {Left = 0, Top = 0}, "wpg:wgp") is not { Length: > 0 } graphic)
        {
            return;
        }

        var kind = graphic[1..].Split(':')[0] switch
        {
            "pic" => "http://schemas.openxmlformats.org/drawingml/2006/picture",
            "wpg" => WordDraft.GroupNamespace,
            _ => WordDraft.ShapeNamespace
        };
        graphic = $"""<a:graphic><a:graphicData uri="{kind}">{graphic}</a:graphicData></a:graphic>""";
        var extent = $"""<wp:extent cx="{place.Width}" cy="{place.Height}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>""";
        var identity = $"""<wp:docPr id="{++pictures}" name=""/>""";

        // How Word writes one that stands in the line as a letter does
        if (shape.Is("fPseudoInline"))
        {
            AddApart($"""<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">{extent}{identity}{graphic}</wp:inline></w:drawing>""");
            return;
        }

        var across = !shape.IgnoresAcross ? shape.Across : shape.Number("posrelh", -1) switch
        {
            0 => "margin",
            1 => "page",
            2 => "column",
            3 => "character",
            _ => shape.Across
        };
        var down = !shape.IgnoresDown ? shape.Down : shape.Number("posrelv", -1) switch
        {
            0 => "margin",
            1 => "page",
            2 => "paragraph",
            3 => "line",
            _ => shape.Down
        };
        var acrossAt = shape.Number("posh") switch
        {
            1 => "<wp:align>left</wp:align>",
            2 => "<wp:align>center</wp:align>",
            3 => "<wp:align>right</wp:align>",
            4 => "<wp:align>inside</wp:align>",
            5 => "<wp:align>outside</wp:align>",
            _ => $"<wp:posOffset>{place.Left}</wp:posOffset>"
        };
        var downAt = shape.Number("posv") switch
        {
            1 => "<wp:align>top</wp:align>",
            2 => "<wp:align>center</wp:align>",
            3 => "<wp:align>bottom</wp:align>",
            4 => "<wp:align>inside</wp:align>",
            5 => "<wp:align>outside</wp:align>",
            _ => $"<wp:posOffset>{place.Top}</wp:posOffset>"
        };
        var sides = shape.Sides switch
        {
            1 => "left",
            2 => "right",
            3 => "largest",
            _ => "bothSides"
        };
        var wrap = shape.Wrap switch
        {
            1 => "<wp:wrapTopAndBottom/>",
            3 => "<wp:wrapNone/>",
            _ => $"""<wp:wrapSquare wrapText="{sides}"/>"""
        };
        var isBehind = shape.IsBehindText || shape.Is("fBehindDocument");
        AddApart(
            $"""<w:drawing><wp:anchor distT="{Distance("dyWrapDistTop", 0)}" distB="{Distance("dyWrapDistBottom", 0)}" distL="{Distance("dxWrapDistLeft", 114300)}" distR="{Distance("dxWrapDistRight", 114300)}" simplePos="0" relativeHeight="{shape.Order + 1L}" behindDoc="{(isBehind ? 1 : 0)}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="{across}">{acrossAt}</wp:positionH><wp:positionV relativeFrom="{down}">{downAt}</wp:positionV>{extent}{wrap}{identity}{graphic}</wp:anchor></w:drawing>""");

        long Distance(string property, long otherwise) =>
            Math.Clamp(shape.Number(property, otherwise), 0, 31680 * emusToTwip);
    }

    // A shape turned nearer to its side than to upright has its edges said as they are when it is on its side:
    // the box it is turned from stands crosswise over the same middle.
    static (long Left, long Top, long Width, long Height) Upright(long left, long top, long width, long height, double turn) =>
        (int) ((turn + 45) / 90) % 2 == 0
            ? (left, top, width, height)
            : (left + (width - height) / 2, top + (height - width) / 2, height, width);

    // What the shape is drawn as, or nothing for one this has no outline for: one drawn by hand, or of a kind
    // Office has no name for.
    string GraphicOf(RtfShape shape, double turn, (long Left, long Top, long Width, long Height) place, string groupElement)
    {
        if (place.Width < 0 ||
            place.Height < 0)
        {
            return "";
        }

        var inGroup = groupElement == "wpg:grpSp";
        var turned = (long) (turn * 60000);
        var frame =
            $"""<a:xfrm rot="{turned}" flipH="{Flip("FlipH")}" flipV="{Flip("FlipV")}"><a:off x="{place.Left}" y="{place.Top}"/><a:ext cx="{place.Width}" cy="{place.Height}"/>""";
        if (shape.IsGroup)
        {
            var (left, top) = (shape.Number("groupLeft"), shape.Number("groupTop"));
            return shape.Members.Length == 0
                ? ""
                : $"""<{groupElement}><wpg:cNvGrpSpPr/><wpg:grpSpPr>{frame}<a:chOff x="{left}" y="{top}"/><a:chExt cx="{shape.Number("groupRight") - left}" cy="{shape.Number("groupBottom") - top}"/></a:xfrm></wpg:grpSpPr>{shape.Members}</{groupElement}>""";
        }

        var kind = shape.Number("shapeType", 1);
        var isPicture = shape.Pictures.TryGetValue("pib", out var picture);
        var text = shape.Text is {Length: > 0} ? shape.Text.ToString() : null;
        var geometry = isPicture ? "rect" : GeometryOf(kind);
        if (geometry == null &&
            text == null)
        {
            return "";
        }

        // One with no outline here still has its text
        var isDrawn = geometry != null;
        var isLine = geometry is "line" || geometry?.Contains("Connector") == true;
        var outline = isDrawn && shape.Is("fLine", kind != 75) ? OutlineOf(shape) : "<a:ln><a:noFill/></a:ln>";
        var painted = $"{frame}</a:xfrm><a:prstGeom prst=\"{geometry ?? "rect"}\"><a:avLst>{Adjusted(shape, geometry)}</a:avLst></a:prstGeom>";
        if (isPicture)
        {
            var crop = $"""<a:srcRect l="{Crop("Left")}" t="{Crop("Top")}" r="{Crop("Right")}" b="{Crop("Bottom")}"/>""";
            return
                $"""<pic:pic><pic:nvPicPr><pic:cNvPr id="{++pictures}" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{picture}"/>{crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>{painted}{outline}</pic:spPr></pic:pic>""";
        }

        var fill = !isDrawn || isLine || !shape.Is("fFilled", true)
            ? "<a:noFill/>"
            : shape.Pictures.TryGetValue("fillBlip", out var paint) && shape.Number("fillType") == 3
                ? $"""<a:blipFill><a:blip r:embed="{paint}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>"""
                : SolidFill(shape, "fill", 0xFFFFFF);
        var box = text == null ? "" : $"<wps:txbx><w:txbxContent>{text}</w:txbxContent></wps:txbx>";
        var identity = inGroup ? $"""<wps:cNvPr id="{++pictures}" name=""/>""" : "";
        return $"<wps:wsp>{identity}<wps:cNvSpPr/><wps:spPr>{painted}{fill}{outline}</wps:spPr>{box}{BodyOf(shape)}</wps:wsp>";

        int Flip(string way) =>
            shape.Is((inGroup ? "fRel" : "f") + way) ? 1 : 0;

        // A share of the picture out of 65536
        long Crop(string side) =>
            Math.Clamp(shape.Number("cropFrom" + side), -655360, 65536) * 100_000 / 65536;
    }

    static string SolidFill(RtfShape shape, string part, int otherwise)
    {
        var color = shape.Number(part + "Color", otherwise);
        var opacity = Math.Clamp(shape.Number(part + "Opacity", 65536), 0, 65536) * 100_000 / 65536;

        // Red is the lowest byte. The highest says it is an entry of a scheme or of the system's, which are not there.
        return $"""<a:solidFill><a:srgbClr val="{color & 0xFF:X2}{color >> 8 & 0xFF:X2}{color >> 16 & 0xFF:X2}"><a:alpha val="{opacity}"/></a:srgbClr></a:solidFill>""";
    }

    static string OutlineOf(RtfShape shape)
    {
        var dash = shape.Number("lineDashing") switch
        {
            1 => "sysDash",
            2 => "sysDot",
            3 => "sysDashDot",
            4 => "sysDashDotDot",
            5 => "dot",
            6 => "dash",
            7 => "lgDash",
            8 => "dashDot",
            9 => "lgDashDot",
            10 => "lgDashDotDot",
            _ => "solid"
        };
        return
            $"""<a:ln w="{Math.Clamp(shape.Number("lineWidth", 9525), 0, 20116800)}">{SolidFill(shape, "line", 0)}<a:prstDash val="{dash}"/>{Head("headEnd", "lineStartArrowhead")}{Head("tailEnd", "lineEndArrowhead")}</a:ln>""";

        string Head(string element, string property)
        {
            var kind = shape.Number(property) switch
            {
                1 => "triangle",
                2 => "stealth",
                3 => "diamond",
                4 => "oval",
                5 => "arrow",
                _ => null
            };
            return kind == null ? "" : $"""<a:{element} type="{kind}"/>""";
        }
    }

    static string BodyOf(RtfShape shape)
    {
        var turned = shape.Number("txflTextFlow") switch
        {
            1 => "eaVert",
            2 => "vert270",
            3 => "vert",
            _ => "horz"
        };
        var anchor = shape.Number("anchorText") switch
        {
            1 or 4 => "ctr",
            2 or 5 => "b",
            _ => "t"
        };
        var wrap = shape.Number("WrapText") == 2 ? "none" : "square";
        return
            $"""<wps:bodyPr vert="{turned}" wrap="{wrap}" lIns="{Inset("dxTextLeft", 91440)}" tIns="{Inset("dyTextTop", 45720)}" rIns="{Inset("dxTextRight", 91440)}" bIns="{Inset("dyTextBottom", 45720)}" anchor="{anchor}">{(shape.Is("fFitShapeToText") ? "<a:spAutoFit/>" : "<a:noAutofit/>")}</wps:bodyPr>""";

        long Inset(string property, long otherwise) =>
            Math.Clamp(shape.Number(property, otherwise), 0, 20116800);
    }

    // How round the corners are, the one adjustment said the same way in both: of the shorter side, out of 21600
    static string Adjusted(RtfShape shape, string? geometry) =>
        geometry == "roundRect" && shape.Number("adjustValue", -1) is >= 0 and var round
            ? $"""<a:gd name="adj" fmla="val {Math.Min(round, 10800) * 100_000 / 21600}"/>"""
            : "";

    // DrawingML's name for one of Office's shapes
    static string? GeometryOf(long kind) =>
        kind switch
        {
            1 or 75 or 202 => "rect",
            2 => "roundRect",
            3 => "ellipse",
            4 => "diamond",
            5 => "triangle",
            6 => "rtTriangle",
            7 => "parallelogram",
            8 => "trapezoid",
            9 => "hexagon",
            10 => "octagon",
            11 => "plus",
            12 => "star5",
            13 => "rightArrow",
            15 => "homePlate",
            16 => "cube",
            19 => "arc",
            20 => "line",
            22 => "can",
            23 => "donut",
            32 => "straightConnector1",
            33 => "bentConnector2",
            34 => "bentConnector3",
            35 => "bentConnector4",
            36 => "bentConnector5",
            37 => "curvedConnector2",
            38 => "curvedConnector3",
            39 => "curvedConnector4",
            40 => "curvedConnector5",
            55 => "chevron",
            56 => "pentagon",
            57 => "noSmoking",
            58 => "star8",
            59 => "star16",
            60 => "star32",
            61 => "wedgeRectCallout",
            62 => "wedgeRoundRectCallout",
            63 => "wedgeEllipseCallout",
            64 => "wave",
            65 => "foldedCorner",
            66 => "leftArrow",
            67 => "downArrow",
            68 => "upArrow",
            69 => "leftRightArrow",
            70 => "upDownArrow",
            71 => "irregularSeal1",
            72 => "irregularSeal2",
            73 => "lightningBolt",
            74 => "heart",
            76 => "quadArrow",
            84 => "bevel",
            85 => "leftBracket",
            86 => "rightBracket",
            87 => "leftBrace",
            88 => "rightBrace",
            92 => "star24",
            95 => "blockArc",
            96 => "smileyFace",
            106 => "cloudCallout",
            183 => "sun",
            184 => "moon",
            185 => "bracketPair",
            186 => "bracePair",
            187 => "star4",
            188 => "doubleWave",
            _ => null
        };
}
