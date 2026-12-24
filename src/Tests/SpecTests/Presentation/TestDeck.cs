/// <summary>Builds decks out of slide markup and parses them.</summary>
static class TestDeck
{
    const string namespaces = """xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" """;

    const string group = """<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>""";

    const string placeholderFill = """<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>""";

    public const string PlaceholderFills = placeholderFill + placeholderFill + placeholderFill;

    /// <summary>The elements of each slide of a deck.</summary>
    public static List<List<DocumentElement>> Parse(params TestSlide[] slides)
    {
        using var stream = Build(slides);
        var parsed = new List<List<DocumentElement>>
        {
            new()
        };
        foreach (var element in PowerPointConverter.Parse(stream, null).Elements)
        {
            if (element is PageBreakElement)
            {
                parsed.Add([]);
            }
            else
            {
                parsed[^1].Add(element);
            }
        }

        return parsed;
    }

    /// <summary>The elements of a one-slide deck of the given shapes.</summary>
    public static List<DocumentElement> Parse(string shapes) =>
        Parse(new TestSlide(shapes))[0];

    public static MemoryStream Build(params TestSlide[] slides)
    {
        var stream = new MemoryStream();
        using (var document = PresentationDocument.Create(stream, PresentationDocumentType.Presentation))
        {
            var presentation = document.AddPresentationPart();
            var ids = new StringBuilder();
            for (var i = 0; i < slides.Length; i++)
            {
                var slide = AddSlide(presentation, slides[i]);
                ids.Append(CultureInfo.InvariantCulture, $"""<p:sldId id="{256 + i}" r:id="{presentation.GetIdOfPart(slide)}"/>""");
            }

            presentation.Presentation = new($"""<p:presentation {namespaces}><p:sldIdLst>{ids}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>""");
        }

        stream.Position = 0;
        return stream;
    }

    static SlidePart AddSlide(PresentationPart presentation, TestSlide slide)
    {
        var part = presentation.AddNewPart<SlidePart>();
        var layout = part.AddNewPart<SlideLayoutPart>();
        var master = layout.AddNewPart<SlideMasterPart>();
        presentation.AddPart(master);
        master.AddNewPart<ThemePart>().Theme = new(Theme(slide));
        master.SlideMaster = new($"<p:sldMaster {namespaces}><p:cSld>{slide.MasterBackground}<p:spTree>{group}</p:spTree></p:cSld></p:sldMaster>");
        layout.SlideLayout = new($"<p:sldLayout {namespaces}><p:cSld><p:spTree>{group}{slide.LayoutShapes}</p:spTree></p:cSld></p:sldLayout>");
        part.Slide = new($"<p:sld {namespaces}><p:cSld>{slide.Background}<p:spTree>{group}{slide.Shapes}</p:spTree></p:cSld></p:sld>");
        if (slide.Link is { } link)
        {
            part.AddHyperlinkRelationship(new(link), true, "rIdLink");
        }

        if (slide.Picture is { } picture)
        {
            var image = part.AddNewPart<ImagePart>(slide.PictureType, "rIdPicture");
            using var data = new MemoryStream(picture);
            image.FeedData(data);
        }

        if (slide.Svg is { } svg)
        {
            using var data = new MemoryStream(svg);
            part.AddNewPart<ImagePart>("image/svg+xml", "rIdSvg").FeedData(data);
        }

        if (slide.Diagram is { } diagram)
        {
            const string drawing = "http://schemas.microsoft.com/office/drawing/2008/diagram";
            part.AddNewPart<DiagramPersistLayoutPart>("rIdDrawing").Drawing = new($"""<dsp:drawing xmlns:dsp="{drawing}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>{diagram}</dsp:spTree></dsp:drawing>""");
            part.AddNewPart<DiagramDataPart>("rIdDiagram").DataModelRoot = new($"""<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst/><dgm:extLst><a:ext uri="{drawing}"><dsp:dataModelExt xmlns:dsp="{drawing}" relId="rIdDrawing" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>""");
        }

        return part;
    }

    /// <summary>A blank picture, to embed as <see cref="TestSlide.Picture"/>.</summary>
    public static byte[] Png(int width, int height)
    {
        using var image = new Image<Rgba32>(width, height);
        using var stream = new MemoryStream();
        image.SaveAsPng(stream);
        return stream.ToArray();
    }

    /// <summary>A shape filling the box, in EMU, whose <c>p:spPr</c> ends in <paramref name="properties"/>.</summary>
    public static string Shape(string properties, string text = "", string style = "", string preset = "rect", string attributes = "", string textBody = "<a:bodyPr/>") =>
        $"""
         <p:sp><p:nvSpPr><p:cNvPr id="2" name="Box" {attributes}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
         <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="{preset}"><a:avLst/></a:prstGeom>{properties}</p:spPr>
         {style}
         <p:txBody>{textBody}<a:p>{(text.Length == 0 ? "" : $"<a:r><a:rPr/><a:t>{text}</a:t></a:r>")}</a:p></p:txBody></p:sp>
         """;

    /// <summary>
    /// A table whose <c>a:tblPr</c> says <paramref name="attributes"/> and names the table style
    /// <paramref name="styleId"/>, its columns in points and each row the markup of its cells.
    /// </summary>
    public static string Table(string attributes, string styleId, int[] columns, params string[] rows)
    {
        var style = styleId.Length == 0 ? "" : $"<a:tableStyleId>{styleId}</a:tableStyleId>";
        var grid = string.Concat(columns.Select(_ => $"""<a:gridCol w="{_ * 12700}"/>"""));
        var body = string.Concat(rows.Select(_ => $"""<a:tr h="254000">{_}</a:tr>"""));
        return $"""
                <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
                <p:xfrm><a:off x="0" y="0"/><a:ext cx="{columns.Sum() * 12700}" cy="{rows.Length * 254000}"/></p:xfrm>
                <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr {attributes}>{style}</a:tblPr><a:tblGrid>{grid}</a:tblGrid>{body}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>
                """;
    }

    static string Theme(TestSlide slide)
    {
        var lines = string.Concat(slide.LineWidths.Select(_ => $"""<a:ln w="{_ * 12700}">{placeholderFill}</a:ln>"""));
        const string effect = "<a:effectStyle><a:effectLst/></a:effectStyle>";
        return $"""
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements>
                <a:clrScheme name="Test"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
                <a:accent1><a:srgbClr val="{slide.Accent1}"/></a:accent1><a:accent2><a:srgbClr val="{slide.Accent2}"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
                <a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>
                <a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>
                <a:fontScheme name="Test"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="{slide.BodyFont}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
                <a:fmtScheme name="Test"><a:fillStyleLst>{slide.Fills}</a:fillStyleLst><a:lnStyleLst>{lines}</a:lnStyleLst><a:effectStyleLst>{effect}{effect}{effect}</a:effectStyleLst><a:bgFillStyleLst>{slide.BackgroundFills}</a:bgFillStyleLst></a:fmtScheme>
                </a:themeElements></a:theme>
                """;
    }
}
