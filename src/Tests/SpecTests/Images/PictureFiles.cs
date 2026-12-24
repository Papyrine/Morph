using XDR = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>Builds Word documents, slides and sheets that hold pictures and shapes, out of the markup of what is done to them.</summary>
static class PictureFiles
{
    const int emu = 12700;

    const string namespaces =
        """
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        """;

    const string legacy =
        """
        xmlns:v="urn:schemas-microsoft-com:vml"
        xmlns:o="urn:schemas-microsoft-com:office:office"
        xmlns:w10="urn:schemas-microsoft-com:office:word"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        """;

    /// <summary>
    /// A Word document of one 100 by 60pt picture in the line, with the <paramref name="frame"/> it has there and
    /// what the <paramref name="crop"/> of its fill leaves of it.
    /// </summary>
    public static ParsedDocument Inline(byte[] picture, string blip = "", string properties = "", string? frame = null, string crop = "") =>
        Parse(picture, InLine(Picture(blip, properties, frame, crop)));

    /// <summary>The same floating 50pt down and across the page.</summary>
    public static ParsedDocument Floating(byte[] picture, string blip = "", string properties = "", string? frame = null, string crop = "", bool behind = false) =>
        Parse(picture, Anchor(Picture(blip, properties, frame, crop), behind));

    /// <summary>The same in a group that floats there.</summary>
    public static ParsedDocument InGroup(byte[] picture, string blip = "", string properties = "", string? frame = null) =>
        Parse(picture, Anchor(Graphic("Group", Group(WordPicture(blip, properties, frame)))));

    /// <summary>The run of a 100 by 60pt picture in the line.</summary>
    public static string InlineRun(string blip = "", string properties = "", string? frame = null) =>
        $"<w:r><w:drawing>{InLine(Picture(blip, properties, frame))}</w:drawing></w:r>";

    /// <summary>The run of a 100 by 60pt shape in the line that the picture fills.</summary>
    public static string FilledRun(string blip = "", string properties = "") =>
        $"<w:r><w:drawing>{InLine(Graphic("Shape", WordShape(blip, properties, "<a:stretch><a:fillRect/></a:stretch>", "")))}</w:drawing></w:r>";

    /// <summary>A Word document of one 100 by 60pt shape filled with the picture, 50pt down and across, with its text.</summary>
    public static ParsedDocument Filled(byte[] png, string blip = "", string properties = "", string fill = "<a:stretch><a:fillRect/></a:stretch>", bool behind = false, string text = "") =>
        Parse(png, Anchor(Graphic("Shape", WordShape(blip, properties, fill, text)), behind));

    /// <summary>The same in a group that floats there.</summary>
    public static ParsedDocument FilledInGroup(byte[] png, string blip = "", string properties = "", string fill = "<a:stretch><a:fillRect/></a:stretch>", bool behind = false, string text = "") =>
        Parse(png, Anchor(Graphic("Group", Group(WordShape(blip, properties, fill, text))), behind));

    /// <summary>The same in the line.</summary>
    public static ParsedDocument FilledInline(byte[] png, string blip = "", string properties = "", string fill = "<a:stretch><a:fillRect/></a:stretch>", string text = "") =>
        Parse(png, InLine(Graphic("Shape", WordShape(blip, properties, fill, text))));

    /// <summary>The same in a group in the line.</summary>
    public static ParsedDocument FilledInInlineGroup(byte[] png, string blip = "", string properties = "", string fill = "<a:stretch><a:fillRect/></a:stretch>", string text = "") =>
        Parse(png, InLine(Graphic("Group", Group(WordShape(blip, properties, fill, text)))));

    /// <summary>
    /// A Word document of one 100 by 60pt picture in a group in the line, or with the <paramref name="frame"/>
    /// it has there.
    /// </summary>
    public static ParsedDocument InInlineGroup(byte[] png, string blip = "", string properties = "", string? frame = null) =>
        Parse(png, InLine(Graphic("Group", Group(WordPicture(blip, properties, frame)))));

    /// <summary>
    /// A Word document of one 100 by 60pt shape, 50pt down and across, whose properties end in
    /// <paramref name="properties"/>.
    /// </summary>
    public static ParsedDocument Shape(string properties, string text = "", bool behind = false) =>
        Parse([], Anchor(Graphic("Shape", WordShape(properties, text)), behind));

    /// <summary>The same in a group that floats there.</summary>
    public static ParsedDocument ShapeInGroup(string properties, string text = "", bool behind = false) =>
        Parse([], Anchor(Graphic("Group", Group(WordShape(properties, text))), behind));

    /// <summary>The same in the line.</summary>
    public static ParsedDocument ShapeInline(string properties, string text = "") =>
        Parse([], InLine(Graphic("Shape", WordShape(properties, text))));

    /// <summary>The same in a group in the line.</summary>
    public static ParsedDocument ShapeInInlineGroup(string properties, string text = "") =>
        Parse([], InLine(Graphic("Group", Group(WordShape(properties, text)))));

    /// <summary>A slide of one shape: where it stands and its outline, what else its properties hold, and its text.</summary>
    public static List<DocumentElement> SlideShape(string frame, string properties, string text = "") =>
        OneSlide(
            [],
            $"""
             <p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{frame}{properties}</p:spPr>
             <p:txBody><a:bodyPr anchor="ctr"/>{SlideText(text)}</p:txBody></p:sp>
             """);

    /// <summary>A slide of one placeholder whose frame and properties its layout's shape has.</summary>
    public static List<DocumentElement> SlidePlaceholder(string frame, string properties)
    {
        const string start = """<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>""";
        return TestDeck.Parse(new TestSlide($"{start}<p:spPr/><p:txBody><a:bodyPr/>{SlideText("E")}</p:txBody></p:sp>")
        {
            LayoutShapes = $"{start}<p:spPr>{frame}{properties}</p:spPr></p:sp>"
        })[0];
    }

    /// <summary>A slide of SmartArt of one shape.</summary>
    public static List<DocumentElement> SlideDiagram(string frame, string properties, string text = "") =>
        TestDeck.Parse(new TestSlide(
            $"""
             <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
             <p:xfrm><a:off x="0" y="0"/><a:ext cx="{200 * emu}" cy="{200 * emu}"/></p:xfrm>
             <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rIdDiagram"/></a:graphicData></a:graphic></p:graphicFrame>
             """)
        {
            Diagram = $"""<dsp:sp modelId="1"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>{frame}{properties}</dsp:spPr><dsp:txBody><a:bodyPr anchor="ctr"/>{SlideText(text)}</dsp:txBody></dsp:sp>"""
        })[0];

    /// <summary>
    /// The drawings of a sheet of one 100 by 60pt picture, 50pt down and across, printed at a percentage of
    /// its size. <paramref name="properties"/> are what follows its frame.
    /// </summary>
    public static List<DocumentElement> SheetPicture(byte[] png, string blip = "", string properties = "", string crop = "", string geometry = "rect", int percent = 100) =>
        Sheet(
            png,
            $"""
             <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture"/><xdr:cNvPicPr/></xdr:nvPicPr>
             <xdr:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip>{crop}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>{Box(50, 50, 100, 60, geometry)}{properties}</xdr:spPr></xdr:pic>
             """,
            percent);

    /// <summary>The same of a shape, which the picture can fill (<see cref="Fill"/>), with its text.</summary>
    public static List<DocumentElement> SheetShape(byte[] png, string properties, string text = "", int percent = 100) =>
        Sheet(
            png,
            $"""
             <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>{Frame}{properties}</xdr:spPr>
             <xdr:txBody><a:bodyPr anchor="ctr"/>{SlideText(text)}</xdr:txBody></xdr:sp>
             """,
            percent);

    /// <summary>
    /// A workbook of the picture turned upright, 70 to 130 points across and 30 to 130 down, over rows 20 points
    /// tall of which the first two are a page of their own.
    /// </summary>
    public static ParsedDocument SheetPages(byte[] picture) =>
        Workbook(
            picture,
            $"""
             <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture"/><xdr:cNvPicPr/></xdr:nvPicPr>
             <xdr:blipFill><a:blip r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>{Box(50, 50, 100, 60, turn: 90)}</xdr:spPr></xdr:pic>
             """,
            string.Concat(Enumerable.Range(1, 8).Select(_ => $"""<row r="{_}" ht="20" customHeight="1"><c r="A{_}"><v>1</v></c></row>""")),
            """<rowBreaks count="1" manualBreakCount="1"><brk id="2" max="16383" man="1"/></rowBreaks>""",
            whole: false);

    /// <summary>The picture of the file as a shape's fill.</summary>
    public static string Fill(string blip = "", string fill = "<a:stretch><a:fillRect/></a:stretch>") =>
        $"""<a:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip>{fill}</a:blipFill>""";

    // A sheet drawn whole is not put through what Excel maps its rows onto the printer by
    static List<DocumentElement> Sheet(byte[] png, string drawing, int percent) =>
    [
        .. Workbook(png, drawing, """<row r="1"><c r="A1"><v>1</v></c></row>""", $"""<pageSetup scale="{percent}"/>""", percent == 100).Elements
            .Where(_ => _ is FloatingImageElement or FloatingShapeElement or FloatingTextBoxElement)
    ];

    static ParsedDocument Workbook(byte[] png, string drawing, string rows, string settings, bool whole)
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, autoSave: true))
        {
            var workbook = document.AddWorkbookPart();
            var sheet = workbook.AddNewPart<WorksheetPart>();
            sheet.Worksheet = new($"""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{rows}</sheetData>{settings}</worksheet>""");
            var drawings = sheet.AddNewPart<DrawingsPart>();
            using (var data = new MemoryStream(png))
            {
                drawings.AddNewPart<ImagePart>(ContentType(png), "rIdPicture").FeedData(data);
            }

            drawings.WorksheetDrawing = new XDR.WorksheetDrawing(
                $"""
                 <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" {namespaces}>
                 <xdr:absoluteAnchor><xdr:pos x="{50 * emu}" y="{50 * emu}"/><xdr:ext cx="{100 * emu}" cy="{60 * emu}"/>{drawing}<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>
                 """);
            sheet.Worksheet.Append(new S.Drawing
            {
                Id = sheet.GetIdOfPart(drawings)
            });
            workbook.Workbook = new(
                new S.Sheets(
                    new S.Sheet
                    {
                        Id = workbook.GetIdOfPart(sheet),
                        SheetId = 1,
                        Name = "Sheet1"
                    }));
        }

        stream.Position = 0;
        return ExcelConverter.Parse(stream, null, null, useLetterPageSize: false, onePagePerSheet: whole);
    }

    static string SlideText(string text) =>
        text.Length == 0
            ? """<a:p><a:endParaRPr lang="en-US"/></a:p>"""
            : $"""<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr><a:t>{text}</a:t></a:r></a:p>""";

    /// <summary>A slide of one 100 by 60pt picture, 50pt down and across.</summary>
    public static List<DocumentElement> Slide(byte[] png, string blip = "", string properties = "") =>
        OneSlide(
            png,
            $"""
             <p:pic><p:nvPicPr><p:cNvPr id="2" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
             <p:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{Frame}{properties}</p:spPr></p:pic>
             """);

    /// <summary>A slide of one 100 by 60pt shape filled with the picture, 50pt down and across.</summary>
    public static List<DocumentElement> SlideFilled(byte[] png, string blip = "", string properties = "", string fill = "<a:stretch><a:fillRect/></a:stretch>", byte[]? svg = null) =>
        OneSlide(
            png,
            $"""
             <p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
             <p:spPr>{Frame}<a:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip>{fill}</a:blipFill>{properties}</p:spPr></p:sp>
             """,
            svg);

    /// <summary>A slide of a table of one cell, 100 by 60pt in the corner, filled with the picture.</summary>
    public static List<DocumentElement> SlideCell(byte[] png, string blip = "") =>
        TestDeck.Parse(new TestSlide(
            TestDeck.Table(
                "",
                "{2D5ABB26-0587-4C30-8999-92F81FD0307C}",
                [100],
                $"""<a:tc><a:txBody><a:bodyPr/><a:p><a:endParaRPr sz="800"/></a:p></a:txBody><a:tcPr><a:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill></a:tcPr></a:tc>""")
                .Replace("h=\"254000\"", $"h=\"{60 * emu}\""))
        {
            Picture = png
        })[0];

    /// <summary>A slide of one embedded object, 200pt square in the corner, over the EMF it is previewed by.</summary>
    public static List<DocumentElement> SlideObject(byte[] emf) =>
        TestDeck.Parse(new TestSlide(
            $"""
             <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Object"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
             <p:xfrm><a:off x="0" y="0"/><a:ext cx="{200 * emu}" cy="{200 * emu}"/></p:xfrm>
             <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="Chart" progId="MSGraph.Chart.8"><p:embed/>
             <p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic>
             </p:oleObj></a:graphicData></a:graphic></p:graphicFrame>
             """)
        {
            Picture = emf,
            PictureType = "image/x-emf"
        })[0];

    static List<DocumentElement> OneSlide(byte[] png, string shape, byte[]? svg = null) =>
        TestDeck.Parse(new TestSlide(shape)
        {
            Picture = png,
            PictureType = ContentType(png),
            Svg = svg
        })[0];

    /// <summary>A 100 by 60pt box, 50pt down and across.</summary>
    public static string Frame { get; } = Box(50, 50, 100, 60);

    /// <summary>A box in points, the outline it has and the degrees it is turned.</summary>
    public static string Box(double x, double y, double width, double height, string geometry = "rect", int turn = 0) =>
        string.Create(CultureInfo.InvariantCulture, $"""<a:xfrm rot="{turn * 60000}"><a:off x="{x * emu}" y="{y * emu}"/><a:ext cx="{width * emu}" cy="{height * emu}"/></a:xfrm><a:prstGeom prst="{geometry}"><a:avLst/></a:prstGeom>""");

    // A drawing's own frame stands in its corner; where that is, the anchor says
    static string OwnFrame { get; } =
        Frame.Replace($"""<a:off x="{50 * emu}" y="{50 * emu}"/>""", """<a:off x="0" y="0"/>""");

    static string Picture(string blip, string properties, string? frame = null, string crop = "") =>
        $"""<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">{WordPicture(blip, properties, frame, crop)}</a:graphicData></a:graphic>""";

    static string WordPicture(string blip, string properties, string? frame = null, string crop = "") =>
        $"""
         <pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture" descr="A &lt;b&gt; picture"/><pic:cNvPicPr/></pic:nvPicPr>
         <pic:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip>{crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>{frame ?? OwnFrame}{properties}</pic:spPr></pic:pic>
         """;

    static string WordShape(string blip, string properties, string fill, string text) =>
        WordShape($"""<a:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip>{fill}</a:blipFill>{properties}""", text);

    static string WordShape(string properties, string text)
    {
        var box = text.Length == 0
            ? ""
            : $"""<wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="36"/></w:rPr><w:t>{text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>""";
        return $"""<wps:wsp><wps:cNvSpPr/><wps:spPr>{OwnFrame}{properties}</wps:spPr>{box}<wps:bodyPr anchor="ctr"/></wps:wsp>""";
    }

    static string Group(string member) =>
        $"""<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{100 * emu}" cy="{60 * emu}"/><a:chOff x="0" y="0"/><a:chExt cx="{100 * emu}" cy="{60 * emu}"/></a:xfrm></wpg:grpSpPr>{member}</wpg:wgp>""";

    static string Graphic(string kind, string drawing) =>
        $"""<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessing{kind}">{drawing}</a:graphicData></a:graphic>""";

    static string InLine(string graphic) =>
        $"""<wp:inline><wp:extent cx="{100 * emu}" cy="{60 * emu}"/><wp:docPr id="1" name="Picture"/>{graphic}</wp:inline>""";

    static string Anchor(string graphic, bool behind = false) =>
        $"""
         <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="{(behind ? 1 : 0)}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
         <wp:positionH relativeFrom="page"><wp:posOffset>{50 * emu}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>{50 * emu}</wp:posOffset></wp:positionV>
         <wp:extent cx="{100 * emu}" cy="{60 * emu}"/><wp:wrapNone/><wp:docPr id="1" name="Picture"/>{graphic}</wp:anchor>
         """;

    static ParsedDocument Parse(byte[] png, string drawing) =>
        Document(png, $"<w:p><w:r><w:drawing>{drawing}</w:drawing></w:r></w:p>");

    /// <summary>
    /// A Word document of these paragraphs on a page of 300pt square with margins of 20, which reach the picture as
    /// <c>rIdPicture</c>, as those of its header do.
    /// </summary>
    public static ParsedDocument Document(byte[] picture, string body, string header = "")
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            AddPicture(main);
            var reference = "";
            if (header.Length > 0)
            {
                var part = main.AddNewPart<HeaderPart>("rIdHeader");
                AddPicture(part);
                using var writer = new StreamWriter(part.GetStream(FileMode.Create));
                writer.Write($"<w:hdr {namespaces} {legacy}>{header}</w:hdr>");
                reference = """<w:headerReference w:type="default" r:id="rIdHeader"/>""";
            }

            // Written as it stands: the SDK reads markup as Strict, which has no VML
            using var text = new StreamWriter(main.GetStream(FileMode.Create));
            text.Write($"""<w:document {namespaces} {legacy}><w:body>{body}<w:sectPr>{reference}<w:pgSz w:w="6000" w:h="6000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="400" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>""");
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);

        void AddPicture(OpenXmlPartContainer part)
        {
            using var data = new MemoryStream(picture);
            part.AddNewPart<ImagePart>(ContentType(picture), "rIdPicture").FeedData(data);
        }
    }

    static string ContentType(byte[] picture) =>
        picture switch
        {
            [1, 0, 0, 0, ..] => "image/x-emf",
            [0xD7, 0xCD, 0xC6, 0x9A, ..] or [1, 0, 9, 0, ..] => "image/x-wmf",
            _ => "image/png"
        };
}
