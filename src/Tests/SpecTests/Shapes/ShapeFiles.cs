using XDR = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>One shape, 200 by 100pt in the page's corner, in a file of each of Office's programs.</summary>
static class ShapeFiles
{
    public const string Word = "Word";
    public const string PowerPoint = "PowerPoint";
    public const string Excel = "Excel";

    const string drawing = """xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" """;

    const string transform = """<a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>""";

    /// <summary>
    /// The file's elements. <paramref name="properties"/> are what follows the shape's <c>a:xfrm</c>: its
    /// geometry, fill and line. A shape with <paramref name="text"/> is read as a text box.
    /// </summary>
    public static ParsedDocument Parse(string program, string properties, string text = "")
    {
        properties = transform + properties;
        return program switch
        {
            Word => ParseWord(properties, text),
            PowerPoint => ParsePowerPoint(properties, text),
            _ => ParseExcel(properties, text)
        };
    }

    /// <summary>The shape of a file that has no text in it.</summary>
    public static FloatingShapeElement Shape(string program, string properties) =>
        Parse(program, properties).Elements.OfType<FloatingShapeElement>().Single();

    /// <summary>The shape of a file, with a word of text in it.</summary>
    public static FloatingTextBoxElement TextBox(string program, string properties) =>
        Parse(program, properties, "One").Elements.OfType<FloatingTextBoxElement>().Single();

    /// <summary>
    /// A geometry of its own: <paramref name="paths"/> are <c>a:path</c> elements, <paramref name="guides"/>
    /// what an <c>a:gdLst</c> holds and <paramref name="rectangle"/> the attributes of an <c>a:rect</c>.
    /// </summary>
    public static string Geometry(string paths, string guides = "", string rectangle = """l="0" t="0" r="r" b="b" """, string adjustments = "") =>
        $"<a:custGeom><a:avLst>{adjustments}</a:avLst><a:gdLst>{guides}</a:gdLst><a:ahLst/><a:cxnLst/><a:rect {rectangle}/><a:pathLst>{paths}</a:pathLst></a:custGeom>";

    /// <summary>A colour as an <c>a:solidFill</c>.</summary>
    public static string Solid(string color) =>
        $"""<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>""";

    /// <summary>A path's contour through these points, closed unless it says otherwise.</summary>
    public static string Contour(bool closed, params ReadOnlySpan<(int X, int Y)> points)
    {
        var builder = new StringBuilder();
        foreach (var (x, y) in points)
        {
            var element = builder.Length == 0 ? "moveTo" : "lnTo";
            builder.Append(CultureInfo.InvariantCulture, $"""<a:{element}><a:pt x="{x}" y="{y}"/></a:{element}>""");
        }

        if (closed)
        {
            builder.Append("<a:close/>");
        }

        return builder.ToString();
    }

    /// <summary>The one shape of a Word document's group, which draws it at the size it was made at.</summary>
    public static FloatingShapeElement WordGroupShape(string properties) =>
        ParseWord(transform + properties, "", grouped: true).Elements.OfType<FloatingShapeElement>().Single();

    /// <summary>The elements of a Word document whose one shape has this <c>wps:style</c>.</summary>
    public static ParsedDocument ParseWordStyled(string properties, string style, bool behind = false) =>
        ParseWord(transform + properties, "", style: style, behind: behind);

    static ParsedDocument ParseWord(string properties, string text, bool grouped = false, string style = "", bool behind = false)
    {
        const string namespaces =
            $"""{drawing} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" """;
        // A box of one paragraph is read as WordArt
        var content = text.Length == 0
            ? ""
            : $"<wps:txbx><w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>";
        var kind = "wordprocessingShape";
        var graphic = $"""<wps:wsp><wps:cNvSpPr/><wps:spPr>{properties}</wps:spPr>{style}{content}<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp>""";
        if (grouped)
        {
            kind = "wordprocessingGroup";
            graphic = $"""<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="1270000"/></a:xfrm></wpg:grpSpPr>{graphic}</wpg:wgp>""";
        }

        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document =
            [
                with($"""
                      <w:document {namespaces}><w:body><w:p><w:r><w:drawing>
                      <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="{(behind ? 1 : 0)}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
                      <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
                      <wp:extent cx="2540000" cy="1270000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="1" name="Shape"/><wp:cNvGraphicFramePr/>
                      <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/{kind}">{graphic}</a:graphicData></a:graphic>
                      </wp:anchor></w:drawing></w:r></w:p></w:body></w:document>
                      """)
            ];
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }

    static ParsedDocument ParsePowerPoint(string properties, string text)
    {
        using var stream = TestDeck.Build(new TestSlide(
            $"""
             <p:sp><p:nvSpPr><p:cNvPr id="2" name="Shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{properties}</p:spPr>
             <p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>{Paragraph(text)}</p:txBody></p:sp>
             """));
        return PowerPointConverter.Parse(stream, null);
    }

    /// <summary>The shape of a sheet printed at a percentage of its size, with a word of text in it.</summary>
    public static FloatingTextBoxElement SheetTextBox(string properties, int percent) =>
        ParseExcel(transform + properties, "One", percent).Elements.OfType<FloatingTextBoxElement>().Single();

    static ParsedDocument ParseExcel(string properties, string text, int percent = 100)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, autoSave: true))
        {
            var workbook = document.AddWorkbookPart();
            var sheet = workbook.AddNewPart<WorksheetPart>();
            sheet.Worksheet = new($"""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><pageSetup scale="{percent}"/></worksheet>""");
            var drawings = sheet.AddNewPart<DrawingsPart>();
            drawings.WorksheetDrawing = new XDR.WorksheetDrawing(
                $"""
                 <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" {drawing}>
                 <xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="2540000" cy="1270000"/>
                 <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>{properties}</xdr:spPr>
                 <xdr:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>{Paragraph(text)}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>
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
        return ExcelConverter.Parse(stream, null, null, useLetterPageSize: false, onePagePerSheet: false);
    }

    static string Paragraph(string text) =>
        text.Length == 0 ? "<a:p/>" : $"<a:p><a:r><a:t>{text}</a:t></a:r></a:p>";
}
