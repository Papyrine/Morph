using XDR = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Pattern fills and gradients in Word's and Excel's shapes. Word 16's own page of them has the same cells,
/// level in a turned shape, the same focuses and, as Excel's pictures have, the same blend as PowerPoint
/// (2026-12-24).
/// </summary>
public class PaintedFillTests
{
    const string pattern = """<a:pattFill prst="lgGrid"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:srgbClr val="0000FF"/></a:bgClr></a:pattFill>""";

    const string gradient = """<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="30000" t="20000" r="70000" b="80000"/></a:path></a:gradFill>""";

    // Black to white from left to right
    const string ramp = """<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>""";

    const string wordText = "<wps:txbx><w:txbxContent><w:p><w:r><w:t>One</w:t></w:r></w:p></w:txbxContent></wps:txbx>";

    const string excelText = "<xdr:txBody><a:bodyPr/><a:p><a:r><a:t>One</a:t></a:r></a:p></xdr:txBody>";

    const string line = "<a:ln><a:noFill/></a:ln>";

    const string transform = """<a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>""";

    static ParsedDocument Word(string fill, bool behind, string text = "")
    {
        const string namespaces =
            """xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" """;
        var drawing =
            $"""
             <w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="{(behind ? 1 : 0)}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
             <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
             <wp:extent cx="2540000" cy="1270000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="1" name="Shape"/><wp:cNvGraphicFramePr/>
             <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
             <wps:wsp><wps:cNvSpPr/><wps:spPr>{transform}{fill}{line}</wps:spPr>{text}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>
             """;
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = [with($"<w:document {namespaces}><w:body><w:p><w:r>{drawing}</w:r></w:p></w:body></w:document>")];
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }

    static ParsedDocument Excel(string fill, string text = "")
    {
        var anchor =
            $"""
             <xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
             <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
             <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>{transform}{fill}{line}</xdr:spPr>{text}</xdr:sp><xdr:clientData/></xdr:twoCellAnchor>
             """;
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, autoSave: true))
        {
            var workbook = document.AddWorkbookPart();
            var sheet = workbook.AddNewPart<WorksheetPart>();
            sheet.Worksheet = new("""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>""");
            var drawings = sheet.AddNewPart<DrawingsPart>();
            drawings.WorksheetDrawing = new XDR.WorksheetDrawing($"""<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{anchor}</xdr:wsDr>""");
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

    static async Task IsPainted(PatternFill? pattern, GradientFill? gradient, bool patterned)
    {
        if (patterned)
        {
            await Assert.That(pattern).IsEqualTo(new PatternFill
            {
                Preset = "lgGrid",
                ForeColorHex = "FF0000",
                BackColorHex = "0000FF"
            });
            return;
        }

        await Assert.That(gradient!.Path).IsEqualTo(GradientPath.Circle);
        await Assert.That(gradient.Focus).IsEqualTo(new GradientBox(0.3, 0.2, 0.7, 0.8));
    }

    // One in front of the text was not drawn at all
    [Test]
    [Arguments(true, true)]
    [Arguments(true, false)]
    [Arguments(false, true)]
    [Arguments(false, false)]
    public async Task A_word_shape_has_its_fill(bool patterned, bool behind)
    {
        var shape = Word(patterned ? pattern : gradient, behind).Elements.OfType<FloatingShapeElement>().Single();

        await IsPainted(shape.Pattern, shape.Gradient, patterned);
        await Assert.That(shape.BehindText).IsEqualTo(behind);
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task A_word_text_box_has_its_fill(bool patterned)
    {
        var box = Word(patterned ? pattern : gradient, false, wordText).Elements.OfType<FloatingTextBoxElement>().Single();

        await IsPainted(box.Pattern, box.Gradient, patterned);
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task An_excel_shape_has_its_fill(bool patterned)
    {
        var shape = Excel(patterned ? pattern : gradient).Elements.OfType<FloatingShapeElement>().Single();

        await IsPainted(shape.Pattern, shape.Gradient, patterned);
    }

    // Its text took the fill's place
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task An_excel_text_box_has_its_fill(bool patterned)
    {
        var box = Excel(patterned ? pattern : gradient, excelText).Elements.OfType<FloatingTextBoxElement>().Single();

        await IsPainted(box.Pattern, box.Gradient, patterned);
    }

    // Halfway from black to white is 186 in all three programs, where a plain blend is 128
    [Test]
    public async Task A_gradient_of_two_colours_is_blended_as_office_does()
    {
        GradientFill?[] gradients =
        [
            Word(ramp, true).Elements.OfType<FloatingShapeElement>().Single().Gradient,
            Word(ramp, false).Elements.OfType<FloatingShapeElement>().Single().Gradient,
            Word(ramp, false, wordText).Elements.OfType<FloatingTextBoxElement>().Single().Gradient,
            Excel(ramp).Elements.OfType<FloatingShapeElement>().Single().Gradient,
            Excel(ramp, excelText).Elements.OfType<FloatingTextBoxElement>().Single().Gradient
        ];

        foreach (var drawn in gradients)
        {
            await Assert.That(drawn!.AllStops.Single(_ => _.Position is 0.5).ColorHex).IsEqualTo("BABABA");
        }
    }

    // The box is 200pt by 100pt from the page's corner
    [Test]
    public async Task Every_output_draws_the_blend()
    {
        var document = Word(ramp, true);

        foreach (var (painter, page) in ShapePainters.Draw(document, 72))
        {
            using (page)
            {
                await Assert.That((double) page.GetPixel(50, 60).Red).IsEqualTo(106).Within(3).Because(painter);
                await Assert.That((double) page.GetPixel(100, 60).Red).IsEqualTo(186).Within(3).Because(painter);
                await Assert.That((double) page.GetPixel(150, 60).Red).IsEqualTo(238).Within(3).Because(painter);
            }
        }

        await Assert.That(ShapePainters.Svg(document)).Contains("""<stop offset="0.375" stop-color="#939393"/>""");
        await Assert.That(HtmlExporter.Export(document, new())).Contains("""<stop offset="0.375" stop-color="#939393" />""");
    }
}
