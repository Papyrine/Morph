using static EmbeddedFile;

/// <summary>
/// A paragraph of no style has the look of the one marked <c>w:default</c>, whatever its id is: a German Word
/// calls it Standard. The lines are what Word 16 printed of the same documents, read off its XPS (2026-12-24).
/// </summary>
public class DefaultParagraphStyleTests
{
    [Test]
    [Arguments("Standard", "Normal")]
    [Arguments("Mine", "My Default")]
    public async Task AParagraphOfNoStyle_HasItsLook(string id, string name)
    {
        var styles = Defaults(Font("Calibri") + Size(16), After(5)) +
                     Style(id, name, run: "<w:b/>" + Color("00A000") + Size(24), basedOn: null, isDefault: true) +
                     "<w:style w:type=\"table\" w:styleId=\"T\"><w:name w:val=\"T\"/><w:rPr><w:i/><w:sz w:val=\"60\"/></w:rPr></w:style>";

        // One that only goes by the name Normal is a style like any other
        if (name != "Normal")
        {
            styles += Style("Normal", "Normal", run: Color("0000FF"), basedOn: null);
        }

        const string table = "<w:tbl><w:tblPr><w:tblStyle w:val=\"T\"/><w:tblW w:w=\"5000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"5000\" w:type=\"dxa\"/></w:tcPr>";
        await Prints(
            Document(P("plain") + table + P("cell") + "</w:tc></w:tr></w:tbl>" + P("last"), styles),
            """
            1 72.1 94.9 Calibri bold 24 00A000 plain
            1 72.1 129.1 Calibri bold italic 24 00A000 cell
            1 72.1 163.3 Calibri bold 24 00A000 last
            """);
    }

    /// <summary>Its emphasis marks and the gradient its text is filled with are that style's too, as its weight is.</summary>
    [Test]
    public async Task AParagraphOfNoStyle_HasItsMarkAndItsGradient()
    {
        const string gradient =
            """
            <w14:textFill xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:gradFill><w14:gsLst>
            <w14:gs w14:pos="0"><w14:srgbClr w14:val="FF0000"/></w14:gs><w14:gs w14:pos="100000"><w14:srgbClr w14:val="0000FF"/></w14:gs>
            </w14:gsLst><w14:lin w14:ang="0" w14:scaled="0"/></w14:gradFill></w14:textFill>
            """;
        var styles = Style("Standard", "Normal", run: "<w:em w:val=\"dot\"/>" + gradient, basedOn: null, isDefault: true);

        var run = Placed(LayOut(Document(P("plain"), styles)).Pages[0].Items).First().Runs[0].Properties;

        await Assert.That(run.EmphasisMark).IsEqualTo(EmphasisMark.Dot);
        await Assert.That(run.Gradient?.StartColorHex).IsEqualTo("FF0000");
    }
}
