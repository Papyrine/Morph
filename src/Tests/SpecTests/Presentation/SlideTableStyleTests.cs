using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// The look a slide table takes from its table style, PowerPoint's own above all, which a deck names
/// without defining. The expected colours and lines are PowerPoint 16's export of a table in each of the
/// 74 built-in styles (2026-12-24).
/// </summary>
public class SlideTableStyleTests
{
    const string mediumStyle2Accent1 = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
    const string mediumStyle2Accent2 = "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}";
    const string mediumStyle1 = "{793D81CF-94F2-401A-BA57-92F5A7B2D0C5}";
    const string lightStyle1 = "{9D7B26C5-4107-4FEC-AEDC-1716B250A1EF}";
    const string lightStyle2Accent1 = "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}";
    const string darkStyle1 = "{E8034E78-7F5D-4C2E-B375-FC64B27BC917}";
    const string darkStyle2Accent1 = "{0660B408-B3CF-4A94-85FC-2B1E0A45F4A2}";
    const string themedStyle1Accent1 = "{3C2FFA5D-87B4-456A-9821-1D502468CF0F}";

    [Test]
    public async Task ABuiltInStyle_IsKnownWithoutADefinition()
    {
        var table = Table("""firstRow="1" bandRow="1" """, mediumStyle2Accent1);

        await Assert.That(Shading(table, 0)).IsEqualTo("4472C4");
        await Assert.That(Text(table, 0).ColorHex).IsEqualTo("FFFFFF");
        await Assert.That(Text(table, 0).Bold).IsTrue();
        await Assert.That(Shading(table, 1)).IsNotEqualTo(Shading(table, 2));
        await Assert.That(Shading(table, 1)).IsEqualTo(Shading(table, 3));
        await Assert.That(Text(table, 1).ColorHex).IsEqualTo("000000");
        await Assert.That(Text(table, 1).Bold).IsFalse();

        var header = table.Rows[0].Cells[0].Properties.Borders!;
        await Assert.That(header.Bottom.WidthPoints).IsEqualTo(3);
        await Assert.That(header.Bottom.ColorHex).IsEqualTo("FFFFFF");
        await Assert.That(header.Left.WidthPoints).IsEqualTo(1);
    }

    [Test]
    public async Task AStylesAccent_IsItsOwn()
    {
        var table = Table("""firstRow="1" """, mediumStyle2Accent2);

        await Assert.That(Shading(table, 0)).IsEqualTo("ED7D31");
    }

    [Test]
    public async Task AStylesSecondAccent_ColoursItsHeader()
    {
        var table = Table("""firstRow="1" """, darkStyle2Accent1);

        await Assert.That(Shading(table, 0)).IsEqualTo("ED7D31");
    }

    [Test]
    public async Task AnId_IsReadWhateverItsCase()
    {
        var table = Table("""firstRow="1" """, mediumStyle2Accent1.ToLowerInvariant());

        await Assert.That(Shading(table, 0)).IsEqualTo("4472C4");
    }

    // Whatever a:tblStyleLst/@def says: that is the style of a table newly inserted
    [Test]
    [Arguments("")]
    [Arguments("{11111111-2222-3333-4444-555555555555}")]
    public async Task ATableOfNoKnownStyle_IsAGrid(string styleId)
    {
        var table = Table("""firstRow="1" bandRow="1" """, styleId);

        foreach (var row in table.Rows)
        {
            foreach (var cell in row.Cells)
            {
                var borders = cell.Properties.Borders!;
                foreach (var edge in new[] {borders.Left, borders.Right, borders.Top, borders.Bottom})
                {
                    await Assert.That(edge.IsVisible).IsTrue();
                    await Assert.That(edge.WidthPoints).IsEqualTo(1);
                    await Assert.That(edge.ColorHex).IsEqualTo("000000");
                }

                await Assert.That(cell.Properties.BackgroundColorHex).IsNull();
            }
        }

        await Assert.That(Text(table, 0).Bold).IsFalse();
    }

    // Light Style 1 bands its rows, and its total row says a:noFill
    [Test]
    public async Task APartWithNoFill_ClearsTheBandUnderIt()
    {
        var banded = Table("""firstRow="1" bandRow="1" """, lightStyle1);
        var totalled = Table("""firstRow="1" lastRow="1" bandRow="1" """, lightStyle1);

        await Assert.That(Shading(banded, 3)).IsNotNull();
        await Assert.That(Shading(totalled, 3)).IsNull();
        await Assert.That(Shading(totalled, 0)).IsNull();
    }

    // The panel memo's table stands on shows through its bands, where they blended with the slide's background
    [Test]
    public async Task ATranslucentBand_KeepsItsOpacity()
    {
        var table = Table("""bandRow="1" """, lightStyle1);

        await Assert.That(Shading(table, 0)).IsEqualTo("33000000");
    }

    // The style's bold is under the run's own: memo's header says b="0"
    [Test]
    public async Task ARunsOwnFormatting_WinsOverTheStyles()
    {
        const string cell = """<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr b="0"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>x</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>""";
        var elements = TestDeck.Parse(TestDeck.Table("""firstRow="1" """, mediumStyle2Accent1, [100], cell));
        var table = (TableElement) elements.OfType<FloatingTextBoxElement>().Single().Content[0];

        await Assert.That(Text(table, 0).Bold).IsFalse();
        await Assert.That(Text(table, 0).ColorHex).IsEqualTo("FF0000");
    }

    [Test]
    public async Task ATotalRowsDoubleRule_IsTwoLinesInItsWidth()
    {
        var table = Table("""lastRow="1" """, mediumStyle1);

        var top = table.Rows[3].Cells[0].Properties.Borders!.Top;
        await Assert.That(top.Style).IsEqualTo(BorderLineStyle.Double);
        await Assert.That(top.WidthPoints).IsEqualTo(4 / 3.0);
    }

    // Light Style 2's rules and header are the theme's lines and fills, by index
    [Test]
    public async Task ThemeLinesAndFills_AreRead()
    {
        var slide = new TestSlide(Markup("""firstRow="1" bandRow="1" """, lightStyle2Accent1))
        {
            LineWidths = [2, 1, 1]
        };
        var table = (TableElement) TestDeck.Parse(slide)[0].OfType<FloatingTextBoxElement>().Single().Content[0];

        await Assert.That(Shading(table, 0)).IsEqualTo("4472C4");
        var borders = table.Rows[1].Cells[0].Properties.Borders!;
        await Assert.That(borders.Left.WidthPoints).IsEqualTo(2);
        await Assert.That(borders.Left.ColorHex).IsEqualTo("4472C4");
        await Assert.That(borders.Top.IsVisible).IsTrue();
        await Assert.That(borders.Right.IsVisible).IsFalse();
    }

    // Dark Style 1 rules off its first column, but not in the header row's corner
    [Test]
    public async Task ACornersPart_IsReadOverItsRowAndColumn()
    {
        var table = Table("""firstRow="1" firstCol="1" """, darkStyle1);

        await Assert.That(table.Rows[1].Cells[0].Properties.Borders!.Right.IsVisible).IsTrue();
        await Assert.That(table.Rows[0].Cells[0].Properties.Borders!.Right.IsVisible).IsFalse();
        await Assert.That(table.Rows[0].Cells[0].Properties.Borders!.Bottom.IsVisible).IsTrue();
    }

    [Test]
    public async Task AStylesTableBackground_StandsBehindTheTable()
    {
        var table = Table("""firstRow="1" bandRow="1" """, themedStyle1Accent1);

        await Assert.That(table.Properties.Fill!.FillColorHex).IsEqualTo("4472C4");
    }

    // A style of the deck's own, which can write its fills out where PowerPoint's refer to the theme's
    [Test]
    public async Task ADeckStylesOwnFills_AreRead()
    {
        const string drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        const string stops = """<a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst>""";
        using var stream = new MemoryStream();
        using var document = PresentationDocument.Create(stream, PresentationDocumentType.Presentation);
        var part = document.AddPresentationPart().AddNewPart<TableStylesPart>();
        part.TableStyleList = new(
            $$"""
              <a:tblStyleLst xmlns:a="{{drawing}}" def="{S}">
                <a:tblStyle styleId="{S}" styleName="Own">
                  <a:tblBg><a:fill><a:gradFill>{{stops}}<a:lin ang="0"/></a:gradFill></a:fill></a:tblBg>
                  <a:wholeTbl><a:tcStyle><a:fill><a:pattFill prst="lgGrid"/></a:fill></a:tcStyle></a:wholeTbl>
                  <a:firstRow><a:tcStyle><a:fill><a:gradFill>{{stops}}<a:lin ang="5400000"/></a:gradFill></a:fill></a:tcStyle></a:firstRow>
                </a:tblStyle>
              </a:tblStyleLst>
              """);
        var table = new A.Table(
            $$"""<a:tbl xmlns:a="{{drawing}}"><a:tblPr firstRow="1"><a:tableStyleId>{S}</a:tableStyleId></a:tblPr></a:tbl>""");

        var resolver = TableStyleResolver.For(table, part, null, new(null, null));

        await Assert.That(resolver.Background.Gradient!.StartColorHex).IsEqualTo("FF0000");
        await Assert.That(resolver.Resolve(table.TableProperties, 0, 2, 0, 1).Fill.Gradient!.EndColorHex).IsEqualTo("0000FF");
        await Assert.That(resolver.Resolve(table.TableProperties, 1, 2, 0, 1).Fill.Pattern!.Preset).IsEqualTo("lgGrid");
    }

    [Test]
    public async Task EveryBuiltInStyle_ReadsAsAStyle()
    {
        foreach (var line in Ids())
        {
            var style = BuiltInTableStyles.Find($"{{{line}}}")!;
            await Assert.That(style.Elements().Select(_ => _.LocalName)).Contains("wholeTbl");
            await Assert.That(style.Descendants().OfType<OpenXmlUnknownElement>()).IsEmpty();
        }

        await Assert.That(Ids().Count()).IsEqualTo(74);

        static IEnumerable<string> Ids()
        {
            var assembly = typeof(BuiltInTableStyles).Assembly;
            var name = assembly.GetManifestResourceNames().Single(_ => _.EndsWith("BuiltInTableStyles.txt", StringComparison.Ordinal));
            using var reader = new StreamReader(assembly.GetManifestResourceStream(name)!);
            while (reader.ReadLine() is { } line)
            {
                if (Guid.TryParse(line.Split(' ')[0], out _))
                {
                    yield return line.Split(' ')[0];
                }
            }
        }
    }

    static string? Shading(TableElement table, int row) =>
        table.Rows[row].Cells[0].Properties.BackgroundColorHex;

    static RunProperties Text(TableElement table, int row) =>
        ((ParagraphElement) table.Rows[row].Cells[0].Content[0]).Runs[0].Properties;

    static TableElement Table(string attributes, string styleId) =>
        (TableElement) TestDeck.Parse(Markup(attributes, styleId)).OfType<FloatingTextBoxElement>().Single().Content[0];

    static string Markup(string attributes, string styleId)
    {
        const string cell = "<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr/><a:t>x</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>";
        const string row = cell + cell + cell;
        return TestDeck.Table(attributes, styleId, [100, 100, 100], row, row, row, row);
    }
}
