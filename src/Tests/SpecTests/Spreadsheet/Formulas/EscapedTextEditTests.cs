using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Text typed that the file cannot hold as it is, or would read back as something else: SpreadsheetML escapes
/// it (ST_Xstring, ECMA-376 §22.9.2.19), and what is expected is how Excel stored the same text typed into it
/// over COM (Excel 16, 2026-12-24).
/// </summary>
public class EscapedTextEditTests
{
    static readonly DateTime now = new(2026, 11, 17, 9, 0, 0);

    static byte[] Type(string typed, byte[]? xlsx = null, int row = 1) =>
        WorkbookEditor.SetCells(xlsx ?? WrittenWorkbook.Create([("Data", "<sheetData/>")]), 0, [new(row, 1, typed)], now);

    static List<string> Strings(byte[] xlsx) =>
        WrittenWorkbook.Look(xlsx, _ => _.WorkbookPart!.SharedStringTablePart!.SharedStringTable!.Elements<S.SharedStringItem>().Select(item => item.InnerText).ToList());

    static GridCell Cell(byte[] xlsx, int row = 1, int column = 1) =>
        WorkbookGrid.Read(xlsx, ProjectFonts.Directory).Sheets[0].Cell(row, column)!;

    [Test]
    [Arguments("a_x0041_b", "a_x005F_x0041_b")]
    [Arguments("one\u0001two", "one_x0001_two")]
    [Arguments("tab\tline\nreturn\r\nend", "tab\tline\nreturn_x000D_\nend")]
    [Arguments("half\uD83Dend", "half_xD83D_end")]
    [Arguments("whole\uD83D\uDE00end", "whole\uD83D\uDE00end")]
    [Arguments("bad\uFFFE\uFFFFend", "bad_xFFFE__xFFFF_end")]
    [Arguments("\u001F?_x41_ _X0041_ _x00zz_ _xabcd_ __x0041_", "_x001F_?_x41_ _X0041_ _x00zz_ _x005F_xabcd_ __x005F_x0041_")]
    // An escape may not run on from what stands before it.
    [Arguments("_x0041_x0042_", "_x005F_x0041_x005F_x0042_")]
    [Arguments("_x0041\u0001", "_x005F_x0041_x0001_")]
    public async Task TextTyped_ReadsBackAsTyped(string typed, string stored)
    {
        var xlsx = Type(typed);

        await Assert.That(Strings(xlsx)).IsEquivalentTo([stored]);
        await Assert.That(Cell(xlsx).Input).IsEqualTo(typed);

        // Typed again, it is the same string, as text repeated down a column is.
        await Assert.That(Strings(Type(typed, xlsx, 2))).IsEquivalentTo([stored]);
    }

    [Test]
    [Arguments("=\"a_x0041_b\"&\"c\"", "\"a_x005F_x0041_b\"&\"c\"", "a_x005F_x0041_bc", "a_x0041_bc")]
    [Arguments("=\"a\"&CHAR(1)&\"_x0041_\"", "\"a\"&CHAR(1)&\"_x005F_x0041_\"", "a_x0001__x005F_x0041_", "a\u0001_x0041_")]
    [Arguments("=\"line\"&CHAR(10)&\"_\"&CHAR(13)", "\"line\"&CHAR(10)&\"_\"&CHAR(13)", "line\n__x000D_", "line\n_\r")]
    public async Task AFormulasText_IsStoredTheSameWay(string typed, string formula, string value, string text)
    {
        var xlsx = Type(typed);

        var stored = WrittenWorkbook.Look(xlsx, _ => WrittenWorkbook.Sheet(_, 0).Descendants<S.Cell>().Select(cell => (cell.CellFormula!.Text, cell.CellValue!.Text)).Single());
        await Assert.That(stored).IsEqualTo((formula, value));
        await Assert.That(Cell(xlsx).Input).IsEqualTo(typed);

        // Read back and worked out again, it is the text it was.
        var length = WorkbookEditor.SetCells(xlsx, 0, [new(2, 1, "=LEN(A1)")], now);
        await Assert.That(Cell(length, 2).Display).IsEqualTo($"{text.Length}");
        await Assert.That(WrittenWorkbook.Formulas(length, 0)).StartsWith($"A1={formula}\n");
    }

    // The pages show the text, not the escapes.
    [Test]
    public async Task AFormulasText_IsShownAsItReads()
    {
        var markdown = ExcelConverter.ConvertToMarkdown(new MemoryStream(Type("=\"a_x0041_b\"&\"c\"")));

        await Assert.That(markdown.Replace("\\", "")).Contains("a_x0041_bc");
    }

    // A defined name's formula holds text as a cell's does.
    [Test]
    public async Task ANamesText_IsReadAsItReads()
    {
        var xlsx = WrittenWorkbook.Create([("Data", "<sheetData/>")], ("Odd", "\"_x005F_x0041_\""));

        await Assert.That(Cell(Type("=Odd&\"!\"", xlsx)).Display).IsEqualTo("_x0041_!");
    }

    [Test]
    public async Task ATablesHeader_IsStoredTheSameWay()
    {
        var xlsx = WrittenWorkbook.AddTable(
            WrittenWorkbook.Create(
            [
                ("Data", WrittenWorkbook.Cells(
                    3,
                    2,
                    ("A1", "<is><t>Name</t></is>"),
                    ("B1", "<is><t>Price</t></is>"),
                    ("B3", "Table1[[#This Row],[Name]]+1")))
            ]),
            0,
            "id=\"1\" name=\"Table1\" displayName=\"Table1\" ref=\"A1:B3\" totalsRowShown=\"0\"",
            "<autoFilter ref=\"A1:B3\"/><tableColumns count=\"2\"><tableColumn id=\"1\" name=\"Name\"/><tableColumn id=\"2\" name=\"Price\"/></tableColumns>");

        xlsx = Type("a_x0041_b", xlsx);

        var names = WrittenWorkbook.Look(xlsx, _ => WrittenWorkbook.Sheet(_, 0).WorksheetPart!.TableDefinitionParts.Single().Table!.Descendants<S.TableColumn>().Select(column => column.Name!.Value!).ToList());
        await Assert.That(names).IsEquivalentTo(["a_x005F_x0041_b", "Price"]);
        await Assert.That(Strings(xlsx)).IsEquivalentTo(["a_x005F_x0041_b"]);
        await Assert.That(WrittenWorkbook.Formulas(xlsx, 0)).IsEqualTo("B3=Table1[[#This Row],[a_x005F_x0041_b]]+1");
        // Row 3's name is 30.
        await Assert.That(Cell(xlsx, 3, 2).Display).IsEqualTo("31");

        // And renamed again from there.
        xlsx = Type("Name", xlsx);
        await Assert.That(WrittenWorkbook.Formulas(xlsx, 0)).IsEqualTo("B3=Table1[[#This Row],[Name]]+1");
    }
}
