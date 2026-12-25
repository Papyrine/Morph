using DocumentFormat.OpenXml.Validation;
using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Formulas that fill more cells than their own, and what becomes of them as the workbook is edited. Each of the edits
/// in <c>Spilling.txt</c> was made in Excel 16 over COM: the edits, a line each after a <c>&gt;</c>, and what the sheet
/// then held, a line for a cell — its place, what the formula bar shows, what the cell shows, and whether its formula
/// fills others (<c>SPILLS</c>, <c>array</c> for one entered with Ctrl+Shift+Enter) or another fills it (<c>spill</c>).
/// They start from 1 to 5 down column A, <c>=A1:A3*10</c> in C2, <c>=SUM(C2#)</c> in E1 and <c>=C3</c> in E2.
/// </summary>
public class SpillTests
{
    const string filled = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";
    static readonly DateTime now = new(2026, 12, 25);

    static readonly Dictionary<string, (List<string> Edits, List<string> Cells)> told = Read();

    static readonly byte[] start = Type(
        WorkbookEditor.SetCells(WorkbookEditor.Blank(), 0, [.. Enumerable.Range(1, 5).Select(_ => new CellEdit(_, 1, _.ToString()))], now),
        ("C2", "=A1:A3*10"),
        ("E1", "=SUM(C2#)"),
        ("E2", "=C3"));

    public static IEnumerable<string> Edited() => told.Keys;

    [Test]
    [MethodDataSource(nameof(Edited))]
    public async Task AnEdit_LeavesWhatExcelLeaves(string name)
    {
        var (edits, cells) = told[name];

        var xlsx = edits.Aggregate(start, Edit);

        await Assert.That(string.Join('\n', State(xlsx))).IsEqualTo(string.Join('\n', cells));
        await Assert.That(Errors(xlsx)).IsEmpty();

        // It is the file that says so, and not only the cells the edit had in hand.
        var again = WorkbookEditor.Recalculate(xlsx, now);
        await Assert.That(string.Join('\n', State(again))).IsEqualTo(string.Join('\n', cells));
    }

    [Test]
    public async Task ATypedFormula_IsWrittenAsExcelWritesIt()
    {
        await Assert.That(Cells(start, "C2", "C3", "C4", "E1")).IsEqualTo(
            """
            <c r="E1"><f>SUM(_xlfn.ANCHORARRAY(C2))</f><v>60</v></c>
            <c r="C2" cm="1"><f t="array" ref="C2:C4">A1:A3*10</f><v>10</v></c>
            <c r="C3"><v>20</v></c>
            <c r="C4"><v>30</v></c>
            """);
        await Assert.That(WrittenWorkbook.Look(start, _ => _.WorkbookPart!.CellMetadataPart!.Metadata!.InnerXml.Contains("fDynamic=\"1\""))).IsTrue();
    }

    // Excel does not open a file with #SPILL! or #CALC! in a cell: it is #VALUE! there, and a rich value says which.
    [Test]
    [Arguments("=A1:A3*10", "#SPILL!", "8")]
    [Arguments("=UNIQUE({1;1},,TRUE)", "#CALC!", "13")]
    public async Task ANewerError_IsWrittenAsExcelWritesIt(string formula, string shown, string number)
    {
        var xlsx = Type(start, ("H3", "x"), ("H2", formula));

        await Assert.That(Grid(xlsx).Cell(2, 8)!.Display).IsEqualTo(shown);
        await Assert.That(Cells(xlsx, "H2")).Contains(" t=\"e\"").And.Contains(" vm=\"1\"").And.Contains("<v>#VALUE!</v>");
        await Assert.That(RichValues(xlsx)).IsEquivalentTo([$"{number} 0"]);
        await Assert.That(Errors(xlsx)).IsEmpty();

        // Nothing is left of it once the cell has something else to say: Excel would go on showing the error.
        var mended = Type(xlsx, ("H2", "5"));
        await Assert.That(Cells(mended, "H2")).IsEqualTo("""<c r="H2"><v>5</v></c>""");
    }

    [Test]
    [Arguments("#SPILL!")]
    [Arguments("#CALC!")]
    public async Task ANewerErrorTyped_IsText(string typed)
    {
        var xlsx = Type(start, ("H2", typed), ("H3", "=ISTEXT(H2)"));

        var grid = Grid(xlsx);
        await Assert.That(grid.Cell(2, 8)!.Display).IsEqualTo(typed);
        await Assert.That(grid.Cell(3, 8)!.Display).IsEqualTo("TRUE");
        await Assert.That(Cells(xlsx, "H2")).DoesNotContain("t=\"e\"");
    }

    // Nor does it take one in a formula.
    [Test]
    [Arguments("=#SPILL!")]
    [Arguments("=IFERROR(#CALC!,1)")]
    public async Task ANewerErrorInAFormula_IsRefused(string typed) =>
        await Assert.That(() => Type(start, ("H2", typed))).Throws<FormulaSyntaxException>();

    // The formula itself is not touched by what clears its way, and has nothing left on it to say that it had none.
    [Test]
    public async Task ABlockWithItsWayCleared_IsAsItWas()
    {
        var blocked = Type(start, ("C3", "99"));
        await Assert.That(Cells(blocked, "C2")).Contains(" vm=\"1\"");

        var cleared = Edit(blocked, "clear C3");

        await Assert.That(Cells(cleared, "C2", "C3", "C4")).IsEqualTo(Cells(start, "C2", "C3", "C4"));
    }

    // The cells it filled are not left behind with nothing in them.
    [Test]
    public async Task ABlockCleared_LeavesNoCells() =>
        await Assert.That(Cells(Edit(start, "clear C2"), "C3", "C4")).IsEmpty();

    [Test]
    public async Task ACopyOnToPartOfAnArray_IsRefused()
    {
        var xlsx = Edit(start, "array H1:H3 =A1:A3*2");

        await Assert.That(() => Edit(xlsx, "copy A1 H2")).Throws<InvalidOperationException>();
        await Assert.That(Grid(Edit(xlsx, "copy A1:A3 H1")).Cell(3, 8)!.Input).IsEqualTo("3");
    }

    [Test]
    public async Task ANewerError_IsShownOnThePages()
    {
        var xlsx = Type(start, ("C3", "99"));
        using var stream = new MemoryStream(xlsx);

        var html = ExcelConverter.ConvertToHtml(stream);

        await Assert.That(html).Contains("#SPILL!").And.DoesNotContain("#VALUE!");
    }

    // One entry is enough for all the formulas, and one for each error, however many edits there are.
    [Test]
    public async Task EditAfterEdit_AddsNothingToTheMetadata()
    {
        var xlsx = start;
        for (var row = 10; row < 16; row++)
        {
            xlsx = Type(xlsx, ($"H{row}", "=A1:A2"), ($"I{row}", "=UNIQUE({1;1},,TRUE)"), ($"J{row}", $"=LEN(A1:A5)+{row}"));
        }

        var (dynamic, errors) = WrittenWorkbook.Look(xlsx, _ =>
        {
            var metadata = _.WorkbookPart!.CellMetadataPart!.Metadata!;
            return (metadata.GetFirstChild<S.CellMetadata>()!.ChildElements.Count, metadata.GetFirstChild<S.ValueMetadata>()!.ChildElements.Count);
        });
        await Assert.That(dynamic).IsEqualTo(1);
        await Assert.That(errors).IsEqualTo(2);
        await Assert.That(Errors(xlsx)).IsEmpty();
    }

    // A whole column fills a million cells. Those past the data are left for Excel to fill as it opens the file.
    [Test]
    [Arguments("G1", "=A:A*1", "G1:G1048576", 5)]
    [Arguments("A8", "=1:1", "A8:XFD8", 5)]
    public async Task AWholeColumn_IsWrittenAsFarAsTheData(string cell, string formula, string reference, int written)
    {
        var xlsx = Type(start, (cell, formula));

        var (stated, cells, calculated) = WrittenWorkbook.Look(xlsx, _ =>
        {
            var formulas = WrittenWorkbook.Sheet(_, 0).Descendants<S.CellFormula>().Select(each => each.Reference?.Value);
            var block = CellReference.ParseRange(reference)!.Value;
            var filling = WrittenWorkbook.Sheet(_, 0).Descendants<S.Cell>()
                .Count(each => block.ContainsRow(CellReference.RowOf(each.CellReference!.Value!)) &&
                               CellReference.ColumnOf(each.CellReference!.Value) >= block.FirstColumn &&
                               CellReference.ColumnOf(each.CellReference!.Value) <= block.LastColumn);
            return (formulas.ToList(), filling, _.WorkbookPart!.Workbook!.CalculationProperties?.FullCalculationOnLoad?.Value == true);
        });
        await Assert.That(stated).Contains(reference);
        await Assert.That(cells).IsLessThanOrEqualTo(8).And.IsGreaterThanOrEqualTo(written);
        await Assert.That(calculated).IsTrue();
    }

    // What the engine cannot work out keeps what Excel had filled its cells with, wherever the block goes.
    [Test]
    public async Task AFunctionItLacks_KeepsWhatItFilled()
    {
        var xlsx = WrittenWorkbook.Create(
        [
            ("Sheet1", """
                       <sheetData>
                       <row r="1"><c r="A1"><v>3</v></c><c r="C1" cm="1"><f t="array" ref="C1:C3">_xlfn.GROUPBY(A1:A3,A1:A3,_xleta.SUM)</f><v>1</v></c></row>
                       <row r="2"><c r="A2"><v>1</v></c><c r="C2"><v>2</v></c></row>
                       <row r="3"><c r="A3"><v>2</v></c><c r="C3"><v>3</v></c><c r="D3"><f>SUM(_xlfn.ANCHORARRAY(C1))</f><v>6</v></c></row>
                       </sheetData>
                       """)
        ]);
        xlsx = Dynamic(xlsx);

        var edited = Edit(Type(xlsx, ("F1", "=C2+1")), "columns 2 1");

        await Assert.That(string.Join('\n', State(edited, 1))).IsEqualTo(
            """
            D1	=GROUPBY(A1:A3,A1:A3,SUM)	1	SPILLS D1:D3
            G1	=D2+1	3
            D2		2	spill D1
            D3		3	spill D1
            E3	=SUM(D1#)	6
            """);
        await Assert.That(Grid(Type(edited, ("D2", "x"))).Cell(2, 4)!.Display).IsEqualTo("x");
    }

    // Excel leaves a formula with nothing in it in each cell that one worked out every time fills.
    [Test]
    public async Task ABlockThatExcelWorksOutEveryTime_IsRead()
    {
        var xlsx = Dynamic(WrittenWorkbook.Create(
        [
            ("Sheet1", """
                       <sheetData>
                       <row r="1"><c r="A1"><v>3</v></c><c r="C1" cm="1"><f t="array" aca="1" ref="C1:C3" ca="1">ROW(INDIRECT("1:"&amp;A1))</f><v>1</v></c></row>
                       <row r="2"><c r="C2"><f ca="1"/><v>2</v></c></row>
                       <row r="3"><c r="C3"><f ca="1"/><v>3</v></c></row>
                       </sheetData>
                       """)
        ]));

        await Assert.That(string.Join('\n', State(Type(xlsx, ("A1", "2")), 1))).IsEqualTo(
            """
            C1	=ROW(INDIRECT("1:"&A1))	1	SPILLS C1:C2
            C2		2	spill C1
            """);
    }

    [Test]
    public async Task TheGrid_KnowsWhatFillsACell()
    {
        var sheet = Grid(start);

        await Assert.That(sheet.Cell(2, 3)!.IsSpilled).IsFalse();
        await Assert.That(sheet.Cell(3, 3)!.IsSpilled).IsTrue();
        await Assert.That(sheet.Cell(3, 3)!.Input).IsEqualTo("=A1:A3*10");
        await Assert.That(sheet.Cell(3, 3)!.HasFormula).IsFalse();
    }

    // A file's formulas say what cells they fill by the entry of the metadata there first, as Excel's do.
    static byte[] Dynamic(byte[] xlsx)
    {
        using var stream = new MemoryStream();
        stream.Write(xlsx);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            new WorkbookMetadata(document.WorkbookPart!).Dynamic();
        }

        return stream.ToArray();
    }

    static SheetGrid Grid(byte[] xlsx) =>
        WorkbookGrid.Read(xlsx, null).Sheets[0];

    static byte[] Type(byte[] xlsx, params (string Cell, string Text)[] typed)
    {
        foreach (var (cell, text) in typed)
        {
            xlsx = WorkbookEditor.SetCells(xlsx, 0, [new(CellReference.RowOf(cell), CellReference.ColumnOf(cell), text)], now);
        }

        return xlsx;
    }

    static byte[] Edit(byte[] xlsx, string edit)
    {
        var words = edit.Split(' ', 3);
        var range = CellReference.ParseRange(words[1]);
        switch (words[0])
        {
            case "type":
                return Type(xlsx, (words[1], words[2]));
            case "clear" or "clearall":
                return WorkbookEditor.Clear(xlsx, 0, range!.Value, true, words[0] == "clearall", now);
            case "copy" or "cut":
                return WorkbookEditor.Copy(xlsx, 0, range!.Value, 0, CellReference.RowOf(words[2]), CellReference.ColumnOf(words[2]), words[0] == "cut", now);
            case "rows" when words[2].StartsWith('-'):
                return WorkbookEditor.DeleteRows(xlsx, 0, int.Parse(words[1]), -int.Parse(words[2]), now);
            case "rows":
                return WorkbookEditor.InsertRows(xlsx, 0, int.Parse(words[1]), int.Parse(words[2]), now);
            case "columns" when words[2].StartsWith('-'):
                return WorkbookEditor.DeleteColumns(xlsx, 0, int.Parse(words[1]), -int.Parse(words[2]), now);
            case "columns":
                return WorkbookEditor.InsertColumns(xlsx, 0, int.Parse(words[1]), int.Parse(words[2]), now);
            case "fill":
                return WorkbookEditor.Format(xlsx, 0, range!.Value, new()
                {
                    FillHex = "FF0000"
                });
            case "table":
                return Table(xlsx, range!.Value);
            case "merge":
                return Changed(xlsx, _ => _.InsertAfter(new S.MergeCells(new S.MergeCell
                {
                    Reference = words[1]
                }), _.GetFirstChild<S.SheetData>()));
            case "array":
                return Changed(Type(xlsx, (words[1].Split(':')[0], "=1")), _ =>
                {
                    var cell = _.Descendants<S.Cell>().Single(each => each.CellReference?.Value == words[1].Split(':')[0]);
                    cell.CellFormula = new(words[2][1..])
                    {
                        FormulaType = S.CellFormulaValues.Array,
                        Reference = words[1]
                    };
                });
            default:
                throw new($"No edit is called {words[0]}.");
        }
    }

    // What the editor has no edit for is put in the file, and the workbook worked out again.
    static byte[] Changed(byte[] xlsx, Action<S.Worksheet> change)
    {
        using var stream = new MemoryStream();
        stream.Write(xlsx);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            change(WrittenWorkbook.Sheet(document, 0));
        }

        return WorkbookEditor.Recalculate(stream.ToArray(), now);
    }

    static byte[] Table(byte[] xlsx, SheetRange range)
    {
        var grid = Grid(xlsx);
        var columns = Enumerable.Range(range.FirstColumn, range.ColumnCount)
            .Select((column, index) => $"<tableColumn id=\"{index + 1}\" name=\"{grid.Cell(range.FirstRow, column)!.Display}\"/>");
        var reference = $"{CellReference.Format(range.FirstColumn, range.FirstRow)}:{CellReference.Format(range.LastColumn, range.LastRow)}";
        return WrittenWorkbook.AddTable(
            xlsx,
            0,
            $"id=\"1\" name=\"Table1\" displayName=\"Table1\" ref=\"{reference}\" totalsRowShown=\"0\"",
            $"<autoFilter ref=\"{reference}\"/><tableColumns count=\"{range.ColumnCount}\">{string.Concat(columns)}</tableColumns>");
    }

    // The cells of the first sheet as Spilling.txt has them, without the numbers of the columns up to one.
    static IEnumerable<string> State(byte[] xlsx, int numbers = 1)
    {
        var grid = Grid(xlsx);
        var book = WrittenWorkbook.Look(xlsx, _ => FormulaWorkbook.Read(_.WorkbookPart!, now));
        var arrays = book.Sheets[0].Cells.Where(_ => _ is {Dynamic: false, ArrayRange: not null}).ToList();
        foreach (var cell in book.Sheets[0].Cells.OrderBy(_ => _.Row).ThenBy(_ => _.Column))
        {
            var shown = grid.Cell(cell.Row, cell.Column)!;
            var formula = shown.Input;
            var kind = string.Empty;
            var array = arrays.FirstOrDefault(_ => _.ArrayRange!.Value.ContainsRow(cell.Row) &&
                                                   cell.Column >= _.ArrayRange.Value.FirstColumn &&
                                                   cell.Column <= _.ArrayRange.Value.LastColumn);
            if (cell.SpilledFrom is { } master)
            {
                formula = string.Empty;
                kind = $"spill {CellReference.Format(master.Column, master.Row)}";
            }
            else if (array != null)
            {
                formula = "=" + array.Formula;
                kind = $"array {Spelled(array.ArrayRange!.Value)}";
            }
            else if (cell.ArrayRange is { } block &&
                     Spelled(block).Contains(':'))
            {
                kind = $"SPILLS {Spelled(block)}";
            }

            if (cell.Column <= numbers &&
                kind.Length == 0 &&
                !cell.HasFormula)
            {
                continue;
            }

            yield return $"{CellReference.Format(cell.Column, cell.Row)}\t{formula}\t{shown.Display}\t{kind}".TrimEnd('\t');
        }
    }

    static string Spelled(SheetRange range)
    {
        var first = CellReference.Format(range.FirstColumn, range.FirstRow);
        if (range is {RowCount: 1, ColumnCount: 1})
        {
            return first;
        }

        return $"{first}:{CellReference.Format(range.LastColumn, range.LastRow)}";
    }

    static string Cells(byte[] xlsx, params string[] cells) =>
        WrittenWorkbook.Look(xlsx, _ => string.Join('\n', WrittenWorkbook.Sheet(_, 0)
            .Descendants<S.Cell>()
            .Where(cell => cells.Contains(cell.CellReference?.Value))
            .Select(cell => cell.OuterXml.Replace("x:", string.Empty).Replace($" xmlns:x=\"{WrittenWorkbook.Main}\"", string.Empty))));

    static List<string> RichValues(byte[] xlsx) =>
        WrittenWorkbook.Look(xlsx, _ => _.WorkbookPart!.RdRichValueParts
            .SelectMany(part => part.RichValueData!.ChildElements)
            .Where(value => value.NamespaceUri == filled)
            .Select(value => string.Join(' ', value.ChildElements.Select(each => each.InnerText)))
            .ToList());

    static List<string> Errors(byte[] xlsx) =>
        WrittenWorkbook.Look(xlsx, _ => new OpenXmlValidator(FileFormatVersions.Office2019).Validate(_).Select(error => $"{error.Path?.XPath}: {error.Description}").ToList());

    static Dictionary<string, (List<string> Edits, List<string> Cells)> Read()
    {
        var read = new Dictionary<string, (List<string> Edits, List<string> Cells)>();
        var name = string.Empty;
        foreach (var line in File.ReadLines(ProjectFiles.ProjectDirectory + "SpecTests" + "Spreadsheet" + "Formulas" + "Spilling.txt"))
        {
            if (line.StartsWith("== "))
            {
                name = line[3..];
                read[name] = ([], []);
            }
            else if (line.StartsWith("> "))
            {
                read[name].Edits.Add(line[2..]);
            }
            else
            {
                read[name].Cells.Add(line);
            }
        }

        return read;
    }
}
