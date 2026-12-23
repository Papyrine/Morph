using DocumentFormat.OpenXml.Validation;
using S = DocumentFormat.OpenXml.Spreadsheet;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using XM = DocumentFormat.OpenXml.Office.Excel;

/// <summary>
/// Conditional formats, validations and calculated columns after rows and columns are inserted and deleted:
/// one formula written for many cells, which Excel changes cell by cell. What is expected is what Excel
/// left the same rule and the same edit over COM (Excel 16, 2026-12-24), its cells put together by the
/// formula they read.
/// </summary>
public class RuleMovementTests
{
    static readonly DateTime now = new(2026, 11, 17, 9, 0, 0);

    static byte[] Edit(byte[] xlsx, string edit)
    {
        var parts = edit.Split(' ');
        var ends = parts[1].Split(':');
        var (first, last) = (ends[0], ends[^1]);
        var rows = char.IsAsciiDigit(first[0]);
        var at = rows ? int.Parse(first) : CellReference.ColumnOf(first);
        var count = (rows ? int.Parse(last) : CellReference.ColumnOf(last)) - at + 1;
        return (parts[0], rows) switch
        {
            ("insert", true) => WorkbookEditor.InsertRows(xlsx, 0, at, count, now),
            ("insert", false) => WorkbookEditor.InsertColumns(xlsx, 0, at, count, now),
            ("delete", true) => WorkbookEditor.DeleteRows(xlsx, 0, at, count, now),
            _ => WorkbookEditor.DeleteColumns(xlsx, 0, at, count, now)
        };
    }

    static string Formats(byte[] xlsx, int sheet = 0) =>
        WrittenWorkbook.Look(xlsx, _ => string.Join(
            "; ",
            WrittenWorkbook.Sheet(_, sheet).Elements<S.ConditionalFormatting>()
                .Select(format => $"{format.SequenceOfReferences!.InnerText} | {string.Join(", ", format.Descendants<S.Formula>().Select(formula => formula.Text))}")));

    static string Validations(byte[] xlsx, int sheet = 0) =>
        WrittenWorkbook.Look(xlsx, _ => string.Join(
            "; ",
            WrittenWorkbook.Sheet(_, sheet).Descendants<S.DataValidation>()
                .Select(validation => $"{validation.SequenceOfReferences!.InnerText} | {validation.Formula1!.Text}")));

    static string Extended(byte[] xlsx) =>
        WrittenWorkbook.Look(xlsx, _ => string.Join(
            "; ",
            WrittenWorkbook.Sheet(_, 0).Descendants<XM.ReferenceSequence>()
                .Select(ranges => $"{ranges.Text} | {string.Join(", ", ranges.Parent!.Descendants<XM.Formula>().Select(formula => formula.Text))}")));

    static string Format(string ranges, string formula) =>
        $"<conditionalFormatting sqref=\"{ranges}\"><cfRule type=\"expression\" priority=\"1\"><formula>{WrittenWorkbook.Escape(formula)}</formula></cfRule></conditionalFormatting>";

    static string Validation(string ranges, string formula) =>
        $"<dataValidations count=\"1\"><dataValidation type=\"custom\" allowBlank=\"1\" sqref=\"{ranges}\"><formula1>{WrittenWorkbook.Escape(formula)}</formula1></dataValidation></dataValidations>";

    static string Extensions(string ranges, string formula) =>
        "<extLst>" +
        $"<ext uri=\"{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}\"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type=\"expression\" priority=\"2\" id=\"{{11111111-2222-3333-4444-555555555555}}\"><xm:f>{WrittenWorkbook.Escape(formula)}</xm:f></x14:cfRule><xm:sqref>{ranges}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>" +
        $"<ext uri=\"{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}\"><x14:dataValidations count=\"1\"><x14:dataValidation type=\"custom\"><x14:formula1><xm:f>{WrittenWorkbook.Escape(formula)}</xm:f></x14:formula1><xm:sqref>{ranges}</xm:sqref></x14:dataValidation></x14:dataValidations></ext>" +
        "</extLst>";

    public static IEnumerable<(string Ranges, string Formula, string Edit, string Expected)> Cases() =>
    [
        // The rule's first row deleted, which is where its formula is written for.
        ("A2:A10", "$B2>3", "delete 2", "A2:A9 | $B2>3"),
        ("A2:A10", "$B2>3", "delete 2:4", "A2:A7 | $B2>3"),
        ("A2:A10", "$B2>3", "delete 5", "A2:A9 | $B2>3"),
        ("A2:A10", "$B2>3", "delete 1", "A1:A9 | $B1>3"),
        ("A2:A10", "SUM($B$2:$B2)>3", "delete 2", "A2:A9 | SUM($B$2:$B2)>3"),
        ("A12:A20", "A12<>A11", "delete 11", "A11 | A11<>#REF!; A12:A19 | A12<>A11"),
        // The cells reading what was deleted are the only ones that lose it.
        ("A2:A10", "$B5>3", "delete 2", "A2:A9 | $B5>3"),
        ("A2:A10", "$B5>3", "delete 3", "A2 | $B4>3; A3:A9 | $B6>3"),
        ("A2:A10", "$B5>3", "delete 5", "A2 | #REF!>3; A3:A4 | $B5>3; A5:A9 | $B8>3"),
        ("A5:A10", "$B2>3", "delete 3", "A4 | $B2>3; A5 | #REF!>3; A6:A9 | $B3>3"),
        ("A5:A10", "$B2>3", "delete 2", "A4 | #REF!>3; A5:A9 | $B2>3"),
        ("A2:A10", "SUM($B2:$B5)>3", "delete 5", "A2:A4 | SUM($B2:$B4)>3; A5:A9 | SUM($B5:$B8)>3"),
        ("A2:A10", "$B$5>3", "delete 2", "A2:A9 | $B$4>3"),
        ("A2:A10", "$B$5>3", "delete 5", "A2:A9 | #REF!>3"),
        // New rows take the rule of the row above, and the formula it has there.
        ("A2:A10", "$B2>3", "insert 2", "A3:A11 | $B3>3"),
        ("A2:A10", "$B2>3", "insert 5:6", "A2:A12 | $B2>3"),
        ("A2:A10", "$B2>3", "insert 11", "A2:A11 | $B2>3"),
        ("A2:A10", "$B5>3", "insert 3", "A2:A3 | $B6>3; A4:A11 | $B7>3"),
        ("A2:A10", "$B5>3", "insert 5:6", "A2:A6 | $B7>3; A7:A12 | $B10>3"),
        ("A12:A20", "A12<>A11", "insert 12", "A13 | A13<>A11; A14:A21 | A14<>A13"),
        // Columns the same.
        ("B2:F2", "$A2+B2+D2>3", "delete D", "B2 | $A2+B2+#REF!>3; C2 | $A2+C2+D2>3; D2:E2 | $A2+D2+F2>3"),
        ("B2:F2", "B$1>3", "delete B", "B2:E2 | B$1>3"),
        ("A2:A10", "$B2>3", "insert B", "A2:B10 | $C2>3"),
        ("A2:A10", "$B2>3", "delete A", ""),
        // The formula is written for the top left of the box round every area, here A1.
        ("C5:C10 A1:A3", "C5>6", "delete 3", "C4:C9 | E8>6; A1:A2 | C4>6"),
        // Each cell compared with the one above it: there is none above A1, and the formula says the sheet's
        // last row. Excel moves that row as if it were meant, and loses the rule (A1:A5 | A1=#REF!).
        ("A1:A20", "A1=A1048576", "insert 5", "A1:A5 A7:A21 | A1=A1048576; A6 | A6=A4"),
        ("A1:A20", "A1=A1048576", "delete 5", "A1:A4 A6:A19 | A1=A1048576; A5 | A5=#REF!")
    ];

    [Test]
    [MethodDataSource(nameof(Cases))]
    public async Task ARule_IsMovedCellByCell(string ranges, string formula, string edit, string expected)
    {
        var body = WrittenWorkbook.Cells(30, 8) + Format(ranges, formula) + Validation(ranges, formula) + Extensions(ranges, formula);

        var xlsx = Edit(WrittenWorkbook.Create([("Data", body)]), edit);

        // The parts of one rule in order down the sheet, however the edit found them.
        await Assert.That(Sorted(Formats(xlsx))).IsEqualTo(Sorted(expected));
        await Assert.That(Sorted(Validations(xlsx))).IsEqualTo(Sorted(expected));
        var both = expected;
        if (expected.Length > 0)
        {
            both = $"{expected}; {expected}";
        }

        await Assert.That(Sorted(Extended(xlsx))).IsEqualTo(Sorted(both));
        await Assert.That(Errors(xlsx)).IsEmpty();
    }

    static string Sorted(string rules) =>
        string.Join("; ", rules.Split("; ").Order(StringComparer.Ordinal));

    static List<string> Errors(byte[] xlsx) =>
        WrittenWorkbook.Look(xlsx, _ => new OpenXmlValidator(FileFormatVersions.Office2019).Validate(_).Select(error => $"{error.Path?.XPath}: {error.Description}").ToList());

    // A block holding a colour scale beside a formula: only the formula's rule is divided.
    [Test]
    public async Task ARuleWithNoFormula_StaysWhole()
    {
        var body = WrittenWorkbook.Cells(30, 8) +
                   "<conditionalFormatting sqref=\"A2:A10\">" +
                   "<cfRule type=\"colorScale\" priority=\"1\"><colorScale><cfvo type=\"min\"/><cfvo type=\"max\"/><color rgb=\"FFFF0000\"/><color rgb=\"FF00FF00\"/></colorScale></cfRule>" +
                   "<cfRule type=\"expression\" priority=\"2\"><formula>$B5&gt;3</formula></cfRule>" +
                   "</conditionalFormatting>";

        var xlsx = Edit(WrittenWorkbook.Create([("Data", body)]), "delete 5");

        await Assert.That(Formats(xlsx)).IsEqualTo("A2:A9 | ; A2 | #REF!>3; A3:A4 | $B5>3; A5:A9 | $B8>3");
        var priorities = WrittenWorkbook.Look(xlsx, _ => WrittenWorkbook.Sheet(_, 0).Descendants<S.ConditionalFormattingRule>().Select(rule => rule.Priority!.Value).ToList());
        await Assert.That(priorities).IsEquivalentTo([1, 2, 3, 4]);
        await Assert.That(Errors(xlsx)).IsEmpty();
    }

    // A rule elsewhere that reads the sheet stays where it is, and its formula is moved cell by cell too.
    [Test]
    public async Task ARuleReadingAnotherSheet_IsMovedCellByCell()
    {
        var other = WrittenWorkbook.Cells(30, 8) + Format("A2:A10", "Data!$B2>3");

        var xlsx = Edit(WrittenWorkbook.Create([("Data", WrittenWorkbook.Cells(30, 8)), ("Other", other)]), "delete 3:6");

        await Assert.That(Sorted(Formats(xlsx, 1))).IsEqualTo("A2 | Data!$B2>3; A3:A6 | Data!#REF!>3; A7:A10 | Data!$B3>3");
    }

    static byte[] Table(string calculated)
    {
        var headings = new[] {"B3", "C3", "D3", "E3"}
            .Zip(["Name", "Price", "Count", "Total"], (cell, name) => (cell, $"<is><t>{name}</t></is>"))
            .ToArray();
        var formulas = Enumerable.Range(4, 5).Select(_ => ($"E{_}", FormulaShifter.Shift(calculated, _ - 4, 0)));
        var body = WrittenWorkbook.Cells(12, 8, [.. headings, .. formulas, ("H1", "SUM(C4:C8)"), ("H2", "C4+C8"), ("H12", "C9")]) + Format("B4:B8", "$C4>3");
        var xlsx = WrittenWorkbook.Create([("Data", body.Replace("><is>", " t=\"inlineStr\"><is>"))]);
        var stream = new MemoryStream();
        stream.Write(xlsx);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var worksheet = WrittenWorkbook.Sheet(document, 0);
            var part = worksheet.WorksheetPart!.AddNewPart<TableDefinitionPart>();
            part.Table = new(
                $"<table xmlns=\"{WrittenWorkbook.Main}\" id=\"1\" name=\"Table1\" displayName=\"Table1\" ref=\"B3:E8\" totalsRowShown=\"0\"><autoFilter ref=\"B3:E8\"/><tableColumns count=\"4\"><tableColumn id=\"1\" name=\"Name\"/><tableColumn id=\"2\" name=\"Price\"/><tableColumn id=\"3\" name=\"Count\"/><tableColumn id=\"4\" name=\"Total\"><calculatedColumnFormula>{calculated}</calculatedColumnFormula></tableColumn></tableColumns></table>");
            worksheet.AppendChild(new S.TableParts(new S.TablePart
            {
                Id = worksheet.WorksheetPart!.GetIdOfPart(part)
            })
            {
                Count = 1
            });
        }

        return stream.ToArray();
    }

    static (string Range, string Calculated) Column(byte[] xlsx) =>
        WrittenWorkbook.Look(xlsx, _ =>
        {
            var table = WrittenWorkbook.Sheet(_, 0).WorksheetPart!.TableDefinitionParts.Single().Table!;
            return (table.Reference!.Value!, table.Descendants<S.CalculatedColumnFormula>().Single().Text);
        });

    // The formula new rows are filled with is the first data row's, which the next one takes over as it was.
    [Test]
    [Arguments("C4*D4", "delete 4", "B3:E7", "C4*D4")]
    [Arguments("C4*D4", "delete 4:5", "B3:E6", "C4*D4")]
    [Arguments("IF(ROW()=4,C4,E3+C4)", "delete 4", "B3:E7", "IF(ROW()=4,C4,E3+C4)")]
    [Arguments("C5-C4", "delete 4", "B3:E7", "C5-C4")]
    [Arguments("C5-C4", "delete 5", "B3:E7", "#REF!-C4")]
    [Arguments("C4*D4", "delete 1", "B2:E7", "C3*D3")]
    [Arguments("C4*D4", "delete 4:8", "B3:E4", "C4*D4")]
    [Arguments("C5-C4", "delete 4:8", "B3:E4", "#REF!-C4")]
    [Arguments("SUM(C4:C8)", "delete 4:8", "B3:E4", "SUM(C4:C4)")]
    public async Task ACalculatedColumn_KeepsItsFormula_WhenItsFirstRowGoes(string formula, string edit, string range, string expected)
    {
        var xlsx = Edit(Table(formula), edit);

        await Assert.That(Column(xlsx)).IsEqualTo((range, expected));
    }

    // Every data row deleted: the first stays, emptied, with what stands beside the table in it, and what was
    // under the table stands under it still.
    [Test]
    public async Task ATableEmptied_KeepsItsFirstDataRow()
    {
        var xlsx = Edit(Table("C4*D4"), "delete 4:8");

        await Assert.That(WrittenWorkbook.Formulas(xlsx, 0)).IsEqualTo("H1=SUM(C4:C4)\nH2=C4+#REF!\nH8=C5");
        await Assert.That(Formats(xlsx)).IsEqualTo("B4 | $C4>3");
        var cells = WrittenWorkbook.Look(xlsx, _ => WrittenWorkbook.Sheet(_, 0).Descendants<S.Cell>().ToDictionary(cell => cell.CellReference!.Value!, cell => cell.CellValue?.Text));
        await Assert.That(cells["A4"]).IsEqualTo("40");
        await Assert.That(cells["B4"]).IsNull();
        await Assert.That(cells["E4"]).IsNull();
        await Assert.That(cells["B5"]).IsEqualTo("91");
    }
}
