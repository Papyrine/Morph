using DocumentFormat.OpenXml.Validation;
using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// What-if data tables when rows and columns are inserted and deleted and cells are cut: what Excel made of the
/// same workbook and the same edit over COM (Excel 16, 2026-12-24).
/// </summary>
public class DataTableEditTests
{
    static readonly DateTime now = new(2026, 11, 17, 9, 0, 0);

    // One table of a single input, B2:B6 for the values in A2:A6, and one of two, F9:H11 for those in E9:E11
    // and F8:H8; their inputs are D1 and D2.
    static byte[] Book() =>
        WrittenWorkbook.Create(
        [
            ("Data", WrittenWorkbook.Cells(
                12,
                8,
                ("B1", "D1*2"),
                ("B2", "<f t=\"dataTable\" ref=\"B2:B6\" dt2D=\"0\" dtr=\"0\" r1=\"D1\"/><v>1</v>"),
                ("E8", "D1*D2"),
                ("F9", "<f t=\"dataTable\" ref=\"F9:H11\" dt2D=\"1\" dtr=\"1\" r1=\"D1\" r2=\"D2\"/><v>1</v>"))),
            ("Other", WrittenWorkbook.Cells(3, 2))
        ]);

    // Each table by the cell its formula is in, its cells and its inputs, one that is gone with an x.
    static string Tables(byte[] xlsx, int sheet) =>
        WrittenWorkbook.Look(xlsx, _ => string.Join(
            "; ",
            WrittenWorkbook.Sheet(_, sheet).Descendants<S.CellFormula>()
                .Where(formula => formula.FormulaType?.Value == S.CellFormulaValues.DataTable)
                .Select(formula => $"{((S.Cell) formula.Parent!).CellReference!.Value} {formula.Reference!.Value} {Input(formula.R1?.Value, formula.Input1Deleted?.Value)} {Input(formula.R2?.Value, formula.Input2Deleted?.Value)}".TrimEnd())));

    static string? Input(string? cell, bool? deleted)
    {
        if (deleted == true)
        {
            return $"x{cell}";
        }

        return cell;
    }

    static byte[] Edit(string edit)
    {
        var words = edit.Split(' ');
        var at = CellReference.ParseArea(words[1])!.Value;
        var rows = at.ColumnCount == CellReference.MaxColumn;
        switch (words[0])
        {
            case "insert" when rows:
                return WorkbookEditor.InsertRows(Book(), 0, at.FirstRow, at.RowCount, now);
            case "insert":
                return WorkbookEditor.InsertColumns(Book(), 0, at.FirstColumn, at.ColumnCount, now);
            case "delete" when rows:
                return WorkbookEditor.DeleteRows(Book(), 0, at.FirstRow, at.RowCount, now);
            case "delete":
                return WorkbookEditor.DeleteColumns(Book(), 0, at.FirstColumn, at.ColumnCount, now);
            default:
                var to = words[2].Split('!');
                var landing = CellReference.ParseRange(to[^1])!.Value;
                return WorkbookEditor.Copy(Book(), 0, at, to.Length - 1, landing.FirstRow, landing.FirstColumn, cut: true, now);
        }
    }

    [Test]
    [Arguments("insert 1:1", "B3 B3:B7 D2; F10 F10:H12 D2 D3")]
    [Arguments("insert 7:8", "B2 B2:B6 D1; F11 F11:H13 D1 D2")]
    [Arguments("insert 12:12", "B2 B2:B6 D1; F9 F9:H11 D1 D2")]
    [Arguments("insert A:A", "C2 C2:C6 E1; G9 G9:I11 E1 E2")]
    [Arguments("insert C:C", "B2 B2:B6 E1; G9 G9:I11 E1 E2")]
    [Arguments("delete 7:7", "B2 B2:B6 D1; F8 F8:H10 D1 D2")]
    [Arguments("delete D:D", "B2 B2:B6 xD1; E9 E9:G11 xD1 xD2")]
    // Every cell it fills deleted, a table is gone, whatever is left beside them.
    [Arguments("delete 9:11", "B2 B2:B6 D1")]
    [Arguments("delete F:H", "B2 B2:B6 D1")]
    [Arguments("delete B:B", "E9 E9:G11 C1 C2")]
    [Arguments("delete 2:6", "F4 F4:H6 D1 xD2")]
    [Arguments("delete 1:7", "F2 F2:H4 xD1 xD2")]
    [Arguments("cut D1 H1", "B2 B2:B6 H1; F9 F9:H11 H1 D2")]
    [Arguments("cut D1:D2 C12", "B2 B2:B6 C12; F9 F9:H11 C12 C13")]
    [Arguments("cut H1 D1", "B2 B2:B6 xD1; F9 F9:H11 xD1 D2")]
    [Arguments("cut A1:B6 K1", "L2 L2:L6 D1; F9 F9:H11 D1 D2")]
    [Arguments("cut A1:E6 K1", "L2 L2:L6 N1; F9 F9:H11 N1 N2")]
    [Arguments("cut K1:L6 A1", "F9 F9:H11 D1 D2")]
    [Arguments("cut K1:K5 B2", "F9 F9:H11 D1 D2")]
    [Arguments("cut K1 A3", "B2 B2:B6 D1; F9 F9:H11 D1 D2")]
    [Arguments("cut A1 K1", "B2 B2:B6 D1; F9 F9:H11 D1 D2")]
    // A table's inputs are on its own sheet, or it has none.
    [Arguments("cut D1 Other!A1", "B2 B2:B6 xD1; F9 F9:H11 xD1 D2")]
    [Arguments("cut A1:B6 Other!A1", "F9 F9:H11 D1 D2", "B2 B2:B6 xD1")]
    [Arguments("cut A1:E6 Other!A1", "F9 F9:H11 xD1 xD2", "B2 B2:B6 D1")]
    [Arguments("cut A1:H11 Other!C3", "", "D4 D4:D8 F3; H11 H11:J13 F3 F4")]
    public async Task ATable_IsMoved(string edit, string expected, string other = "")
    {
        var xlsx = Edit(edit);

        await Assert.That(Tables(xlsx, 0)).IsEqualTo(expected);
        await Assert.That(Tables(xlsx, 1)).IsEqualTo(other);
        var errors = WrittenWorkbook.Look(xlsx, _ => new OpenXmlValidator(FileFormatVersions.Office2019).Validate(_).Select(error => error.Description).ToList());
        await Assert.That(errors).IsEmpty();
    }

    [Test]
    [Arguments("insert 2:2")]
    [Arguments("insert 4:4")]
    [Arguments("insert B:B")]
    [Arguments("insert G:G")]
    [Arguments("delete 1:1")]
    [Arguments("delete 2:2")]
    [Arguments("delete 8:8")]
    [Arguments("delete A:A")]
    [Arguments("delete F:F")]
    [Arguments("cut A3 K1")]
    [Arguments("cut B1 K1")]
    [Arguments("cut B2:B6 C2")]
    [Arguments("cut B3 K1")]
    [Arguments("cut K1 B3")]
    public async Task PartOfATable_IsNotChanged(string edit)
    {
        var error = await Assert.That(() => Edit(edit)).Throws<InvalidOperationException>();

        await Assert.That(error!.Message).IsEqualTo("Can't change part of a data table.");
    }
}
