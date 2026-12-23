using DocumentFormat.OpenXml.Validation;
using S = DocumentFormat.OpenXml.Spreadsheet;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using XM = DocumentFormat.OpenXml.Office.Excel;

/// <summary>
/// Cells cut and pasted elsewhere, and what that does to all that names them. What is expected is what Excel
/// made of the same workbook and the same cut over COM (Excel 16, 2026-12-24), but where a comment says
/// otherwise.
/// </summary>
public class CutTests
{
    static readonly DateTime now = new(2026, 11, 17, 9, 0, 0);

    // A1:A3 to Other!E1: whole columns and rows too.
    static byte[] Cut(byte[] xlsx, string cut)
    {
        var parts = cut.Split(" to ");
        var from = CellReference.ParseArea(parts[0])!.Value;
        var to = parts[1];
        var sheet = 0;
        if (to.StartsWith("Other!"))
        {
            to = to["Other!".Length..];
            sheet = 1;
        }

        var landing = CellReference.ParseArea(to) ?? CellReference.ParseArea($"{to}:{to}")!.Value;
        return WorkbookEditor.Copy(xlsx, 0, from, sheet, landing.FirstRow, landing.FirstColumn, cut: true, now);
    }

    static byte[] Book() =>
        WrittenWorkbook.Create(
            [
                ("Data", WrittenWorkbook.Cells(
                    20,
                    8,
                    ("C1", "A1+C2+$A$1+Other!A1"),
                    ("C2", "SUM(A1:A3)+SUM(C1:C3)+B2"),
                    ("C3", "Data!A1+Data!C2"),
                    ("H1", "A1*2"),
                    ("H2", "SUM(A1:A3)"),
                    ("H3", "SUM(A1:A4)"),
                    ("H4", "SUM(A2:A5)"),
                    ("H5", "SUM(A1:B3)"),
                    ("H6", "$A$2+A$3+$A1"),
                    ("H7", "SUM(A:A)"),
                    ("H8", "SUM(1:3)"),
                    ("H9", "E1+E2"),
                    ("H10", "SUM(E1:E3)"),
                    ("H11", "SUM(E1:E5)"),
                    ("H12", "SUM(E2:F2)"),
                    ("H13", "SUM(D1:F10)"),
                    ("H14", "SUM(A3:A4)"),
                    ("H15", "SUM(A1:F1)"),
                    ("H16", "SUM(E3:E6)"),
                    ("H17", "SUM(A3:A6)"))),
                ("Other", WrittenWorkbook.Cells(
                    4,
                    2,
                    ("A1", "Data!A1+1"),
                    ("A2", "SUM(Data!A1:A3)"),
                    ("A3", "SUM(Data!$A$1:$A$4)"),
                    ("A4", "Data!C1+Data!C2"),
                    ("B1", "E1+A2"),
                    ("B2", "SUM(E1:E3)")))
            ],
            ("Exact", "Data!$A$1:$A$3"),
            ("Landing", "Data!$E$1:$E$3"),
            ("One", "Data!$A$2"),
            ("Partly", "Data!$A$1:$A$4"));

    static List<string> Read(byte[] xlsx) =>
    [
        .. WrittenWorkbook.Formulas(xlsx, 0).Split('\n').Select(_ => $"Data!{_}"),
        .. WrittenWorkbook.Formulas(xlsx, 1).Split('\n').Select(_ => $"Other!{_}"),
        .. WrittenWorkbook.Names(xlsx).Split('\n')
    ];

    public static IEnumerable<(string Cut, string Changed)> Cuts() =>
    [
        ("A1:A3 to E1", """
            Data!C1=E1+C2+$E$1+Other!A1
            Data!H1=E1*2
            Data!C2=SUM(E1:E3)+SUM(C1:C3)+B2
            Data!H2=SUM(E1:E3)
            Data!C3=Data!E1+Data!C2
            Data!H6=$E$2+E$3+$E1
            Data!H9=#REF!+#REF!
            Data!H10=SUM(#REF!)
            Data!H15=SUM(B1:F1)
            Data!H16=SUM(E4:E6)
            Other!A1=Data!E1+1
            Other!A2=SUM(Data!E1:E3)
            Exact=Data!$E$1:$E$3
            Landing=Data!#REF!
            One=Data!$E$2
            """),
        ("A1:A3 to Other!E1", """
            Data!C1=Other!E1+C2+Other!$E$1+Other!A1
            Data!H1=Other!E1*2
            Data!C2=SUM(Other!E1:E3)+SUM(C1:C3)+B2
            Data!H2=SUM(Other!E1:E3)
            Data!C3=Other!E1+Data!C2
            Data!H3=SUM(A4:A4)
            Data!H4=SUM(A4:A5)
            Data!H5=SUM(B1:B3)
            Data!H6=Other!$E$2+Other!E$3+Other!$E1
            Data!H14=SUM(A4:A4)
            Data!H15=SUM(B1:F1)
            Data!H17=SUM(A4:A6)
            Other!A1=Other!E1+1
            Other!B1=#REF!+A2
            Other!A2=SUM(Other!E1:E3)
            Other!B2=SUM(#REF!)
            Other!A3=SUM(Data!$A$4:$A$4)
            Exact=Other!$E$1:$E$3
            One=Other!$E$2
            Partly=Data!$A$4:$A$4
            """),
        ("C1:C3 to Other!E1", """
            Other!B1=#REF!+A2
            Other!E1=Data!A1+E2+Data!$A$1+Other!A1
            Other!B2=SUM(#REF!)
            Other!E2=SUM(Data!A1:A3)+SUM(E1:E3)+Data!B2
            Other!E3=Data!A1+Other!E2
            Other!A4=Other!E1+Other!E2
            """),
        ("A4 to A8", """
            Data!H3=SUM(A1:A8)
            Data!H14=SUM(A3:A8)
            Other!A3=SUM(Data!$A$1:$A$8)
            Partly=Data!$A$1:$A$8
            """),
        ("A4 to B4", ""),
        ("A1 to A2", """
            Data!C1=A2+C2+$A$2+Other!A1
            Data!H1=A2*2
            Data!C2=SUM(A2:A3)+SUM(C1:C3)+B2
            Data!H2=SUM(A2:A3)
            Data!C3=Data!A2+Data!C2
            Data!H3=SUM(A2:A4)
            Data!H6=#REF!+A$3+$A2
            Other!A1=Data!A2+1
            Other!A2=SUM(Data!A2:A3)
            Other!A3=SUM(Data!$A$2:$A$4)
            Exact=Data!$A$2:$A$3
            One=Data!#REF!
            Partly=Data!$A$2:$A$4
            """),
        ("A1:A2 to A7", """
            Data!C1=A7+C2+$A$7+Other!A1
            Data!H1=A7*2
            Data!C3=Data!A7+Data!C2
            Data!H6=$A$8+A$3+$A7
            Other!A1=Data!A7+1
            One=Data!$A$8
            """),
        ("A3:A10 to A5", """
            Data!C2=SUM(A1:A5)+SUM(C1:C3)+B2
            Data!H2=SUM(A1:A5)
            Data!H3=SUM(A1:A6)
            Data!H4=SUM(A2:A7)
            Data!H6=$A$2+A$5+$A1
            Data!H14=SUM(A5:A6)
            Data!H17=SUM(A5:A8)
            Other!A2=SUM(Data!A1:A5)
            Other!A3=SUM(Data!$A$1:$A$6)
            Exact=Data!$A$1:$A$5
            Partly=Data!$A$1:$A$6
            """),
        ("A1:A3 to A2", """
            Data!C1=A2+C2+$A$2+Other!A1
            Data!H1=A2*2
            Data!C2=SUM(A2:A4)+SUM(C1:C3)+B2
            Data!H2=SUM(A2:A4)
            Data!C3=Data!A2+Data!C2
            Data!H3=SUM(A2:A4)
            Data!H4=SUM(A3:A5)
            Data!H6=$A$3+A$4+$A2
            Data!H14=SUM(A4:A4)
            Data!H17=SUM(A4:A6)
            Other!A1=Data!A2+1
            Other!A2=SUM(Data!A2:A4)
            Other!A3=SUM(Data!$A$2:$A$4)
            Exact=Data!$A$2:$A$4
            One=Data!$A$3
            Partly=Data!$A$2:$A$4
            """),
        ("A1:B10 to E1", """
            Data!C1=E1+C2+$E$1+Other!A1
            Data!H1=E1*2
            Data!C2=SUM(E1:E3)+SUM(C1:C3)+F2
            Data!H2=SUM(E1:E3)
            Data!C3=Data!E1+Data!C2
            Data!H3=SUM(E1:E4)
            Data!H4=SUM(E2:E5)
            Data!H5=SUM(E1:F3)
            Data!H6=$E$2+E$3+$E1
            Data!H9=#REF!+#REF!
            Data!H10=SUM(#REF!)
            Data!H11=SUM(#REF!)
            Data!H12=SUM(#REF!)
            Data!H14=SUM(E3:E4)
            Data!H15=SUM(C1:F1)
            Data!H16=SUM(#REF!)
            Data!H17=SUM(E3:E6)
            Other!A1=Data!E1+1
            Other!A2=SUM(Data!E1:E3)
            Other!A3=SUM(Data!$E$1:$E$4)
            Exact=Data!$E$1:$E$3
            Landing=Data!#REF!
            One=Data!$E$2
            Partly=Data!$E$1:$E$4
            """),
        ("A2:A3 to A1", """
            Data!C1=#REF!+C2+#REF!+Other!A1
            Data!H1=#REF!*2
            Data!C2=SUM(A1:A2)+SUM(C1:C3)+B2
            Data!H2=SUM(A1:A2)
            Data!C3=Data!#REF!+Data!C2
            Data!H4=SUM(A1:A5)
            Data!H6=$A$1+A$2+#REF!
            Data!H14=SUM(A2:A4)
            Data!H17=SUM(A2:A6)
            Other!A1=Data!#REF!+1
            Other!A2=SUM(Data!A1:A2)
            Exact=Data!$A$1:$A$2
            One=Data!$A$1
            """),
        ("B3 to A3", """
            Data!H6=$A$2+#REF!+$A1
            """),
        ("B1:B6 to E1", """
            Data!C2=SUM(A1:A3)+SUM(C1:C3)+E2
            Data!H5=SUM(A1:E3)
            Data!H9=#REF!+#REF!
            Data!H10=SUM(#REF!)
            Data!H11=SUM(#REF!)
            Data!H16=SUM(#REF!)
            Landing=Data!#REF!
            """),
        ("A:A to E:E", """
            Data!C1=E1+C2+$E$1+Other!A1
            Data!H1=E1*2
            Data!C2=SUM(E1:E3)+SUM(C1:C3)+B2
            Data!H2=SUM(E1:E3)
            Data!C3=Data!E1+Data!C2
            Data!H3=SUM(E1:E4)
            Data!H4=SUM(E2:E5)
            Data!H6=$E$2+E$3+$E1
            Data!H7=SUM(E:E)
            Data!H9=#REF!+#REF!
            Data!H10=SUM(#REF!)
            Data!H11=SUM(#REF!)
            Data!H14=SUM(E3:E4)
            Data!H15=SUM(B1:F1)
            Data!H16=SUM(#REF!)
            Data!H17=SUM(E3:E6)
            Other!A1=Data!E1+1
            Other!A2=SUM(Data!E1:E3)
            Other!A3=SUM(Data!$E$1:$E$4)
            Exact=Data!$E$1:$E$3
            Landing=Data!#REF!
            One=Data!$E$2
            Partly=Data!$E$1:$E$4
            """),
        ("1:3 to 21", """
            Data!H5=SUM(A21:B23)
            Data!H6=$A$22+A$23+$A21
            Data!H8=SUM(21:23)
            Data!H9=E21+E22
            Data!H10=SUM(E21:E23)
            Data!H12=SUM(E22:F22)
            Data!H15=SUM(A21:F21)
            Data!C21=A21+C22+$A$21+Other!A1
            Data!H21=A21*2
            Data!C22=SUM(A21:A23)+SUM(C21:C23)+B22
            Data!H22=SUM(A21:A23)
            Data!C23=Data!A21+Data!C22
            Data!H23=SUM(A1:A4)
            Other!A1=Data!A21+1
            Other!A2=SUM(Data!A21:A23)
            Other!A4=Data!C21+Data!C22
            Exact=Data!$A$21:$A$23
            Landing=Data!$E$21:$E$23
            One=Data!$A$22
            """)
    ];

    [Test]
    [MethodDataSource(nameof(Cuts))]
    public async Task FormulasAndNames_FollowTheCells(string cut, string changed)
    {
        var book = Book();

        var after = Read(Cut(book, cut));

        await Assert.That(string.Join('\n', after.Except(Read(book)))).IsEqualTo(changed.ReplaceLineEndings("\n"));
    }

    public static IEnumerable<(string Cut, string Changed)> Ranges() =>
    [
        ("B1:B1 to B2", "1:1>2:2 1:2>2:2 1:3>2:3 1:4>2:4 1:5>2:5 1:6>2:6 1:7>2:7 1:8>2:8 2:2>#REF!"),
        ("B3:B3 to B1", "1:1>#REF! 1:3>1:2 3:3>1:1 3:4>1:4 3:5>1:5 3:6>1:6 3:7>1:7 3:8>1:8"),
        ("B3:B3 to B5", "1:3>1:5 2:3>2:5 3:3>5:5 3:5>4:5 3:6>4:6 3:7>4:7 3:8>4:8 5:5>#REF!"),
        ("B3:B3 to B9", "1:3>1:9 2:3>2:9 3:3>9:9"),
        ("B2:B4 to B1", "1:1>#REF! 1:2>1:1 1:3>1:2 1:4>1:3 2:2>1:1 2:3>1:2 2:4>1:3 2:5>1:5 2:6>1:6 2:7>1:7 2:8>1:8 3:3>2:2 3:4>2:3 3:5>2:5 3:6>2:6 3:7>2:7 3:8>2:8 4:4>3:3 4:5>3:5 4:6>3:6 4:7>3:7 4:8>3:8"),
        ("B2:B4 to B5", "1:2>1:5 1:3>1:6 1:4>1:7 1:5>1:4 1:6>1:4 2:2>5:5 2:3>5:6 2:4>5:7 2:5>5:7 2:6>5:7 2:7>5:7 2:8>5:8 3:3>6:6 3:4>6:7 3:5>5:7 3:6>5:7 3:7>5:7 3:8>6:8 4:4>7:7 4:5>5:7 4:6>5:7 4:7>5:7 4:8>7:8 5:5>#REF! 5:6>#REF! 5:7>#REF! 6:6>#REF! 6:7>#REF! 6:8>8:8 7:7>#REF! 7:8>8:8"),
        ("B2:B4 to B7", "1:2>1:7 1:3>1:8 1:4>1:9 1:7>1:6 1:8>1:6 2:2>7:7 2:3>7:8 2:4>7:9 2:7>5:9 2:8>5:9 3:3>8:8 3:4>8:9 3:7>5:9 3:8>5:9 4:4>9:9 4:7>5:9 4:8>5:9 5:7>5:6 5:8>5:6 6:7>6:6 6:8>6:6 7:7>#REF! 7:8>#REF! 8:8>#REF!"),
        ("B5:B8 to B1", "1:1>#REF! 1:2>#REF! 1:3>#REF! 1:4>#REF! 1:5>1:4 1:6>1:4 1:7>1:4 1:8>1:4 2:2>#REF! 2:3>#REF! 2:4>#REF! 2:5>1:4 2:6>1:4 2:7>1:4 2:8>1:4 3:3>#REF! 3:4>#REF! 3:5>1:4 3:6>1:4 3:7>1:4 3:8>1:4 4:4>#REF! 4:5>1:4 4:6>1:4 4:7>1:4 4:8>1:4 5:5>1:1 5:6>1:2 5:7>1:3 5:8>1:4 6:6>2:2 6:7>2:3 6:8>2:4 7:7>3:3 7:8>3:4 8:8>4:4"),
        ("B5:B8 to B2", "1:2>1:1 1:3>1:1 1:4>1:1 1:5>1:2 1:6>1:3 1:7>1:4 1:8>1:5 2:2>#REF! 2:3>#REF! 2:4>#REF! 2:5>2:4 2:6>2:4 2:7>2:4 2:8>2:5 3:3>#REF! 3:4>#REF! 3:5>2:4 3:6>2:4 3:7>2:4 3:8>2:5 4:4>#REF! 4:5>2:4 4:6>2:4 4:7>2:4 4:8>2:5 5:5>2:2 5:6>2:3 5:7>2:4 5:8>2:5 6:6>3:3 6:7>3:4 6:8>3:5 7:7>4:4 7:8>4:5 8:8>5:5"),
        ("B5:B7 to B1", "1:1>#REF! 1:2>#REF! 1:3>#REF! 1:5>1:4 1:6>1:4 1:7>1:4 2:2>#REF! 2:3>#REF! 2:4>4:4 2:5>1:4 2:6>1:4 2:7>1:4 2:8>4:8 3:3>#REF! 3:4>4:4 3:5>1:4 3:6>1:4 3:7>1:4 3:8>4:8 5:5>1:1 5:6>1:2 5:7>1:3 5:8>1:8 6:6>2:2 6:7>2:3 6:8>2:8 7:7>3:3 7:8>3:8"),
        ("B6:B9 to B7", "1:6>1:7 1:7>1:8 1:8>1:9 2:6>2:7 2:7>2:8 2:8>2:9 3:6>3:7 3:7>3:8 3:8>3:9 4:6>4:7 4:7>4:8 4:8>4:9 5:6>5:7 5:7>5:8 5:8>5:9 6:6>7:7 6:7>7:8 6:8>7:9 7:7>8:8 7:8>8:9 8:8>9:9"),
        ("B2:B4 to C2", "2:2>C2:C2 2:3>C2:C3 2:4>C2:C4 3:3>C3:C3 3:4>C3:C4 4:4>C4:C4"),
        ("B2:B4 to Other!B2", "1:2>1:1 1:3>1:1 1:4>1:1 2:2>Other!2:2 2:3>Other!2:3 2:4>Other!2:4 2:5>5:5 2:6>5:6 2:7>5:7 2:8>5:8 3:3>Other!3:3 3:4>Other!3:4 3:5>5:5 3:6>5:6 3:7>5:7 3:8>5:8 4:4>Other!4:4 4:5>5:5 4:6>5:6 4:7>5:7 4:8>5:8"),
        ("B10:B12 to B1", "1:1>#REF! 1:2>#REF! 1:3>#REF! 2:2>#REF! 2:3>#REF! 2:4>4:4 2:5>4:5 2:6>4:6 2:7>4:7 2:8>4:8 3:3>#REF! 3:4>4:4 3:5>4:5 3:6>4:6 3:7>4:7 3:8>4:8"),
        ("B10:B12 to B3", "1:3>1:2 1:4>1:2 2:3>2:2 2:4>2:2 3:3>#REF! 3:4>#REF! 3:5>#REF! 4:4>#REF! 4:5>#REF! 4:6>6:6 4:7>6:7 4:8>6:8 5:5>#REF! 5:6>6:6 5:7>6:7 5:8>6:8")
    ];

    // Every range of rows 1 to 8, SUM(B1:B1) to SUM(B8:B8), by the rows it is of before and after.
    [Test]
    [MethodDataSource(nameof(Ranges))]
    public async Task ARange_StretchesOrShrinks(string cut, string changed)
    {
        var ranges = new List<(int First, int Last)>();
        for (var first = 1; first <= 8; first++)
        {
            for (var last = first; last <= 8; last++)
            {
                ranges.Add((first, last));
            }
        }

        var formulas = ranges.Select((_, index) => ($"H{index + 1}", $"SUM(B{_.First}:B{_.Last})")).ToArray();
        var xlsx = WrittenWorkbook.Create([("Data", WrittenWorkbook.Cells(40, 8, formulas)), ("Other", "<sheetData/>")]);

        var after = WrittenWorkbook.Formulas(Cut(xlsx, cut), 0).Split('\n');

        var found = ranges
            .Zip(after, (range, formula) => (
                Before: $"{range.First}:{range.Last}",
                After: formula[(formula.IndexOf('(') + 1)..^1].Replace("B", "")))
            .Where(_ => _.Before != _.After)
            .Select(_ => $"{_.Before}>{_.After}");
        await Assert.That(string.Join(' ', found)).IsEqualTo(changed);
    }

    static string Format(string ranges, string formula, int priority = 1) =>
        $"<conditionalFormatting sqref=\"{ranges}\"><cfRule type=\"expression\" priority=\"{priority}\"><formula>{WrittenWorkbook.Escape(formula)}</formula></cfRule></conditionalFormatting>";

    static string Validation(string ranges, string formula) =>
        $"<dataValidations count=\"1\"><dataValidation type=\"custom\" allowBlank=\"1\" sqref=\"{ranges}\"><formula1>{WrittenWorkbook.Escape(formula)}</formula1></dataValidation></dataValidations>";

    static string Extensions(string ranges, string formula) =>
        "<extLst>" +
        $"<ext uri=\"{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}\"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type=\"expression\" priority=\"2\" id=\"{{11111111-2222-3333-4444-555555555555}}\"><xm:f>{WrittenWorkbook.Escape(formula)}</xm:f></x14:cfRule><xm:sqref>{ranges}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>" +
        $"<ext uri=\"{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}\"><x14:dataValidations count=\"1\"><x14:dataValidation type=\"custom\"><x14:formula1><xm:f>{WrittenWorkbook.Escape(formula)}</xm:f></x14:formula1><xm:sqref>{ranges}</xm:sqref></x14:dataValidation></x14:dataValidations></ext>" +
        "</extLst>";

    static byte[] Ruled(string ranges, string formula) =>
        WrittenWorkbook.Create(
        [
            ("Data", WrittenWorkbook.Cells(30, 8) + Format(ranges, formula) + Validation(ranges, formula) + Extensions(ranges, formula)),
            ("Other", WrittenWorkbook.Cells(4, 2))
        ]);

    static string Sorted(IEnumerable<string> rules) =>
        string.Join("; ", rules.Order(StringComparer.Ordinal));

    static string Formats(byte[] xlsx, int sheet = 0) =>
        WrittenWorkbook.Look(xlsx, _ => Sorted(WrittenWorkbook.Sheet(_, sheet).Elements<S.ConditionalFormatting>()
            .Select(format => $"{format.SequenceOfReferences!.InnerText} | {format.Descendants<S.Formula>().Single().Text}")));

    static string Validations(byte[] xlsx, int sheet = 0) =>
        WrittenWorkbook.Look(xlsx, _ => Sorted(WrittenWorkbook.Sheet(_, sheet).Descendants<S.DataValidation>()
            .Select(validation => $"{validation.SequenceOfReferences!.InnerText} | {validation.Formula1!.Text}")));

    static string Extended<T>(byte[] xlsx, int sheet = 0)
        where T : OpenXmlElement =>
        WrittenWorkbook.Look(xlsx, _ => Sorted(WrittenWorkbook.Sheet(_, sheet).Descendants<T>()
            .Select(rule => $"{rule.GetFirstChild<XM.ReferenceSequence>()!.Text} | {rule.Descendants<XM.Formula>().Single().Text}")));

    static List<string> Errors(byte[] xlsx) =>
        WrittenWorkbook.Look(xlsx, _ => new OpenXmlValidator(FileFormatVersions.Office2019).Validate(_).Select(error => $"{error.Path?.XPath}: {error.Description}").ToList());

    // Every kind of rule there is, the same: here and on the sheet pasted on.
    static async Task AssertRules(byte[] xlsx, string expected, string landed = "")
    {
        foreach (var (sheet, rules) in new[] {(0, expected), (1, landed)})
        {
            var sorted = Sorted(rules.Split("; "));
            await Assert.That(Formats(xlsx, sheet)).IsEqualTo(sorted);
            await Assert.That(Validations(xlsx, sheet)).IsEqualTo(sorted);
            await Assert.That(Extended<X14.ConditionalFormatting>(xlsx, sheet)).IsEqualTo(sorted);
            await Assert.That(Extended<X14.DataValidation>(xlsx, sheet)).IsEqualTo(sorted);
        }

        await Assert.That(Errors(xlsx)).IsEmpty();
    }

    [Test]
    [Arguments("C1:C5", "$A1=3", "A3 to N3", "C1:C2 C4:C5 | $A1=3; C3 | $N3=3")]
    [Arguments("C1:C5", "$A1=3", "A1 to N1", "C1 | $N1=3; C2:C5 | $A2=3")]
    [Arguments("C1:C5", "$A1=3", "A1:A5 to N1", "C1:C5 | $N1=3")]
    [Arguments("C1:C5", "$A1=3", "N1 to A3", "C1:C2 C4:C5 | $A1=3; C3 | #REF!=3")]
    [Arguments("C1:C5", "$A1+$B1=3", "B3 to N3", "C1:C2 C4:C5 | $A1+$B1=3; C3 | $A3+$N3=3")]
    [Arguments("C1:C9", "SUM($A1:$A3)=3", "A3 to A20", "C1 | SUM($A1:$A20)=3; C2:C9 | SUM($A2:$A4)=3")]
    [Arguments("C1:C9", "SUM($A1:$A3)=3", "A5 to A20", "C1:C2 C4:C9 | SUM($A1:$A3)=3; C3 | SUM($A3:$A20)=3")]
    [Arguments("C1:C9", "COUNTIF($A$1:$A$9,A1)=3", "A9 to A20", "C1:C8 | COUNTIF($A$1:$A$20,A1)=3; C9 | COUNTIF($A$1:$A$20,A20)=3")]
    [Arguments("A8:E8", "A1=3", "C1 to N1", "A8:B8 D8:E8 | A1=3; C8 | N1=3")]
    // The cell with the rule cut, which goes on reading what it read.
    [Arguments("C1:C5", "$A1=3", "C2 to N9", "C1 C3:C5 | $A1=3; N9 | $A2=3")]
    [Arguments("A2:A9", "$A2=$A1", "A4 to A20", "A2:A3 A6:A9 | $A2=$A1; A20 | $A20=$A3; A5 | $A5=$A20")]
    // Excel looks only at the first cell of a rule relative both ways, here A1: C3 is left reading A3, which
    // is empty, and with A1 cut every cell reads the N beside the A it did. The rule is moved here as one
    // that has a $ is.
    [Arguments("C1:C5", "A1=3", "A3 to N3", "C1:C2 C4:C5 | A1=3; C3 | N3=3")]
    [Arguments("C1:C5", "A1=3", "A1 to N1", "C1 | N1=3; C2:C5 | A2=3")]
    public async Task ARule_IsMovedCellByCell(string ranges, string formula, string cut, string expected) =>
        await AssertRules(Cut(Ruled(ranges, formula), cut), expected);

    [Test]
    [Arguments("$B2>3", "A4:A5 to Other!C1", "A2:A3 A6:A9 | $B2>3", "C1:C2 | Data!$B4>3")]
    [Arguments("$B2>3", "A4:B5 to Other!C1", "A2:A3 A6:A9 | $B2>3", "C1:C2 | $D1>3")]
    [Arguments("$B2>3", "B4 to Other!C1", "A2:A3 A5:A9 | $B2>3; A4 | Other!$C1>3", "")]
    [Arguments("$B2>3", "A1:B20 to Other!A1", "", "A2:A9 | $B2>3")]
    public async Task ARule_GoesToTheSheetItsCellsGoTo(string formula, string cut, string left, string landed) =>
        await AssertRules(Cut(Ruled("A2:A9", formula), cut), left, landed);

    // The rules landing on a sheet come before its own, as Excel puts them.
    [Test]
    public async Task ARuleLandingOnASheet_ComesFirstThere()
    {
        var xlsx = WrittenWorkbook.Create(
        [
            ("Data", WrittenWorkbook.Cells(9, 3) + Format("A1:A3", "A1>1", 4) + Format("A1:A9", "A1>2", 7)),
            ("Other", WrittenWorkbook.Cells(9, 3) + Format("A1:A9", "A1>3"))
        ]);

        xlsx = Cut(xlsx, "A1:A2 to Other!A1");

        var rules = WrittenWorkbook.Look(xlsx, _ => WrittenWorkbook.Sheet(_, 1).Elements<S.ConditionalFormatting>()
            .Select(format => (Rule: format.GetFirstChild<S.ConditionalFormattingRule>()!, Ranges: format.SequenceOfReferences!.InnerText))
            .OrderBy(rule => rule.Rule.Priority!.Value)
            .Select(rule => $"{rule.Rule.Priority!.Value}: {rule.Ranges} | {rule.Rule.InnerText}")
            .ToList());
        await Assert.That(string.Join("; ", rules)).IsEqualTo("1: A1:A2 | A1>1; 2: A1:A2 | A1>2; 3: A1:A9 | A1>3");
    }

    // A value pasted into a list keeps the list's highlight, which reads the value pasted. Excel takes the
    // cell out of the rule when the cut touches what the rule reads (A1:A5 with $A1=3 loses A3) and not when
    // the rule's first cell alone would show it (A1=3 keeps it).
    [Test]
    [Arguments("$A1=3")]
    [Arguments("A1=3")]
    public async Task ACellPastedOver_KeepsItsRule(string formula)
    {
        var xlsx = WrittenWorkbook.Create([("Data", WrittenWorkbook.Cells(9, 8) + Format("A1:A5", formula))]);

        await Assert.That(Formats(Cut(xlsx, "H1 to A3"))).IsEqualTo($"A1:A5 | {formula}");
    }

    // A cell's validation is replaced by that of the cell pasted over it, and kept when that has none.
    [Test]
    [Arguments("C1 to A3", "A1:A5 | $B1>1; C2 | D2>1")]
    [Arguments("C2 to A3", "A1:A2 A4:A5 | $B1>1; A3 | D2>1")]
    [Arguments("C1:C2 to A3", "A1:A3 A5 | $B1>1; A4 | D2>1")]
    public async Task AValidation_ReplacesTheOnePastedOver(string cut, string expected)
    {
        var rules =
            "<dataValidations count=\"2\">" +
            "<dataValidation type=\"custom\" sqref=\"A1:A5\"><formula1>$B1&gt;1</formula1></dataValidation>" +
            "<dataValidation type=\"custom\" sqref=\"C2\"><formula1>D2&gt;1</formula1></dataValidation>" +
            "</dataValidations>";
        var xlsx = WrittenWorkbook.Create([("Data", WrittenWorkbook.Cells(9, 8) + rules)]);

        await Assert.That(Validations(Cut(xlsx, cut))).IsEqualTo(expected);
    }

    static byte[] Tabled() =>
        WrittenWorkbook.AddTable(
            WrittenWorkbook.Create(
                [
                    ("Data", WrittenWorkbook.Cells(
                        12,
                        7,
                        ("B3", "<is><t>Name</t></is>"),
                        ("C3", "<is><t>Price</t></is>"),
                        ("D3", "<is><t>Double</t></is>"),
                        ("D4", "Table1[[#This Row],[Price]]*2+C4"),
                        ("D5", "Table1[[#This Row],[Price]]*2+C5"),
                        ("D6", "Table1[[#This Row],[Price]]*2+C6"),
                        ("F2", "SUM(Table1[Price])"))),
                    ("Other", WrittenWorkbook.Cells(4, 2))
                ],
                ("_xlnm.Print_Area", "Data!$A$1:$G$8"),
                ("_xlnm.Print_Titles", "Data!$A:$A,Data!$1:$2")),
            0,
            "id=\"1\" name=\"Table1\" displayName=\"Table1\" ref=\"B3:D6\" totalsRowShown=\"0\"",
            "<autoFilter ref=\"B3:D6\"/><tableColumns count=\"3\"><tableColumn id=\"1\" name=\"Name\"/><tableColumn id=\"2\" name=\"Price\"/><tableColumn id=\"3\" name=\"Double\"><calculatedColumnFormula>Table1[[#This Row],[Price]]*2+C4</calculatedColumnFormula></tableColumn></tableColumns>");

    static string Table(byte[] xlsx) =>
        WrittenWorkbook.Look(xlsx, _ => string.Join("; ", new[] {0, 1}.SelectMany(sheet =>
        {
            var worksheet = WrittenWorkbook.Sheet(_, sheet);
            return (worksheet.GetFirstChild<S.TableParts>()?.Elements<S.TablePart>() ?? [])
                .Select(part => ((TableDefinitionPart) worksheet.WorksheetPart!.GetPartById(part.Id!.Value!)).Table!)
                .Select(table => $"{sheet} {table.Reference!.Value} {table.AutoFilter!.Reference!.Value} {table.Descendants<S.CalculatedColumnFormula>().Single().Text}");
        })));

    [Test]
    [Arguments("A1:G8 to A20", "0 B22:D25 B22:D25 Table1[[#This Row],[Price]]*2+C23", 156, "Data!$A$20:$G$27", "Data!$A:$A,Data!$1:$2")]
    [Arguments("A1:G8 to Other!A20", "1 B22:D25 B22:D25 Table1[[#This Row],[Price]]*2+C23", 156, "Other!$A$20:$G$27", "Data!$A:$A,Data!$1:$2")]
    // The column's formula follows the cells it reads, and is no other for one of its own being cut.
    [Arguments("C4:C6 to H4", "0 B3:D6 B3:D6 Table1[[#This Row],[Price]]*2+H4", 0, "Data!$A$1:$G$8", "Data!$A:$A,Data!$1:$2")]
    [Arguments("D5 to H5", "0 B3:D6 B3:D6 Table1[[#This Row],[Price]]*2+C4", 156, "Data!$A$1:$G$8", "Data!$A:$A,Data!$1:$2")]
    [Arguments("A:A to J:J", "0 B3:D6 B3:D6 Table1[[#This Row],[Price]]*2+C4", 156, "Data!$A$1:$G$8", "Data!$J:$J,Data!$1:$2")]
    [Arguments("1:2 to 20", "0 B3:D6 B3:D6 Table1[[#This Row],[Price]]*2+C4", 156, "Data!$A$1:$G$8", "Data!$A:$A,Data!$20:$21")]
    public async Task ATable_GoesWithItsCells(string cut, string table, int total, string area, string titles)
    {
        var xlsx = Cut(Tabled(), cut);

        await Assert.That(Table(xlsx)).IsEqualTo(table);
        await Assert.That(WrittenWorkbook.Names(xlsx)).IsEqualTo($"_xlnm.Print_Area={area}\n_xlnm.Print_Titles={titles}");
        await Assert.That(Errors(xlsx)).IsEmpty();
        // The Price column summed, wherever it and the sum are.
        var sum = WrittenWorkbook.Look(xlsx, _ => new[] {0, 1}
            .SelectMany(sheet => WrittenWorkbook.Sheet(_, sheet).Descendants<S.Cell>())
            .Single(cell => cell.CellFormula?.Text == "SUM(Table1[Price])").CellValue!.Text);
        await Assert.That(sum).IsEqualTo($"{total}");
    }

    // The sheet's filter goes with its cells; cut to another sheet it is off, and only the hidden name follows.
    [Test]
    [Arguments("A1:B6 to F1", "F1:G6", "Data!$F$1:$G$6")]
    [Arguments("A1:B6 to Other!F1", null, "Other!$F$1:$G$6")]
    [Arguments("A6:B6 to A9", "A1:B6", "Data!$A$1:$B$9")]
    public async Task TheSheetsFilter_GoesWithItsCells(string cut, string? filter, string name)
    {
        var xlsx = WrittenWorkbook.Create(
            [("Data", WrittenWorkbook.Cells(12, 3) + "<autoFilter ref=\"A1:B6\"/>"), ("Other", "<sheetData/>")],
            ("_xlnm._FilterDatabase", "Data!$A$1:$B$6"));

        xlsx = Cut(xlsx, cut);

        await Assert.That(WrittenWorkbook.Look(xlsx, _ => WrittenWorkbook.Sheet(_, 0).GetFirstChild<S.AutoFilter>()?.Reference?.Value)).IsEqualTo(filter);
        await Assert.That(WrittenWorkbook.Names(xlsx)).IsEqualTo($"_xlnm._FilterDatabase={name}");
    }

    static byte[] Array() =>
        WrittenWorkbook.Create(
        [
            ("Data", WrittenWorkbook.Cells(12, 5, ("C2", "<f t=\"array\" ref=\"C2:C4\">A2:A4*2</f>"))),
            ("Other", "<sheetData/>")
        ]);

    [Test]
    [Arguments("C2:C4 to E5", 0, "E5", "E5:E7", "A2:A4*2")]
    [Arguments("A1:C4 to Other!A1", 1, "C2", "C2:C4", "A2:A4*2")]
    [Arguments("A2:A4 to A9", 0, "C2", "C2:C4", "A9:A11*2")]
    public async Task AnArray_GoesWhole(string cut, int sheet, string cell, string block, string formula)
    {
        var xlsx = Cut(Array(), cut);

        var found = WrittenWorkbook.Look(xlsx, _ => WrittenWorkbook.Sheet(_, sheet).Descendants<S.CellFormula>()
            .Select(array => (((S.Cell) array.Parent!).CellReference!.Value, array.Reference!.Value, array.Text))
            .Single());
        await Assert.That(found).IsEqualTo((cell, block, formula));
    }

    // "You can't change part of an array."
    [Test]
    [Arguments("C2:C3 to E5")]
    [Arguments("A1:C2 to Other!A1")]
    [Arguments("A1 to C3")]
    [Arguments("C2:C4 to E5", true)]
    public async Task AnArray_IsNotCutInTwo(string cut, bool allowed = false)
    {
        if (allowed)
        {
            await Assert.That(() => Cut(Array(), cut)).ThrowsNothing();
            return;
        }

        await Assert.That(() => Cut(Array(), cut)).Throws<InvalidOperationException>();
    }

    // back-to-school-planner's charts read its first sheet's cells.
    [Test]
    public async Task AChart_FollowsTheCellsItReads()
    {
        var planner = await File.ReadAllBytesAsync(Path.Combine(ScenarioInputs.Root(ScenarioFormat.Excel), "back-to-school-planner", "input.xlsx"));
        await Assert.That(Series(planner)).Contains("'Shopping list'!$E$4");

        var xlsx = WorkbookEditor.Copy(planner, 0, new(4, 5, 4, 5), 0, 40, 12, cut: true, now);

        await Assert.That(Series(xlsx)).Contains("'Shopping list'!$L$40");
        await Assert.That(Series(xlsx)).DoesNotContain("'Shopping list'!$E$4");

        static List<string> Series(byte[] xlsx) =>
            WrittenWorkbook.Look(xlsx, _ => _.WorkbookPart!.WorksheetParts
                .SelectMany(part => part.DrawingsPart?.ChartParts ?? [])
                .SelectMany(chart => chart.ChartSpace!.Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>())
                .Select(formula => formula.Text)
                .ToList());
    }

    [Test]
    public async Task CellsCutOntoThemselves_StayAsTheyAre()
    {
        var book = Book();

        await Assert.That(Read(Cut(book, "A1:C3 to A1"))).IsEquivalentTo(Read(book));
    }

    // What the cells hold and look like is what goes, and their places are left empty.
    [Test]
    public async Task TheCells_AreMoved()
    {
        var xlsx = WorkbookEditor.Format(Book(), 0, new(1, 1, 1, 1), new()
        {
            Bold = true
        });

        xlsx = Cut(xlsx, "A1:A3 to A2");

        var cells = WrittenWorkbook.Look(xlsx, _ => WrittenWorkbook.Sheet(_, 0).Descendants<S.Cell>()
            .Where(cell => cell.CellReference!.Value!.StartsWith('A'))
            .Take(4)
            .Select(cell => $"{cell.CellReference!.Value} {cell.CellValue?.Text} {cell.StyleIndex?.Value ?? 0}")
            .ToList());
        await Assert.That(string.Join("; ", cells)).IsEqualTo("A2 10 1; A3 20 0; A4 30 0; A5 50 0");
    }
}
