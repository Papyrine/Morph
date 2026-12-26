using S = OfficeOpenXml.Spreadsheet;

/// <summary>
/// What Excel 16 makes of an amount as it is typed, asked over COM: of some two and a half thousand, with a dollar sign,
/// a sign, brackets, commas, a percent sign or an exponent wherever one can be put (<c>TypedAmounts.txt</c>). A line has
/// what was typed; the number the cell then held, or nothing where it was a text; and the format the cell was given, or
/// nothing where it had none still. VALUE reads every one of them as the cell does.
/// </summary>
public class TypedAmountTests
{
    static readonly DateTime now = new(2026, 12, 25, 9, 30, 0);

    static readonly DateReading reading = new(DateSystem.From1900, now.Year);

    [Test]
    public async Task EveryAmount_IsReadAsExcelReadsIt()
    {
        var path = ProjectFiles.ProjectDirectory + "SpecTests" + "Spreadsheet" + "Formulas" + "TypedAmounts.txt";
        var wrong = new List<string>();
        var asked = 0;
        foreach (var line in await File.ReadAllLinesAsync(path))
        {
            var parts = line.Split('\t');
            var (typed, expected, format) = (parts[0], parts[1], parts[2]);
            var entry = CellEntry.Read(typed, reading);
            var value = FormulaCoercion.ParseNumber(typed, reading);
            asked++;
            if (expected.Length == 0)
            {
                if (entry.Kind == CellEntryKind.Number ||
                    value != null)
                {
                    wrong.Add($"{typed}: a text but was {entry.Number} and {value}");
                }

                continue;
            }

            var number = double.Parse(expected, CultureInfo.InvariantCulture);
            if (entry.Kind != CellEntryKind.Number ||
                !Same(entry.Number, number) ||
                value is not { } read ||
                !Same(read, number))
            {
                wrong.Add($"{typed}: {expected} but was {entry.Kind} {entry.Number} and {value}");
            }
            else if ((entry.ImpliedFormat ?? string.Empty) != format)
            {
                wrong.Add($"{typed}: {format} but was {entry.ImpliedFormat}");
            }
        }

        await Assert.That(asked).IsGreaterThan(2_500);
        if (wrong.Count > 0)
        {
            Assert.Fail(string.Join('\n', wrong.Take(40).Prepend(wrong.Count.ToString())));
        }
    }

    // The fault that this started from: an amount owed was shown as any other, with a minus.
    [Test]
    public async Task AnAmountOwed_IsShownInRedAndInBrackets()
    {
        var xlsx = WorkbookEditor.SetCells(WorkbookEditor.Blank(), 0, [new(1, 1, "-$1,200"), new(2, 1, "$3.5"), new(3, 1, "=A1+A2")], now);

        var sheet = WorkbookGrid.Read(xlsx, ProjectFonts.Directory).Sheets[0];
        await Assert.That(sheet.Cell(1, 1)!.Display).IsEqualTo("($1,200)");
        await Assert.That(sheet.Cell(1, 1)!.FormatColorHex).IsEqualTo("FF0000");
        await Assert.That(sheet.Cell(2, 1)!.Display).IsEqualTo("$3.50 ");
        await Assert.That(sheet.Cell(2, 1)!.FormatColorHex).IsNull();
        await Assert.That(sheet.Cell(3, 1)!.Display).IsEqualTo("($1,197)");
    }

    // By their numbers, as Excel writes them: it then shows them the way the reader's region writes money.
    [Test]
    public async Task TheFormats_AreExcelsOwn()
    {
        var xlsx = WorkbookEditor.SetCells(WorkbookEditor.Blank(), 0, [new(1, 1, "$5"), new(2, 1, "$5.00")], now);

        var (formats, made) = WrittenWorkbook.Look(xlsx, _ =>
        {
            var stylesheet = _.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            var looks = stylesheet.CellFormats!.Elements<S.CellFormat>().ToList();
            var ids = WrittenWorkbook.Sheet(_, 0)
                .Descendants<S.Cell>()
                .Select(each => looks[(int) each.StyleIndex!.Value].NumberFormatId!.Value)
                .ToList();
            return (ids, stylesheet.NumberingFormats?.Count() ?? 0);
        });
        await Assert.That(string.Join(' ', formats)).IsEqualTo("6 8");
        await Assert.That(made).IsEqualTo(0);
    }

    static bool Same(double first, double second) =>
        Math.Abs(first - second) <= 1e-14 * Math.Abs(second);
}
