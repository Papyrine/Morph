/// <summary>
/// What is typed in a cell that shows percentages, where Excel 16 puts a <c>%</c> in after the caret as a number is typed:
/// asked in 2026 by posting the keys to Excel's own window.
///
/// <c>TypedPercents.txt</c> has the keys; the text they leave in the cell, with Excel's <c>%</c> in it; and what the cell
/// then shows, in the format <c>0.000%</c>. Putting the <c>%</c> in is the grid script's part, which
/// <c>SnapshotTests.APercentSign_IsPutInAsExcelDoes</c> holds to the first two. <c>PercentFormats.txt</c> has the formats
/// Excel takes for percentages, and those it does not, by what it shows as a cell of 0.25 is edited: it does both by the
/// same rule.
/// </summary>
public class TypedPercentTests
{
    static readonly DateTime now = new(2026, 12, 27, 9, 30, 0);

    [Test]
    public async Task EveryEntry_ShowsWhatExcelShows()
    {
        var entries = await Lines("TypedPercents.txt");
        var xlsx = Formatted(WorkbookEditor.Blank(), new(1, 1, entries.Count, 1), "0.000%");

        var sheet = Set(xlsx, entries.Select((entry, index) => new CellEdit(index + 1, 1, entry[1])));

        var wrong = new List<string>();
        for (var index = 0; index < entries.Count; index++)
        {
            var shown = sheet.Cell(index + 1, 1)?.Display;
            if (shown != entries[index][2])
            {
                wrong.Add($"{entries[index][1]}: {entries[index][2]} but was {shown}");
            }
        }

        await Assert.That(entries.Count).IsGreaterThan(150);
        await Assert.That(string.Join('\n', wrong)).IsEmpty();
    }

    [Test]
    public async Task EveryFormat_IsAPercentageWhereExcelHasIt()
    {
        var formats = await Lines("PercentFormats.txt");
        var xlsx = WorkbookEditor.Blank();
        for (var index = 0; index < formats.Count; index++)
        {
            xlsx = Formatted(xlsx, new(index + 1, 1, index + 1, 2), formats[index][0]);
        }

        var sheet = Set(
            xlsx,
            Enumerable.Range(1, formats.Count)
                .SelectMany(_ => new CellEdit[] {new(_, 1, "0.25"), new(_, 2, "-0.25")}));

        var wrong = new List<string>();
        for (var index = 0; index < formats.Count; index++)
        {
            var (format, edited) = (formats[index][0], formats[index][1]);
            if (NumberFormat.IsPercentage(format) != edited.EndsWith('%'))
            {
                wrong.Add($"{format} was {(edited.EndsWith('%') ? "not " : "")}a percentage");
            }

            var shown = $"{sheet.Cell(index + 1, 1)?.Input} {sheet.Cell(index + 1, 2)?.Input}";
            if (shown != $"{edited} -{edited}")
            {
                wrong.Add($"{format}: {edited} but was {shown}");
            }
        }

        await Assert.That(formats.Count).IsGreaterThan(120);
        await Assert.That(string.Join('\n', wrong)).IsEmpty();
    }

    // Either section will do, whatever the other shows.
    [Test]
    [Arguments("0%;yyyy")]
    [Arguments("yyyy;0%")]
    [Arguments("[h]:mm;0%")]
    [Arguments("mm:ss;0%")]
    public async Task AFormatOfDatesAndPercentages_IsAPercentage(string format) =>
        await Assert.That(NumberFormat.IsPercentage(format)).IsTrue();

    static byte[] Formatted(byte[] xlsx, SheetRange range, string format) =>
        WorkbookEditor.Format(xlsx, 0, range, new()
        {
            NumberFormat = format
        });

    static SheetGrid Set(byte[] xlsx, IEnumerable<CellEdit> edits) =>
        WorkbookGrid.Read(WorkbookEditor.SetCells(xlsx, 0, [.. edits], now), ProjectFonts.Directory).Sheets[0];

    static async Task<List<string[]>> Lines(string file) =>
        [.. (await File.ReadAllLinesAsync(ProjectFiles.ProjectDirectory + "SpecTests" + "Spreadsheet" + "Formulas" + file)).Select(_ => _.Split('\t'))];
}
