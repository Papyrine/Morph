// Numbers typed in the sheet editor in cells that show percentages, where Excel puts a % in after the caret. What it does
// with each sequence of keys is in TypedPercents.txt, which TypedPercentTests holds the cells' values to as well.
public partial class SnapshotTests
{
    [Test]
    public async Task APercentSign_IsPutInAsExcelDoes()
    {
        var page = await OpenSheetAsync("0.000%");
        var entries = (await File.ReadAllLinesAsync(Path.Combine(AppContext.BaseDirectory, ProjectFiles.TypedPercents_txt)))
            .Select(_ => _.Split('\t'))
            .ToList();

        var wrong = new List<string>();
        foreach (var entry in entries)
        {
            await PressAsync(page, entry[0]);
            var box = await page.InputValueAsync(grid);
            var bar = await page.InputValueAsync(".sheet-formula");
            if (box != entry[1] ||
                bar != box)
            {
                wrong.Add($"{entry[0]}: {entry[1]} but was {box} and, in the bar, {bar}");
            }

            await page.Keyboard.PressAsync("Escape");
        }

        await Assert.That(entries.Count).IsGreaterThan(150);
        await Assert.That(string.Join('\n', wrong)).IsEmpty();
    }

    // The formula bar starts from what the cell holds, so there it takes a sign.
    [Test]
    public async Task APercentSign_IsPutInTheFormulaBar_AfterASign()
    {
        var page = await OpenSheetAsync("0.000%");
        await page.ClickAsync(".sheet-formula");
        await page.WaitForSelectorAsync(".sheet-mode:text-is('Edit')");
        await page.Keyboard.TypeAsync("-5");
        await Assert.That(await page.InputValueAsync(".sheet-formula")).IsEqualTo("-5%");
        await page.Keyboard.TypeAsync(".5%");
        await Assert.That(await page.InputValueAsync(".sheet-formula")).IsEqualTo("-5.5%");
        await Assert.That(await page.InputValueAsync(grid)).IsEqualTo("-5.5%");
        await page.Keyboard.PressAsync("Enter");
        await page.WaitForSelectorAsync($"{grid}[aria-label='Cell A2']", timeout: 60000);

        await Assert.That(await CellTextsAsync(page)).IsEquivalentTo(["-5.500%"]);
    }

    // The next cell's typing starts while the one before is still being set, and that one's format is not its own.
    [Test]
    public async Task NumbersTypedFast_AreEachReadForTheirOwnCell()
    {
        var page = await OpenSheetAsync("General", "0%", "General", "0%", "@", "0%", "0.0");

        foreach (var typed in (string[]) ["10", "20", "30", "40%", "50", "60"])
        {
            await page.Keyboard.TypeAsync(typed);
            await page.Keyboard.PressAsync("Tab");
        }

        await page.Keyboard.TypeAsync("70\n");
        await page.WaitForSelectorAsync($"{grid}[aria-label='Cell A2']", timeout: 60000);

        await Assert.That(await CellTextsAsync(page)).IsEquivalentTo(["10", "20%", "30", "40%", "50", "60%", "70.0"]);
    }

    // An empty sheet, each of its first columns in a format, with its first cell taken.
    static async Task<IPage> OpenSheetAsync(params string[] formats)
    {
        var xlsx = WorkbookEditor.Blank();
        for (var index = 0; index < formats.Length; index++)
        {
            xlsx = WorkbookEditor.Format(xlsx, 0, new(1, index + 1, 1, index + 1), new()
            {
                NumberFormat = formats[index]
            });
        }

        var page = await browser!.NewPageAsync();
        await page.SetInputFilesAsync(
            await EmptyEditorAsync(page),
            new FilePayload
            {
                Name = "book.xlsx",
                MimeType = ConversionService.Find(InputFormat.Xlsx).ContentType,
                Buffer = xlsx
            });
        await page.WaitForSelectorAsync($"{grid}[aria-label='Cell A1']", timeout: 60000);
        await page.FocusAsync(grid);
        return page;
    }

    // Types a line of TypedPercents.txt, where {F2}, {BS} and the like are keys. One of those that starts the cell's
    // editing does it by way of .NET, so what comes after it waits for that.
    static async Task PressAsync(IPage page, string keys)
    {
        var starts = keys.StartsWith("{F2}") || keys.StartsWith("{BS}");
        if (starts)
        {
            await page.WaitForSelectorAsync(".sheet-mode:text-is('Ready')");
        }

        foreach (var part in Regex.Split(keys, "({[A-Z0-9]+})"))
        {
            var key = part switch
            {
                "{BS}" => "Backspace",
                "{DEL}" => "Delete",
                "{LEFT}" => "ArrowLeft",
                "{RIGHT}" => "ArrowRight",
                "{HOME}" => "Home",
                "{END}" => "End",
                "{F2}" => "F2",
                _ => null
            };
            if (key == null)
            {
                await page.Keyboard.TypeAsync(part);
                continue;
            }

            await page.Keyboard.PressAsync(key);
            if (starts)
            {
                starts = false;
                await page.WaitForSelectorAsync($".sheet:has(.sheet-mode:not(:text-is('Ready'))) {grid}.editing");
            }
        }
    }
}
