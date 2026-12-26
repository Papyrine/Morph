// Formulas typed in the sheet editor in the browser, where the runtime's one thread has a small stack: a LAMBDA that
// asks itself is worked out as deep as FormulaWorkbook goes there, one that would go deeper is left for Excel, and
// the page answers after either. Only the app compiled ahead of time, or only the interpreted one, may run out.
public partial class SnapshotTests
{
    const string grid = ".sheet-input";

    [Test]
    public async Task FormulasTyped_AreWorkedOutInTheBrowser()
    {
        var page = await browser!.NewPageAsync();
        await page.SetInputFilesAsync(
            await EmptyEditorAsync(page),
            new FilePayload
            {
                Name = "book.xlsx",
                MimeType = ConversionService.Find(InputFormat.Xlsx).ContentType,
                Buffer = Sample.XlsxBytes
            });
        await page.WaitForSelectorAsync(grid, timeout: 60000);
        await page.ClickAsync(".sheet-tab-add");
        await page.WaitForSelectorAsync(".sheet-tab[aria-selected=true]:text-is('Sheet1')");
        await page.FocusAsync(grid);

        // So deep, through as many functions as a formula like it has in each turn.
        await TypeFormulaAsync(page, "=LET(f,LAMBDA(g,n,LET(m,n-1,IF(n=0,0,SUM(1,IF(TRUE,IFERROR(g(g,m),0)))))),f(f,125))", "A2");
        await TypeFormulaAsync(page, "=LET(f,LAMBDA(g,n,IF(n=0,0,1+g(g,n-1))),f(f,3000))", "A3");
        await TypeFormulaAsync(page, "=SUM(SEQUENCE(300))", "A4");
        await TypeFormulaAsync(page, "=REGEXREPLACE(\"a1b2\",\"\\d\",\"\")", "A5");
        await TypeFormulaAsync(page, "=TEXTSPLIT(\"left-right\",\"-\")", "A6");

        await Assert.That(await CellTextsAsync(page)).IsEquivalentTo(["125", "45150", "ab", "left", "right"]);
    }

    // After a sign the arrows and the mouse point at the next reference, as they do after =; after a text they do not.
    [Test]
    public async Task ASignTyped_PointsAtCells()
    {
        var page = await browser!.NewPageAsync();
        await page.SetInputFilesAsync(
            await EmptyEditorAsync(page),
            new FilePayload
            {
                Name = "book.xlsx",
                MimeType = ConversionService.Find(InputFormat.Xlsx).ContentType,
                Buffer = Sample.XlsxBytes
            });
        await page.WaitForSelectorAsync(grid, timeout: 60000);
        await page.ClickAsync(".sheet-tab-add");
        await page.WaitForSelectorAsync(".sheet-tab[aria-selected=true]:text-is('Sheet1')");
        await page.FocusAsync(grid);
        await TypeFormulaAsync(page, "7", "A2");
        await TypeFormulaAsync(page, "3", "A3");

        await page.Keyboard.TypeAsync("-");
        await page.Keyboard.PressAsync("ArrowUp");
        await page.Keyboard.TypeAsync("+");
        await page.Keyboard.PressAsync("ArrowUp");
        await page.Keyboard.PressAsync("ArrowUp");
        await Assert.That(await page.InputValueAsync(grid)).IsEqualTo("-A2+A1");
        await page.Keyboard.PressAsync("Enter");
        await page.WaitForSelectorAsync($"{grid}[aria-label='Cell A4']", timeout: 60000);

        await page.Keyboard.TypeAsync("5-");
        await page.Keyboard.PressAsync("ArrowDown");
        await page.WaitForSelectorAsync($"{grid}[aria-label='Cell A5']", timeout: 60000);

        await Assert.That(await CellTextsAsync(page)).IsEquivalentTo(["7", "3", "4", "5-"]);
    }

    // Types a formula in the active cell and hands it in with Enter, which goes to the cell below.
    static async Task TypeFormulaAsync(IPage page, string formula, string below)
    {
        await page.Keyboard.TypeAsync(formula);
        await page.Keyboard.PressAsync("Enter");
        await page.WaitForSelectorAsync($"{grid}[aria-label='Cell {below}']", timeout: 60000);
    }

    static Task<string[]> CellTextsAsync(IPage page) =>
        page.EvaluateAsync<string[]>("() => [...document.querySelectorAll('.sheet-cells span')].map(_ => _.textContent).filter(_ => _)");
}
