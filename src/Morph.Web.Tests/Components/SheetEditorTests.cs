// An Excel workbook in MorphEditor: shown as a grid (SheetEditor) rather than as pages, and edited there.
// The keys, the typing and the mouse are the script's (morph-sheet.js); these tests pin what .NET does with
// what the script hands it — a cell handed in, a paste, a key — and that each edit becomes the editor's file.
//
// The sample is an invoice: C15 its subtotal (750), C16 the tax rate (8.75%), C17 other costs (0) and C18
// the total, =IFERROR(C15*(1+C16)+C17, "").

public class SheetEditorTests : BunitTestContext
{
    public SheetEditorTests()
    {
        JSInterop.Mode = JSRuntimeMode.Loose;
        SetupViewerController();
        var module = JSInterop.SetupModule($"./{MorphAssets.SheetScript}");
        sheet = module.SetupModule("attachSheet", _ => true);
        sheet.Mode = JSRuntimeMode.Loose;
    }

    // What the grid asks of its script.
    readonly BunitJSModuleInterop sheet;

    async Task<IRenderedComponent<MorphEditor>> Open(byte[]? bytes = null, Action<ComponentParameterCollectionBuilder<MorphEditor>>? parameters = null)
    {
        var cut = Render(parameters ?? (_ =>
        {
        }));
        await cut.InvokeAsync(() => cut.Instance.OpenAsync(bytes ?? Sample.XlsxBytes, "invoice.xlsx", Sample.FontDirectory));
        return cut;
    }

    static FormulaValue Value(byte[] xlsx, int row, int column)
    {
        using var stream = new MemoryStream(xlsx);
        using var document = SpreadsheetDocument.Open(stream, false);
        return FormulaWorkbook.Read(document.WorkbookPart!, DateTime.Now).Cell(0, row, column)?.Value ?? FormulaValue.Blank;
    }

    [Test]
    public async Task AWorkbook_IsShownAsAGrid_InPlaceOfTheRibbonAndThePages()
    {
        var cut = await Open();

        await Assert.That(cut.FindAll(".sheet").Count).IsEqualTo(1);
        // The Word ribbon's panel and status bar give way to the grid's toolbar and status bar.
        await Assert.That(cut.FindAll("#editor-tabpanel")).IsEmpty();
        await Assert.That(cut.FindAll(".editor-status")).IsEmpty();
        await Assert.That(cut.Find(".viewer").ClassList.Contains("editor-sheet")).IsTrue();
        await Assert.That(string.Join(' ', cut.FindAll(".editor-tab").Select(_ => _.TextContent.Trim()))).IsEqualTo("Home");
        await Assert.That(cut.FindAll(".sheet-tab").Select(_ => _.TextContent).Single()).IsEqualTo("Invoice");
        await Assert.That(cut.Find(".sheet-mode").TextContent).IsEqualTo("Ready");
    }

    // The grid reaches a little past what the sheet holds and what is in view, never to the sheet's last
    // row: laid out that far it was a canvas tens of millions of pixels tall, which the browser left blank.
    [Test]
    public async Task TheGrid_ReachesOnlyALittlePastTheSheet()
    {
        var cut = await Open();
        var grid = cut.FindComponent<SheetEditor>().Instance;

        await Assert.That(grid.ExtentRows).IsLessThan(200);
        await Assert.That(grid.ExtentColumns).IsLessThan(100);
        await Assert.That(grid.tops[^1]).IsLessThan(20_000);

        // Scrolled far down, it reaches that far and a little more.
        await cut.InvokeAsync(() => grid.OnSheetScroll(50_000, 0, 1200, 800));
        await Assert.That(grid.tops[^1]).IsGreaterThan(50_800);
        await Assert.That(grid.tops[^1]).IsLessThan(200_000);
    }

    [Test]
    public async Task Edges_StopPastWhatIsInView()
    {
        var edges = SheetEditor.Edges(10, CellReference.MaxRow, _ => 40, 1000);

        await Assert.That(edges.Length - 1).IsEqualTo(43);
    }

    // The viewer shows a workbook as its pages, as before.
    [Test]
    public async Task TheViewer_ShowsAWorkbookAsPages()
    {
        var cut = Render<MorphViewer>();
        await cut.InvokeAsync(() => cut.Instance.OpenAsync(Sample.XlsxBytes, "invoice.xlsx", Sample.FontDirectory));

        await Assert.That(cut.FindAll(".sheet")).IsEmpty();
    }

    [Test]
    public async Task ACellHandedIn_IsTheEditorsFile_ItsFormulasWorkedOut()
    {
        byte[]? changed = null;
        var cut = await Open(parameters: _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("C17"));

        var ok = await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("25", "down"));

        await Assert.That(ok).IsTrue();
        await Assert.That(changed).IsNotNull();
        await Assert.That(Value(changed!, 17, 3).Number).IsEqualTo(25);
        await Assert.That(Value(changed!, 18, 3).Number).IsEqualTo(750 * 1.0875 + 25).Within(1e-9);
        // The selection went on down, and the editor's title says the file is edited.
        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("C18");
        await Assert.That(cut.Find(".editor-name").TextContent).Contains("edited");
    }

    // The script puts a % in as a number is typed in a cell of percentages, which it knows by the box. Typed fast, the
    // cell before is still the active one as the typing starts, so what was done for that one is put right.
    [Test]
    [Arguments("C16", "5%", true, 0.05)]
    [Arguments("C16", "5", false, 0.05)]
    [Arguments("C16", "5%", false, 0.05)]
    [Arguments("C16", "5", true, 5d)]
    [Arguments("C16", "5", null, 5d)]
    [Arguments("C17", "5%", true, 5d)]
    [Arguments("C17", "5", false, 5d)]
    [Arguments("C17", "5%", null, 0.05)]
    [Arguments("C17", "5", true, 5d)]
    public async Task ANumberTyped_IsAPercentageWhereItsCellShowsThem(string cell, string text, bool? percent, double number)
    {
        byte[]? changed = null;
        var cut = await Open(parameters: _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo(cell));
        await Assert.That(cut.Find(".sheet-input").HasAttribute("data-percent")).IsEqualTo(cell == "C16");

        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit(text, "down", percent));

        await Assert.That(Value(changed!, cell == "C16" ? 16 : 17, 3).Number).IsEqualTo(number);
    }

    // The box emptied clears the cell, whatever was put in it before.
    [Test]
    public async Task ACellOfPercentagesEmptied_IsCleared()
    {
        byte[]? changed = null;
        var cut = await Open(parameters: _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("C16"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit(string.Empty, "down", false));

        await Assert.That(Value(changed!, 16, 3)).IsEqualTo(FormulaValue.Blank);
    }

    [Test]
    public async Task Undo_PutsTheFileBack_AsItWasSaved()
    {
        var cut = await Open();
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("C17"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("25", "none"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("Undo", false, true));

        await Assert.That(cut.Instance.Dirty).IsFalse();
        await Assert.That(cut.Find(".editor-name").TextContent).DoesNotContain("edited");
        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("C17");
    }

    // A formula that cannot be read is refused: the cell stays open, and the status bar says why.
    [Test]
    public async Task AFormulaThatCannotBeRead_KeepsTheCellOpen()
    {
        var cut = await Open();
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("E5"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetEditStart("enter"));

        var ok = await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("=SUM(1,", "down"));

        await Assert.That(ok).IsFalse();
        await Assert.That(cut.Instance.Dirty).IsFalse();
        await Assert.That(cut.Find(".sheet-note").TextContent).StartsWith("There's a problem with this formula");
        await Assert.That(cut.Find(".sheet-mode").TextContent).IsEqualTo("Enter");
    }

    // One formula typed fills the cells under it. Those show it greyed, and hold nothing: editing one starts from
    // nothing, and only something typed in it is in the formula's way, as in Excel.
    [Test]
    public async Task AFormulaThatFillsCells_IsShownInEachOfThem()
    {
        byte[]? changed = null;
        var cut = await Open(WorkbookEditor.Blank(), _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetPaste("1\t\r\n2\t\r\n3\t\r\n"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("C2"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("=A1:A3*10", "none"));
        await Assert.That(cut.Find(".sheet-formula").GetAttribute("value")).IsEqualTo("=A1:A3*10");
        await Assert.That(cut.Find(".sheet-formula").ClassList.Contains("spilled")).IsFalse();
        await Assert.That(Value(changed!, 4, 3).Number).IsEqualTo(30);

        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("C3"));
        await Assert.That(cut.Find(".sheet-formula").GetAttribute("value")).IsEqualTo("=A1:A3*10");
        await Assert.That(cut.Find(".sheet-formula").ClassList.Contains("spilled")).IsTrue();

        // Opened, and left as it is.
        changed = null;
        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("F2", false, false));
        await Assert.That(sheet.Invocations["beginEdit"][^1].Arguments[0]).IsEqualTo(string.Empty);
        await Assert.That(cut.Find(".sheet-formula").ClassList.Contains("spilled")).IsFalse();
        await Assert.That(await cut.InvokeAsync(() => grid.Instance.OnSheetCommit(string.Empty, "none"))).IsTrue();
        await Assert.That(changed).IsNull();

        // Its own cell opens with it.
        await cut.InvokeAsync(() => grid.Instance.OnSheetPointer(2, 3, false, "double"));
        await Assert.That(sheet.Invocations["beginEdit"][^1].Arguments[0]).IsEqualTo("=A1:A3*10");
        await cut.InvokeAsync(() => grid.Instance.OnSheetCancel());

        // Typed in, it is in the way, and cleared it is not.
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("C3"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("99", "none"));
        await Assert.That(cut.Find(".sheet-formula").GetAttribute("value")).IsEqualTo("99");
        await Assert.That(cut.Markup).Contains("#SPILL!");
        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("Delete", false, false));
        await Assert.That(cut.Markup).DoesNotContain("#SPILL!");
        await Assert.That(Value(changed!, 3, 3).Number).IsEqualTo(20);
    }

    // A formula typed in a cell of no format is shown as what it gives: a date as a date, and a cell as that cell is.
    [Test]
    public async Task AFormulaTyped_IsShownInTheFormatItGives()
    {
        var cut = await Open(WorkbookEditor.Blank());
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("A1"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetPaste("=DATE(2024,3,5)\r\n12.5%\r\n=A2+A2\r\n=A2*4\r\n"));

        await Assert.That(cut.Markup).Contains("3/5/2024");
        await Assert.That(cut.Markup).DoesNotContain("45356");
        await Assert.That(cut.Markup).Contains("25.00%");
        await Assert.That(cut.Markup).DoesNotContain("50.00%");
    }

    // Text pasted from elsewhere fills cells from the active one, a tab between columns.
    [Test]
    public async Task Pasting_Text_FillsTheCells()
    {
        byte[]? changed = null;
        var cut = await Open(parameters: _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("E20"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetPaste("1\t2\r\n3\t=E20+F21\r\n"));

        await Assert.That(Value(changed!, 20, 5).Number).IsEqualTo(1);
        await Assert.That(Value(changed!, 21, 6).Number).IsEqualTo(1 + 0);
        await Assert.That(Value(changed!, 21, 5).Number).IsEqualTo(3);
        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("E20:F21");
    }

    // A list with a dash before each line has some that read as formulas and some that do not, which are text.
    [Test]
    public async Task Pasting_LinesThatStartWithADash_KeepsThoseThatAreNoFormulas()
    {
        byte[]? changed = null;
        var cut = await Open(WorkbookEditor.Blank(), _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();

        await cut.InvokeAsync(() => grid.Instance.OnSheetPaste("-5\r\n-A1*2\r\n- eggs, milk and bread\r\n"));

        await Assert.That(Value(changed!, 1, 1).Number).IsEqualTo(-5);
        await Assert.That(Value(changed!, 2, 1).Number).IsEqualTo(10);
        await Assert.That(Value(changed!, 3, 1).Text).IsEqualTo("- eggs, milk and bread");
        await Assert.That(cut.Find(".sheet-note").TextContent).IsEmpty();
    }

    // Ctrl+Enter: a formula that starts with a sign reads as far from each cell as from the one it was typed in.
    [Test]
    public async Task FillingTheSelection_MovesAFormulaThatStartsWithASign()
    {
        byte[]? changed = null;
        var cut = await Open(WorkbookEditor.Blank(), _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetPaste("1\r\n2\r\n3\r\n"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("B1:B3"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("-A1", "fill"));

        await Assert.That(Value(changed!, 1, 2).Number).IsEqualTo(-1);
        await Assert.That(Value(changed!, 2, 2).Number).IsEqualTo(-2);
        await Assert.That(Value(changed!, 3, 2).Number).IsEqualTo(-3);
    }

    // What was copied in the grid is pasted as it was: a formula's references moved with it.
    [Test]
    public async Task Pasting_WhatWasCopied_MovesItsFormula()
    {
        byte[]? changed = null;
        var cut = await Open(parameters: _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("C18"));
        var text = await cut.InvokeAsync(() => grid.Instance.OnSheetCopy(false));
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("D18"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetPaste(text!));

        using var stream = new MemoryStream(changed!);
        using var document = SpreadsheetDocument.Open(stream, false);
        var formula = FormulaWorkbook.Read(document.WorkbookPart!, DateTime.Now).Cell(0, 18, 4)!.Formula;
        await Assert.That(formula).IsEqualTo("IFERROR(D15*(1+D16)+D17, \"\")");
    }

    [Test]
    public async Task Bold_FormatsTheSelection()
    {
        var cut = await Open();
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("E3:E4"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("Bold", false, true));

        var sheet = grid.Instance.Sheet!;
        await Assert.That(sheet.Look(3, 5).Bold).IsTrue();
        await Assert.That(sheet.Look(4, 5).Bold).IsTrue();
        await Assert.That(cut.Find("button[aria-label='Bold (Ctrl+B)']").GetAttribute("aria-pressed")).IsEqualTo("true");
    }

    // A read-only editor shows the grid and edits nothing.
    [Test]
    public async Task ReadOnly_EditsNothing()
    {
        var cut = await Open(parameters: _ => _.Add(_ => _.ReadOnly, true));
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("C17"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("25", "none"));

        await Assert.That(cut.Instance.Dirty).IsFalse();
        await Assert.That(cut.Find(".sheet-input").HasAttribute("readonly")).IsTrue();
    }

    [Test]
    public async Task ABlankWorkbook_OpensAsAGrid()
    {
        var cut = Render<MorphEditor>();

        await cut.InvokeAsync(() => cut.Instance.OpenAsync(WorkbookEditor.Blank(), "Book1.xlsx", Sample.FontDirectory));

        await Assert.That(cut.FindAll(".sheet-tab").Single().TextContent).IsEqualTo("Sheet1");
        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("A1");
    }

    // A row typed cell by cell with Tab, then Enter, goes on at the start of the next row, as Excel's does.
    [Test]
    public async Task Enter_AfterTabs_GoesBackToWhereTheyStarted()
    {
        var cut = Render<MorphEditor>();
        await cut.InvokeAsync(() => cut.Instance.OpenAsync(WorkbookEditor.Blank(), "Book1.xlsx", Sample.FontDirectory));
        var grid = cut.FindComponent<SheetEditor>();

        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("Item", "right"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("Cost", "right"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("Tax", "down"));
        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("A2");

        // Moved anywhere else first, Enter just goes down.
        await cut.InvokeAsync(() => grid.Instance.OnSheetCommit("Paper", "right"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("Right", false, false));
        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("Enter", false, false));
        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("C3");
    }

    // Keys the script sent before it heard a cell was opened wait for it: they do not move the cell.
    [Test]
    public async Task MovingKeys_WaitWhileACellIsOpen()
    {
        var cut = await Open();
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("E5"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetEditStart("enter"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("Down", false, false));

        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("E5");
    }

    [Test]
    public async Task Rows_ReadsTabSeparatedText()
    {
        var rows = SheetEditor.Rows("a\tb\r\n\"c\td\"\t\"e \"\"q\"\"\"\r\n");

        await Assert.That(rows.Count).IsEqualTo(2);
        await Assert.That(string.Join('|', rows[0])).IsEqualTo("a|b");
        await Assert.That(string.Join('|', rows[1])).IsEqualTo("c\td|e \"q\"");
    }

    static string? Formula(byte[] xlsx, int row, int column)
    {
        using var stream = new MemoryStream(xlsx);
        using var document = SpreadsheetDocument.Open(stream, false);
        return FormulaWorkbook.Read(document.WorkbookPart!, DateTime.Now).Cell(0, row, column)?.Formula;
    }

    // Whole rows selected, Ctrl+Plus inserts as many above them, and the total below moves down, its
    // formula's references with it.
    [Test]
    public async Task CtrlPlus_OnWholeRows_InsertsAsMany()
    {
        byte[]? changed = null;
        var cut = await Open(parameters: _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetHeader("row", 16, false, "down"));
        await cut.InvokeAsync(() => grid.Instance.OnSheetHeader("row", 17, true, "drag"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("InsertCells", true, true));

        await Assert.That(Formula(changed!, 20, 3)).IsEqualTo("IFERROR(C15*(1+C18)+C19, \"\")");
        await Assert.That(Value(changed!, 20, 3).Number).IsEqualTo(750 * 1.0875).Within(1e-9);
        // The rows inserted are what is selected, as in Excel.
        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("16:17");
    }

    // On a cell, Ctrl+Minus asks which, where Excel's dialog asks: the tax rate's row deleted, the total's
    // reference to it is #REF!.
    [Test]
    public async Task CtrlMinus_OnACell_AsksWhich()
    {
        byte[]? changed = null;
        var cut = await Open(parameters: _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("C16"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("DeleteCells", false, true));
        await Assert.That(changed).IsNull();
        await cut.FindAll(".editor-menu[aria-label='Delete'] .editor-menu-item").First(_ => _.TextContent == "Delete sheet rows").ClickAsync(new());

        await Assert.That(Formula(changed!, 17, 3)).IsEqualTo("IFERROR(C15*(1+#REF!)+C16, \"\")");
        await Assert.That(cut.FindAll(".editor-menu")).IsEmpty();
    }

    // A right-click on a row's number selects the row and offers Insert; a row inserted inside the line
    // items' table grows it, and the subtotal over its column is what it was.
    [Test]
    public async Task ARightClickOnARowsNumber_OffersToInsertThere()
    {
        byte[]? changed = null;
        var cut = await Open(parameters: _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));
        var grid = cut.FindComponent<SheetEditor>();

        await cut.InvokeAsync(() => grid.Instance.OnSheetContextMenu("row", 12, 3, 40, 300));

        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("12:12");
        await Assert.That(cut.Find(".sheet-context-menu").GetAttribute("style")).IsEqualTo("left:40px;top:300px");
        await cut.FindAll(".sheet-context-menu .editor-menu-item").First(_ => _.TextContent == "Insert").ClickAsync(new());

        await Assert.That(Formula(changed!, 16, 3)).IsEqualTo("IFERROR(SUM(InvoiceDetails[AMOUNT]), \"\")");
        await Assert.That(Value(changed!, 16, 3).Number).IsEqualTo(750);
        await Assert.That(Value(changed!, 13, 3).Number).IsEqualTo(400);
        await Assert.That(cut.FindAll(".sheet-context-menu")).IsEmpty();
    }

    static List<string> Tabs(IRenderedComponent<MorphEditor> cut) =>
        cut.FindAll(".sheet-tab").Select(_ => _.TextContent).ToList();

    // The + after the tabs adds a sheet after this one, named as Excel names it, and shows it; undone,
    // the workbook is as it was.
    [Test]
    public async Task ThePlusButton_AddsASheet_AndShowsIt()
    {
        var cut = await Open();

        await cut.Find(".sheet-tab-add").ClickAsync(new());

        await Assert.That(string.Join('|', Tabs(cut))).IsEqualTo("Invoice|Sheet1");
        await Assert.That(cut.Find(".sheet-tab[aria-selected='true']").TextContent).IsEqualTo("Sheet1");
        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("A1");

        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("Undo", false, true));
        await Assert.That(string.Join('|', Tabs(cut))).IsEqualTo("Invoice");
    }

    // A double-click on a tab opens its name for typing; Enter renames the sheet.
    [Test]
    public async Task ADoubleClickedTab_IsRenamed()
    {
        byte[]? changed = null;
        var cut = await Open(parameters: _ => _.Add(_ => _.OnDocumentChanged, _ => changed = _));

        await cut.Find(".sheet-tab").DoubleClickAsync(new());
        var box = cut.Find(".sheet-tab-rename");
        await Assert.That(box.GetAttribute("value")).IsEqualTo("Invoice");
        await box.InputAsync(new()
        {
            Value = "March invoice"
        });
        await cut.Find(".sheet-tab-rename").KeyDownAsync(new KeyboardEventArgs
        {
            Key = "Enter"
        });

        await Assert.That(string.Join('|', Tabs(cut))).IsEqualTo("March invoice");
        await Assert.That(cut.FindAll(".sheet-tab-rename")).IsEmpty();
        using var stream = new MemoryStream(changed!);
        using var document = SpreadsheetDocument.Open(stream, false);
        await Assert.That(document.WorkbookPart!.Workbook!.Sheets!.Elements<OfficeOpenXml.Spreadsheet.Sheet>().Single().Name!.Value).IsEqualTo("March invoice");
    }

    // A name Excel would refuse keeps the box open, and the status bar says why; Escape gives up.
    [Test]
    public async Task ANameExcelRefuses_KeepsTheBoxOpen()
    {
        var cut = await Open();
        await cut.Find(".sheet-tab").DoubleClickAsync(new());

        await cut.Find(".sheet-tab-rename").InputAsync(new()
        {
            Value = "a/b"
        });
        await cut.Find(".sheet-tab-rename").KeyDownAsync(new KeyboardEventArgs
        {
            Key = "Enter"
        });

        await Assert.That(cut.FindAll(".sheet-tab-rename").Count).IsEqualTo(1);
        await Assert.That(cut.Find(".sheet-note").TextContent).Contains("can't hold");

        await cut.Find(".sheet-tab-rename").KeyDownAsync(new KeyboardEventArgs
        {
            Key = "Escape"
        });
        await Assert.That(string.Join('|', Tabs(cut))).IsEqualTo("Invoice");
    }

    // A tab's right-click menu: Delete is greyed out for the only sheet, and moves are where there is a
    // sheet to move past; with two, the first moved right is second.
    [Test]
    public async Task ATabsMenu_DeletesAndMoves()
    {
        var cut = await Open();
        var grid = cut.FindComponent<SheetEditor>();

        await cut.InvokeAsync(() => grid.Instance.OnSheetTabMenu(0, 20, 400));

        bool Off(string label) =>
            cut.FindAll(".sheet-context-menu .editor-menu-item").Single(_ => _.TextContent == label).HasAttribute("disabled");

        await Assert.That(Off("Delete")).IsTrue();
        await Assert.That(Off("Move left")).IsTrue();
        await Assert.That(Off("Move right")).IsTrue();

        await cut.FindAll(".sheet-context-menu .editor-menu-item").Single(_ => _.TextContent == "Insert").ClickAsync(new());
        await Assert.That(string.Join('|', Tabs(cut))).IsEqualTo("Sheet1|Invoice");

        await cut.InvokeAsync(() => grid.Instance.OnSheetTabMenu(0, 20, 400));
        await cut.FindAll(".sheet-context-menu .editor-menu-item").Single(_ => _.TextContent == "Move right").ClickAsync(new());
        await Assert.That(string.Join('|', Tabs(cut))).IsEqualTo("Invoice|Sheet1");
        await Assert.That(cut.Find(".sheet-tab[aria-selected='true']").TextContent).IsEqualTo("Sheet1");

        await cut.InvokeAsync(() => grid.Instance.OnSheetTabMenu(1, 20, 400));
        await cut.FindAll(".sheet-context-menu .editor-menu-item").Single(_ => _.TextContent == "Delete").ClickAsync(new());
        await Assert.That(string.Join('|', Tabs(cut))).IsEqualTo("Invoice");
        await Assert.That(cut.Find(".sheet-tab[aria-selected='true']").TextContent).IsEqualTo("Invoice");
    }

    // A right-click inside the selection keeps it.
    [Test]
    public async Task ARightClickInTheSelection_KeepsIt()
    {
        var cut = await Open();
        var grid = cut.FindComponent<SheetEditor>();
        await cut.InvokeAsync(() => grid.Instance.OnSheetGoTo("B3:C5"));

        await cut.InvokeAsync(() => grid.Instance.OnSheetContextMenu("cell", 4, 3, 10, 10));

        await Assert.That(cut.Find(".sheet-name-box").GetAttribute("value")).IsEqualTo("B3:C5");
        var lines = cut.FindAll(".sheet-context-menu .editor-menu-item").Select(_ => _.TextContent).ToList();
        await Assert.That(lines).Contains("Insert sheet rows");
        await Assert.That(lines).Contains("Delete sheet columns");

        // Escape closes it.
        await cut.InvokeAsync(() => grid.Instance.OnSheetKey("Escape", false, false));
        await Assert.That(cut.FindAll(".sheet-context-menu")).IsEmpty();
    }
}
