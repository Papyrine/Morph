/// <summary>
/// What a workbook remembers of the ranges its formulas read (<see cref="RangeMemory"/>) while it is worked
/// out: that it gives the values reading them through gives, and that a formula filled down twice the rows
/// takes twice as much and not four times.
/// </summary>
public class RangeMemoryTests
{
    const int together = 50;

    // Workbooks made at random, with formulas that read what others have only just worked out, over ranges
    // of every way of moving; in some they read themselves.
    [Test]
    [MethodDataSource(nameof(Seeds))]
    public async Task ARangeRemembered_ComesToWhatReadingItThroughDoes(int first, bool cycles)
    {
        for (var seed = first; seed < first + together; seed++)
        {
            await Assert.That(Values(seed, cycles, true)).IsEqualTo(Values(seed, cycles, false)).Because($"of seed {seed}");
        }
    }

    public static IEnumerable<(int First, bool Cycles)> Seeds()
    {
        for (var first = 0; first < 500; first += together)
        {
            yield return (first, false);
            yield return (first, true);
        }
    }

    static string Values(int seed, bool cycles, bool remembers)
    {
        var book = new FormulaWorkbook(new(2026, 12, 23))
        {
            Remembers = remembers
        };
        RandomWorkbook.Fill(book, seed, cycles);
        book.Recalculate();
        return RandomWorkbook.Describe(book.Sheets[0]);
    }

    // Working out again after a cell has changed forgets what was learnt before.
    [Test]
    public async Task ACellChanged_ChangesWhatReadsIt()
    {
        const int rows = 300;
        var book = new FormulaWorkbook(new(2026, 12, 23));
        var sheet = book.AddSheet("Sheet1");
        for (var row = 1; row <= rows; row++)
        {
            sheet.Add(row, 1).Value = FormulaValue.FromNumber(row);
            sheet.Add(row, 2).Formula = $"SUM(A$1:A{row})";
            sheet.Add(row, 3).Formula = $"RANK(A{row},A$1:A${rows})";
            sheet.Add(row, 4).Formula = $"SUM(B$1:B{row})-B{row}";
            sheet.Add(row, 5).Formula = $"MATCH({row},A$1:A${rows},0)";
            sheet.Add(row, 6).Value = FormulaValue.FromText("all");
            sheet.Add(row, 7).Formula = $"SUMIF(F$1:F${rows},F{row},A$1:A${rows})";
            sheet.Add(row, 8).Formula = $"SUMPRODUCT((A$1:A${rows}>{row})*A$1:A${rows})";
        }

        book.Recalculate();
        await Assert.That(sheet.Find(rows, 2)!.Value.Number).IsEqualTo(45150);
        await Assert.That(sheet.Find(1, 3)!.Value.Number).IsEqualTo(300);
        await Assert.That(sheet.Find(3, 4)!.Value.Number).IsEqualTo(4);
        await Assert.That(sheet.Find(rows, 5)!.Value.Number).IsEqualTo(300);
        await Assert.That(sheet.Find(rows, 7)!.Value.Number).IsEqualTo(45150);
        await Assert.That(sheet.Find(rows, 8)!.Value.Number).IsEqualTo(0);

        sheet.Find(1, 1)!.Value = FormulaValue.FromNumber(1001);
        book.Recalculate();
        await Assert.That(sheet.Find(rows, 2)!.Value.Number).IsEqualTo(46150);
        await Assert.That(sheet.Find(1, 3)!.Value.Number).IsEqualTo(1);
        await Assert.That(sheet.Find(3, 4)!.Value.Number).IsEqualTo(2004);
        await Assert.That(sheet.Find(1, 5)!.Value.Error).IsEqualTo(FormulaError.NotAvailable);
        await Assert.That(sheet.Find(rows, 7)!.Value.Number).IsEqualTo(46150);
        await Assert.That(sheet.Find(rows, 8)!.Value.Number).IsEqualTo(1001);
    }

    // OFFSET reaches a block no order could put first: it is read as it was, and the array formula that
    // fills it then changes it, for the formulas that come after.
    [Test]
    public async Task AnArrayFormula_ChangesWhatHasBeenRead()
    {
        const int rows = 200;
        var block = $"OFFSET(A$1,1,1,{rows - 1},1)";
        var book = new FormulaWorkbook(new(2026, 12, 23));
        var sheet = book.AddSheet("Sheet1");

        // Added first, so worked out first: they read the block before it is filled, from its second row on so
        // as not to ask for it.
        for (var row = 1; row <= 4; row++)
        {
            sheet.Add(row, 4).Formula = $"SUM({block})";
            sheet.Add(row, 6).Formula = $"MATCH(100,{block},0)";
            sheet.Add(row, 7).Formula = $"SUMIF({block},\">50\")";
            sheet.Add(row, 8).Formula = $"SUMPRODUCT({block}*1)";
        }

        for (var row = 1; row <= rows; row++)
        {
            sheet.Add(row, 1).Value = FormulaValue.FromNumber(1);
            sheet.Add(row, 2).Value = FormulaValue.FromNumber(100);
        }

        var master = sheet.Add(1, 2);
        master.Formula = $"A1:A{rows}*3";
        master.ArrayRange = new SheetRange(1, 2, rows, 2);
        sheet.Add(5, 5).Formula = $"SUM(B2:B{rows})";
        sheet.Add(6, 5).Formula = $"SUM({block})";
        sheet.Add(6, 6).Formula = $"MATCH(100,{block},0)";
        sheet.Add(6, 7).Formula = $"SUMIF({block},\">50\")";
        sheet.Add(6, 8).Formula = $"SUMPRODUCT({block}*1)";
        book.Recalculate();
        await Assert.That(sheet.Find(4, 4)!.Value.Number).IsEqualTo(19900);
        await Assert.That(sheet.Find(4, 6)!.Value.Number).IsEqualTo(1);
        await Assert.That(sheet.Find(4, 7)!.Value.Number).IsEqualTo(19900);
        await Assert.That(sheet.Find(4, 8)!.Value.Number).IsEqualTo(19900);
        await Assert.That(sheet.Find(5, 5)!.Value.Number).IsEqualTo(597);
        await Assert.That(sheet.Find(6, 5)!.Value.Number).IsEqualTo(597);
        await Assert.That(sheet.Find(6, 6)!.Value.Error).IsEqualTo(FormulaError.NotAvailable);
        await Assert.That(sheet.Find(6, 7)!.Value.Number).IsEqualTo(0);
        await Assert.That(sheet.Find(6, 8)!.Value.Number).IsEqualTo(597);
    }

    // Four times the rows, so four times as much if a formula costs the same however many there are, and
    // sixteen times if each reads its range through.
    [Test]
    [NotInParallel]
    [Arguments("SUM(A$1:AROW#)")]
    [Arguments("AVERAGE(A$1:AROW#)-MAX(A$1:AROW#)-COUNTA(B$1:BROW#)")]
    [Arguments("SUBTOTAL(109,A$1:AROW#)")]
    [Arguments("AROW#/SUM(A$1:A$ROWS#)")]
    [Arguments("STDEV(A$1:AROW#)")]
    [Arguments("MEDIAN(A$1:AROW#)")]
    [Arguments("LARGE(A$1:A$ROWS#,ROW#)")]
    [Arguments("RANK(AROW#,A$1:A$ROWS#)")]
    [Arguments("VLOOKUP(\"key\"&ROW#,B$1:C$ROWS#,2,FALSE)")]
    [Arguments("IFERROR(VLOOKUP(ROW#+0.5,A$1:C$ROWS#,3,FALSE),0)")]
    [Arguments("MATCH(AROW#,A$1:A$ROWS#,0)")]
    [Arguments("MATCH(ROW#,A$1:AROW#)")]
    [Arguments("XLOOKUP(BROW#,B$1:B$ROWS#,C$1:C$ROWS#)")]
    [Arguments("SUMIF(B$1:B$ROWS#,BROW#,A$1:A$ROWS#)")]
    [Arguments("SUMIF(C$1:CROW#,CROW#,A$1:AROW#)")]
    [Arguments("SUMIF(A$1:A$ROWS#,\">\"&AROW#)")]
    [Arguments("SUMIFS(A$1:A$ROWS#,C$1:C$ROWS#,CROW#,B$1:B$ROWS#,BROW#)")]
    [Arguments("COUNTIF(B$1:BROW#,BROW#)")]
    [Arguments("COUNTIF(A$1:A$ROWS#,\">\"&AROW#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(A$1:A$ROWS#>AROW#))")]
    [Arguments("SUMPRODUCT(--(B$1:B$ROWS#=BROW#),A$1:A$ROWS#)")]
    [Arguments("SUMPRODUCT(A$1:AROW#,A$1:AROW#)")]
    public async Task AFormulaFilledDown_TakesInProportionToItsRows(string formula)
    {
        Allocated(formula, 100);
        var few = Allocated(formula, 1000);
        var many = Allocated(formula, 4000);
        await Assert.That(many / (double) few).IsLessThan(6);
    }

    static long Allocated(string formula, int rows)
    {
        var book = new FormulaWorkbook(new(2026, 12, 23));
        var sheet = book.AddSheet("Sheet1");
        for (var row = 1; row <= rows; row++)
        {
            sheet.Add(row, 1).Value = FormulaValue.FromNumber(row * 7 % rows);
            sheet.Add(row, 2).Value = FormulaValue.FromText($"key{row * 7 % rows}");
            sheet.Add(row, 3).Value = FormulaValue.FromText($"group{row % 10}");
            sheet.Add(row, 4).Formula = formula.Replace("ROWS#", $"{rows}").Replace("ROW#", $"{row}");
        }

        var before = GC.GetAllocatedBytesForCurrentThread();
        book.Recalculate();
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }
}
