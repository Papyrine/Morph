/// <summary>
/// What a workbook remembers of the ranges its formulas read (<see cref="RangeMemory"/>) while it is worked
/// out: that it gives the values reading them through gives, and that a formula filled down twice the rows
/// takes twice as much and not four times.
/// </summary>
public class RangeMemoryTests
{
    const int together = 50;

    // Workbooks made at random, with formulas that read what others have only just worked out, over ranges
    // of every way of moving; in some they read themselves, and in some they all look for more or less than
    // what is in their own row.
    [Test]
    [MethodDataSource(nameof(Seeds))]
    public async Task ARangeRemembered_ComesToWhatReadingItThroughDoes(int first, RandomWorkbookKind kind)
    {
        for (var seed = first; seed < first + together; seed++)
        {
            await Assert.That(Values(seed, kind, true)).IsEqualTo(Values(seed, kind, false)).Because($"of seed {seed}");
        }
    }

    public static IEnumerable<(int First, RandomWorkbookKind Kind)> Seeds()
    {
        for (var first = 0; first < 500; first += together)
        {
            yield return (first, RandomWorkbookKind.Straight);
            yield return (first, RandomWorkbookKind.Circular);
            yield return (first, RandomWorkbookKind.Ordered);
        }
    }

    static string Values(int seed, RandomWorkbookKind kind, bool remembers)
    {
        var book = new FormulaWorkbook(new(2026, 12, 23))
        {
            Remembers = remembers
        };
        RandomWorkbook.Fill(book, seed, kind);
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

    static long Allocated(string formula, int rows, bool arrays = false)
    {
        var book = FilledDown(formula, rows, arrays: arrays);
        var before = GC.GetAllocatedBytesForCurrentThread();
        book.Recalculate();
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    // A formula that looks for more or less than what is in its own row. Going through the range again in each
    // takes no more memory, only sixteen times as long, so it is the rows gone through that are counted.
    //
    // The numbers are whole in A, D and E, and in F and G are cents, which have to be added down the sheet.
    [Test]
    [NotInParallel]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*1)")]
    [Arguments("SUMPRODUCT(--(AROW#<A$1:A$ROWS#))+1")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*F$1:F$ROWS#)")]
    [Arguments("SUMPRODUCT((F$1:F$ROWS#<=FROW#)*G$1:G$ROWS#)")]
    [Arguments("SUMPRODUCT(--(A$1:A$ROWS#>AROW#),D$1:D$ROWS#,F$1:F$ROWS#)")]
    [Arguments("SUMPRODUCT((B$1:B$ROWS#<BROW#)*1)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(A$1:A$ROWS#>AROW#))+1")]
    [Arguments("SUMPRODUCT((H$1:H$ROWS#=HROW#)*(A$1:A$ROWS#>AROW#)*F$1:F$ROWS#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*(D$1:D$ROWS#<DROW#)*E$1:E$ROWS#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>=AROW#)*(A$1:A$ROWS#<AROW#+50)*E$1:E$ROWS#)")]
    [Arguments("SUMPRODUCT((E$1:E$ROWS#>EROW#)/COUNTIF(E$1:E$ROWS#,E$1:E$ROWS#))+1")]
    [Arguments("SUMIF(A$1:A$ROWS#,\">\"&AROW#,F$1:F$ROWS#)")]
    [Arguments("SUMIF(F$1:F$ROWS#,\">\"&FROW#)")]
    [Arguments("AVERAGEIF(A$1:A$ROWS#,\"<\"&AROW#,F$1:F$ROWS#)")]
    [Arguments("COUNTIF(B$1:B$ROWS#,\">\"&BROW#)")]
    [Arguments("COUNTIFS(C$1:C$ROWS#,CROW#,A$1:A$ROWS#,\">\"&AROW#)+1")]
    [Arguments("COUNTIFS(A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)")]
    [Arguments("SUMIFS(F$1:F$ROWS#,H$1:H$ROWS#,HROW#,A$1:A$ROWS#,\">\"&AROW#)")]
    [Arguments("SUMIFS(E$1:E$ROWS#,A$1:A$ROWS#,\">\"&AROW#,A$1:A$ROWS#,\"<\"&AROW#+50)")]
    [Arguments("MINIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#)")]
    [Arguments("MAXIFS(F$1:F$ROWS#,A$1:A$ROWS#,\"<=\"&AROW#)")]
    [Arguments("SUMPRODUCT((A$1:AROW#>AROW#)*1)")]
    [Arguments("SUMPRODUCT((C$1:CROW#=CROW#)*(A$1:AROW#>AROW#)*E$1:EROW#)")]
    [Arguments("SUMIF(A$1:AROW#,\">\"&AROW#,E$1:EROW#)")]
    [Arguments("COUNTIFS(C$1:CROW#,CROW#,A$1:AROW#,\">\"&AROW#)")]
    public async Task AnAmountInEveryRow_IsNotLookedForThroughEveryRow(string formula)
    {
        var few = Read(formula, 1000);
        var many = Read(formula, 4000);
        await Assert.That(many / (double) few).IsLessThan(8);
        Allocated(formula, 100);
        await Assert.That(Allocated(formula, 4000) / (double) Allocated(formula, 1000)).IsLessThan(6);
    }

    // Two amounts that are both others in the next row. The decimals to be added up, and the largest and the
    // least, are looked for through every row still, but once in plain numbers and not once for each range.
    // An amount that comes again, as one of E's 97 does, has not the rows put in order for it alone: they
    // would be kept in 97 orders, five times the memory for four times the rows, and take three times as long.
    // MINIFS and MAXIFS did that too while they went through the cells, which took twelve times as long.
    [Test]
    [NotInParallel]
    [Arguments("MINIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)")]
    [Arguments("MAXIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)")]
    [Arguments("MINIFS(G$1:G$ROWS#,A$1:A$ROWS#,\">\"&AROW#,E$1:E$ROWS#,\"<=\"&EROW#)")]
    [Arguments("MAXIFS(G$1:G$ROWS#,A$1:A$ROWS#,\"<\"&AROW#,E$1:E$ROWS#,\">=\"&EROW#)")]
    [Arguments("SUMIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#,E$1:E$ROWS#,\"<\"&EROW#)")]
    public async Task TwoAmountsInEveryRow_AreLookedForOnceThroughTheRows(string formula)
    {
        const int rows = 4000;
        await Assert.That(Read(formula, rows) / (double) rows / rows).IsLessThan(1.2);
        Allocated(formula, 100);
        await Assert.That(Allocated(formula, rows) / (double) Allocated(formula, 1000)).IsLessThan(4.4);
    }

    // Over rows enough for each way of finding them to come up, and in F and G with numbers on both sides of
    // nothing. The first row of A that is largest has none over it, and a run of rows none before it, which
    // both come to 0 as in Excel.
    [Test]
    [Arguments("MINIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)")]
    [Arguments("MAXIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)")]
    [Arguments("MINIFS(G$1:G$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<=\"&DROW#)")]
    [Arguments("MAXIFS(G$1:G$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<=\"&DROW#)")]
    [Arguments("MINIFS(G$1:G$ROWS#,A$1:A$ROWS#,\">=\"&AROW#,A$1:A$ROWS#,\"<\"&AROW#+50)")]
    [Arguments("MINIFS(G$1:G$ROWS#,A$1:A$ROWS#,\">\"&AROW#,E$1:E$ROWS#,\"<\"&EROW#)")]
    [Arguments("MAXIFS(G$1:G$ROWS#,H$1:H$ROWS#,HROW#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)")]
    [Arguments("MINIFS(G$1:GROW#,A$1:AROW#,\">\"&AROW#)")]
    [Arguments("MAXIFS(G$1:GROW#,A$1:AROW#,\">\"&AROW#)")]
    [Arguments("MAXIFS(B$1:B$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)")]
    public async Task TheLargestAndTheLeastOfTwoAmounts_AreThoseOfReadingTheRowsThrough(string formula)
    {
        const int rows = 600;
        var remembered = FilledDown(formula, rows);
        remembered.Recalculate();
        var gone = FilledDown(formula, rows, remembers: false);
        gone.Recalculate();
        await Assert.That(RandomWorkbook.Describe(remembered.Sheets[0])).IsEqualTo(RandomWorkbook.Describe(gone.Sheets[0]));
    }

    // Excel writes a formula that could come to an array as an array formula of the one cell it fills. Nothing
    // is written over for one, so nothing is forgotten, and no formula looks for what it reads among them all.
    [Test]
    [NotInParallel]
    [Arguments("SUM(FROW#:GROW#)")]
    [Arguments("SUM(F$1:FROW#)")]
    [Arguments("SUMIF(B$1:B$ROWS#,BROW#,F$1:F$ROWS#)")]
    public async Task AnArrayFormulaOfOneCell_ForgetsNothing(string formula)
    {
        await Assert.That(Read(formula, 4000, true) / (double) Read(formula, 1000, true)).IsLessThan(6);
        Allocated(formula, 100);
        await Assert.That(Allocated(formula, 4000, true) / (double) Allocated(formula, 1000, true)).IsLessThan(6);
    }

    static long Read(string formula, int rows, bool arrays = false)
    {
        var book = FilledDown(formula, rows, arrays: arrays);
        book.Recalculate();
        return book.Sheets[0].RowsRead;
    }

    static FormulaWorkbook FilledDown(string formula, int rows, bool remembers = true, bool arrays = false)
    {
        var book = new FormulaWorkbook(new(2026, 12, 23))
        {
            Remembers = remembers
        };
        var sheet = book.AddSheet("Sheet1");
        for (var row = 1; row <= rows; row++)
        {
            sheet.Add(row, 1).Value = FormulaValue.FromNumber(row * 7 % rows);
            sheet.Add(row, 2).Value = FormulaValue.FromText($"key{row * 7 % rows}");
            sheet.Add(row, 3).Value = FormulaValue.FromText($"group{row % 10}");
            sheet.Add(row, 4).Value = FormulaValue.FromNumber(row * 13 % 1009);
            sheet.Add(row, 5).Value = FormulaValue.FromNumber(row * 11 % 97);
            sheet.Add(row, 6).Value = FormulaValue.FromNumber(row * 7919 % 99_991 / 100d);
            sheet.Add(row, 7).Value = FormulaValue.FromNumber((row * 6151 % 99_989 - 40_000) / 100d);
            sheet.Add(row, 8).Value = FormulaValue.FromText($"part{row % 3}");
            var cell = sheet.Add(row, 9);
            cell.Formula = formula.Replace("ROWS#", $"{rows}").Replace("ROW#", $"{row}");
            if (arrays)
            {
                cell.ArrayRange = new SheetRange(row, 9, row, 9);
            }
        }

        return book;
    }
}
