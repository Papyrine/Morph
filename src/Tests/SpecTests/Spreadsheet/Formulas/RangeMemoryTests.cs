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
            yield return (first, RandomWorkbookKind.Each);
            yield return (first, RandomWorkbookKind.Together);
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
    [Arguments("PERCENTILE(A$1:A$ROWS#,0.9)-QUARTILE.EXC(A$1:A$ROWS#,1)")]
    [Arguments("PERCENTRANK(A$1:A$ROWS#,AROW#)")]
    [Arguments("FORECAST(AROW#,A$1:A$ROWS#,F$1:F$ROWS#)-SLOPE(A$1:A$ROWS#,F$1:F$ROWS#)*CORREL(F$1:F$ROWS#,A$1:A$ROWS#)")]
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
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*E$1:E$ROWS#*DROW#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*DROW#)")]
    [Arguments("SUMPRODUCT(DROW#/4*(A$1:AROW#>AROW#),E$1:EROW#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*D$1:D$ROWS#*(AROW#-DROW#))")]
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

    // Several amounts that are all others in the next row, or one over a range that runs to it or between two
    // amounts. The rows are looked at sixty-four at a time, a word for each amount, and gone through one by one
    // only where decimals are added up that two amounts say which: here a quarter of them, or an eighth. So are
    // those that are multiplied by a number of the formula's own, each time another, as long as the rows are
    // picked at all: half of them, and a tenth.
    // An amount that comes again, as one of E's 97 does, has not the rows put in order for it alone: they
    // would be kept in 97 orders, five times the memory for four times the rows, and take three times as long.
    // MINIFS and MAXIFS did that too while they went through the cells, which took twelve times as long.
    [Test]
    [NotInParallel]
    [Arguments("MINIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)", 0.05)]
    [Arguments("MAXIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)", 0.05)]
    [Arguments("MINIFS(G$1:G$ROWS#,A$1:A$ROWS#,\">\"&AROW#,E$1:E$ROWS#,\"<=\"&EROW#)", 0.05)]
    [Arguments("MAXIFS(G$1:G$ROWS#,A$1:A$ROWS#,\"<\"&AROW#,E$1:E$ROWS#,\">=\"&EROW#)", 0.05)]
    [Arguments("MAXIFS(A$1:A$ROWS#,A$1:A$ROWS#,\"<\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)", 0.05)]
    [Arguments("COUNTIFS(A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#,F$1:F$ROWS#,\">\"&FROW#)", 0.05)]
    [Arguments("MAXIFS(G$1:G$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#,F$1:F$ROWS#,\">\"&FROW#)", 0.05)]
    [Arguments("COUNTIFS(A$1:AROW#,\">\"&AROW#,D$1:DROW#,\"<\"&DROW#)", 0.05)]
    [Arguments("MINIFS(F$1:FROW#,A$1:AROW#,\">\"&AROW#,D$1:DROW#,\"<\"&DROW#)", 0.05)]
    [Arguments("MAXIFS(F$1:FROW#,A$1:AROW#,\">\"&AROW#)", 0.05)]
    [Arguments("MAXIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#-500,A$1:A$ROWS#,\"<=\"&AROW#)", 0.05)]
    [Arguments("SUMIF(A$1:AROW#,\">\"&AROW#,F$1:FROW#)", 0.15)]
    [Arguments("SUMIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#-2000,A$1:A$ROWS#,\"<=\"&AROW#)", 0.15)]
    [Arguments("SUMIFS(F$1:F$ROWS#,L$1:L$ROWS#,\"<=\"&LROW#,A$1:A$ROWS#,\">=\"&AROW#)", 0.15)]
    [Arguments("SUMPRODUCT((A$1:AROW#>AROW#)*F$1:FROW#)", 0.15)]
    [Arguments("SUMIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#,E$1:E$ROWS#,\"<\"&EROW#)", 0.35)]
    [Arguments("SUMIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#,E$1:E$ROWS#,\">\"&EROW#)", 0.2)]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*F$1:F$ROWS#*DROW#)", 0.6)]
    [Arguments("SUMPRODUCT((A$1:AROW#>AROW#)*F$1:FROW#*GROW#)", 0.35)]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*FROW#)", 0.6)]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#*DROW#)", 0.15)]
    [Arguments("SUMPRODUCT((A$1:AROW#>AROW#)*F$1:GROW#)", 0.35)]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*(D$1:D$ROWS#<DROW#)*F$1:G$ROWS#)", 0.65)]
    public async Task SeveralAmountsInEveryRow_AreNotLookedForThroughEveryRow(string formula, double most)
    {
        const int rows = 4000;
        await Assert.That(Read(formula, rows) / (double) rows / rows).IsLessThan(most);
        Allocated(formula, 100);
        await Assert.That(Allocated(formula, rows) / (double) Allocated(formula, 1000)).IsLessThan(4.5);
    }

    // Over rows enough for each way of finding them to come up, and in F and G with numbers on both sides of
    // nothing. The first row of A that is largest has none over it, and a run of rows none before it, which
    // both come to 0 as in Excel. In J what is to be added up is not all numbers, and in K some is an error.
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
    [Arguments("MAXIFS(J$1:J$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)-MINIFS(J$1:JROW#,A$1:AROW#,\">\"&AROW#)")]
    [Arguments("SUMIFS(J$1:J$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#)-SUMIF(A$1:AROW#,\">\"&AROW#,J$1:JROW#)")]
    [Arguments("AVERAGEIFS(J$1:J$ROWS#,A$1:A$ROWS#,\">\"&AROW#-50,A$1:A$ROWS#,\"<=\"&AROW#)")]
    [Arguments("SUMIFS(K$1:K$ROWS#,A$1:A$ROWS#,\">\"&AROW#-50,A$1:A$ROWS#,\"<=\"&AROW#)")]
    [Arguments("MAXIFS(K$1:KROW#,A$1:AROW#,\">\"&AROW#,J$1:JROW#,\"<=\"&JROW#)")]
    [Arguments("COUNTIFS(A$1:AROW#,\">\"&AROW#,D$1:DROW#,\"<\"&DROW#,J$1:JROW#,\">\"&JROW#)")]
    [Arguments("SUMIFS(F$1:F$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#,G$1:G$ROWS#,\">\"&GROW#)")]
    [Arguments("MINIFS(A$1:A$ROWS#,A$1:A$ROWS#,\">\"&AROW#,D$1:D$ROWS#,\"<\"&DROW#,G$1:G$ROWS#,\">\"&GROW#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*F$1:F$ROWS#*GROW#)")]
    [Arguments("SUMPRODUCT((A$1:AROW#>AROW#)*F$1:FROW#*-GROW#)")]
    [Arguments("SUMPRODUCT(-(A$1:A$ROWS#>AROW#)*GROW#,F$1:F$ROWS#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*GROW#)-SUMPRODUCT((A$1:A$ROWS#<AROW#)*DROW#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#<AROW#)*(D$1:D$ROWS#>DROW#)*G$1:G$ROWS#*FROW#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*-DROW#*E$1:E$ROWS#)-SUMPRODUCT((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#*E$1:E$ROWS#*GROW#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#*GROW#*G$1:G$ROWS#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#/GROW#)-SUMPRODUCT((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#*GROW#%)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#*GROW#*1.1)-SUMPRODUCT((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#*1.1*GROW#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(F$1:F$ROWS#*GROW#)%)")]
    [Arguments("SUMPRODUCT((H$1:H$ROWS#=HROW#)*F$1:F$ROWS#*GROW#*DROW#)")]
    [Arguments("SUMPRODUCT(F$1:F$ROWS#*GROW#)-SUMPRODUCT((H$1:H$ROWS#<>HROW#)*F$1:F$ROWS#*GROW#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*E$1:E$ROWS#*JROW#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*A$1:A$ROWS#*(DROW#*1E+13))")]
    public async Task WhatSeveralAmountsHoldFor_IsWhatReadingTheRowsThroughGives(string formula)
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

    // A range that starts somewhere else in every row, what is left of a column or a long window that slides
    // down it, and a second range in one sum. A window grows with the rows here, as a year's does with the
    // years there are.
    [Test]
    [NotInParallel]
    [Arguments("SUM(FROW#:F$ROWS#)")]
    [Arguments("SUM(FROW#:G$ROWS#)")]
    [Arguments("SUM(OFFSET(F$1,ROW#-1,0,ROWS#-ROW#+1,1))")]
    [Arguments("SUM(INDEX(F:F,ROW#):F$ROWS#)")]
    [Arguments("MAX(FROW#:F$ROWS#)-MIN(FROW#:F$ROWS#)")]
    [Arguments("AVERAGE(FROW#:F$ROWS#)-COUNT(FROW#:F$ROWS#)-COUNTA(BROW#:B$ROWS#)")]
    [Arguments("SUM(FROW#:F$ROWS#)/COUNT(FROW#:F$ROWS#)-AVERAGE(FROW#:F$ROWS#)")]
    [Arguments("SUBTOTAL(109,FROW#:F$ROWS#)")]
    [Arguments("SUMSQ(GROW#:G$ROWS#)")]
    [Arguments("AVERAGE(INDEX(G:G,MAX(1,ROW#-QUARTER#)):GROW#)")]
    [Arguments("SUM(F$1:FROW#,G$1:GROW#)")]
    [Arguments("COUNTIF(BROW#:B$ROWS#,\"<>\")")]
    [Arguments("MEDIAN(FROW#:F$ROWS#)")]
    [Arguments("MEDIAN(INDEX(G:G,MAX(1,ROW#-QUARTER#)):GROW#)")]
    [Arguments("RANK(FROW#,FROW#:F$ROWS#)")]
    [Arguments("IFERROR(LARGE(FROW#:G$ROWS#,3)-SMALL(FROW#:F$ROWS#,2),0)")]
    public async Task ARangeThatStartsInEveryRow_IsNotReadThroughInEachRow(string formula)
    {
        await Assert.That(Read(formula, 8000) / (double) Read(formula, 2000)).IsLessThan(7);
        Allocated(formula, 100);
        await Assert.That(Allocated(formula, 4000) / (double) Allocated(formula, 1000)).IsLessThan(6);
    }

    // The same over rows enough for them to be taken in stretches, of numbers that cancel, text and blanks, and
    // in K with an error that the ranges come to and go past.
    [Test]
    [Arguments("SUM(JROW#:J$ROWS#)")]
    [Arguments("SUM(FROW#:K$ROWS#)")]
    [Arguments("SUMSQ(KROW#:K$ROWS#)")]
    [Arguments("PRODUCT(JROW#:J$ROWS#)")]
    [Arguments("MAX(JROW#:J$ROWS#)-MIN(JROW#:K$ROWS#)")]
    [Arguments("AVERAGE(JROW#:J$ROWS#)-COUNT(JROW#:J$ROWS#)-COUNTA(JROW#:J$ROWS#)-COUNTBLANK(JROW#:J$ROWS#)")]
    [Arguments("SUBTOTAL(9,JROW#:J$ROWS#)-SUBTOTAL(104,JROW#:J$ROWS#)")]
    [Arguments("AVERAGE(INDEX(G:G,MAX(1,ROW#-QUARTER#)):GROW#)")]
    [Arguments("SUM(INDEX(J:J,MAX(1,ROW#-QUARTER#)):JROW#)")]
    [Arguments("SUM(J$1:JROW#,G$1:GROW#,JROW#:J$ROWS#)")]
    [Arguments("SUM(0.1,J$1:JROW#,-0.1)")]
    [Arguments("MEDIAN(FROW#:G$ROWS#)-MEDIAN(INDEX(F:F,MAX(1,ROW#-QUARTER#)):FROW#)")]
    [Arguments("IFERROR(MEDIAN(JROW#:J$ROWS#),-1)-IFERROR(MEDIAN(KROW#:K$ROWS#),-1)")]
    [Arguments("IFERROR(LARGE(JROW#:J$ROWS#,EROW#/2),-1)-IFERROR(SMALL(JROW#:J$ROWS#,EROW#/2),-1)")]
    [Arguments("IFERROR(LARGE(KROW#:K$ROWS#,2),-1)-IFERROR(SMALL(FROW#:F$ROWS#,JROW#),-1)")]
    [Arguments("IFERROR(RANK(JROW#,JROW#:J$ROWS#),-1)-IFERROR(RANK.AVG(JROW#,JROW#:K$ROWS#,1),-1)")]
    [Arguments("IFERROR(PERCENTILE(JROW#:J$ROWS#,0.3),-1)-IFERROR(QUARTILE.EXC(FROW#:F$ROWS#,3),-1)")]
    [Arguments("IFERROR(PERCENTRANK(JROW#:J$ROWS#,JROW#),-1)-IFERROR(PERCENTRANK.EXC(FROW#:G$ROWS#,GROW#,5),-1)")]
    [Arguments("IFERROR(TRIMMEAN(FROW#:F$ROWS#,0.2),-1)-IFERROR(TRIMMEAN(J$1:JROW#,0.4),-1)")]
    public async Task ARangeThatStartsInEveryRow_ComesToWhatReadingItThroughDoes(string formula) =>
        await Assert.That(Described(formula, 600, true)).IsEqualTo(Described(formula, 600, false));

    // A formula that looks for what is in its own row, which stands in a tenth or a third of the rows, or for all
    // but it; and one that does so from its own row on.
    [Test]
    [NotInParallel]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(H$1:H$ROWS#=HROW#)*F$1:F$ROWS#)")]
    [Arguments("SUMPRODUCT(--(C$1:CROW#=CROW#),F$1:FROW#)")]
    [Arguments("SUMPRODUCT(F$1:F$ROWS#,G$1:G$ROWS#)")]
    [Arguments("SUMPRODUCT(F$1:FROW#,G$1:GROW#)")]
    [Arguments("SUMPRODUCT((B$1:B$ROWS#<>BROW#)*F$1:F$ROWS#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(B$1:B$ROWS#<>BROW#)*F$1:F$ROWS#)")]
    [Arguments("SUMIF(B$1:B$ROWS#,\"<>\"&BROW#,F$1:F$ROWS#)")]
    [Arguments("COUNTIFS(C$1:C$ROWS#,CROW#,B$1:B$ROWS#,\"<>\"&BROW#)")]
    [Arguments("SUMIFS(F$1:F$ROWS#,C$1:C$ROWS#,CROW#,B$1:B$ROWS#,\"<>\"&BROW#)")]
    [Arguments("MAXIFS(F$1:F$ROWS#,C$1:C$ROWS#,CROW#,A$1:A$ROWS#,\"<>\"&AROW#)")]
    [Arguments("COUNTIFS(C$1:CROW#,CROW#,B$1:BROW#,\"<>\"&BROW#)")]
    [Arguments("SUMIFS(FROW#:F$ROWS#,CROW#:C$ROWS#,CROW#)")]
    [Arguments("COUNTIFS(CROW#:C$ROWS#,CROW#,HROW#:H$ROWS#,HROW#)")]
    [Arguments("COUNTIFS(CROW#:C$ROWS#,CROW#,AROW#:A$ROWS#,\">\"&AROW#)")]
    [Arguments("COUNTIF(B$1:D$ROWS#,BROW#)")]
    [Arguments("COUNTIF(A$1:E$ROWS#,\">\"&AROW#)-COUNTIF(B$1:C$ROWS#,\"<>\"&BROW#)")]
    [Arguments("SUMIF(AROW#:A$ROWS#,\">\"&AROW#,EROW#:E$ROWS#)")]
    [Arguments("COUNTIF(M$1:M$ROWS#,\"*\"&MROW#&\"*\")")]
    [Arguments("COUNTIF(M$1:MROW#,MROW#&\"*\")")]
    [Arguments("SUMIF(M$1:M$ROWS#,\"?\"&MROW#,F$1:F$ROWS#)-COUNTIFS(C$1:C$ROWS#,CROW#,M$1:M$ROWS#,\"*\"&MROW#)")]
    [Arguments("IFERROR(VLOOKUP(\"x*\"&MROW#,M$1:M$ROWS#,1,FALSE),0)")]
    [Arguments("MATCH(MROW#&\"*\",M$1:M$ROWS#,0)-XLOOKUP(\"*\"&MROW#,M$1:M$ROWS#,F$1:F$ROWS#,0,2,-1)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(D$1:G$1=INDEX(D$1:G$1,1+MOD(ROW#,4)))*D$1:G$ROWS#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*(D$1:G$1=INDEX(D$1:G$1,1+MOD(ROW#,4))),D$1:G$ROWS#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*D$1:G$ROWS#)")]
    [Arguments("SUMPRODUCT((C$1:CROW#=CROW#)*D$1:G$1*D$1:GROW#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(D$2:G$2<=INDEX(D$2:G$2,1+MOD(ROW#,4)))*D$1:G$ROWS#)")]
    public async Task AValueInEveryRow_IsNotLookedForThroughEveryRow(string formula)
    {
        await Assert.That(Read(formula, 8000) / (double) Read(formula, 2000)).IsLessThan(10);
        Allocated(formula, 100);
        await Assert.That(Allocated(formula, 4000) / (double) Allocated(formula, 1000)).IsLessThan(6);
    }

    [Test]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#)")]
    [Arguments("SUMPRODUCT((J$1:JROW#=JROW#)*G$1:GROW#)")]
    [Arguments("SUMPRODUCT((J$1:J$ROWS#<>JROW#)*G$1:G$ROWS#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(B$1:B$ROWS#<>BROW#)*(A$1:A$ROWS#<>DROW#)*J$1:J$ROWS#)")]
    [Arguments("SUMIF(J$1:J$ROWS#,\"<>\"&JROW#,F$1:F$ROWS#)")]
    [Arguments("SUMIF(B$1:B$ROWS#,\"<>\"&BROW#,J$1:J$ROWS#)")]
    [Arguments("SUMIFS(K$1:K$ROWS#,C$1:C$ROWS#,CROW#,B$1:B$ROWS#,\"<>\"&BROW#)")]
    [Arguments("MINIFS(J$1:J$ROWS#,H$1:H$ROWS#,HROW#,A$1:A$ROWS#,\"<>\"&AROW#)")]
    [Arguments("AVERAGEIFS(J$1:JROW#,H$1:HROW#,HROW#,A$1:AROW#,\"<>\"&AROW#)")]
    [Arguments("SUMIFS(JROW#:J$ROWS#,HROW#:H$ROWS#,HROW#)")]
    [Arguments("MAXIFS(KROW#:K$ROWS#,HROW#:H$ROWS#,HROW#)")]
    [Arguments("SUMIFS(FROW#:F$ROWS#,HROW#:H$ROWS#,HROW#,JROW#:J$ROWS#,\"<>\"&JROW#)")]
    [Arguments("COUNTIFS(HROW#:H$ROWS#,HROW#,JROW#:J$ROWS#,\">\"&JROW#)")]
    [Arguments("COUNTIF(H$1:L$ROWS#,JROW#)-COUNTIF(F$1:GROW#,GROW#)")]
    [Arguments("COUNTIF(H$1:K$ROWS#,\"<>\"&JROW#)-COUNTIF(J$1:N$ROWS#,\"<=\"&JROW#)-COUNTIF(J$1:T$ROWS#,JROW#&\"\")")]
    [Arguments("SUMIFS(JROW#:J$ROWS#,AROW#:A$ROWS#,\"<\"&AROW#)")]
    [Arguments("COUNTIF(B$1:B$ROWS#,\"*\"&BROW#&\"*\")-COUNTIF(B$1:BROW#,BROW#&\"*\")")]
    [Arguments("SUMIF(B$1:B$ROWS#,\"K?\"&AROW#&\"*\",G$1:G$ROWS#)")]
    [Arguments("COUNTIF(J$1:J$ROWS#,\"*\"&JROW#&\"*\")-COUNTIF(J$1:J$ROWS#,\"k*\")-COUNTIF(J$1:J$ROWS#,\"*k3*\")")]
    [Arguments("MATCH(\"*\"&AROW#&\"*\",B$1:B$ROWS#,0)-IFERROR(MATCH(\"ey\"&AROW#&\"*\",B$1:B$ROWS#,0),0)")]
    [Arguments("XLOOKUP(\"*y\"&EROW#&\"*\",B$1:B$ROWS#,G$1:G$ROWS#,0,2)-XLOOKUP(\"*y\"&EROW#&\"*\",B$1:B$ROWS#,G$1:G$ROWS#,0,2,-1)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(D$1:G$1=INDEX(D$1:G$1,1+MOD(ROW#,4)))*D$1:G$ROWS#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*(D$1:G$1=INDEX(D$1:G$1,1+MOD(ROW#,4))),D$1:G$ROWS#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(D$2:G$2<=INDEX(D$2:G$2,1+MOD(ROW#,4)))*D$1:G$ROWS#*FROW#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(D$1:G$1=\"none\")*D$1:G$ROWS#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*(I$1:L$1=I$1)*I$1:L$ROWS#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>=AROW#)*(D$1:G$ROWS#>5)*(D$2:G$2>EROW#))")]
    [Arguments("SUMPRODUCT((C$1:CROW#=CROW#)*D$1:GROW#)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#<AROW#)*D$1:E$ROWS#)")]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#=CROW#)*D$1:G$ROWS#)-IFERROR(SUMPRODUCT((C$1:C$500=CROW#)*D$1:G$ROWS#),0)")]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*1/COUNTIF(J$1:J4ROW#,J$1:J$ROWS#&\"\"))")]
    public async Task AValueInEveryRow_ComesToWhatReadingTheRowsThroughDoes(string formula) =>
        await Assert.That(Described(formula, 600, true)).IsEqualTo(Described(formula, 600, false));

    // How many different values there are down to its own row, which asks for each of them as often as it stands
    // there. It is gone through all the same: what is added up are thirds and sevenths.
    [Test]
    [NotInParallel]
    [Arguments("SUMPRODUCT(1/COUNTIF(C$1:CROW#,C$1:CROW#))")]
    [Arguments("SUMPRODUCT((H$1:HROW#<>\"\")/COUNTIF(H$1:HROW#,H$1:HROW#&\"\"))")]
    public async Task AValueThatIsCountedMoreThanOnce_IsLookedForOnce(string formula)
    {
        Allocated(formula, 100);
        const int rows = 1000;
        await Assert.That(Allocated(formula, rows) / (rows * rows / 2)).IsLessThan(250);
        await Assert.That(Described(formula, 200, true)).IsEqualTo(Described(formula, 200, false));
    }

    // An array formula that picks its rows by what is in its own, which had an array made for every step of it.
    [Test]
    [NotInParallel]
    [Arguments("SUM(IF(C$1:C$ROWS#=CROW#,F$1:F$ROWS#))")]
    [Arguments("MAX(IF(C$1:C$ROWS#=CROW#,F$1:F$ROWS#,0))")]
    [Arguments("AVERAGE(IF((C$1:C$ROWS#=CROW#)*(H$1:H$ROWS#=HROW#),F$1:F$ROWS#))")]
    [Arguments("MIN(IF(C$1:C$ROWS#=CROW#,IF(H$1:H$ROWS#=HROW#,F$1:F$ROWS#)))")]
    [Arguments("SUM(IF(C$1:C$ROWS#=CROW#,1,0))")]
    [Arguments("MEDIAN(IF(C$1:C$ROWS#=CROW#,F$1:F$ROWS#))")]
    [Arguments("LARGE(IF(C$1:C$ROWS#=CROW#,F$1:F$ROWS#),2)")]
    [Arguments("SUM((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#)")]
    [Arguments("SUM(IF((A$1:A$ROWS#>=AROW#)*(A$1:A$ROWS#<AROW#+30),E$1:E$ROWS#))")]
    [Arguments("AVERAGE(IF(A$1:A$ROWS#>=AROW#,F$1:F$ROWS#,0))-COUNT(IF(A$1:A$ROWS#>=AROW#,F$1:F$ROWS#))")]
    [Arguments("TEXTJOIN(\",\",TRUE,IF(B$1:B$ROWS#=BROW#,C$1:C$ROWS#,\"\"))")]
    [Arguments("MAX((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#)")]
    [Arguments("MATCH(1,(C$1:C$ROWS#=CROW#)*(B$1:B$ROWS#=BROW#),0)")]
    [Arguments("INDEX(F$1:F$ROWS#,MATCH(BROW#&CROW#,B$1:B$ROWS#&C$1:C$ROWS#,0))")]
    [Arguments("XLOOKUP(1,(C$1:C$ROWS#=CROW#)*(H$1:H$ROWS#=HROW#),F$1:F$ROWS#)")]
    [Arguments("XLOOKUP(BROW#&CROW#,B$1:B$ROWS#&C$1:C$ROWS#,F$1:F$ROWS#,0,0,-1)")]
    public async Task AnArrayFormulaThatPicksRows_MakesNoArrayInEveryRow(string formula)
    {
        Allocated(formula, 100, true);
        await Assert.That(Allocated(formula, 4000, true) / (double) Allocated(formula, 1000, true)).IsLessThan(6);
        await Assert.That(Read(formula, 4000, true) / (double) Read(formula, 1000, true)).IsLessThan(8);
    }

    [Test]
    [Arguments("SUM(IF(H$1:H$ROWS#=HROW#,J$1:J$ROWS#))")]
    [Arguments("SUM(IF(B$1:B$ROWS#<>BROW#,J$1:J$ROWS#))")]
    [Arguments("SUM(IF(J$1:J$ROWS#=JROW#,J$1:J$ROWS#,0))")]

    // Ranges that come again and again, each counted in as far as it goes and no less.
    [Arguments("SUM(IF(E$1:INDEX(E:E,150+90*MOD(ROW#,4))<>\"\",1/COUNTIF(E$1:INDEX(E:E,150+90*MOD(ROW#,4)),E$1:INDEX(E:E,150+90*MOD(ROW#,4)))))")]
    [Arguments("MIN(IF(A$1:A$ROWS#>AROW#,J$1:J$ROWS#))-MAX(IF(H$1:H$ROWS#=HROW#,J$1:J$ROWS#,0))")]
    [Arguments("SUM(IF((A$1:A$ROWS#>=AROW#)*(A$1:A$ROWS#<AROW#+30),J$1:J$ROWS#))")]
    [Arguments("SUM(IF(A$1:A$ROWS#>AROW#,J$1:J$ROWS#,0))-AVERAGE(IF(A$1:A$ROWS#>=AROW#,F$1:F$ROWS#,0))")]
    [Arguments("SUM(IF(L$1:L$ROWS#<=LROW#,O$1:O$ROWS#))")]
    [Arguments("AVERAGE(IF(L$1:L$ROWS#>LROW#,O$1:O$ROWS#,0))-AVERAGE(IF(L$1:L$ROWS#>=LROW#,O$1:O$ROWS#))")]
    [Arguments("IFERROR(SUM(IF(A$1:A$ROWS#<AROW#,K$1:K$ROWS#)),-1)-COUNT(IF(A$1:A$ROWS#<AROW#,K$1:K$ROWS#))")]
    [Arguments("TEXTJOIN(\",\",TRUE,IF(H$1:H$ROWS#=HROW#,J$1:J$ROWS#,\"\"))")]
    [Arguments("IFERROR(TEXTJOIN(\"-\",TRUE,IF(A$1:A$ROWS#>AROW#+580,K$1:K$ROWS#,\"\"),1),\"none\")")]
    [Arguments("COUNT(IF(H$1:H$ROWS#=HROW#,K$1:K$ROWS#))")]
    [Arguments("AVERAGE(IF(H$1:HROW#=HROW#,IF(J$1:JROW#>0,G$1:GROW#)))")]
    [Arguments("MEDIAN(IF(H$1:H$ROWS#=HROW#,J$1:J$ROWS#))-STDEV(IF(H$1:H$ROWS#=HROW#,J$1:J$ROWS#))")]
    [Arguments("SMALL(IF(C$1:C$ROWS#=CROW#,J$1:J$ROWS#),3)")]
    [Arguments("SUM((H$1:H$ROWS#=HROW#)*(J$1:J$ROWS#=JROW#)*G$1:G$ROWS#)")]
    [Arguments("MIN((H$1:H$ROWS#=HROW#)*G$1:G$ROWS#)-MAX((A$1:A$ROWS#>AROW#)*G$1:G$ROWS#)")]
    [Arguments("MATCH(1,(H$1:H$ROWS#=HROW#)*(J$1:J$ROWS#=JROW#),0)")]
    [Arguments("INDEX(G$1:G$ROWS#,MATCH(HROW#&JROW#,H$1:H$ROWS#&J$1:J$ROWS#,0))")]
    [Arguments("XLOOKUP(1,(H$1:H$ROWS#=HROW#)*(J$1:J$ROWS#=JROW#),G$1:G$ROWS#,0,0,-1)")]

    // Of numbers that come again the first counts for them all, and where some are past every limit there is one more
    // place than there are rows to pick from, which is #N/A.
    [Arguments("SUM(IF(FREQUENCY(E$1:EROW#,E$1:EROW#)>0,F$1:FROW#))")]
    [Arguments("SUM(IF(FREQUENCY(E$1:E$ROWS#,E$1:EROW#)>0,F$1:FROW#))")]
    [Arguments("SUM(IF(FREQUENCY(MATCH(E$1:EROW#,E$1:EROW#,0),MATCH(E$1:EROW#,E$1:EROW#,0))>0,F$1:FROW#))")]
    public async Task AnArrayFormulaThatPicksRows_ComesToWhatMakingTheArraysDoes(string formula) =>
        await Assert.That(Described(formula, 600, true, true)).IsEqualTo(Described(formula, 600, false, true));

    // A lookup of what need not be there: an approximate one along texts in order, one that takes the next
    // smaller or larger, and one for a blank cell or a logical.
    [Test]
    [NotInParallel]
    [Arguments("MATCH(MROW#&\"x\",M$1:M$ROWS#)")]
    [Arguments("VLOOKUP(MROW#,M$1:M$ROWS#,1)")]
    [Arguments("XLOOKUP(MROW#&\"x\",M$1:M$ROWS#,F$1:F$ROWS#,0,-1)")]
    [Arguments("XLOOKUP(BROW#&\"x\",B$1:BROW#,F$1:FROW#,0,1)")]
    [Arguments("XLOOKUP(FROW#+0.001,F$1:F$ROWS#,G$1:G$ROWS#,0,1)")]
    [Arguments("XLOOKUP(LROW#-1,L$1:LROW#,G$1:GROW#,0,-1,-1)")]
    [Arguments("XLOOKUP(NROW#,B$1:B$ROWS#,G$1:G$ROWS#,0)")]
    [Arguments("XLOOKUP(TRUE,B$1:B$ROWS#,G$1:G$ROWS#,0,1)")]
    [Arguments("IFERROR(MATCH(TRUE,B$1:B$ROWS#),0)")]
    public async Task ALookupOfWhatIsNotThere_GoesThroughNoRowsInEachRow(string formula)
    {
        await Assert.That(Read(formula, 4000) / (double) Read(formula, 1000)).IsLessThan(6);
        Allocated(formula, 100);
        await Assert.That(Allocated(formula, 4000) / (double) Allocated(formula, 1000)).IsLessThan(6);
    }

    [Test]
    [Arguments("MATCH(MROW#&\"x\",M$1:M$ROWS#)")]
    [Arguments("IFERROR(MATCH(JROW#,J$1:J$ROWS#),0)")]
    [Arguments("IFERROR(MATCH(BROW#,B$1:BROW#),0)-IFERROR(MATCH(BROW#,B$1:BROW#,-1),0)")]
    [Arguments("IFERROR(MATCH(JROW#&\"\",J$1:JROW#,-1),0)")]
    [Arguments("XLOOKUP(JROW#,J$1:J$ROWS#,F$1:F$ROWS#,0,-1)-XLOOKUP(JROW#,J$1:J$ROWS#,F$1:F$ROWS#,0,1,-1)")]
    [Arguments("XLOOKUP(GROW#,J$1:J$ROWS#,F$1:F$ROWS#,0,-1)-XLOOKUP(GROW#,J$1:J$ROWS#,F$1:F$ROWS#,0,1,-1)")]
    [Arguments("XLOOKUP(CROW#&\"5\",C$1:CROW#,F$1:FROW#,0,-1)-XLOOKUP(CROW#&\"5\",C$1:CROW#,F$1:FROW#,0,1,-1)")]
    [Arguments("XLOOKUP(\"k2\",J$1:J$ROWS#,F$1:F$ROWS#,0,-1)-XLOOKUP(\"k2\",J$1:J$ROWS#,F$1:F$ROWS#,0,1,-1)")]
    [Arguments("XLOOKUP(NROW#,J$1:J$ROWS#,F$1:F$ROWS#,0)-XLOOKUP(NROW#,J$1:J$ROWS#,F$1:F$ROWS#,0,0,-1)")]
    [Arguments("IFERROR(MATCH(TRUE,J$1:J$ROWS#,0),0)-IFERROR(MATCH(TRUE,J$1:J$ROWS#),0)-IFERROR(MATCH(FALSE,J$1:JROW#,-1),0)")]
    public async Task ALookupOfWhatIsNotThere_ComesToWhatGoingDownTheColumnDoes(string formula) =>
        await Assert.That(Described(formula, 600, true)).IsEqualTo(Described(formula, 600, false));

    // What a function or an operator makes of a column is worked out once and then looked through as cells are.
    [Test]
    [NotInParallel]
    [Arguments("SUMPRODUCT((MONTH(D$1:D$ROWS#)=MONTH(DROW#))*F$1:F$ROWS#)", false)]
    [Arguments("SUMPRODUCT((YEAR(D$1:D$ROWS#)*100+MONTH(D$1:D$ROWS#)=190001)*(C$1:C$ROWS#=CROW#))", false)]
    [Arguments("SUMPRODUCT((LEFT(B$1:B$ROWS#,4)=LEFT(BROW#,4))*F$1:F$ROWS#)", false)]
    [Arguments("SUMPRODUCT((MONTH(D$1:DROW#)=MONTH(DROW#))*F$1:FROW#)", false)]
    [Arguments("SUMPRODUCT(--(ROUND(F$1:F$ROWS#,0)>FROW#))", false)]
    [Arguments("SUMPRODUCT((C$1:C$ROWS#&H$1:H$ROWS#=CROW#&HROW#)*F$1:F$ROWS#)", false)]
    [Arguments("SUMPRODUCT(--ISNUMBER(MATCH(C$1:C$ROWS#,H$1:H$ROWS#,0)))", false)]
    [Arguments("SUMPRODUCT((MOD(ROW(F$1:F$ROWS#),7)=MOD(ROW#,7))*F$1:F$ROWS#)", false)]
    [Arguments("SUM((MONTH(D$1:D$ROWS#)=MONTH(DROW#))*F$1:F$ROWS#)", true)]
    [Arguments("MAX(IF(TRIM(B$1:B$ROWS#)=BROW#,F$1:F$ROWS#))", true)]
    [Arguments("MATCH(BROW#,TRIM(B$1:B$ROWS#),0)", true)]
    [Arguments("MATCH(1,(LEFT(B$1:B$ROWS#,5)=LEFT(BROW#,5))*(C$1:C$ROWS#=CROW#),0)", true)]
    [Arguments("IFERROR(INDEX(F$1:F$ROWS#,SMALL(IF(C$1:C$ROWS#=C$1,ROW(F$1:F$ROWS#)),ROW#)),0)", true)]
    [Arguments("IFERROR(INDEX(UNIQUE(C$1:C$ROWS#),ROW#),0)", true)]
    [Arguments("INDEX(FREQUENCY(D$1:D$ROWS#,E$1:E$ROWS#),ROW#)", true)]
    [Arguments("LOOKUP(2,1/((B$1:B$ROWS#=BROW#)*(C$1:C$ROWS#=CROW#)),F$1:F$ROWS#)", false)]
    [Arguments("SUM(COUNTIFS(C$1:C$ROWS#,{\"group1\",\"group2\"},B$1:B$ROWS#,BROW#))", false)]
    [Arguments("XMATCH(BROW#,B$1:B$ROWS#)", false)]
    public async Task AFunctionOfARange_IsNotWorkedOutInEveryRow(string formula, bool arrays)
    {
        await Assert.That(Read(formula, 4000, arrays) / (double) Read(formula, 1000, arrays)).IsLessThan(6);
        Allocated(formula, 100, arrays);
        await Assert.That(Allocated(formula, 4000, arrays) / (double) Allocated(formula, 1000, arrays)).IsLessThan(6);
        await Assert.That(Described(formula, 300, true, arrays)).IsEqualTo(Described(formula, 300, false, arrays));
    }

    // How far numbers lie apart and which is there most often, over ranges that grow, shrink and slide; what is asked
    // of several columns at once; the cells that a text is the same as, or is in; a table of cents beside amounts that
    // change; and how many different values there are: nothing is gone through again in every row.
    [Test]
    [NotInParallel]
    [Arguments("STDEV(FROW#:F$ROWS#)-VAR.P(INDEX(G:G,MAX(1,ROW#-QUARTER#)):GROW#)", false)]
    [Arguments("IFERROR(MODE(E$1:EROW#),0)-IFERROR(MODE(F$1:FROW#),0)", false)]
    [Arguments("MODE(E$1:E$ROWS#)-IFERROR(MODE(EROW#:E$ROWS#),0)-IFERROR(MODE(FROW#:F$ROWS#),0)", false)]
    [Arguments("IFERROR(MODE(INDEX(E:E,MAX(1,ROW#-QUARTER#)):EROW#),0)", false)]
    [Arguments("SUMIF(A$1:B$ROWS#,AROW#,F$1:G$ROWS#)", false)]
    [Arguments("SUMIF(A$1:B$ROWS#,\"<>\"&BROW#,F$1:G$ROWS#)", false)]
    [Arguments("COUNTIFS(A$1:BROW#,BROW#,F$1:GROW#,\">0\")", false)]
    [Arguments("SUMPRODUCT((A$1:B$ROWS#=AROW#)*(F$1:G$ROWS#>GROW#))", false)]
    [Arguments("SUMPRODUCT((A$1:A$ROWS#>AROW#)*F$1:G$ROWS#)", false)]
    [Arguments("SUMPRODUCT(--EXACT(B$1:B$ROWS#,BROW#),F$1:F$ROWS#)", false)]
    [Arguments("SUMPRODUCT(ISNUMBER(SEARCH(MROW#,M$1:M$ROWS#))*(C$1:C$ROWS#=CROW#)*F$1:F$ROWS#)", false)]
    [Arguments("SUM(IF(ISNUMBER(FIND(MROW#,M$1:M$ROWS#)),F$1:F$ROWS#))", true)]
    [Arguments("SUM(IF(EXACT(M$1:M$ROWS#,MROW#),F$1:F$ROWS#,0))", true)]
    [Arguments("MATCH(TRUE,EXACT(M$1:M$ROWS#,MROW#),0)", true)]
    [Arguments("ROWS(UNIQUE(C$1:CROW#))-ROWS(UNIQUE(HROW#:H$ROWS#))", false)]
    public async Task WhatIsAskedOfARangeInEveryRow_IsNotReadThroughInEachRow(string formula, bool arrays)
    {
        await Assert.That(Read(formula, 8000, arrays) / (double) Read(formula, 2000, arrays)).IsLessThan(9);
        Allocated(formula, 100, arrays);
        await Assert.That(Allocated(formula, 4000, arrays) / (double) Allocated(formula, 1000, arrays)).IsLessThan(6);
        await Assert.That(Described(formula, 300, true, arrays)).IsEqualTo(Described(formula, 300, false, arrays));
    }

    // What functions make of every row together with the formula's own is another array in each formula. It is of plain
    // numbers, in arrays used again and again, where a value for each took a hundred bytes and more; and a pair of
    // values is counted once, where it was looked for in every row for each of them.
    [Test]
    [NotInParallel]
    [Arguments("SUMPRODUCT(--(ABS(A$1:A$ROWS#-AROW#)<5))", false)]
    [Arguments("SUMPRODUCT(ROUND(F$1:F$ROWS#*GROW#,1)*MOD(A$1:A$ROWS#-DROW#,7))", false)]
    [Arguments("SUMPRODUCT(--(SQRT(ABS(F$1:F$ROWS#-GROW#))<3),F$1:F$ROWS#)", false)]
    [Arguments("SUMPRODUCT(--NOT(ISNUMBER(SEARCH(MROW#,M$1:M$ROWS#))))", false)]
    [Arguments("SUMPRODUCT((A$1:B$ROWS#=BROW#)*F$1:F$ROWS#)", false)]
    [Arguments("MIN(ABS(F$1:F$ROWS#-GROW#))", true)]
    [Arguments("MATCH(MIN(ABS(F$1:F$ROWS#-GROW#)),ABS(F$1:F$ROWS#-GROW#),0)", true)]
    [Arguments("MEDIAN(IF(ABS(A$1:A$ROWS#-AROW#)<50,F$1:F$ROWS#))", true)]
    [Arguments("SUM(IF(A$1:A$ROWS#<>AROW#,F$1:F$ROWS#/(A$1:A$ROWS#-AROW#)))", true)]
    [Arguments("LARGE((C$1:C$ROWS#=CROW#)*F$1:F$ROWS#,3)-STDEV(F$1:F$ROWS#-GROW#)", true)]
    [Arguments("SUM(IF(H$1:HROW#<>\"\",1/COUNTIF(H$1:HROW#,H$1:HROW#)))", true)]
    [Arguments("SUMPRODUCT(1/COUNTIF(CROW#:C$ROWS#,CROW#:C$ROWS#))", false)]
    [Arguments("SUMPRODUCT((C$1:CROW#=CROW#)/COUNTIFS(C$1:CROW#,C$1:CROW#,H$1:HROW#,H$1:HROW#))", false)]
    [Arguments("SUM(--(FREQUENCY(E$1:EROW#,E$1:EROW#)>0))", false)]
    [Arguments("SUM(IF(FREQUENCY(E$1:EROW#,E$1:EROW#)>0,1))", false)]
    [Arguments("SUMPRODUCT(--(FREQUENCY(MATCH(C$1:CROW#,C$1:CROW#,0),ROW(C$1:CROW#)-ROW(C$1)+1)>0))", false)]
    [Arguments("SUM(IF(FREQUENCY(IF(LEN(C$1:CROW#)>0,MATCH(C$1:CROW#,C$1:CROW#,0),\"\"),IF(LEN(C$1:CROW#)>0,MATCH(C$1:CROW#,C$1:CROW#,0),\"\"))>0,1))", true)]
    [Arguments("SUM(IF(FREQUENCY(MATCH(C$1:CROW#,C$1:CROW#,0),ROW(C$1:CROW#)-ROW(C$1)+1)>0,F$1:FROW#))", true)]
    public async Task WhatIsMadeOfARangeInEveryRow_IsMadeInPlainNumbers(string formula, bool arrays)
    {
        const int rows = 1500;
        Allocated(formula, 100, arrays);
        await Assert.That(Allocated(formula, rows, arrays) / (double) (rows * rows)).IsLessThan(45);
        await Assert.That(Described(formula, 200, true, arrays)).IsEqualTo(Described(formula, 200, false, arrays));
    }

    // A column is held against one value once, and not again in every formula that asks the same.
    [Test]
    [NotInParallel]
    [Arguments("SUMPRODUCT((M$1:MROW#<>\"\")/COUNTIF(M$1:MROW#,M$1:MROW#&\"\"))")]
    public async Task AComparisonWithOneValue_IsMadeOnce(string formula)
    {
        const int rows = 2000;

        await Assert.That(Read(formula, rows) / (double) rows / rows).IsLessThan(1.75);
    }

    // What SEARCH looks for is made into a pattern once for a formula, and not again for each cell it looks in, a few
    // that it looks for by turns as well.
    [Test]
    [NotInParallel]
    [Arguments("SUMPRODUCT(--ISNUMBER(SEARCH(BROW#,B$1:B$ROWS#)))")]
    [Arguments("SUMPRODUCT(--ISNUMBER(SEARCH({\"y1\",\"y2\"},B$1:B$ROWS#)))")]
    public async Task APattern_IsMadeOnceForTheCellsItIsLookedForIn(string formula)
    {
        const int rows = 300;
        Allocated(formula, 100);

        await Assert.That(Allocated(formula, rows) / (rows * rows)).IsLessThan(1000);
    }

    // A column that counts itself is in a circle, and its cells are read one by one as they are worked out: those
    // there are, and not the million that a whole column has.
    [Test]
    [Arguments("COUNTIF(I:I,\"<>\"&AROW#)")]
    [Arguments("COUNTIFS(I:I,\"<>\"&AROW#,B:B,\"\")")]
    [Arguments("SUMPRODUCT((I:I<AROW#)/COUNTIF(I:I,I:I&\"\"))")]
    public async Task AWholeColumnThatReadsItself_IsReadAsFarAsThereAreCells(string formula)
    {
        const int rows = 40;

        await Assert.That(Read(formula, rows)).IsBetween(rows * rows, rows * rows * rows * 2);
    }

    static string Described(string formula, int rows, bool remembers, bool arrays = false)
    {
        var book = FilledDown(formula, rows, remembers, arrays);
        book.Sheets[0].HiddenRows.UnionWith(Enumerable.Range(1, rows).Where(_ => _ % 7 == 3));
        book.Recalculate();
        return RandomWorkbook.Describe(book.Sheets[0]);
    }

    static long Read(string formula, int rows, bool arrays = false)
    {
        var book = FilledDown(formula, rows, arrays: arrays);
        book.Recalculate();
        return book.Sheets.Sum(_ => _.RowsRead);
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
            if (OddsAndEnds(row) is { } odd)
            {
                sheet.Add(row, 10).Value = odd;
                sheet.Add(row, 11).Value = row == rows / 8 ? FormulaValue.FromError(FormulaError.DivideByZero) : odd;
            }

            sheet.Add(row, 12).Value = FormulaValue.FromNumber(row * 2);
            sheet.Add(row, 13).Value = FormulaValue.FromText($"name{row:D5}");

            // Three that all but cancel, which SUM makes 0 of only where the last of them is the last it adds.
            sheet.Add(row, 15).Value = FormulaValue.FromNumber(row % 3 == 0 ? -0.3 : row % 3 / 10d);
            var cell = sheet.Add(row, 9);
            cell.Formula = formula
                .Replace("QUARTER#", $"{rows / 4}")
                .Replace("ROWS#", $"{rows}")
                .Replace("ROW#", $"{row}");
            if (arrays)
            {
                cell.ArrayRange = new SheetRange(row, 9, row, 9);
            }
        }

        return book;
    }

    static FormulaValue? OddsAndEnds(int row) =>
        (row * 31 % 101) switch
        {
            < 10 => null,
            < 15 => FormulaValue.FromText(""),
            < 20 => FormulaValue.FromText("k3"),
            < 25 => FormulaValue.FromBoolean(row % 2 == 0),
            < 40 => FormulaValue.FromNumber(-0d),
            < 45 => FormulaValue.FromNumber(1e15 + 0.125),
            < 50 => FormulaValue.FromNumber(-1e15),
            < 60 => FormulaValue.FromNumber(0.1 + 0.2),
            < 70 => FormulaValue.FromNumber(-0.3),
            _ => FormulaValue.FromNumber(row * 6151 % 9973 / 100d)
        };
}
