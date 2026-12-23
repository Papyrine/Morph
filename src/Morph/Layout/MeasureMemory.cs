/// <summary>
/// What was measured of a document, kept from one parse of it to the next. An editor parses and lays
/// the whole document out again after every edit, and nearly all of a layout's time is breaking
/// paragraphs into lines: of a paragraph the edit did not touch, the lines are the same. The parse makes
/// every paragraph afresh, though, and the measurer knows a paragraph by which object it is.
///
/// So this holds one measurer for as long as the document is open, and before each layout pairs the
/// paragraphs of the parse before with those of this one: from the front for as long as they are alike,
/// and from the back likewise, which leaves out what was edited and whatever lies between two edits. The
/// measurer hands what it measured of each on to its pair (<see cref="CanonicalParagraphMeasurer.Carry"/>)
/// and forgets the rest. A paragraph is alike when everything it is measured from is the same
/// (<see cref="MeasuredAlike"/>); one that is not, or cannot be told, is measured again, which costs
/// time and nothing else. The pipeline is unchanged: file, parse, layout.
///
/// Only the body's paragraphs, those in its tables included. A header's, a footer's and a note's are
/// measured again, being few.
///
/// A table's geometry, its columns' widths and its rows' heights at a width, is kept the same way: the
/// tables of the two parses are paired as the paragraphs are, and each that is alike throughout
/// (<see cref="MeasuredAlike.Tables"/>) has the geometry of its pair. Measuring a table's rows is most
/// of what is left of a layout once its paragraphs' lines are kept.
/// </summary>
sealed class MeasureMemory(string? fontDirectory, Func<string, string?>? fontFallback, double fontWidthScale)
{
    // Never disposed: a face's metrics hold nothing to release, and a layout that was left part way
    // (Pacer) may still be reading them when the document it was of is closed.
    readonly FontResolver<FontMetrics> resolver = LayoutFonts.CreateResolver(fontDirectory, fontFallback);
    CanonicalParagraphMeasurer? measurer;
    CompatibilitySettings? compatibility;
    List<ParagraphElement> paragraphs = [];
    List<TableElement> tables = [];

    /// <summary>How many paragraphs the last layout was of, and how many of them were paired with one before.</summary>
    public (int Paragraphs, int Kept) Last { get; private set; }

    /// <summary>How many tables the last layout was of, and how many of them were paired with one before.</summary>
    public (int Tables, int Kept) LastTables { get; private set; }

    /// <summary>The measurer to lay <paramref name="document"/> out with, knowing what it can of it already.</summary>
    public CanonicalParagraphMeasurer For(ParsedDocument document)
    {
        var now = new List<ParagraphElement>();
        var nowTables = new List<TableElement>();
        Collect(document.Elements, now, nowTables);
        if (measurer == null ||
            compatibility?.Same(document.Compatibility) != true)
        {
            // Other settings measure otherwise, so nothing measured under the old ones stands.
            measurer = LayoutFonts.Measurer(resolver, fontWidthScale, document.Compatibility);
            measurer.TableGeometries = [];
            compatibility = document.Compatibility;
            Last = (now.Count, 0);
            LastTables = (nowTables.Count, 0);
        }
        else
        {
            var kept = Pair(paragraphs, now, MeasuredAlike.Paragraphs);
            measurer.Carry(kept);
            Last = (now.Count, kept.Count);
            var keptTables = Pair(tables, nowTables, MeasuredAlike.Tables);
            measurer.TableGeometries = Carry(measurer.TableGeometries!, keptTables);
            LastTables = (nowTables.Count, keptTables.Count);
        }

        paragraphs = now;
        tables = nowTables;
        return measurer;
    }

    // Every geometry of a table paired with one of this parse, as its pair's; the rest forgotten.
    static Dictionary<(TableElement Table, float Width), (float[] ColWidths, float[] RowHeights)> Carry(
        Dictionary<(TableElement Table, float Width), (float[] ColWidths, float[] RowHeights)> before,
        Dictionary<TableElement, TableElement> kept)
    {
        var carried = new Dictionary<(TableElement Table, float Width), (float[] ColWidths, float[] RowHeights)>();
        foreach (var ((table, width), geometry) in before)
        {
            if (kept.TryGetValue(table, out var now))
            {
                carried[(now, width)] = geometry;
            }
        }

        return carried;
    }

    // The paragraphs and the tables, a table's own included, in the order they come.
    static void Collect(IReadOnlyList<DocumentElement> elements, List<ParagraphElement> into, List<TableElement> tables)
    {
        foreach (var element in elements)
        {
            switch (element)
            {
                case ParagraphElement paragraph:
                    into.Add(paragraph);
                    break;
                case TableElement table:
                    tables.Add(table);
                    foreach (var row in table.Rows)
                    {
                        foreach (var cell in row.Cells)
                        {
                            Collect(cell.Content, into, tables);
                        }
                    }

                    break;
            }
        }
    }

    static Dictionary<T, T> Pair<T>(List<T> before, List<T> now, Func<T, T, bool> alike)
        where T : class
    {
        var kept = new Dictionary<T, T>(ReferenceEqualityComparer.Instance);
        var front = 0;
        while (front < before.Count &&
               front < now.Count &&
               alike(before[front], now[front]))
        {
            kept[before[front]] = now[front];
            front++;
        }

        var back = 0;
        while (back < before.Count - front &&
               back < now.Count - front &&
               alike(before[^(back + 1)], now[^(back + 1)]))
        {
            kept[before[^(back + 1)]] = now[^(back + 1)];
            back++;
        }

        return kept;
    }
}
