using S = DocumentFormat.OpenXml.Spreadsheet;

static partial class WorkbookEditor
{
    /// <summary>
    /// A table's header row, which Excel keeps in step with the table's own list of columns: a header
    /// cell's text IS its column's name, and a file where the two differ is one Excel repairs. So text
    /// typed into a header renames the column — to <c>Column1</c> and the like when it is cleared, with a
    /// number added where another column has the name already — and the structured references that name
    /// it are renamed with it, as Excel renames them.
    /// </summary>
    static class Tables
    {
        public sealed record Header(S.Table Table, int Index);

        public static Header? HeaderAt(S.Worksheet worksheet, int row, int column)
        {
            if (worksheet.WorksheetPart is not { } part)
            {
                return null;
            }

            foreach (var tablePart in part.TableDefinitionParts)
            {
                if (tablePart.Table is not { } table ||
                    (table.HeaderRowCount?.Value ?? 1) == 0 ||
                    CellReference.ParseRange(table.Reference?.Value) is not { } range ||
                    range.FirstRow != row ||
                    column < range.FirstColumn ||
                    column > range.LastColumn)
                {
                    continue;
                }

                return new(table, column - range.FirstColumn);
            }

            return null;
        }

        public static void Rename(SpreadsheetDocument document, Header header, CellEntry entry, StringTable strings, S.Cell cell)
        {
            var columns = header.Table.TableColumns?.Elements<S.TableColumn>().ToList() ?? [];
            if (header.Index >= columns.Count)
            {
                return;
            }

            var named = columns[header.Index];
            var old = ExcelEscapes.Decode(named.Name?.Value ?? string.Empty);
            var wanted = entry.Kind switch
            {
                CellEntryKind.Clear => $"Column{header.Index + 1}",
                CellEntryKind.Number => FormulaCoercion.NumberText(entry.Number),
                CellEntryKind.Boolean when entry.Number != 0 => "TRUE",
                CellEntryKind.Boolean => "FALSE",
                CellEntryKind.Error => FormulaErrors.Text(entry.Error),
                CellEntryKind.Formula => "=" + entry.Text,
                _ => entry.Text
            };

            var others = columns.Where((_, index) => index != header.Index)
                .Select(_ => ExcelEscapes.Decode(_.Name?.Value ?? string.Empty))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            var name = wanted;
            for (var suffix = 2; others.Contains(name); suffix++)
            {
                name = wanted + suffix.ToString(CultureInfo.InvariantCulture);
            }

            cell.CellFormula = null;
            cell.InlineString = null;
            cell.DataType = S.CellValues.SharedString;
            cell.CellValue = new(strings.Index(name).ToString(CultureInfo.InvariantCulture));
            Tidy(cell);

            if (string.Equals(old, name, StringComparison.Ordinal))
            {
                return;
            }

            named.Name = Encode(name);
            var table = header.Table.DisplayName?.Value ?? header.Table.Name?.Value ?? string.Empty;
            RenameReferences(document, table, old, name);
        }

        // The formulas that name the column by its old name, in cells and in the tables' own columns.
        static void RenameReferences(SpreadsheetDocument document, string table, string old, string name)
        {
            var workbookPart = document.WorkbookPart!;
            foreach (var part in workbookPart.WorksheetParts)
            {
                if (part.Worksheet is not { } worksheet)
                {
                    continue;
                }

                var tables = TablesOf(worksheet);
                foreach (var cell in worksheet.Descendants<S.Cell>())
                {
                    if (cell.CellFormula is {Text: {Length: > 0} text} formula &&
                        Renamed(text, table, old, name, TableAt(tables, RowOf(cell), ColumnOf(cell))) is { } renamed)
                    {
                        formula.Text = renamed;
                    }
                }

                foreach (var tablePart in part.TableDefinitionParts)
                {
                    var owner = tablePart.Table?.DisplayName?.Value ?? tablePart.Table?.Name?.Value;
                    foreach (var element in tablePart.Table?.Descendants<OpenXmlLeafTextElement>() ?? [])
                    {
                        if (element is S.CalculatedColumnFormula or S.TotalsRowFormula &&
                            element.Text is {Length: > 0} text &&
                            Renamed(text, table, old, name, owner) is { } renamed)
                        {
                            element.Text = renamed;
                        }
                    }
                }
            }

            foreach (var defined in workbookPart.Workbook?.DefinedNames?.Elements<S.DefinedName>() ?? [])
            {
                if (Renamed(defined.Text, table, old, name, null) is { } renamed)
                {
                    defined.Text = renamed;
                }
            }
        }

        // A formula with the table's structured references to the old column renamed; null when it has none.
        // A reference without a table's name stands in the table its formula is in (owner): [@Price] in
        // another table is that table's own column.
        static string? Renamed(string formula, string table, string old, string name, string? owner)
        {
            List<FormulaToken> tokens;
            try
            {
                tokens = FormulaLexer.Tokenize(formula);
            }
            catch (FormulaSyntaxException)
            {
                return null;
            }

            var builder = new StringBuilder(formula.Length);
            var copied = 0;
            var changed = false;
            var from = "[" + Escape(old) + "]";
            var to = "[" + Escape(name) + "]";
            foreach (var token in tokens)
            {
                if (token.Kind != FormulaTokenKind.Structured)
                {
                    continue;
                }

                var named = owner;
                if (token.Sheet is {Length: > 0} given)
                {
                    named = given;
                }

                if (!string.Equals(named, table, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var text = token.Text;
                var brackets = (token.Sheet ?? string.Empty).Length;
                string replaced;
                if (text.AsSpan(brackets + 1).TrimStart().StartsWith('@'))
                {
                    // [@Price], the shorthand for this row, which another program may have written but no
                    // Excel reads in a file: written as Excel writes it, [[#This Row],[Cost]], which also
                    // spells a name such as Unit Price as Excel would read it.
                    if (Shorthand(text[brackets..], old, name) is not { } stored)
                    {
                        continue;
                    }

                    replaced = text[..brackets] + stored;
                }
                else
                {
                    replaced = text.Replace(from, to, StringComparison.OrdinalIgnoreCase);
                    // Table1[Price] has its column's name in the outer brackets alone.
                    if (replaced.Length > brackets &&
                        replaced.AsSpan(brackets).Equals(from, StringComparison.OrdinalIgnoreCase))
                    {
                        replaced = replaced[..brackets] + to;
                    }
                }

                if (replaced == text)
                {
                    continue;
                }

                builder.Append(formula, copied, token.Start - copied);
                builder.Append(replaced);
                copied = token.Start + token.Length;
                changed = true;
            }

            if (!changed)
            {
                return null;
            }

            builder.Append(formula, copied, formula.Length - copied);
            return builder.ToString();
        }

        // The brackets of a [@...] reference to the old column, for one row, as the file stores them with the
        // column renamed; null where it names another column, or cannot be read.
        static string? Shorthand(string brackets, string old, string name)
        {
            StructuredSpecifier specifier;
            try
            {
                specifier = StructuredSpecifier.Parse(ExcelEscapes.Decode(brackets));
            }
            catch (FormulaSyntaxException)
            {
                return null;
            }

            if (!string.Equals(specifier.FirstColumn, old, StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(specifier.LastColumn, old, StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            return ExcelEscapes.Encode(FormulaText.ThisRow(Swap(specifier.FirstColumn), Swap(specifier.LastColumn)));

            string? Swap(string? column)
            {
                if (string.Equals(column, old, StringComparison.OrdinalIgnoreCase))
                {
                    return name;
                }

                return column;
            }
        }

        // A column's name as a formula in the file spells it.
        static string Escape(string name) =>
            ExcelEscapes.Encode(FormulaText.StoredName(name));

        // A line break in a column's name is written _x000a_, which an attribute keeps where a raw one
        // would be read back as a space.
        public static string Encode(string name) =>
            ExcelEscapes.Encode(name)
                .Replace("\n", "_x000a_", StringComparison.Ordinal);
    }
}
