using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// A workbook written as its parts' XML, for what the editor does not make itself — rules, names, data
/// tables — so a test says the file it edits and reads back the file it gets.
/// </summary>
static class WrittenWorkbook
{
    public const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    public const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public const string Excel2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    public const string ExcelMain = "http://schemas.microsoft.com/office/excel/2006/main";

    /// <summary>
    /// The workbook: each sheet by its name and what its <c>worksheet</c> element holds, and the names it
    /// defines.
    /// </summary>
    public static byte[] Create((string Name, string Xml)[] sheets, params (string Name, string Formula)[] names)
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new(new S.Sheets());
            uint id = 1;
            foreach (var (name, xml) in sheets)
            {
                var part = workbook.AddNewPart<WorksheetPart>();
                part.Worksheet = new($"<worksheet xmlns=\"{Main}\" xmlns:r=\"{Relationships}\" xmlns:x14=\"{Excel2010}\" xmlns:xm=\"{ExcelMain}\">{xml}</worksheet>");
                workbook.Workbook.Sheets!.AppendChild(new S.Sheet
                {
                    Id = workbook.GetIdOfPart(part),
                    SheetId = id++,
                    Name = name
                });
            }

            if (names.Length > 0)
            {
                workbook.Workbook.AppendChild(new S.DefinedNames(names.Select(_ => new S.DefinedName(_.Formula)
                {
                    Name = _.Name
                })));
            }
        }

        return stream.ToArray();
    }

    /// <summary>
    /// A sheet's cells: numbers in as many rows and columns, and the formulas given over them, or the markup
    /// where what is given is that.
    /// </summary>
    public static string Cells(int rows, int columns, params (string Cell, string Formula)[] formulas)
    {
        var own = formulas.ToDictionary(_ => _.Cell, _ => _.Formula);
        var builder = new StringBuilder("<sheetData>");
        for (var row = 1; row <= rows; row++)
        {
            builder.Append($"<row r=\"{row}\">");
            for (var column = 1; column <= columns; column++)
            {
                var name = CellReference.Format(column, row);
                if (own.TryGetValue(name, out var formula))
                {
                    builder.Append(Cell(name, formula));
                    continue;
                }

                builder.Append($"<c r=\"{name}\"><v>{row * 10 + column - 1}</v></c>");
            }

            builder.Append("</row>");
        }

        return builder.Append("</sheetData>").ToString();
    }

    static string Cell(string name, string content)
    {
        if (content.StartsWith("<is>"))
        {
            return $"<c r=\"{name}\" t=\"inlineStr\">{content}</c>";
        }

        if (content.StartsWith('<'))
        {
            return $"<c r=\"{name}\">{content}</c>";
        }

        return $"<c r=\"{name}\"><f>{Escape(content)}</f></c>";
    }

    /// <summary>Puts a table on a sheet: its element's attributes, and what it holds.</summary>
    public static byte[] AddTable(byte[] xlsx, int sheet, string attributes, string xml)
    {
        using var stream = new MemoryStream();
        stream.Write(xlsx);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var worksheet = Sheet(document, sheet);
            var part = worksheet.WorksheetPart!.AddNewPart<TableDefinitionPart>();
            part.Table = new($"<table xmlns=\"{Main}\" {attributes}>{xml}</table>");
            worksheet.AppendChild(new S.TableParts(new S.TablePart
            {
                Id = worksheet.WorksheetPart!.GetIdOfPart(part)
            })
            {
                Count = 1
            });
        }

        return stream.ToArray();
    }

    public static string Escape(string text) =>
        text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

    /// <summary>Reads something off the package.</summary>
    public static T Look<T>(byte[] xlsx, Func<SpreadsheetDocument, T> look)
    {
        using var stream = new MemoryStream(xlsx);
        using var document = SpreadsheetDocument.Open(stream, false);
        return look(document);
    }

    public static S.Worksheet Sheet(SpreadsheetDocument document, int index)
    {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<S.Sheet>().ElementAt(index);
        return ((WorksheetPart) workbook.GetPartById(sheet.Id!.Value!)).Worksheet!;
    }

    /// <summary>The formulas of a sheet as the file has them, by cell: <c>H1=SUM(A1:A3)</c>, one to a line.</summary>
    public static string Formulas(byte[] xlsx, int sheet) =>
        Look(xlsx, _ => string.Join(
            '\n',
            Sheet(_, sheet).Descendants<S.CellFormula>()
                .Where(formula => formula.Text.Length > 0)
                .Select(formula => $"{((S.Cell) formula.Parent!).CellReference!.Value}={formula.Text}")));

    public static string Names(byte[] xlsx) =>
        Look(xlsx, _ => string.Join(
            '\n',
            _.WorkbookPart!.Workbook!.DefinedNames!.Elements<S.DefinedName>().Select(name => $"{name.Name!.Value}={name.Text}")));
}
