// Morph has its own Run and Paragraph in scope here, so the OOXML ones are qualified.
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// With <see cref="HtmlExportOptions.Pages"/> the HTML export writes what the layout puts on those
/// pages: the pages <see cref="DocumentConverter.GetPageTexts(Stream, ImageExportOptions)"/> divides
/// the text into, and the PDF and image exports draw.
/// </summary>
public class HtmlPageRangeTests
{
    static readonly string fontsDirectory = (ProjectFiles.ProjectDirectory + ".." + "Fonts").FullPath;

    static string Html(Stream docx, PageRange pages)
    {
        docx.Position = 0;
        return DocumentConverter.ConvertToHtml(docx, new()
        {
            FontDirectory = fontsDirectory,
            Pages = pages
        });
    }

    static IReadOnlyList<string> PageTexts(Stream docx)
    {
        docx.Position = 0;
        return DocumentConverter.GetPageTexts(docx, new()
        {
            FontDirectory = fontsDirectory
        });
    }

    static int Count(string html, string text) =>
        html.Split(text).Length - 1;

    [Test]
    public async Task OnlyThePagesOfTheRangeAreWritten()
    {
        using var docx = PageTextTests.BuildDocument(
            PageTextTests.Paragraph("On page one"),
            PageTextTests.PageBreak(),
            PageTextTests.Paragraph("On page two"),
            PageTextTests.PageBreak(),
            PageTextTests.Paragraph("On page three"));

        var first = Html(docx, PageRange.Single(1));
        await Assert.That(first).Contains("On page one");
        await Assert.That(first).DoesNotContain("On page two");
        await Assert.That(first).DoesNotContain("On page three");

        var second = Html(docx, PageRange.Single(2));
        await Assert.That(second).DoesNotContain("On page one");
        await Assert.That(second).Contains("On page two");
        await Assert.That(second).DoesNotContain("On page three");

        var rest = Html(docx, new(2, 99));
        await Assert.That(rest).DoesNotContain("On page one");
        await Assert.That(rest).Contains("On page two");
        await Assert.That(rest).Contains("On page three");
    }

    // Nothing is told where to break, so the pages are the layout's: each paragraph is written for
    // the page GetPageTexts puts it on, and for no other.
    [Test]
    public async Task ParagraphsAreWrittenForThePageTheLayoutPutsThemOn()
    {
        var paragraphs = Enumerable.Range(0, 150).Select(_ => $"Paragraph {_:000}").ToList();
        using var docx = PageTextTests.BuildDocument(paragraphs.Select(PageTextTests.Paragraph).ToArray());
        var pages = PageTexts(docx);
        await Assert.That(pages.Count).IsGreaterThan(2);

        var html = Html(docx, PageRange.Single(2));

        for (var page = 0; page < pages.Count; page++)
        {
            foreach (var paragraph in pages[page].Split('\n'))
            {
                await Assert.That(html.Contains(paragraph)).IsEqualTo(page == 1);
            }
        }
    }

    // A table over several pages is cut between its rows, as the layout divides it; its header row
    // repeats at the top of the cut, as Word repeats it at the top of the page.
    [Test]
    public async Task ATableIsCutBetweenTheRowsOfThePages()
    {
        var rows = Enumerable.Range(0, 150).Select(_ => $"Row {_:000}").ToList();
        using var docx = PageTextTests.BuildDocument(Table("Column title", rows));
        var pages = PageTexts(docx);
        await Assert.That(pages.Count).IsGreaterThan(2);

        var html = Html(docx, PageRange.Single(2));

        await Assert.That(html).Contains("Column title");
        foreach (var row in rows)
        {
            var onPageTwo = pages[1].Contains(row);
            await Assert.That(html.Contains(row)).IsEqualTo(onPageTwo);
        }

        await Assert.That(Count(html, "<tr")).IsEqualTo(rows.Count(_ => pages[1].Contains(_)) + 1);
    }

    // A cell merged down from a row on an earlier page still has its place in the cut table's first
    // row, or every cell after it would shift a column left. Word moves a merge to the next page
    // whole, but Excel prints a merge a page break parts on both pages.
    [Test]
    public async Task ACellMergedFromAnEarlierPageKeepsItsPlace()
    {
        var rows = Enumerable.Range(1, 150).Select(_ => $"Row {_:000}").ToList();
        using var xlsx = MergedWorkbook(rows);

        var whole = ExcelConverter.ConvertToHtml(xlsx, new()
        {
            FontDirectory = fontsDirectory
        });
        xlsx.Position = 0;
        var html = ExcelConverter.ConvertToHtml(xlsx, new()
        {
            FontDirectory = fontsDirectory,
            Pages = PageRange.Single(2)
        });

        await Assert.That(html).DoesNotContain("Row 001");
        await Assert.That(html).DoesNotContain("Row 150");
        await Assert.That(Count(html, "<tr")).IsLessThan(Count(whole, "<tr"));

        // One cell for each row, and the merged cell once more, in the cut's first row.
        await Assert.That(Count(html, "<td")).IsEqualTo(Count(html, "<tr") + 1);
        await Assert.That(html).Contains("rowspan=");
    }

    // A range that starts in a later section is laid out at that section's page, from the section's
    // first page or from a later one.
    [Test]
    public async Task ARangeInALaterSectionHasThatSectionsPage()
    {
        using var docx = PageTextTests.BuildDocument(
            SectionEnd(PageTextTests.Paragraph("Wide section"), widthTwips: 12240, marginTwips: 1440),
            PageTextTests.Paragraph("Narrow section"),
            PageTextTests.PageBreak(),
            PageTextTests.Paragraph("Narrow section again"),
            Section(widthTwips: 10000, marginTwips: 720));

        var first = Html(docx, PageRange.Single(1));
        var second = Html(docx, PageRange.Single(2));
        var third = Html(docx, PageRange.Single(3));

        // 12240 - 2 × 1440 twips is 468pt; 10000 - 2 × 720 is 428pt.
        await Assert.That(first).Contains("max-width: 468pt");
        await Assert.That(first).DoesNotContain("Narrow section");
        await Assert.That(second).Contains("max-width: 428pt");
        await Assert.That(second).DoesNotContain("Wide section");
        await Assert.That(second).DoesNotContain("Narrow section again");
        await Assert.That(third).Contains("max-width: 428pt");
        await Assert.That(third).Contains("Narrow section again");
    }

    // Under "Different first page" a range shows the first-page header only when it starts on the
    // first page; past it, the page it starts on shows the default one.
    [Test]
    public async Task AFirstPageHeaderIsShownOnlyFromTheFirstPage()
    {
        var document = new ParsedDocument
        {
            PageSettings = new()
            {
                DifferentFirstPage = true
            },
            Header = Band("Running header"),
            FirstPageHeader = Band("Cover header"),
            Elements =
            [
                Para(TextRun("Title page text")),
                new PageBreakElement(),
                Para(TextRun("Inside text"))
            ]
        };

        string Export(PageRange pages) =>
            HtmlExporter.Export(document, new()
            {
                FontDirectory = fontsDirectory,
                Pages = pages
            });

        var cover = Export(PageRange.Single(1));
        await Assert.That(cover).Contains("Cover header");
        await Assert.That(cover).DoesNotContain("Running header");
        await Assert.That(cover).Contains("Title page text");
        await Assert.That(cover).DoesNotContain("Inside text");

        var inside = Export(PageRange.Single(2));
        await Assert.That(inside).Contains("Running header");
        await Assert.That(inside).DoesNotContain("Cover header");
        await Assert.That(inside).DoesNotContain("Title page text");
        await Assert.That(inside).Contains("Inside text");
    }

    [Test]
    public async Task ARangePastTheLastPageWritesNoBody()
    {
        using var docx = PageTextTests.BuildDocument(PageTextTests.Paragraph("The only page"));

        var html = Html(docx, PageRange.Single(5));

        await Assert.That(html).DoesNotContain("The only page");
    }

    static HeaderFooterContent Band(string text) =>
        new()
        {
            Elements = [Para(TextRun(text))]
        };

    static W.Table Table(string heading, IEnumerable<string> rows)
    {
        var table = new W.Table(
            new W.TableProperties(
                new W.TableWidth
                {
                    Type = W.TableWidthUnitValues.Auto
                }),
            new W.TableGrid(new W.GridColumn()));
        table.Append(
            new W.TableRow(
                new W.TableRowProperties(new W.TableHeader()),
                new W.TableCell(PageTextTests.Paragraph(heading))));
        foreach (var row in rows)
        {
            table.Append(new W.TableRow(new W.TableCell(PageTextTests.Paragraph(row))));
        }

        return table;
    }

    // A sheet of two columns, A merged down every row and B holding the rows' text.
    static MemoryStream MergedWorkbook(IReadOnlyList<string> rows)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            var data = new S.SheetData();
            for (var index = 0; index < rows.Count; index++)
            {
                var number = index + 1;
                var row = new S.Row
                {
                    RowIndex = (uint) number
                };
                if (index == 0)
                {
                    row.Append(Cell("A1", "Merged"));
                }

                row.Append(Cell($"B{number}", rows[index]));
                data.Append(row);
            }

            worksheetPart.Worksheet = new(
                data,
                new S.MergeCells(
                    new S.MergeCell
                    {
                        Reference = $"A1:A{rows.Count}"
                    }));
            workbookPart.Workbook =
            [
                with(new S.Sheets(
                    new S.Sheet
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = 1,
                        Name = "Sheet1"
                    }))
            ];
        }

        stream.Position = 0;
        return stream;
    }

    static S.Cell Cell(string reference, string text) =>
        new()
        {
            CellReference = reference,
            DataType = S.CellValues.InlineString,
            InlineString = [with(new S.Text(text))]
        };

    static W.SectionProperties Section(int widthTwips, int marginTwips) =>
        new(
            new W.PageSize
            {
                Width = (uint) widthTwips,
                Height = 15840
            },
            new W.PageMargin
            {
                Top = 1440,
                Bottom = 1440,
                Left = (uint) marginTwips,
                Right = (uint) marginTwips
            });

    // The paragraph that ends a section, carrying the section's settings.
    static W.Paragraph SectionEnd(W.Paragraph paragraph, int widthTwips, int marginTwips)
    {
        paragraph.PrependChild(new W.ParagraphProperties(Section(widthTwips, marginTwips)));
        return paragraph;
    }
}
