// Files that make the SDK or Morph throw while the package's parts are gone through. In the app compiled ahead
// of time that is where the runtime froze or crashed (dotnet/runtime#134743), so what is asked of each is that
// the page answers, and opens the next file. The interpreted app was never at fault: the deploy's test-aot job
// is where these can fail.
public partial class SnapshotTests
{
    const string officeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    // The file with the text of one of its parts changed
    static byte[] WithPart(byte[] file, string part, Func<string, string> change)
    {
        var stream = new MemoryStream();
        stream.Write(file);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            var entry = archive.GetEntry(part)!;
            string text;
            using (var reader = new StreamReader(entry.Open()))
            {
                text = reader.ReadToEnd();
            }

            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(part).Open());
            writer.Write(change(text));
        }

        return stream.ToArray();
    }

    // The file with a relationship to a part it does not hold
    static byte[] Missing(byte[] file, string relationships, string kind) =>
        WithPart(
            file,
            relationships,
            _ => _.Replace(
                "</Relationships>",
                $"""<Relationship Id="rMissing" Type="{officeRelationships}/{kind}" Target="missing.xml"/></Relationships>"""));

    static string Nested(int deep) =>
        string.Concat(Enumerable.Repeat("<a>", deep)) + string.Concat(Enumerable.Repeat("</a>", deep));

    static async Task<string> EmptyEditorAsync(IPage page)
    {
        await page.GotoAsync($"http://localhost:{port}/edit");
        await page.WaitForSelectorAsync(
            ".viewer-open input[type=file]",
            state: WaitForSelectorState.Attached,
            timeout: 120000);
        return ".viewer-open input[type=file]";
    }

    static async Task<string> RefusalAsync(IPage page, byte[] file, string name)
    {
        var input = await EmptyEditorAsync(page);
        await page.SetInputFilesAsync(
            input,
            new FilePayload
            {
                Name = name,
                MimeType = "application/octet-stream",
                Buffer = file
            });
        await page.WaitForSelectorAsync(".error-message", timeout: 60000);
        return (await page.TextContentAsync(".error-message"))!;
    }

    [Test]
    public async Task FileWithoutAPictureItNames_Opens()
    {
        var page = await OpenEditAsync(Missing(TextBoxFixture(), "word/_rels/document.xml.rels", "image"));

        await Assert.That(await LayerTextAsync(page)).Contains("Second paragraph");
    }

    [Test]
    [Arguments("word/document.xml")]
    [Arguments("word/settings.xml")]
    [Arguments("word/fontTable.xml")]
    public async Task FileNestedTooDeep_IsRefused(string part)
    {
        var page = await browser!.NewPageAsync();

        var refusal = await RefusalAsync(page, WithPart(TextBoxFixture(), part, _ => Nested(300)), "deep.docx");

        await Assert.That(refusal).Contains("nests its elements more than 256 deep");
        await LoadIntoAsync(page, TextBoxFixture(), "whole.docx");
        await Assert.That(await LayerTextAsync(page)).Contains("Second paragraph");
    }

    [Test]
    [Arguments(InputFormat.Docx, "word/_rels/document.xml.rels", "theme")]
    [Arguments(InputFormat.Xlsx, "xl/_rels/workbook.xml.rels", "theme")]
    [Arguments(InputFormat.Xlsx, "xl/worksheets/_rels/sheet1.xml.rels", "drawing")]
    [Arguments(InputFormat.Pptx, "ppt/_rels/presentation.xml.rels", "theme")]
    [Arguments(InputFormat.Pptx, "ppt/slides/_rels/slide2.xml.rels", "image")]
    public async Task FileWithoutAPartItNeeds_IsRefused(InputFormat format, string relationships, string kind)
    {
        var page = await browser!.NewPageAsync();
        var file = Missing(Sample.BytesFor(format), relationships, kind);

        var refusal = await RefusalAsync(page, file, "missing" + ConversionService.Find(format).Extension);

        await Assert.That(refusal).StartsWith("Could not open the");
        await LoadIntoAsync(page, TextBoxFixture(), "whole.docx");
        await Assert.That(await LayerTextAsync(page)).Contains("Second paragraph");
    }
}
