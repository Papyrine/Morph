/// <summary>
/// The HTML export's opt-in options are off in every snapshot, so this exports each Word document of
/// the corpus with all of them on: each must export, without throwing and to something.
/// </summary>
public class HtmlOptInCorpusTests
{
    static readonly HtmlExportOptions allOn = new()
    {
        WriteFormControls = true,
        RegenerateTableOfContents = true,
        SectionHeadersAndFooters = true,
        WriteCustomProperties = true,
        PageFields = HtmlPageFields.Cached,
        TrackedChanges = HtmlTrackedChanges.Markup,
        WriteMathMl = true
    };

    [Test]
    public async Task EveryWordDocument_ExportsWithEveryOptionOn()
    {
        var failures = new List<string>();
        foreach (var directory in ScenarioInputs.Directories(ScenarioFormat.Word))
        {
            try
            {
                using var stream = File.OpenRead(ScenarioInputs.InputFile(directory));
                var html = DocumentConverter.ConvertToHtml(stream, allOn);
                if (html.Length == 0)
                {
                    failures.Add($"{ScenarioInputs.ScenarioName(directory)}: empty");
                }
            }
            catch (Exception exception)
            {
                failures.Add($"{ScenarioInputs.ScenarioName(directory)}: {exception.GetType().Name}: {exception.Message}");
            }
        }

        await Assert.That(failures).IsEmpty();
    }

    // A range past the first page goes through all of the cut: the sections and breaks before it,
    // the tables it divides, and the header of a page past a title page.
    [Test]
    public async Task EveryWordDocument_ExportsARangeOfItsPages()
    {
        var options = allOn with
        {
            FontDirectory = (ProjectFiles.ProjectDirectory + ".." + "Fonts").FullPath,
            Pages = new(2, 3)
        };
        var failures = new List<string>();
        foreach (var directory in ScenarioInputs.Directories(ScenarioFormat.Word))
        {
            try
            {
                using var stream = File.OpenRead(ScenarioInputs.InputFile(directory));
                DocumentConverter.ConvertToHtml(stream, options);
            }
            catch (Exception exception)
            {
                failures.Add($"{ScenarioInputs.ScenarioName(directory)}: {exception.GetType().Name}: {exception.Message}");
            }
        }

        await Assert.That(failures).IsEmpty();
    }
}
