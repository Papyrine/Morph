/// <summary>
/// Runs of the same formatting are merged before they are written, so the formatting compared has
/// to be everything the exporters write. A run that differs from its neighbour only in a comment or
/// a text effect was merged with it, moving the comment's highlight or spreading the effect.
/// </summary>
public class RunMergeTests
{
    static Run With(string text, Func<RunProperties, RunProperties> change)
    {
        var run = TextRun(text);
        return new()
        {
            Text = text,
            Properties = change(run.Properties)
        };
    }

    static RunProperties Differ(RunProperties properties, string difference) =>
        difference switch
        {
            "comment" => properties with
            {
                CommentId = "1"
            },
            "emboss" => properties with
            {
                Emboss = true
            },
            "imprint" => properties with
            {
                Imprint = true
            },
            "shadow" => properties with
            {
                Shadow = new()
                {
                    ColorHex = "808080",
                    DistancePoints = 2,
                    DirectionDegrees = 45,
                    BlurPoints = 1,
                    AlphaPercent = 60
                }
            },
            "outline" => properties with
            {
                Outline = new()
                {
                    ColorHex = "FF0000",
                    WidthPoints = 1
                }
            },
            _ => throw new ArgumentException(difference)
        };

    [Test]
    [Arguments("comment")]
    [Arguments("emboss")]
    [Arguments("imprint")]
    [Arguments("shadow")]
    [Arguments("outline")]
    public async Task RunsThatDifferInIt_AreNotMerged(string difference)
    {
        var runs = DocumentExportHelpers.CoalesceRuns([TextRun("plain "), With("marked", _ => Differ(_, difference)), TextRun(" plain")]);

        await Assert.That(runs.Select(_ => _.Text)).IsEquivalentTo(["plain ", "marked", " plain"]);
    }

    [Test]
    public async Task ACommentHighlight_CoversOnlyTheCommentedText()
    {
        var document = new ParsedDocument
        {
            PageSettings = new(),
            Elements = [Para(TextRun("before "), With("commented", _ => Differ(_, "comment")), TextRun(" after"))],
            Comments =
            [
                new()
                {
                    Id = "1",
                    Author = "Ann",
                    Initials = "A",
                    Text = "Check this",
                    Number = 1
                }
            ]
        };

        var html = HtmlExporter.Export(document, new()
        {
            EmitDocument = false,
            ShowComments = true
        });

        await Assert.That(html).Contains("before <mark");
        await Assert.That(html).Contains(">commented</mark>");
    }
}
