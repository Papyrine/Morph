// Morph has its own Run, Paragraph and Comment in scope here, so the OOXML ones are qualified.
using W = DocumentFormat.OpenXml.Wordprocessing;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

/// <summary>
/// A comment in the HTML says who wrote it and when (as data and as a byline, the way Word's comments
/// pane heads it), and its replies stand in its thread beneath it rather than as comments of their own.
/// </summary>
public class HtmlCommentExportTests
{
    static readonly DateTimeOffset written = new(2024, 3, 5, 14, 30, 0, TimeSpan.Zero);

    static string Html(IReadOnlyList<Comment> comments) =>
        HtmlExporter.Export(
            new ParsedDocument
            {
                PageSettings = new(),
                Elements =
                [
                    Para(
                        TextRun("before "),
                        new Run
                        {
                            Text = "commented",
                            Properties = new()
                            {
                                CommentId = "1"
                            }
                        },
                        TextRun(" after"))
                ],
                Comments = comments
            },
            new()
            {
                EmitDocument = false,
                ShowComments = true
            });

    [Test]
    public async Task AComment_SaysWhoWroteItAndWhen()
    {
        var html = Html(
        [
            new()
            {
                Id = "1",
                Number = 1,
                Author = "Ann Brown",
                Initials = "AB",
                Date = written,
                Text = "Check this."
            }
        ]);

        await Assert.That(html).Contains("""<div id="comment-1" class="comment" data-author="Ann Brown" data-initials="AB" data-date="2024-03-05T14:30:00">""");
        await Assert.That(html).Contains("<p><strong>Commented [AB1]:</strong> Check this.</p>");
        await Assert.That(html).Contains("""<p class="comment-byline">Ann Brown, <time datetime="2024-03-05T14:30:00">2024-03-05 14:30</time></p>""");
    }

    [Test]
    public async Task AReply_StandsInItsThread()
    {
        var html = Html(
        [
            new()
            {
                Id = "1",
                Number = 1,
                Author = "Ann Brown",
                Initials = "AB",
                Text = "Check this.",
                Resolved = true
            },
            new()
            {
                Id = "2",
                Author = "Cal Diaz",
                Initials = "CD",
                Text = "Checked.",
                ParentId = "1"
            }
        ]);

        var reply = html.IndexOf("""<div class="comment-reply" data-author="Cal Diaz" data-initials="CD">""", StringComparison.Ordinal);
        await Assert.That(reply).IsGreaterThan(html.IndexOf("""<div id="comment-1" class="comment" """, StringComparison.Ordinal));
        await Assert.That(html).Contains("<p><strong>Cal Diaz:</strong> Checked.</p>");
        await Assert.That(html).Contains("data-resolved=\"true\"");
        await Assert.That(html).Contains("""<p class="comment-byline">Ann Brown, resolved</p>""");
    }

    [Test]
    public async Task TheParser_ReadsTheThreadFromCommentsExtended()
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = package.AddMainDocumentPart();
            mainPart.Document = new(
                new W.Body(
                    new W.Paragraph(
                        new W.CommentRangeStart
                        {
                            Id = "0"
                        },
                        new W.CommentRangeStart
                        {
                            Id = "1"
                        },
                        new W.Run(new W.Text("commented")),
                        new W.CommentRangeEnd
                        {
                            Id = "0"
                        },
                        new W.CommentRangeEnd
                        {
                            Id = "1"
                        },
                        new W.Run(new W.CommentReference
                        {
                            Id = "0"
                        }),
                        new W.Run(new W.CommentReference
                        {
                            Id = "1"
                        }))));
            var commentsPart = mainPart.AddNewPart<WordprocessingCommentsPart>();
            commentsPart.Comments = new(
                CommentOf("0", "Ann Brown", "Check this.", "00000001"),
                CommentOf("1", "Cal Diaz", "Checked.", "00000002"));
            var extendedPart = mainPart.AddNewPart<WordprocessingCommentsExPart>();
            extendedPart.CommentsEx = new(
                new W15.CommentEx
                {
                    ParaId = "00000001",
                    Done = true
                },
                new W15.CommentEx
                {
                    ParaId = "00000002",
                    ParaIdParent = "00000001"
                });
        }

        stream.Position = 0;
        var comments = new DocumentParser().Parse(stream).Comments;

        await Assert.That(comments[0].ParentId).IsNull();
        await Assert.That(comments[0].Resolved).IsTrue();
        await Assert.That(comments[1].ParentId).IsEqualTo("0");
    }

    static W.Comment CommentOf(string id, string author, string text, string paraId) =>
        new(
            new W.Paragraph(new W.Run(new W.Text(text)))
            {
                ParagraphId = new HexBinaryValue(paraId)
            })
        {
            Id = id,
            Author = author,
            Initials = author[..1]
        };
}
