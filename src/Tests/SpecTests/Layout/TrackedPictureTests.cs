using static EditDocuments;
using static ReviewDocuments;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// A picture in the line that a tracked change inserted or deleted, drawn as Word prints it with All Markup
/// (_probe_tracked_pictures, read from Word's XPS, 2026-12-06): an inserted one underlined as its run's
/// text would be, a deleted one struck through its middle by a 1.8pt rule over it, both in the revision
/// colour, and its line barred. Word drew the 1.8pt strike for pictures 40 to 150pt tall in 8, 12 and
/// 24pt runs alike.
/// </summary>
public class TrackedPictureTests
{
    const string section =
        "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr>";

    // A real one-pixel PNG, so the parser reads it as a picture.
    static readonly byte[] pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    // "Picture " and a 200pt by 100pt picture after it, in the line, its run then put in a tracked change
    // of the kind given (or left as it is), and the page laid out.
    static LaidOutPage Laid(string? change)
    {
        var docx = DocumentEditor.InsertPicture(Build(P(R("Picture after")) + section), 0, 8, new(pixel, "image/png", 200, 100), Plain).Document;
        var stream = new MemoryStream();
        stream.Write(docx);
        stream.Position = 0;
        if (change != null)
        {
            using var document = WordprocessingDocument.Open(stream, true);
            var run = document.MainDocumentPart!.Document!.Body!.Descendants<W.Drawing>().Single().Ancestors<W.Run>().First();
            OpenXmlElement wrapper = change == "ins" ? new W.InsertedRun() : new W.DeletedRun();
            const string main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            wrapper.SetAttribute(new("w", "id", main, "1"));
            wrapper.SetAttribute(new("w", "author", main, "Ann"));
            wrapper.SetAttribute(new("w", "date", main, "2026-12-06T10:00:00Z"));
            run.InsertBeforeSelf(wrapper);
            run.Remove();
            wrapper.Append(run);
        }

        stream.Position = 0;
        var parsed = DocumentConverter.Parse(stream, null, false);
        return new Fragmenter(LayoutTestFonts.Measurer, parsed.Compatibility)
            .Layout(parsed.Elements, parsed.PageSettings)
            .Pages[0];
    }

    [Test]
    public async Task AnInsertedPicture_IsUnderlined_AndItsLineBarred()
    {
        var page = Laid("ins");

        var line = page.Items.OfType<PlacedLine>().First();
        var picture = line.Images.Single();
        var rule = page.Items.OfType<PlacedShading>().Single();
        await Assert.That(line.ChangeBar).IsNotNull();
        await Assert.That(rule.ColorHex).IsEqualTo("D13438");
        await Assert.That(rule.X).IsEqualTo(picture.X);
        await Assert.That(rule.Width).IsEqualTo(picture.Width);
        // The underline of the run's 12pt text: under the baseline the picture stands on.
        await Assert.That(rule.Y).IsGreaterThan(line.Baseline);
        await Assert.That(rule.Y + rule.Height).IsLessThan(line.Baseline + 2);
    }

    [Test]
    public async Task ADeletedPicture_IsStruckThroughItsMiddle_OverIt()
    {
        var page = Laid("del");

        var items = page.Items.ToList();
        var line = items.OfType<PlacedLine>().First();
        var picture = line.Images.Single();
        var rule = items.OfType<PlacedShading>().Single();
        await Assert.That(line.ChangeBar).IsNotNull();
        await Assert.That(rule.ColorHex).IsEqualTo("D13438");
        await Assert.That(rule.Height).IsEqualTo(1.8f);
        await Assert.That(rule.Y + rule.Height / 2).IsEqualTo(picture.Y + picture.Height / 2);
        await Assert.That(rule.X).IsEqualTo(picture.X);
        await Assert.That(rule.Width).IsEqualTo(picture.Width);
        // Drawn after the line, so over the picture.
        await Assert.That(items.IndexOf(rule)).IsGreaterThan(items.IndexOf(line));
    }

    [Test]
    public async Task APictureNoChangeMade_HasNoRule_AndNoBar()
    {
        var page = Laid(null);

        await Assert.That(page.Items.OfType<PlacedShading>()).IsEmpty();
        await Assert.That(page.Items.OfType<PlacedLine>().First().ChangeBar).IsNull();
    }
}
