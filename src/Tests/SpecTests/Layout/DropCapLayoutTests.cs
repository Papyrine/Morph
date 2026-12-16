/// <summary>
/// A drop cap is a paragraph of its own, the capital, framed (<c>w:framePr/@w:dropCap</c>), that the
/// paragraph after it wraps round. The markup is Word's own: _probe_dropcap was made by Word's Drop Cap
/// command over COM (2026-12-17) and read off its XPS. Dropped, the cap stands at the text's left with
/// its top on the first line's, and the first <c>w:lines</c> lines start its advance plus <c>w:hSpace</c>
/// in; in the margin it stands left of the text, which it leaves alone. The engine had laid the cap out as
/// a paragraph above the text until then.
/// </summary>
public class DropCapLayoutTests
{
    const string text = "Whereas the quick brown fox jumps over the lazy dog, the pack of wizards boxes quickly and the jovial judge vexes the dozen quaint mixers. ";

    // The cap paragraph as Word writes it: an exact line and a lowered w:position, at Word's size for
    // the number of lines.
    static string Cap(string dropCap, int lines, int hSpace, int size, int line, int position)
    {
        var space = hSpace > 0 ? $" w:hSpace=\"{hSpace}\"" : "";
        var properties = $"""<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:position w:val="{position}"/><w:sz w:val="{size}"/></w:rPr>""";
        return $"""<w:p><w:pPr><w:keepNext/><w:framePr w:dropCap="{dropCap}" w:lines="{lines}"{space} w:wrap="around" w:vAnchor="text" w:hAnchor="text"/><w:spacing w:after="0" w:line="{line}" w:lineRule="exact"/><w:textAlignment w:val="baseline"/>{properties}</w:pPr><w:r>{properties}<w:t>W</w:t></w:r></w:p>""";
    }

    static string Body() =>
        $"""<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">{text}{text}{text}{text}</w:t></w:r></w:p>""";

    static MemoryStream Package(string body)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var writer = new StreamWriter(main.GetStream(FileMode.Create));
            writer.Write(
                $"""
                 <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}
                 <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
                 </w:body></w:document>
                 """);
        }

        stream.Position = 0;
        return stream;
    }

    static (PlacedLine Cap, List<PlacedLine> Body) Layout(string cap)
    {
        var document = new DocumentParser().Parse(Package(cap + Body()));
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility).Layout(document.Elements, document.PageSettings);
        var lines = laidOut.Pages.Single().Items.OfType<PlacedLine>().ToList();
        var capLine = lines.Single(_ => _.Runs.Any(_ => _.Text == "W"));
        return (capLine, [.. lines.Where(_ => !ReferenceEquals(_, capLine))]);
    }

    [Test]
    public async Task TheDistanceFromText_IsParsed()
    {
        var document = new DocumentParser().Parse(Package(Cap("drop", 5, 360, 240, 1696, -22) + Body()));
        var cap = (ParagraphElement) document.Elements[0];

        await Assert.That(cap.Properties.DropCap).IsEqualTo(DropCapPosition.Drop);
        await Assert.That(cap.Properties.DropCapLines).IsEqualTo(5);
        await Assert.That(cap.Properties.DropCapSpacePoints).IsEqualTo(18);
    }

    [Test]
    [Arguments(3, 0, 134, 1018, -9)]
    [Arguments(5, 360, 240, 1696, -22)]
    public async Task ADroppedCap_StandsBesideTheFirstLines(int lines, int hSpace, int size, int line, int position)
    {
        var (cap, body) = Layout(Cap("drop", lines, hSpace, size, line, position));

        // The cap at the margin, its top on the first line's, and the paragraph not pushed below it.
        await Assert.That(cap.X).IsEqualTo(72).Within(0.01f);
        await Assert.That(cap.Y).IsEqualTo(body[0].Y).Within(0.01f);

        // The first lines start the cap's advance and its distance in; the next is back at the margin.
        var inset = cap.Width + hSpace / 20f;
        for (var i = 0; i < lines; i++)
        {
            await Assert.That(body[i].X).IsEqualTo(72 + inset).Within(0.01f);
        }

        await Assert.That(body[lines].X).IsEqualTo(72).Within(0.01f);

        // Lowered by its w:position, the cap's baseline is the last line's beside it: Word's 117.70
        // against 117.70, and 277.40 against 278.00.
        var drawn = cap.Baseline - cap.Runs.Single(_ => _.Text == "W").BaselineShift;
        await Assert.That(drawn).IsEqualTo(body[lines - 1].Baseline).Within(1.5f);
    }

    [Test]
    public async Task ACapInTheMargin_HangsLeftOfTheText()
    {
        var (cap, body) = Layout(Cap("margin", 3, 0, 134, 1018, -9));

        await Assert.That(cap.X + cap.Width).IsEqualTo(72).Within(0.01f);
        await Assert.That(cap.Y).IsEqualTo(body[0].Y).Within(0.01f);
        await Assert.That(body.Take(4).All(_ => Math.Abs(_.X - 72) < 0.01f)).IsTrue();
    }
}
