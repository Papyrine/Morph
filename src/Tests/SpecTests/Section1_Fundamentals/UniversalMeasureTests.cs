using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// <c>w:spacing/@w:before</c>, <c>w:ind/@w:left</c> and the other twip attributes are
/// <c>ST_TwipsMeasure</c> / <c>ST_SignedTwipsMeasure</c>: a plain number of twips OR an
/// <c>ST_UniversalMeasure</c> with its own unit (ECMA-376 Part 1 §22.9.2.14-16). A unit-carrying value
/// is read in its unit, and one that is neither form is ignored rather than failing the parse.
/// </summary>
public class UniversalMeasureTests
{
    [Test]
    [Arguments("240", 12.0)]
    [Arguments("12pt", 12.0)]
    [Arguments("1in", 72.0)]
    [Arguments("2.54cm", 72.0)]
    [Arguments("25.4mm", 72.0)]
    [Arguments("2pc", 24.0)]
    [Arguments("2pi", 24.0)]
    public async Task Measure_IsReadInItsUnit(string value, double points)
    {
        var properties = Parse(value);

        await Assert.That(properties.SpacingBeforePoints).IsEqualTo(points).Within(1e-9);
        await Assert.That(properties.LeftIndentPoints).IsEqualTo(points).Within(1e-9);
    }

    [Test]
    [Arguments("garbage")]
    [Arguments("12px")]
    [Arguments("50%")]
    public async Task Unreadable_IsAbsent(string value)
    {
        var properties = Parse(value);

        await Assert.That(properties.SpacingBeforePoints).IsEqualTo(0);
        await Assert.That(properties.LeftIndentPoints).IsEqualTo(0);
    }

    [Test]
    [Arguments("-1in", -72.0)]
    [Arguments("-720", -36.0)]
    public async Task SignedMeasure_KeepsItsSign(string value, double points)
    {
        await Assert.That(OoxmlUnits.TryParseTwipsMeasure(value, out var parsed)).IsTrue();
        await Assert.That(parsed).IsEqualTo(points).Within(1e-9);
    }

    static ParagraphProperties Parse(string value)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var paragraph = new W.Paragraph(
                new W.ParagraphProperties(
                    new W.SpacingBetweenLines
                    {
                        Before = value
                    },
                    new W.Indentation
                    {
                        Left = value
                    }),
                new W.Run(new W.Text("a")));

            document.AddMainDocumentPart().Document = [with(new W.Body(paragraph))];
        }

        stream.Position = 0;
        var parsed = new DocumentParser().Parse(stream);
        return parsed.Elements.FirstParagraph().Properties;
    }
}
