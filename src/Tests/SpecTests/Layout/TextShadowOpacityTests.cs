/// <summary>
/// How opaque a run's shadow and glow are. <c>w14:alpha</c> says how clear a colour is, the reverse of
/// DrawingML's <c>a:alpha</c>: Word 16 draws a shadow at 0 solid and one at 100000 not at all (2026-12-24).
/// </summary>
public class TextShadowOpacityTests
{
    static byte[] Shadowed(string alpha) =>
        TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run(
            "H",
            $"""<w14:glow w14:rad="63500"><w14:srgbClr w14:val="000000">{alpha}</w14:srgbClr></w14:glow><w14:shadow w14:blurRad="0" w14:dist="1270000" w14:dir="0" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl"><w14:srgbClr w14:val="000000">{alpha}</w14:srgbClr></w14:shadow>""")));

    [Test]
    [Arguments("", 100)]
    [Arguments("""<w14:alpha w14:val="0"/>""", 100)]
    [Arguments("""<w14:alpha w14:val="60000"/>""", 40)]
    [Arguments("""<w14:alpha w14:val="100000"/>""", 0)]
    public async Task EveryPainterDrawsTheShadowAsClearAsItSays(string alpha, int opaquePercent)
    {
        var docx = Shadowed(alpha);
        await Assert.That(TextEffectDocument.Runs(docx)[0].Properties.Shadow!.AlphaPercent).IsEqualTo(opaquePercent);
        foreach (var (painter, page) in ShapePainters.Draw(TextEffectDocument.Parse(docx), 72))
        {
            using (page)
            {
                // 100pt to the right of the letter, clear of it
                var darkest = 255;
                for (var y = 80; y < 140; y++)
                {
                    for (var x = 172; x < 224; x++)
                    {
                        darkest = Math.Min(darkest, page.GetPixel(x, y).Red);
                    }
                }

                await Assert.That(darkest).IsEqualTo(255 - opaquePercent * 255 / 100).Within(2).Because(painter);
            }
        }
    }

    [Test]
    public async Task HtmlWritesTheOpacity()
    {
        using var stream = new MemoryStream(Shadowed("""<w14:alpha w14:val="60000"/>"""));
        var html = DocumentConverter.ConvertToHtml(stream);
        await Assert.That(html).Contains("text-shadow: 100pt 0pt 0pt color-mix(in srgb, #000000 40%, transparent), 0 0 5pt color-mix(in srgb, #000000 40%, transparent);");
    }
}
