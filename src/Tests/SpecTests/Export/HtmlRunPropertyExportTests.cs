/// <summary>
/// Run properties the HTML export wrote nothing for: a double strike, an underline's style, a
/// raised or lowered baseline, a character scale, a run border, a glow, outline-only text, a
/// right-to-left run, and a shadow or outline on a run with nothing else to say.
/// </summary>
public class HtmlRunPropertyExportTests
{
    static string Html(Func<RunProperties, RunProperties> change, string text = "styled")
    {
        var run = TextRun(text);
        return HtmlExporter.Export(
            Doc(Para(TextRun("plain "), new()
            {
                Text = text,
                Properties = change(run.Properties)
            })),
            new()
            {
                EmitDocument = false
            });
    }

    [Test]
    public async Task ADoubleStrike_IsADoubleLine()
    {
        var html = Html(_ => _ with
        {
            DoubleStrikethrough = true
        });

        await Assert.That(html).Contains("""<s style="text-decoration-style: double">styled</s>""");
    }

    [Test]
    [Arguments("Dotted", "text-decoration-style: dotted")]
    [Arguments("DashLong", "text-decoration-style: dashed")]
    [Arguments("Wave", "text-decoration-style: wavy")]
    [Arguments("Double", "text-decoration-style: double")]
    [Arguments("Thick", "text-decoration-thickness: 0.1em")]
    [Arguments("WavyHeavy", "text-decoration-style: wavy; text-decoration-thickness: 0.1em")]
    public async Task AnUnderlinesStyle_IsItsLine(string style, string css)
    {
        var html = Html(_ => _ with
        {
            Underline = true,
            UnderlineStyle = Enum.Parse<UnderlineStyle>(style)
        });

        await Assert.That(html).Contains($"""<u style="{css}">styled</u>""");
    }

    [Test]
    public async Task AWordsUnderline_LeavesTheSpacesBare()
    {
        var html = Html(_ => _ with
        {
            Underline = true,
            UnderlineStyle = UnderlineStyle.Words
        }, "two words");

        await Assert.That(html).Contains("<u>two</u> <u>words</u>");
    }

    [Test]
    public async Task ABaselineShift_MovesTheTextAndNotTheLine()
    {
        var html = Html(_ => _ with
        {
            BaselineShiftPoints = 3
        });

        await Assert.That(html).Contains("""<span style="position: relative; top: -3pt;">styled</span>""");
    }

    /// <summary>
    /// Each word is scaled on its own, so the line can still break between them, and gives back
    /// (or takes) the width it loses (or gains) as measured in its face.
    /// </summary>
    [Test]
    public async Task ACharacterScale_ScalesEachWordAcross()
    {
        var run = TextRun("HHHH HH");
        var html = HtmlExporter.Export(
            Doc(Para(new Run
            {
                Text = "HHHH HH",
                Properties = run.Properties with
                {
                    FontFamily = "Arial",
                    CharacterScalePercent = 50
                }
            })),
            new()
            {
                EmitDocument = false,
                FontDirectory = (ProjectFiles.ProjectDirectory + ".." + "Fonts").FullPath
            });

        // Arial's H is 0.722 em and its space 0.278 em: at 11pt, as the layout measures them on
        // Word's pixel grid, four H are 31.8pt and two 15.6pt, and half of each is given back.
        await Assert.That(html).Contains("""<span style="word-spacing: -1.5pt">""");
        await Assert.That(html).Contains("""<span style="display: inline-block; transform: scaleX(0.5); transform-origin: 0 0; margin-right: -15.9pt">HHHH</span> """);
        await Assert.That(html).Contains("""margin-right: -7.8pt">HH</span>""");
    }

    [Test]
    public async Task ARunBorder_BoxesTheRun()
    {
        var html = Html(_ => _ with
        {
            Border = new()
            {
                IsVisible = true,
                WidthPoints = 1,
                ColorHex = "FF0000",
                SpacePoints = 2
            }
        });

        await Assert.That(html).Contains("border: 1pt solid #ff0000; padding: 0 2pt");
    }

    [Test]
    public async Task AGlow_IsAHalo()
    {
        var html = Html(_ => _ with
        {
            Glow = new()
            {
                ColorHex = "00FF00",
                RadiusPoints = 5,
                AlphaPercent = 40
            }
        });

        await Assert.That(html).Contains("text-shadow: 0 0 5pt color-mix(in srgb, #00ff00 40%, transparent)");
    }

    [Test]
    public async Task AShadowAlone_IsWritten()
    {
        var html = Html(_ => _ with
        {
            Shadow = new()
            {
                ColorHex = "808080",
                DistancePoints = 2,
                DirectionDegrees = 45,
                BlurPoints = 1,
                AlphaPercent = 100
            }
        });

        await Assert.That(html).Contains("text-shadow:");
    }

    [Test]
    public async Task OutlineOnlyText_IsStrokedAndUnfilled()
    {
        var html = Html(_ => _ with
        {
            OutlineOnly = true
        });

        await Assert.That(html).Contains("-webkit-text-stroke: 0.04em currentColor; -webkit-text-fill-color: transparent");
    }

    [Test]
    public async Task ARightToLeftRun_SaysSo()
    {
        var html = Html(_ => _ with
        {
            IsRightToLeft = true
        }, "שלום");

        await Assert.That(html).Contains("""<span dir="rtl">שלום</span>""");
    }
}
