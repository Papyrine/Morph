using OfficeOpenXml.Wordprocessing;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// <c>w:keepNext</c>, <c>w:keepLines</c> and <c>w:contextualSpacing</c> are on/off toggles
/// (ECMA-376 §17.17.4): bare presence turns them on, <c>w:val="0"</c> or <c>"false"</c> turns them
/// off, also over a style that turns them on. Google Docs writes <c>&lt;w:keepNext w:val="0"/&gt;</c>
/// on every paragraph; read as on, the whole body became one keep-with-next chain and moved to the
/// next page, leaving the first page with only its title.
/// </summary>
public class ParagraphOnOffTogglesTests
{
    [Test]
    public async Task Bare_toggles_are_on()
    {
        var properties = Parse(new(new KeepNext(), new KeepLines(), new ContextualSpacing()));

        await Assert.That(properties.KeepNext).IsTrue();
        await Assert.That(properties.KeepLines).IsTrue();
        await Assert.That(properties.ContextualSpacing).IsTrue();
    }

    [Test]
    public async Task Toggles_with_val_0_are_off()
    {
        var properties = Parse(new(
            new KeepNext
            {
                Val = false
            },
            new KeepLines
            {
                Val = false
            },
            new ContextualSpacing
            {
                Val = false
            }));

        await Assert.That(properties.KeepNext).IsFalse();
        await Assert.That(properties.KeepLines).IsFalse();
        await Assert.That(properties.ContextualSpacing).IsFalse();
    }

    [Test]
    public async Task Val_0_turns_off_what_the_style_turns_on()
    {
        var properties = Parse(
            new(
                new ParagraphStyleId
                {
                    Val = "Keep"
                },
                new KeepNext
                {
                    Val = false
                },
                new KeepLines
                {
                    Val = false
                }),
            new(new KeepNext(), new KeepLines()));

        await Assert.That(properties.KeepNext).IsFalse();
        await Assert.That(properties.KeepLines).IsFalse();
    }

    [Test]
    public async Task Val_0_in_a_style_turns_off_what_its_base_turns_on()
    {
        var properties = Parse(
            new(
                new ParagraphStyleId
                {
                    Val = "Loose"
                }),
            new(new KeepNext(), new KeepLines()),
            new(
                new KeepNext
                {
                    Val = false
                },
                new KeepLines
                {
                    Val = false
                }));

        await Assert.That(properties.KeepNext).IsFalse();
        await Assert.That(properties.KeepLines).IsFalse();
    }

    [Test]
    public async Task Bare_suppressions_and_mirror_are_on()
    {
        var properties = Parse(new(new SuppressLineNumbers(), new SuppressAutoHyphens(), new MirrorIndents()));

        await Assert.That(properties.SuppressLineNumbers).IsTrue();
        await Assert.That(properties.SuppressAutoHyphens).IsTrue();
        await Assert.That(properties.MirrorIndents).IsTrue();
    }

    [Test]
    public async Task Suppressions_and_mirror_with_val_0_are_off()
    {
        var properties = Parse(new(
            new SuppressLineNumbers
            {
                Val = false
            },
            new SuppressAutoHyphens
            {
                Val = false
            },
            new MirrorIndents
            {
                Val = false
            }));

        await Assert.That(properties.SuppressLineNumbers).IsFalse();
        await Assert.That(properties.SuppressAutoHyphens).IsFalse();
        await Assert.That(properties.MirrorIndents).IsFalse();
    }

    // These were never read from a style at all: a style that turns them on reaches its paragraphs.
    [Test]
    public async Task Suppressions_and_mirror_come_from_the_style()
    {
        var properties = Parse(
            new(
                new ParagraphStyleId
                {
                    Val = "Keep"
                }),
            new(new SuppressLineNumbers(), new SuppressAutoHyphens(), new MirrorIndents()));

        await Assert.That(properties.SuppressLineNumbers).IsTrue();
        await Assert.That(properties.SuppressAutoHyphens).IsTrue();
        await Assert.That(properties.MirrorIndents).IsTrue();
    }

    [Test]
    public async Task Val_0_turns_off_the_suppressions_and_mirror_the_style_turns_on()
    {
        var properties = Parse(
            new(
                new ParagraphStyleId
                {
                    Val = "Keep"
                },
                new SuppressLineNumbers
                {
                    Val = false
                },
                new SuppressAutoHyphens
                {
                    Val = false
                },
                new MirrorIndents
                {
                    Val = false
                }),
            new(new SuppressLineNumbers(), new SuppressAutoHyphens(), new MirrorIndents()));

        await Assert.That(properties.SuppressLineNumbers).IsFalse();
        await Assert.That(properties.SuppressAutoHyphens).IsFalse();
        await Assert.That(properties.MirrorIndents).IsFalse();
    }

    [Test]
    public async Task Val_0_in_a_style_turns_off_the_suppressions_and_mirror_of_its_base()
    {
        var properties = Parse(
            new(
                new ParagraphStyleId
                {
                    Val = "Loose"
                }),
            new(new SuppressLineNumbers(), new SuppressAutoHyphens(), new MirrorIndents()),
            new(
                new SuppressLineNumbers
                {
                    Val = false
                },
                new SuppressAutoHyphens
                {
                    Val = false
                },
                new MirrorIndents
                {
                    Val = false
                }));

        await Assert.That(properties.SuppressLineNumbers).IsFalse();
        await Assert.That(properties.SuppressAutoHyphens).IsFalse();
        await Assert.That(properties.MirrorIndents).IsFalse();
    }

    // A document with one paragraph carrying paragraphProperties; keepStyle is a paragraph style
    // "Keep", looseStyle one "Loose" based on it.
    static ParagraphProperties Parse(
        W.ParagraphProperties paragraphProperties,
        StyleParagraphProperties? keepStyle = null,
        StyleParagraphProperties? looseStyle = null)
    {
        var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new(new Body(new Paragraph(paragraphProperties, new W.Run(new Text("Text")))));

            var styles = new Styles();
            if (keepStyle != null)
            {
                styles.Append(new Style(new StyleName
                    {
                        Val = "Keep"
                    },
                    keepStyle)
                {
                    Type = StyleValues.Paragraph,
                    StyleId = "Keep"
                });
            }

            if (looseStyle != null)
            {
                styles.Append(new Style(
                    new StyleName
                    {
                        Val = "Loose"
                    },
                    new BasedOn
                    {
                        Val = "Keep"
                    },
                    looseStyle)
                {
                    Type = StyleValues.Paragraph,
                    StyleId = "Loose"
                });
            }

            mainPart.AddNewPart<StyleDefinitionsPart>().Styles = styles;
        }

        stream.Position = 0;
        using (stream)
        {
            return new DocumentParser().Parse(stream).Elements.FirstParagraph().Properties;
        }
    }
}
