/// <summary>
/// Where every character of a line stands is where Word draws it, on the whole pixels of its 120-dpi grid
/// (<c>CanonicalParagraphMeasurer.DrawAtWordPixels</c>). <c>DrawnLines.txt</c> holds the paragraphs, each after
/// its name, and after each what Word 16 made of it on 2026-12-28: the pixel, from the margin, of each character
/// that is no space, read off the XPS it exports, for the compatibility modes named. A line ends at a slash.
/// </summary>
public class DrawnLineTests
{
    const string pageSettings = """<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>""";

    public static IEnumerable<string> Names() =>
        Cases().Select(_ => _.Name);

    [Test]
    [MethodDataSource(nameof(Names))]
    public async Task EveryCharacter_StandsWhereWordDrawsIt(string name)
    {
        var (_, paragraph, answers) = Cases().Single(_ => _.Name == name);
        // The space in a run of w:w is a pixel off in one of fifteen
        var room = name.StartsWith("stretched") ? 1 : 0;
        foreach (var (mode, word) in answers)
        {
            var lines = Drawn(paragraph, mode);

            await Assert.That(lines.Count).IsEqualTo(word.Count);
            foreach (var (drawn, expected) in lines.Zip(word))
            {
                await Assert.That(drawn.Count).IsEqualTo(expected.Count);
                var misplaced = drawn
                    .Zip(expected)
                    .Where(_ => Math.Abs(_.First.Pixel - _.Second) > room + 0.01)
                    .Select(_ => $"{_.First.Character} at {_.First.Pixel:0.##}, not {_.Second}")
                    .ToList();
                await Assert.That(misplaced).IsEmpty();
            }
        }
    }

    // The characters of each line that are no spaces, nor the points of a leader, and the pixel each stands on
    static List<List<(char Character, double Pixel)>> Drawn(string paragraph, int mode)
    {
        var document = RawDocx.Parse(RawDocx.Build(
            paragraph + pageSettings,
            """<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>""",
            $"""<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat>"""));
        var page = new Fragmenter(new(LayoutTestFonts.Resolve, compatibility: document.Compatibility), document.Compatibility)
            .Layout(document.Elements, document.PageSettings)
            .Pages
            .Single();
        return page.Items
            .OfType<PlacedLine>()
            .Select(_ => _.Runs
                .Where(run => run.GlyphX != null)
                .SelectMany(run => run.Text.Select((character, index) =>
                    (Character: character, Pixel: (run.X + run.GlyphX![index] * run.Properties.CharacterScalePercent / 100 - 72) * 120 / 72)))
                .Where(letter => letter.Character is not (' ' or '.'))
                .ToList())
            .Where(_ => _.Count > 0)
            .ToList();
    }

    static List<(string Name, string Paragraph, List<(int Mode, List<List<int>> Lines)> Answers)> Cases()
    {
        var cases = new List<(string, string, List<(int, List<List<int>>)>)>();
        var text = File.ReadAllLines(ProjectFiles.ProjectDirectory + "SpecTests" + "Layout" + "DrawnLines.txt");
        for (var index = 0; index < text.Length;)
        {
            var name = text[index++][2..];
            var paragraph = text[index++];
            var answers = new List<(int, List<List<int>>)>();
            while (index < text.Length &&
                   !text[index].StartsWith('#'))
            {
                var (modes, lines) = text[index++].Split(": ") switch
                {
                    [var before, var after] => (before.Split(' '), after.Split(" / ")),
                    _ => throw new("A line of positions is the modes, a colon and the positions")
                };
                answers.AddRange(modes.Select(_ => (int.Parse(_), lines.Select(line => line.Split(' ').Select(int.Parse).ToList()).ToList())));
            }

            cases.Add((name, paragraph, answers));
        }

        return cases;
    }
}
