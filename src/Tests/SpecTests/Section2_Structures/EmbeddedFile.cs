/// <summary>
/// The documents the embedded-file tests are made of, and the reading of where their lines come to.
/// </summary>
static class EmbeddedFile
{
    const string namespaces =
        """
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        """;

    public const string Docx = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

    /// <summary>The embedded file, in the document's own look and, as <c>w:matchSrc</c> asks, in its own.</summary>
    public const string Chunk = "<w:altChunk r:id=\"chunk\"/>";

    public const string Matched = "<w:altChunk r:id=\"chunk\"><w:altChunkPr><w:matchSrc/></w:altChunkPr></w:altChunk>";

    /// <summary>A page of 8.5 by 11 inches with an inch round it, whose header and footer are named.</summary>
    public const string Letter = "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr>";

    public static string P(string text, string properties = "", string run = "")
    {
        var paragraph = properties == "" ? "" : $"<w:pPr>{properties}</w:pPr>";
        var look = run == "" ? "" : $"<w:rPr>{run}</w:rPr>";
        var content = text == "" ? "" : $"<w:r>{look}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";
        return $"<w:p>{paragraph}{content}</w:p>";
    }

    public static string InStyle(string style, string text) =>
        P(text, $"<w:pStyle w:val=\"{style}\"/>");

    public static string Item(string text, int list, int level = 0) =>
        P(text, $"<w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"{list}\"/></w:numPr>");

    /// <summary>A section's last paragraph.</summary>
    public static string EndOf(string section, string text) =>
        P(text, section);

    public static string Font(string family) =>
        $"<w:rFonts w:ascii=\"{family}\" w:hAnsi=\"{family}\" w:cs=\"{family}\" w:eastAsia=\"{family}\"/>";

    public static string Size(double points) =>
        $"<w:sz w:val=\"{points * 2}\"/>";

    public static string Color(string hex) =>
        $"<w:color w:val=\"{hex}\"/>";

    public static string After(int points, int line = 240) =>
        $"<w:spacing w:before=\"0\" w:after=\"{points * 20}\" w:line=\"{line}\" w:lineRule=\"auto\"/>";

    public static string Defaults(string run, string paragraph) =>
        $"<w:docDefaults><w:rPrDefault><w:rPr>{run}</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>{paragraph}</w:pPr></w:pPrDefault></w:docDefaults>";

    public static string Style(string id, string name, string paragraph = "", string run = "", string? basedOn = "Normal", string kind = "paragraph", string more = "", bool isDefault = false)
    {
        var based = basedOn == null ? "" : $"<w:basedOn w:val=\"{basedOn}\"/>";
        var marked = isDefault ? " w:default=\"1\"" : "";
        return $"<w:style w:type=\"{kind}\"{marked} w:styleId=\"{id}\"><w:name w:val=\"{name}\"/>{based}<w:pPr>{paragraph}</w:pPr><w:rPr>{run}</w:rPr>{more}</w:style>";
    }

    public static string Normal(string run = "", string paragraph = "") =>
        Style("Normal", "Normal", paragraph, run, basedOn: null, isDefault: true);

    /// <summary>
    /// A document, compatible with Word 2013 and on unless <paramref name="mode"/> says otherwise, that embeds <paramref name="file"/> wherever it says
    /// <see cref="Chunk"/>. <paramref name="headers"/> are the headers <c>h1</c>, <c>h2</c> and on;
    /// <paramref name="theme"/> is the first accent of its theme, whose fonts are Georgia.
    /// </summary>
    public static byte[] Document(
        string body,
        string styles = "",
        string numbering = "",
        string footnotes = "",
        string endnotes = "",
        string section = Letter,
        string[]? headers = null,
        byte[]? file = null,
        string fileType = Docx,
        byte[]? second = null,
        string? theme = null,
        int mode = 15)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            Embed(main, file, fileType);
            if (second != null)
            {
                using var data = new MemoryStream(second);
                main.AddNewPart<AlternativeFormatImportPart>(fileType, "second").FeedData(data);
            }

            Write(main.AddNewPart<DocumentSettingsPart>(), "settings", $"<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{mode}\"/></w:compat>");
            if (styles != "")
            {
                Write(main.AddNewPart<StyleDefinitionsPart>(), "styles", styles);
            }

            if (theme != null)
            {
                using var data = new MemoryStream(Encoding.UTF8.GetBytes(Theme(theme)));
                main.AddNewPart<ThemePart>().FeedData(data);
            }

            if (numbering != "")
            {
                Write(main.AddNewPart<NumberingDefinitionsPart>(), "numbering", numbering);
            }

            if (footnotes != "")
            {
                Write(main.AddNewPart<FootnotesPart>(), "footnotes", footnotes);
            }

            if (endnotes != "")
            {
                Write(main.AddNewPart<EndnotesPart>(), "endnotes", endnotes);
            }

            for (var i = 0; i < headers?.Length; i++)
            {
                var header = main.AddNewPart<HeaderPart>($"h{i + 1}");
                Embed(header, file, fileType);
                Write(header, "hdr", headers[i]);
            }

            Write(main, "document", $"<w:body>{body}{section}</w:body>");
        }

        return stream.ToArray();
    }

    static string Theme(string accent)
    {
        string[] names = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
        var colors = string.Concat(names.Select(_ => $"<a:{_}><a:srgbClr val=\"{(_ == "accent1" ? accent : "808080")}\"/></a:{_}>"));
        const string fonts = "<a:latin typeface=\"Georgia\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/>";
        return $"<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"t\"><a:themeElements><a:clrScheme name=\"c\">{colors}</a:clrScheme><a:fontScheme name=\"f\"><a:majorFont>{fonts}</a:majorFont><a:minorFont>{fonts}</a:minorFont></a:fontScheme></a:themeElements></a:theme>";
    }

    static void Embed(OpenXmlPart part, byte[]? file, string fileType)
    {
        if (file == null)
        {
            return;
        }

        using var data = new MemoryStream(file);
        part.AddNewPart<AlternativeFormatImportPart>(fileType, "chunk").FeedData(data);
    }

    static void Write(OpenXmlPart part, string root, string content)
    {
        using var data = new MemoryStream(Encoding.UTF8.GetBytes($"<w:{root} {namespaces}>{content}</w:{root}>"));
        part.FeedData(data);
    }

    /// <summary>
    /// Checks each printed line of a document against Word's: its page, where its first character starts and
    /// its baseline stands, in points, the look of its first run and its text without its spaces. A line
    /// within a point of Word's stands where Word's does; Word rounds each line to a pixel of its own grid.
    /// </summary>
    public static async Task Prints(byte[] docx, string expected)
    {
        var word = expected.Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
        var lines = Lines(docx)
            .Select((line, index) =>
            {
                if (index < word.Length &&
                    word[index].Split(' ', 4) is [var page, var x, var y, _] &&
                    int.Parse(page) == line.Page &&
                    Math.Abs(Number(x) - line.X) < 1 &&
                    Math.Abs(Number(y) - line.Y) < 1.2)
                {
                    return $"{page} {x} {y} {line.Look}";
                }

                return string.Create(CultureInfo.InvariantCulture, $"{line.Page} {line.X:0.0} {line.Y:0.0} {line.Look}");
            });
        await Assert.That(string.Join('\n', lines)).IsEqualTo(string.Join('\n', word));
    }

    static double Number(string text) =>
        double.Parse(text, CultureInfo.InvariantCulture);

    static List<(int Page, float X, float Y, string Look)> Lines(byte[] docx)
    {
        var laidOut = LayOut(docx);
        var lines = new List<(int, float, float, string)>();
        foreach (var page in laidOut.Pages)
        {
            lines.AddRange(
                Placed(page.Items)
                    .Where(_ => _.Runs.Any(run => !string.IsNullOrWhiteSpace(run.Text)))
                    .OrderBy(_ => _.Baseline)
                    .ThenBy(_ => _.X)
                    .Select(_ => (page.Number, _.Runs[0].X, _.Baseline, LookOf(_))));
        }

        return lines;
    }

    public static LaidOutDocument LayOut(byte[] docx)
    {
        using var stream = new MemoryStream(docx);
        var document = new DocumentParser().Parse(stream);
        return new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility).Layout(
            document.Elements,
            document.PageSettings,
            document.Header,
            document.Footer,
            document.FirstPageHeader,
            document.FirstPageFooter,
            document.EvenPageHeader,
            document.EvenPageFooter,
            DocumentNotes.From(document));
    }

    static string LookOf(PlacedLine line)
    {
        var look = line.Runs[0].Properties;
        var weight = (look.Bold ? " bold" : "") + (look.Italic ? " italic" : "");
        var text = string.Concat(line.Runs.SelectMany(_ => _.Text).Where(_ => !char.IsWhiteSpace(_)));
        return $"{look.FontFamily}{weight} {look.FontSizePoints:0} {look.ColorHex ?? "000000"} {text}";
    }

    public static IEnumerable<PlacedLine> Placed(IEnumerable<PlacedItem> items) =>
        items.SelectMany(_ => _ switch
        {
            PlacedLine line => [line],
            PlacedClipGroup group => Placed(group.Items),
            PlacedTableRow row => row.Cells.SelectMany(cell => Placed(cell.Content).Concat(Placed(cell.Floats))),
            _ => []
        });
}
