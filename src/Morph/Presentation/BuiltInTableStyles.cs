using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// The table styles PowerPoint builds in, which a deck names by id without having to hold a definition
/// of. They are kept in <c>BuiltInTableStyles.txt</c>, whose head says how it reads, and handed out as the
/// <c>a:tblStyle</c> PowerPoint would write.
/// </summary>
static class BuiltInTableStyles
{
    /// <summary>
    /// "No Style, Table Grid", which PowerPoint draws a table in when it names no style or one that is
    /// not known, whatever <c>a:tblStyleLst/@def</c> says (probed 2026-12-24).
    /// </summary>
    public const string TableGrid = "{5940675A-B579-460E-94D1-54222C63F5DA}";

    static readonly string[] edges = ["left", "right", "top", "bottom", "insideH", "insideV"];

    static readonly Lazy<Dictionary<string, Style>> styles = new(Load);

    /// <summary>The built-in style of the id, which is read whatever its case, or null when there is none.</summary>
    public static OpenXmlElement? Find(string? id)
    {
        if (id == null ||
            !styles.Value.TryGetValue(id.Trim(), out var style))
        {
            return null;
        }

        var parts = string.Concat(style.Parts.Select(_ => Part(_, style.Colors)));
        return new A.TableStyleEntry(
            $"""<a:tblStyle xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" styleId="{id}" styleName="{style.Name}">{parts}</a:tblStyle>""");
    }

    static Dictionary<string, Style> Load()
    {
        var result = new Dictionary<string, Style>(StringComparer.OrdinalIgnoreCase);
        var name = "";
        var ids = new List<string[]>();
        var parts = new List<string>();

        foreach (var line in Lines().Append(""))
        {
            if (line.Length == 0)
            {
                foreach (var id in ids)
                {
                    result[$"{{{id[0]}}}"] = new(name, id[1..], [.. parts]);
                }

                name = "";
                ids.Clear();
                parts.Clear();
            }
            else if (name.Length == 0)
            {
                name = line;
            }
            else if (line.Contains(':'))
            {
                parts.Add(line);
            }
            else
            {
                ids.Add(line.Split(' '));
            }
        }

        return result;
    }

    static IEnumerable<string> Lines()
    {
        var assembly = typeof(BuiltInTableStyles).Assembly;
        var resource = assembly.GetManifestResourceNames()
            .Single(_ => _.EndsWith(".BuiltInTableStyles.txt", StringComparison.Ordinal));
        using var reader = new StreamReader(assembly.GetManifestResourceStream(resource)!);
        while (reader.ReadLine() is { } line)
        {
            if (!line.StartsWith('#'))
            {
                yield return line.Trim();
            }
        }
    }

    static string Part(string line, string[] colors)
    {
        var colon = line.IndexOf(':');
        var name = line[..colon];
        var text = "";
        var borders = "";
        var fill = "";
        foreach (var item in line[(colon + 1)..].Split(';', StringSplitOptions.TrimEntries))
        {
            var words = item.Split(' ');
            switch (words[0])
            {
                case "text":
                    var bold = words.Length > 1 && words[1] == "bold";
                    text = $"<a:tcTxStyle{(bold ? " b=\"on\"" : "")}>{Color(words[(bold ? 2 : 1)..], colors)}</a:tcTxStyle>";
                    break;
                case "fill":
                    fill = words[1] == "none"
                        ? "<a:fill><a:noFill/></a:fill>"
                        : $"<a:fill>{Solid(words[1..], colors)}</a:fill>";
                    break;
                case "fillRef":
                    fill = $"""<a:fillRef idx="{words[1]}">{Color(words[2..], colors)}</a:fillRef>""";
                    break;
                default:
                    var named = words.TakeWhile(edges.Contains).ToArray();
                    var stroke = Line(words[named.Length..], colors);
                    borders += string.Concat(named.Select(_ => $"<a:{_}>{stroke}</a:{_}>"));
                    break;
            }
        }

        return name == "tblBg"
            ? $"<a:tblBg>{fill}</a:tblBg>"
            : $"<a:{name}>{text}<a:tcStyle><a:tcBdr>{borders}</a:tcBdr>{fill}</a:tcStyle></a:{name}>";
    }

    static string Line(string[] words, string[] colors)
    {
        if (words[0] == "none")
        {
            return "<a:ln><a:noFill/></a:ln>";
        }

        if (words[0] == "theme")
        {
            return $"""<a:lnRef idx="{words[1]}">{Color(words[2..], colors)}</a:lnRef>""";
        }

        var isDouble = words[0] == "double";
        if (isDouble)
        {
            words = words[1..];
        }

        var width = int.Parse(words[0], CultureInfo.InvariantCulture) * OoxmlUnits.EmusPerPoint;
        return $"""<a:ln w="{width}" cmpd="{(isDouble ? "dbl" : "sng")}">{Solid(words[1..], colors)}</a:ln>""";
    }

    static string Solid(string[] words, string[] colors) =>
        $"<a:solidFill>{Color(words, colors)}</a:solidFill>";

    // A scheme colour and its transforms, each a name and a value.
    static string Color(string[] words, string[] colors)
    {
        if (words.Length == 0)
        {
            return "";
        }

        var name = words[0] switch
        {
            "main" => colors[0],
            "second" => colors[1],
            _ => words[0]
        };
        var transforms = string.Concat(words[1..].Chunk(2).Select(_ => $"""<a:{_[0]} val="{_[1]}"/>"""));
        return $"""<a:schemeClr val="{name}">{transforms}</a:schemeClr>""";
    }

    sealed record Style(string Name, string[] Colors, string[] Parts);
}
