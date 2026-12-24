/// <summary>
/// The definition of one preset shape, from <c>PresetShapes.txt</c>, whose head says how it is written: its
/// handles, the guides worked out from them, and the paths and text box those guides place.
/// </summary>
sealed class PresetShapeDefinition
{
    static readonly Lazy<Dictionary<string, PresetShapeDefinition>> definitions = new(Load);

    readonly List<(string Name, double Initial, double Unit)> handles = [];
    readonly List<(string Name, string Formula)> guides = [];
    readonly List<string> paths = [];
    string? textBox;

    /// <summary>The definition of the preset DrawingML gives this name, or null when there is none.</summary>
    public static PresetShapeDefinition? Find(string name) =>
        definitions.Value.GetValueOrDefault(name);

    public static IReadOnlyCollection<string> Names => definitions.Value.Keys;

    /// <summary>The shape's paths at a size, with the handles the document sets, in DrawingML's own units.</summary>
    public IReadOnlyList<PresetShapePath> Paths(double width, double height, IReadOnlyDictionary<string, double> adjustments)
    {
        var names = Work(width, height, adjustments);
        return [.. paths.Select(_ => new PresetShapePath(_, names, width, height))];
    }

    /// <summary>The box the shape's text stands in, from its top left, or null when that is all of the shape.</summary>
    public (double Left, double Top, double Right, double Bottom)? TextBox(double width, double height, IReadOnlyDictionary<string, double> adjustments)
    {
        if (textBox == null)
        {
            return null;
        }

        var edges = ShapeFormula.EvaluateList(textBox, Work(width, height, adjustments));
        return (edges[0], edges[1], edges[2], edges[3]);
    }

    // Every number a path can name: the size, the handles and the guides
    Dictionary<string, double> Work(double width, double height, IReadOnlyDictionary<string, double> adjustments)
    {
        var names = new Dictionary<string, double>(StringComparer.Ordinal)
        {
            ["w"] = width,
            ["h"] = height,
            ["ss"] = Math.Min(width, height),
            ["hc"] = width / 2,
            ["vc"] = height / 2
        };
        foreach (var (name, initial, unit) in handles)
        {
            names[name] = adjustments.TryGetValue(name, out var set) ? set / unit : initial;
        }

        foreach (var (name, formula) in guides)
        {
            names[name] = ShapeFormula.Evaluate(formula, names);
        }

        return names;
    }

    static Dictionary<string, PresetShapeDefinition> Load()
    {
        var result = new Dictionary<string, PresetShapeDefinition>(StringComparer.Ordinal);
        PresetShapeDefinition? current = null;
        foreach (var line in Lines())
        {
            if (line.Length == 0)
            {
                current = null;
            }
            else if (current == null)
            {
                var words = line.Split(' ');
                current = new();
                foreach (var word in words.AsSpan(1))
                {
                    current.AddHandle(word);
                }

                result[words[0]] = current;
            }
            else if (line.StartsWith("text ", StringComparison.Ordinal))
            {
                current.textBox = line[5..];
            }
            else if (line.IndexOf(" = ", StringComparison.Ordinal) is > 0 and var equals)
            {
                current.guides.Add((line[..equals], line[(equals + 3)..]));
            }
            else
            {
                current.paths.Add(line);
            }
        }

        return result;
    }

    void AddHandle(string word)
    {
        var equals = word.IndexOf('=');
        var value = word.AsSpan(equals + 1);
        var angle = value.EndsWith("deg", StringComparison.Ordinal);
        handles.Add((
            word[..equals],
            double.Parse(angle ? value[..^3] : value, NumberStyles.Float, CultureInfo.InvariantCulture),
            angle ? 60000 : 100000));
    }

    static IEnumerable<string> Lines()
    {
        var assembly = typeof(PresetShapeDefinition).Assembly;
        var resource = assembly.GetManifestResourceNames()
            .Single(_ => _.EndsWith(".PresetShapes.txt", StringComparison.Ordinal));
        using var reader = new StreamReader(assembly.GetManifestResourceStream(resource)!);
        while (reader.ReadLine() is { } line)
        {
            if (!line.StartsWith('#'))
            {
                yield return line;
            }
        }
    }
}
