using OoxmlRun = DocumentFormat.OpenXml.Wordprocessing.Run;
using Unit = ParagraphContent.Unit;

/// <summary>
/// A document's paragraphs and runs, numbered across its stories as <see cref="SourceRuns"/> numbers them,
/// and the fields each paragraph begins in: read once, so that an edit of many paragraphs does not read the
/// document up to each of them again, which over a long one is the square of its length.
///
/// The numbers are of the document as it was read, which is what the places an edit was given are in,
/// however many runs its steps so far have made. A paragraph's units are read from the markup as it is
/// when they are asked for. What fields it begins in does not change under an edit: a field goes whole or
/// not at all.
/// </summary>
sealed class StoryIndex
{
    readonly List<Paragraph> paragraphs = [];
    readonly List<OoxmlRun> runs = [];
    readonly Dictionary<OoxmlRun, int> runOrdinals = [with(ReferenceEqualityComparer.Instance)];

    // For the few that begin in a field, the innermost last.
    readonly Dictionary<Paragraph, bool[]> openFields = [with(ReferenceEqualityComparer.Instance)];

    public StoryIndex(IEnumerable<OpenXmlElement> stories)
    {
        foreach (var root in stories)
        {
            var first = paragraphs.Count;
            var fields = false;
            foreach (var element in root.Descendants())
            {
                switch (element)
                {
                    case Paragraph paragraph:
                        paragraphs.Add(paragraph);
                        break;
                    case OoxmlRun run:
                        runOrdinals[run] = runs.Count;
                        runs.Add(run);
                        break;
                    case FieldChar:
                        fields = true;
                        break;
                }
            }

            if (fields)
            {
                FollowFields(root, first);
            }
        }
    }

    void FollowFields(OpenXmlElement root, int first)
    {
        var fields = new Dictionary<OpenXmlElement, Stack<bool>>(ReferenceEqualityComparer.Instance);
        foreach (var paragraph in paragraphs.Skip(first))
        {
            var story = ParagraphContent.Story(paragraph, root);
            if (!fields.TryGetValue(story, out var open))
            {
                fields[story] = open = new();
            }

            if (open.Count > 0)
            {
                openFields[paragraph] = [.. open.Reverse()];
            }

            ParagraphContent.FollowFields(paragraph, open);
        }
    }

    /// <summary>The paragraph with an ordinal; null for one there is not.</summary>
    public Paragraph? ParagraphAt(int ordinal) =>
        paragraphs.ElementAtOrDefault(ordinal);

    /// <summary>The paragraph a run is in, by the run's ordinal; null for a run there is not.</summary>
    public Paragraph? ParagraphOfRun(int ordinal) =>
        runs.ElementAtOrDefault(ordinal)?.Ancestors<Paragraph>().FirstOrDefault();

    /// <summary>The paragraphs the runs from one ordinal to another are in, in the order they come to them.</summary>
    public List<Paragraph> ParagraphsOfRuns(int first, int last)
    {
        var found = new List<Paragraph>();
        var seen = new HashSet<Paragraph>(ReferenceEqualityComparer.Instance);
        for (var ordinal = Math.Max(first, 0); ordinal <= last && ordinal < runs.Count; ordinal++)
        {
            if (ParagraphOfRun(ordinal) is { } paragraph &&
                seen.Add(paragraph))
            {
                found.Add(paragraph);
            }
        }

        return found;
    }

    /// <summary>A run's ordinal; false for a run the document did not have when it was read.</summary>
    public bool TryOrdinal(OoxmlRun run, out int ordinal) =>
        runOrdinals.TryGetValue(run, out ordinal);

    /// <summary>What a paragraph now holds.</summary>
    public List<Unit> Units(Paragraph paragraph) =>
        ParagraphContent.Read(
            ParagraphContent.Runs(paragraph),
            new(openFields.GetValueOrDefault(paragraph) ?? []),
            cells: true);
}
