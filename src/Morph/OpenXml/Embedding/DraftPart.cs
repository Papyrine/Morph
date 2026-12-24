namespace Morph;

/// <summary>A part of a <see cref="WordDraft"/>: its markup, inside its root element, and what that refers to.</summary>
/// <param name="root">The root element's name, without its prefix.</param>
/// <param name="container">The part it stands in, for an element that is no part of its own.</param>
sealed class DraftPart(string root, DraftPart? container = null)
{
    readonly Dictionary<(string Type, string Target), string> relationships = container?.relationships ?? [];

    /// <summary>The root element's name, without its prefix.</summary>
    public string Root { get; } = root;

    /// <summary>What stands in the root element.</summary>
    public StringBuilder Markup { get; } = new();

    /// <summary>The relationships, by what each is to and its type, in the order they were made.</summary>
    public IReadOnlyDictionary<(string Type, string Target), string> Relationships => relationships;

    /// <summary>The id of the relationship to another part, named from this one, or to an address on the web.</summary>
    public string Relate(string type, string target)
    {
        if (!relationships.TryGetValue((type, target), out var id))
        {
            id = "rId" + (relationships.Count + 1);
            relationships.Add((type, target), id);
        }

        return id;
    }
}
