/// <summary>
/// A selector of a style sheet's rule: the element it names and those that one has to stand in, <c>#report td.total</c>.
/// </summary>
sealed class HtmlSelector
{
    // More names of one element than a page has a use for.
    const int maxNames = 16;

    readonly List<HtmlCompound> compounds;

    HtmlSelector(List<HtmlCompound> compounds, HtmlStyle style, int order)
    {
        this.compounds = compounds;
        Style = style;
        var ids = 0;
        var classes = 0;
        var types = 0;
        foreach (var compound in compounds)
        {
            ids += compound.Ids.Count;
            classes += compound.Classes.Count + (compound.IsLink ? 1 : 0);
            types += compound.Type == null ? 0 : 1;
        }

        Precedence = Math.Min(ids, 1023L) << 52 | Math.Min(classes, 1023L) << 42 | Math.Min(types, 1023L) << 32 | (uint) order;
    }

    /// <summary>What it names, from the outermost element in.</summary>
    public IReadOnlyList<HtmlCompound> Compounds => compounds;

    /// <summary>What its rule says.</summary>
    public HtmlStyle Style { get; }

    /// <summary>
    /// How closely it names its element, by its ids, its classes and its types, and after that where it stands: of two
    /// that say the same thing of an element the greater is the one that counts.
    /// </summary>
    public long Precedence { get; }

    /// <summary>
    /// How many of the elements it names the one being resolved stands in, taken from the outermost in
    /// (<see cref="HtmlStyles"/>).
    /// </summary>
    public int Reached { get; set; }

    /// <summary>The element it says something of.</summary>
    public HtmlCompound Subject => compounds[^1];

    /// <summary>
    /// Reads a selector, false when there is something in it that is not known. Word knows an element by its type, a
    /// class, its id and a link by <c>:link</c>, and those that stand in others (2026-12-24): not <c>*</c>,
    /// <c>&gt;</c>, <c>+</c>, <c>~</c>, an attribute, nor any of CSS's pseudo-classes and elements but those of a
    /// link and <c>:first-letter</c>, which it takes for ones that nothing is. Two names of one element, <c>.a.b</c>
    /// and <c>#a.b</c>, it knows no more, and those are read here, as is every class of an element where Word has only
    /// its first: a page that says them says nothing that it does not mean.
    /// </summary>
    /// <param name="text">The selector.</param>
    /// <param name="style">What its rule says.</param>
    /// <param name="order">Where it stands among the selectors of the page.</param>
    /// <param name="selector">What was read, null when it is known and nothing is ever of it.</param>
    public static bool TryRead(CharSpan text, HtmlStyle style, int order, out HtmlSelector? selector)
    {
        selector = null;
        var compounds = new List<HtmlCompound>();
        var isOfNone = false;
        text = text.Trim();
        if (text.IsEmpty)
        {
            return false;
        }

        while (!text.IsEmpty)
        {
            var end = text.IndexOfAny(" \t\r\n\f");
            var name = end < 0 ? text : text[..end];
            text = end < 0 ? default : text[end..].TrimStart();
            if (!TryRead(name, out var compound))
            {
                return false;
            }

            if (compound == null)
            {
                isOfNone = true;
                continue;
            }

            compounds.Add(compound);
        }

        if (!isOfNone)
        {
            selector = new(compounds, style, order);
        }

        return true;
    }

    static bool TryRead(CharSpan text, out HtmlCompound? compound)
    {
        compound = null;
        var type = TakeName(ref text);
        List<string>? classes = null;
        List<string>? ids = null;
        var isLink = false;
        var isOfNone = false;
        var names = type.IsEmpty ? 0 : 1;
        while (!text.IsEmpty)
        {
            var mark = text[0];
            text = text[1..];
            var name = TakeName(ref text);
            names++;
            if (name.IsEmpty ||
                names > maxNames)
            {
                return false;
            }

            switch (mark)
            {
                case '.':
                    (classes ??= []).Add(name.ToString());
                    break;

                case '#':
                    (ids ??= []).Add(name.ToString());
                    break;

                case ':' when name.Equals("link", StringComparison.OrdinalIgnoreCase):
                    isLink = true;
                    break;

                case ':' when IsOfNone(name):
                    isOfNone = true;
                    break;

                default:
                    return false;
            }
        }

        if (!isOfNone)
        {
            compound = new()
            {
                Type = type.IsEmpty ? null : type.ToString(),
                Classes = classes ?? [],
                Ids = ids ?? [],
                IsLink = isLink,
                IsOneName = names == 1 && !isLink
            };
        }

        return true;
    }

    // What is of a link under a pointer or one followed before, which no page on paper has, and what is of a part of
    // the text, which is not read.
    static bool IsOfNone(CharSpan pseudo) =>
        pseudo.Equals("visited", StringComparison.OrdinalIgnoreCase) ||
        pseudo.Equals("hover", StringComparison.OrdinalIgnoreCase) ||
        pseudo.Equals("active", StringComparison.OrdinalIgnoreCase) ||
        pseudo.Equals("first-letter", StringComparison.OrdinalIgnoreCase);

    static CharSpan TakeName(ref CharSpan text)
    {
        var length = 0;
        while (length < text.Length &&
               (char.IsAsciiLetterOrDigit(text[length]) || text[length] is '-' or '_' or > '\x7f'))
        {
            length++;
        }

        var name = text[..length];
        text = text[length..];
        return name;
    }
}
