/// <summary>
/// One of the elements a selector names, <c>td.total</c> in <c>#report td.total</c>: its type, its classes and its id,
/// all of which an element has to have. No case is told apart in any of them, as in Word and in a page of no doctype.
/// </summary>
sealed class HtmlCompound
{
    public string? Type { get; init; }

    public IReadOnlyList<string> Classes { get; init; } = [];

    public IReadOnlyList<string> Ids { get; init; } = [];

    /// <summary>Whether this is of a link alone, <c>:link</c>.</summary>
    public bool IsLink { get; init; }

    /// <summary>Whether this says nothing but the one thing it is found by (<see cref="HtmlStyleSheet"/>).</summary>
    public bool IsOneName { get; init; }

    /// <summary>Whether this names an element by its type and by nothing else.</summary>
    public bool IsBareType => Type != null && IsOneName;

    /// <param name="element">The element.</param>
    /// <param name="classes">Its <c>class</c>.</param>
    public bool Names(IElement element, string classes)
    {
        if (IsOneName)
        {
            return true;
        }

        if (Type != null &&
            !Type.Equals(element.LocalName, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        if (IsLink &&
            !(element.LocalName is "a" or "area" && element.HasAttribute("href")))
        {
            return false;
        }

        foreach (var id in Ids)
        {
            if (!id.Equals(element.Id, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
        }

        foreach (var name in Classes)
        {
            if (!Has(classes, name))
            {
                return false;
            }
        }

        return true;
    }

    static bool Has(CharSpan classes, CharSpan name)
    {
        while (HtmlStyleSheet.TakeClass(ref classes) is {IsEmpty: false} own)
        {
            if (own.Equals(name, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }
}
