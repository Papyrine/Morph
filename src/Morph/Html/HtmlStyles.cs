/// <summary>
/// What CSS says of a page's elements: its style sheets' rules, each over those that name the element less closely or
/// stand before it, and the element's own <c>style</c> over them all, but that what is <c>!important</c> is over
/// what is not (Word-probed 2026-12-24; docs/html-import.md, Style sheets).
///
/// The page is gone through once. How far each selector has got, <see cref="HtmlSelector.Reached"/>, is kept as the
/// elements are opened and closed, so that whether an element stands in those a selector names is known without looking
/// at what is around it, and an element costs what the rules that could be its own do, however deep in the page it is.
/// </summary>
sealed class HtmlStyles
{
    // How many times a rule is looked at for an element before what is left of the page is read without its sheets, one
    // that is the element's being worth as many as it takes the time of. A page of 100,000 elements with 200 rules to
    // each comes to half of it; one made to have every rule be of every element would take the square of its length.
    const long maxSteps = 50_000_000;

    const int stepsPerRule = 10;

    // How many styles made of two are kept to be used again. A page of a sheet has some dozens; one of a megabyte made
    // to have another at every rule of every element had two million of them, a gigabyte.
    const int maxMerged = 10_000;

    // The styles read so far, by how they are written, and those made of two: a page says the same ones over and over.
    readonly Dictionary<string, HtmlStyle> read = [];
    readonly Dictionary<(HtmlStyle Under, HtmlStyle Over), HtmlStyle> merged = [];

    // The elements a style sheet says something of.
    readonly Dictionary<IElement, HtmlStyle> styles = [];
    readonly HashSet<IElement> normals = [];
    readonly List<IElement> hidden = [];

    // What is being gone through: the rules of the element at hand, those that name it as one their own stands in, and
    // of the elements still open those that did.
    readonly List<HtmlSelector> matched = [];
    readonly List<(HtmlSelector Selector, int Position)> named = [];
    readonly List<HtmlSelector> reached = [];

    public HtmlStyles(IDocument document)
    {
        if (HtmlStyleSheet.Of(document) is { } sheet)
        {
            Resolve(sheet, document.DocumentElement);
        }
    }

    /// <summary>How many times a rule was looked at for an element.</summary>
    public long Steps { get; private set; }

    /// <summary>How many styles made of two are kept to be used again.</summary>
    public int Merges => merged.Count;

    /// <summary>
    /// What the rules for <c>body</c> say, by that name and no other. Of all that is said around a table it is what
    /// reaches the text in it: Word gives a cell what <c>body { … }</c> says, a nested table's too, and nothing of an
    /// <c>html { … }</c>, a <c>body.report { … }</c> or a <c>&lt;body style&gt;</c>.
    /// </summary>
    public HtmlStyle Body { get; private set; } = HtmlStyle.None;

    /// <summary>The elements that style sheets have not be shown, but for those in another.</summary>
    public IReadOnlyList<IElement> Hidden => hidden;

    /// <summary>What is said of an element.</summary>
    public HtmlStyle Of(IElement element) =>
        styles.TryGetValue(element, out var style) ? style : Own(element);

    /// <summary>
    /// Whether a paragraph or a heading is one Word makes the document's Normal of rather than HTML's own: one that a
    /// rule names by its type alone, as standing in another element (<c>.report p { … }</c>). It keeps no
    /// <c>&lt;p&gt;</c> for it that a rule names by a class of its own.
    /// </summary>
    public bool IsNormal(IElement element) => normals.Contains(element);

    HtmlStyle Own(IElement element)
    {
        var text = element.GetAttribute("style");
        if (string.IsNullOrEmpty(text))
        {
            return HtmlStyle.None;
        }

        if (!read.TryGetValue(text, out var style))
        {
            style = HtmlDeclarations.Read(text);
            read.Add(text, style);
        }

        return style;
    }

    HtmlStyle Merged(HtmlStyle under, HtmlStyle over)
    {
        if (ReferenceEquals(under, HtmlStyle.None) ||
            ReferenceEquals(under, over))
        {
            return over;
        }

        if (ReferenceEquals(over, HtmlStyle.None))
        {
            return under;
        }

        if (!merged.TryGetValue((under, over), out var style))
        {
            if (merged.Count == maxMerged)
            {
                merged.Clear();
            }

            style = under.With(over);
            merged.Add((under, over), style);
        }

        return style;
    }

    void Resolve(HtmlStyleSheet sheet, IElement root)
    {
        var open = new Stack<(INodeList Nodes, int Next, int Reached)>();
        Open(root);
        while (Steps < maxSteps &&
               open.TryPop(out var frame))
        {
            if (frame.Next == frame.Nodes.Length)
            {
                while (reached.Count > frame.Reached)
                {
                    sheet.Leave(reached[^1]);
                    reached.RemoveAt(reached.Count - 1);
                }

                continue;
            }

            open.Push(frame with {Next = frame.Next + 1});
            if (frame.Nodes[frame.Next] is IElement {LocalName: not "head"} child)
            {
                Open(child);
            }
        }

        void Open(IElement element)
        {
            Match(sheet, element);
            if (Style(element))
            {
                open.Push((element.ChildNodes, 0, reached.Count));
                foreach (var (selector, position) in named)
                {
                    // An element that says a class twice is still the one element.
                    if (selector.Reached == position)
                    {
                        sheet.Reach(selector);
                        reached.Add(selector);
                    }
                }
            }
        }
    }

    // Finds what names an element.
    void Match(HtmlStyleSheet sheet, IElement element)
    {
        matched.Clear();
        named.Clear();
        var classes = element.ClassName ?? "";
        Match(sheet.OfType(element.LocalName), element, classes);
        if (element.Id is { } id)
        {
            Match(sheet.OfId(id), element, classes);
        }

        CharSpan rest = classes;
        while (HtmlStyleSheet.TakeClass(ref rest) is {IsEmpty: false} name)
        {
            Match(sheet.OfClass(name), element, classes);
        }
    }

    void Match(List<(HtmlSelector Selector, int Position)>? found, IElement element, string classes)
    {
        if (found == null)
        {
            return;
        }

        foreach (var (selector, position) in found)
        {
            Steps++;
            if (selector.Reached != position)
            {
                continue;
            }

            var compound = selector.Compounds[position];
            if (compound.Classes.Count > 1)
            {
                Steps += classes.Length;
            }

            if (Steps > maxSteps)
            {
                return;
            }

            if (!compound.Names(element, classes))
            {
                continue;
            }

            if (position == selector.Compounds.Count - 1)
            {
                Steps += stepsPerRule;
                matched.Add(selector);
            }
            else
            {
                named.Add((selector, position));
            }
        }
    }

    // The rules that name an element by the one thing were found in their order already.
    void SortMatched()
    {
        for (var i = 1; i < matched.Count; i++)
        {
            if (matched[i - 1].Precedence > matched[i].Precedence)
            {
                matched.Sort(static (first, second) => first.Precedence.CompareTo(second.Precedence));
                return;
            }
        }
    }

    // Puts together what the rules found say of an element, and says whether it is shown.
    bool Style(IElement element)
    {
        if (matched.Count == 0)
        {
            return true;
        }

        SortMatched();
        var style = HtmlStyle.None;
        foreach (var selector in matched)
        {
            style = Merged(style, selector.Style);
        }

        switch (element.LocalName)
        {
            case "body":
                foreach (var selector in matched)
                {
                    if (selector.Compounds.Count == 1 &&
                        selector.Subject.IsBareType)
                    {
                        Body = Merged(Body, selector.Style);
                    }
                }

                break;

            case "p" when matched.Exists(_ => _.Subject.Classes.Count > 0):
                break;

            case "p" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6":
                if (matched.Exists(_ => _.Compounds.Count > 1 && _.Subject.IsBareType))
                {
                    normals.Add(element);
                }

                break;
        }

        style = Merged(style, Own(element));
        styles[element] = style;
        if (!style.IsHidden ||
            element.LocalName is "html" or "body")
        {
            return true;
        }

        hidden.Add(element);
        return false;
    }
}
