using System.Xml.XPath;

/// <summary>
/// A navigator that takes each move an XPath makes, and each character of text it reads, off a
/// <see cref="BindingBudget"/>, and throws once nothing is left: the framework evaluates an expression to
/// its end however long that takes, and <c>//*[//*[//*]]</c> takes the cube of the number of nodes.
/// </summary>
sealed class BudgetedNavigator(XPathNavigator inner, BindingBudget budget) : XPathNavigator
{
    /// <summary>The navigator it moves, which is on the same node.</summary>
    public XPathNavigator Inner => inner;

    void Step(long count = 1)
    {
        if (!budget.Step(count))
        {
            throw new XPathException("The document's data bindings take too long to evaluate.");
        }
    }

    bool Moved(bool moved)
    {
        Step();
        return moved;
    }

    public override string BaseURI => inner.BaseURI;

    public override bool IsEmptyElement => inner.IsEmptyElement;

    public override string LocalName => inner.LocalName;

    public override string Name => inner.Name;

    public override string NamespaceURI => inner.NamespaceURI;

    public override XmlNameTable NameTable => inner.NameTable;

    public override XPathNodeType NodeType => inner.NodeType;

    public override string Prefix => inner.Prefix;

    public override string Value
    {
        get
        {
            var value = inner.Value;
            Step(value.Length + 1);
            return value;
        }
    }

    public override XPathNavigator Clone()
    {
        Step();
        return new BudgetedNavigator(inner.Clone(), budget);
    }

    public override bool IsSamePosition(XPathNavigator other) =>
        other is BudgetedNavigator navigator &&
        Moved(inner.IsSamePosition(navigator.Inner));

    public override XmlNodeOrder ComparePosition(XPathNavigator? navigator)
    {
        Step();
        return inner.ComparePosition(navigator is BudgetedNavigator other ? other.Inner : navigator);
    }

    public override bool MoveTo(XPathNavigator other) =>
        other is BudgetedNavigator navigator &&
        Moved(inner.MoveTo(navigator.Inner));

    public override bool MoveToFirstAttribute() => Moved(inner.MoveToFirstAttribute());

    public override bool MoveToFirstChild() => Moved(inner.MoveToFirstChild());

    public override bool MoveToFirstNamespace(XPathNamespaceScope namespaceScope) => Moved(inner.MoveToFirstNamespace(namespaceScope));

    public override bool MoveToId(string id) => Moved(inner.MoveToId(id));

    public override bool MoveToNext() => Moved(inner.MoveToNext());

    public override bool MoveToNextAttribute() => Moved(inner.MoveToNextAttribute());

    public override bool MoveToNextNamespace(XPathNamespaceScope namespaceScope) => Moved(inner.MoveToNextNamespace(namespaceScope));

    public override bool MoveToParent() => Moved(inner.MoveToParent());

    public override bool MoveToPrevious() => Moved(inner.MoveToPrevious());

}
