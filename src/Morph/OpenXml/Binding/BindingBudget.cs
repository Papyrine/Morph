/// <summary>
/// How much filling one document's bound controls may come to. The XPath, the XML it reads and how many
/// controls ask it all come from the file, so a few kilobytes could ask for a search of every node from
/// every node, or for one long text a thousand times over. What is left when a budget runs out keeps the
/// text it holds, as it does when Word finds nothing.
/// </summary>
sealed class BindingBudget
{
    /// <summary>The most bytes of XML that are read from the data stores and the placeholders.</summary>
    public const long MaxXml = 32 << 20;

    /// <summary>What is left of them.</summary>
    public long Xml { get; private set; } = MaxXml;

    // A step is a move from one node to the next, or a character of a node's text: 40 million take one or two
    // seconds. A table of 2,000 rows, each asking for four of its own fields by number, takes 16 million.
    long steps = 40_000_000;

    long characters = 8 << 20;
    long pictures = 128 << 20;
    long elements = 500_000;

    public bool HasSteps => steps > 0;

    public bool Step(long count = 1)
    {
        steps -= count;
        return steps > 0;
    }

    /// <summary>Takes a part's XML off what is left.</summary>
    public void TakeXml(long length) =>
        Xml = Math.Max(Xml - length, 0);

    /// <summary>Takes a text to be put in a control off what is left; false when there is no room for it.</summary>
    public bool TakeText(long length) =>
        Take(ref characters, length);

    /// <summary>The same of a picture's base64.</summary>
    public bool TakePicture(long length) =>
        Take(ref pictures, length);

    /// <summary>The same of elements copied into the document.</summary>
    public bool TakeElements(long count) =>
        Take(ref elements, count);

    static bool Take(ref long left, long count)
    {
        if (count > left)
        {
            return false;
        }

        left -= count;
        return true;
    }
}
