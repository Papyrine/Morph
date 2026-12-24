using System.Xml.XPath;

/// <summary>
/// The XML a document's content controls can show: its custom XML parts, and the three stores Word keeps
/// itself, for the core properties, the company and manager, and a cover page's fields.
/// </summary>
/// <remarks>
/// Both the XPath and the XML it is asked of come from the file. Neither can reach outside it: a part is
/// read with no document type and no resolver, and <c>System.Xml.XPath</c> has only XPath 1.0's own
/// functions, none of which opens anything (<c>document()</c> is XSLT's). A <see cref="BindingBudget"/>
/// bounds what both may cost.
/// </remarks>
sealed class DataStores(WordprocessingDocument document, BindingBudget budget)
{
    public const string CoreId = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}";
    public const string ExtendedId = "{6668398D-A668-4E3E-A5EB-62B293D839F1}";
    public const string CoverPageId = "{55AF091B-3C7A-41E3-B477-F2FDAA23CFDA}";

    const string coreNamespace = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    const string dublinCoreNamespace = "http://purl.org/dc/elements/1.1/";
    const string extendedNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
    const string coverPageNamespace = "http://schemas.microsoft.com/office/2006/coverPageProps";

    // An expression's own depth is limited by the framework, its length is not. Word's own dialogs write
    // paths of a few hundred characters.
    const int maxPath = 8192;

    // Word's own stores hold these elements whatever the file says, each empty where the file has no value
    // for it: a control bound to one of them shows its placeholder, and one bound to any other element
    // (dc:language, Application) keeps its text (Word 16, 2026-12-25).
    static readonly WordStore core = new(
        CoreId,
        "cp",
        "coreProperties",
        coreNamespace,
        [
            ("dc", dublinCoreNamespace, "title"),
            ("dc", dublinCoreNamespace, "subject"),
            ("dc", dublinCoreNamespace, "creator"),
            ("cp", coreNamespace, "keywords"),
            ("dc", dublinCoreNamespace, "description"),
            ("cp", coreNamespace, "category"),
            ("cp", coreNamespace, "contentStatus")
        ]);

    static readonly WordStore extended = new(
        ExtendedId,
        "",
        "Properties",
        extendedNamespace,
        [
            ("", extendedNamespace, "Manager"),
            ("", extendedNamespace, "Company")
        ]);

    static readonly WordStore coverPage = new(
        CoverPageId,
        "",
        "CoverPageProperties",
        coverPageNamespace,
        [
            ("", coverPageNamespace, "PublishDate"),
            ("", coverPageNamespace, "Abstract"),
            ("", coverPageNamespace, "CompanyAddress"),
            ("", coverPageNamespace, "CompanyPhone"),
            ("", coverPageNamespace, "CompanyFax"),
            ("", coverPageNamespace, "CompanyEmail")
        ]);

    List<DataStore>? stores;

    List<DataStore> Stores => stores ??= Find();

    /// <summary>
    /// The text of the first node a binding finds, or null when it finds none, or one that is not text
    /// alone: an element that holds another, a comment or an instruction keeps the control as it is, as do
    /// an XPath that is not one, a prefix no namespace is given for and a function's result.
    /// </summary>
    public string? ValueOf(BindingPath path) =>
        NodeOf(path).Node is { } node ? TextOf(node) : null;

    /// <summary>
    /// The first node a binding finds, a <see cref="BudgetedNavigator"/>, and the store it is in; null when
    /// it finds none.
    /// </summary>
    public (XPathNavigator? Node, DataStore? Store) NodeOf(BindingPath path)
    {
        var (node, _, store) = Select(path, _ => _.MoveNext() ? (_.Current!.Clone(), 1) : (null, 0));
        return (node, store);
    }

    /// <summary>How many nodes a binding finds.</summary>
    public int CountOf(BindingPath path) =>
        Select(path, nodes =>
        {
            var count = 0;
            while (nodes.MoveNext())
            {
                count++;
            }

            return (null, count);
        }).Count;

    // The stores a binding asks, until one has a node for it: the one it names, or every one when it names
    // none, or one the document does not have.
    (XPathNavigator? Node, int Count, DataStore? Store) Select(
        BindingPath path,
        Func<XPathNodeIterator, (XPathNavigator? Node, int Count)> read)
    {
        if (!budget.HasSteps ||
            path.Path.Length > maxPath ||
            Compile(path) is not { } expression)
        {
            return default;
        }

        var named = path.StoreId == null
            ? null
            : Stores.FirstOrDefault(_ => string.Equals(_.Id, path.StoreId, StringComparison.OrdinalIgnoreCase));
        foreach (var store in named == null ? Stores : [named])
        {
            if (store.Document is not { } xml)
            {
                continue;
            }

            try
            {
                var navigator = new BudgetedNavigator(xml.CreateNavigator(), budget);
                var (node, count) = read(navigator.Select(expression));
                if (count > 0)
                {
                    return (node, count, store);
                }
            }
            catch (XPathException)
            {
                return default;
            }
        }

        return default;
    }

    /// <summary>A binding's XPath, or null when it is none, or one that finds no nodes.</summary>
    public static XPathExpression? Compile(BindingPath path)
    {
        try
        {
            var expression = XPathExpression.Compile(path.Path, Prefixes(path.Prefixes));
            return expression.ReturnType == XPathResultType.NodeSet ? expression : null;
        }
        catch (Exception exception) when (exception is XPathException or ArgumentException)
        {
            return null;
        }
    }

    // xmlns:ns0='…' xmlns:ns1='…': the attributes of a start tag, which an XML reader reads
    static XmlNamespaceManager Prefixes(string declarations)
    {
        var manager = new XmlNamespaceManager(new NameTable());
        if (string.IsNullOrWhiteSpace(declarations))
        {
            return manager;
        }

        try
        {
            using var reader = XmlReader.Create(
                new StringReader($"<prefixes {declarations}/>"),
                new()
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null
                });
            reader.MoveToContent();
            while (reader.MoveToNextAttribute())
            {
                if (reader.Prefix == "xmlns")
                {
                    manager.AddNamespace(reader.LocalName, reader.Value);
                }
            }
        }
        catch (XmlException)
        {
            // As when none are given: a path that uses one is then no path
        }

        return manager;
    }

    /// <summary>The text of a node, or null when it is not text alone.</summary>
    public static string? TextOf(XPathNavigator node)
    {
        try
        {
            if (node.NodeType == XPathNodeType.Attribute)
            {
                return node.Value;
            }

            if (node.NodeType != XPathNodeType.Element)
            {
                return null;
            }

            var child = node.Clone();
            if (!child.MoveToFirstChild())
            {
                return "";
            }

            // Text and a CDATA section beside it are one node
            if (child.NodeType is XPathNodeType.Text or XPathNodeType.Whitespace or XPathNodeType.SignificantWhitespace)
            {
                var text = child.Value;
                return child.MoveToNext() ? null : text;
            }

            return null;
        }
        catch (XPathException)
        {
            return null;
        }
    }

    // Word's own come after the document's: a binding that names no store finds its node in the custom XML
    // part it was made for, whatever else has one of that name.
    List<DataStore> Find()
    {
        var found = new List<DataStore>();
        foreach (var part in document.MainDocumentPart?.CustomXmlParts ?? [])
        {
            found.Add(new(IdOf(part), () => Read(part), part));
        }

        AddWords(core, document.CoreFilePropertiesPart);
        AddWords(extended, document.ExtendedFilePropertiesPart);
        if (!found.Any(_ => string.Equals(_.Id, CoverPageId, StringComparison.OrdinalIgnoreCase)))
        {
            AddWords(coverPage, null);
        }

        return found;

        void AddWords(WordStore store, OpenXmlPart? part) =>
            found.Add(new(store.Id, () => store.Read(part == null ? null : Read(part)), part, store));
    }

    // A part's id is its properties part's ds:itemID. Read from its XML and not through the SDK, which
    // would hold the part's tree from then on and write it out again with a live package.
    static string? IdOf(CustomXmlPart part)
    {
        if (part.CustomXmlPropertiesPart is not { } properties)
        {
            return null;
        }

        try
        {
            using var stream = properties.GetStream(FileMode.Open, FileAccess.Read);
            using var reader = XmlReader.Create(stream, Settings(1 << 20));
            reader.MoveToContent();
            while (reader.MoveToNextAttribute())
            {
                if (reader.LocalName == "itemID")
                {
                    return reader.Value.Trim();
                }
            }

            return null;
        }
        catch (Exception exception) when (IsUnreadable(exception))
        {
            return null;
        }
    }

    XPathDocument? Read(OpenXmlPart part)
    {
        try
        {
            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            var bytes = EmbeddedBytes.Read(stream, budget.Xml);
            budget.TakeXml(bytes?.Length ?? budget.Xml);
            if (bytes == null)
            {
                return null;
            }

            // A character of the file can be one byte, and no part declares an entity that grows
            using var reader = XmlReader.Create(new MemoryStream(bytes), Settings(Math.Max(bytes.Length, 1)));
            return new(reader, XmlSpace.Preserve);
        }
        catch (Exception exception) when (IsUnreadable(exception))
        {
            return null;
        }
    }

    /// <summary>How XML out of a file is read: with nothing outside it, and to a limit in characters.</summary>
    public static XmlReaderSettings Settings(long limit) =>
        new()
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = limit
        };

    /// <summary>Whether an exception says a part could not be read.</summary>
    public static bool IsUnreadable(Exception exception) =>
        exception is XmlException or IOException or InvalidDataException;
}
