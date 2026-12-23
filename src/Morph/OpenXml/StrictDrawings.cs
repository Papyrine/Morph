using System.Collections.Frozen;

namespace Morph;

/// <summary>
/// What a Strict file's drawings spell differently from a Transitional one's beyond their namespaces, put
/// in Transitional's spelling. Word 16 saving a document as "Strict Open XML Document" writes:
/// <list type="bullet">
/// <item>a shape, a group and a canvas, and everything their schemas hold, in the drawing's own namespace
/// (<c>wp:wsp</c>, <c>wp:wgp</c>, <c>wp:spPr</c>), where a Transitional file has Word 2010's three;</item>
/// <item>a text box's content as <c>wne:txbxContent</c> rather than <c>w:txbxContent</c>;</item>
/// <item>a percentage with its sign (<c>a:lumMod val="50%"</c>), where a Transitional file has thousandths
/// of a percent, or whole percents in a chart.</item>
/// </list>
/// </summary>
static class StrictDrawings
{
    static readonly XNamespace word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    static readonly XNamespace wordExtensions = "http://schemas.microsoft.com/office/word/2006/wordml";
    static readonly XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    static readonly XNamespace drawing2010 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
    static readonly XNamespace shape = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    static readonly XNamespace group = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
    static readonly XNamespace canvas = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
    static readonly XNamespace chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    // Attributes that hold text or a number format, where "50%" is what the author wrote
    static readonly FrozenSet<string> textAttributes = FrozenSet.ToFrozenSet(["name", "descr", "title", "tooltip", "formatCode", "phldrT", "typeface"]);

    /// <summary>
    /// The part with its shapes, text boxes and percentages in Transitional's spelling, or the very string
    /// given when it holds none of them. <paramref name="xml"/> is in the Transitional namespaces already.
    /// </summary>
    public static string Rewrite(string xml)
    {
        if (!xml.Contains("%\"", StringComparison.Ordinal) &&
            !xml.Contains("%<", StringComparison.Ordinal) &&
            !xml.Contains("txbxContent", StringComparison.Ordinal) &&
            !xml.Contains(shape.NamespaceName, StringComparison.Ordinal) &&
            !xml.Contains(group.NamespaceName, StringComparison.Ordinal) &&
            !xml.Contains(canvas.NamespaceName, StringComparison.Ordinal))
        {
            return xml;
        }

        var document = Load(xml);
        var changed = false;

        // Document order, so that a shape's children find the namespace their parent was given
        foreach (var element in document.Descendants())
        {
            if (TransitionalName(element) is { } name && name != element.Name)
            {
                element.Name = name;
                changed = true;
            }

            changed |= RewritePercentages(element);
        }

        return changed ? Save(document) : xml;
    }

    static XName? TransitionalName(XElement element)
    {
        var name = element.Name;
        if (name == wordExtensions + "txbxContent")
        {
            return word + "txbxContent";
        }

        if (name.Namespace != drawing)
        {
            return null;
        }

        return name.LocalName switch
        {
            "wsp" => shape + name.LocalName,
            "wgp" or "grpSp" or "graphicFrame" => group + name.LocalName,
            "wpc" => canvas + name.LocalName,
            _ when element.Parent?.Name.Namespace is { } parent && (parent == shape || parent == group || parent == canvas) =>
                parent + name.LocalName,
            _ => null
        };
    }

    static bool RewritePercentages(XElement element)
    {
        var owner = element.Name.Namespace;

        // wp14:pctPosHOffset, pctWidth and the like: the one place a percentage is an element's text
        if (owner == drawing2010)
        {
            if (element.HasElements ||
                !TryReadPercentage(element.Value, out var text))
            {
                return false;
            }

            element.Value = InThousandths(text);
            return true;
        }

        if (!owner.NamespaceName.StartsWith("http://schemas.openxmlformats.org/drawingml/", StringComparison.Ordinal) &&
            !owner.NamespaceName.StartsWith("http://schemas.microsoft.com/office/drawing/", StringComparison.Ordinal))
        {
            return false;
        }

        var changed = false;
        foreach (var attribute in element.Attributes())
        {
            if (textAttributes.Contains(attribute.Name.LocalName) ||
                !TryReadPercentage(attribute.Value, out var percent))
            {
                continue;
            }

            // A gap's width, an overlap, a hole's size: whole percents in a Transitional chart
            attribute.Value = owner == chart ? Whole(percent) : InThousandths(percent);
            changed = true;
        }

        return changed;
    }

    static bool TryReadPercentage(string value, out double percent)
    {
        percent = 0;
        return value.EndsWith('%') &&
               double.TryParse(value.AsSpan(0, value.Length - 1), NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out percent);
    }

    static string InThousandths(double percent) => Whole(percent * 1000);

    static string Whole(double value) => Math.Round(value).ToString("0", CultureInfo.InvariantCulture);

    static XDocument Load(string xml)
    {
        using var text = new StringReader(xml);
        using var reader = XmlReader.Create(
            text,
            new()
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null
            });
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    static string Save(XDocument document)
    {
        var buffer = new StringBuilder();
        using (var writer = XmlWriter.Create(
                   buffer,
                   new()
                   {
                       // The part is written as UTF-8, and a StringBuilder would declare UTF-16
                       OmitXmlDeclaration = true,
                       NewLineHandling = NewLineHandling.Entitize
                   }))
        {
            document.Save(writer);
        }

        return buffer.ToString();
    }
}
