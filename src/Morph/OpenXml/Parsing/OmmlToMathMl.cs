/// <summary>
/// Office Math (<c>m:oMath</c>) as Presentation MathML, for the HTML export to write where layout draws
/// the equation's linear text (<see cref="MathParser"/>). Each OMML structure maps to the MathML element
/// that means the same: a fraction to <c>mfrac</c>, a radical to <c>msqrt</c> or <c>mroot</c>, scripts to
/// <c>msub</c>/<c>msup</c>/<c>msubsup</c>/<c>mmultiscripts</c>, an n-ary operator to <c>munderover</c> or
/// <c>msubsup</c>, a delimiter to fenced <c>mo</c>s, a matrix or equation array to <c>mtable</c>, and an
/// accent, bar, group character or limit to <c>mover</c>/<c>munder</c>. A run's text is split into
/// numbers (<c>mn</c>), identifiers (<c>mi</c>) and operators (<c>mo</c>), as MathML wants it; normal
/// text (<c>m:nor</c>) is <c>mtext</c>. Anything else is read through for what it holds.
/// </summary>
static class OmmlToMathMl
{
    /// <summary>The MathML of one equation: an <c>m:oMath</c>, or each of an <c>m:oMathPara</c>'s lines.</summary>
    public static string Convert(OpenXmlElement math, bool display)
    {
        var builder = new StringBuilder();
        var equations = math.LocalName == "oMathPara"
            ? math.ChildElements.Where(_ => _.LocalName == "oMath").ToList()
            : [math];
        foreach (var equation in equations)
        {
            builder.Append("<math");
            if (display)
            {
                builder.Append(" display=\"block\"");
            }

            builder.Append('>');
            Row(builder, equation);
            builder.Append("</math>");
        }

        return builder.ToString();
    }

    // An element's children as one row.
    static void Row(StringBuilder builder, OpenXmlElement? element)
    {
        if (element == null)
        {
            builder.Append("<mrow></mrow>");
            return;
        }

        builder.Append("<mrow>");
        foreach (var child in element.ChildElements)
        {
            Write(builder, child);
        }

        builder.Append("</mrow>");
    }

    static OpenXmlElement? Child(OpenXmlElement element, string localName) =>
        element.ChildElements.FirstOrDefault(_ => _.LocalName == localName);

    // A property of a structure (its m:*Pr child's m:name/@m:val).
    static string? Property(OpenXmlElement element, string name) =>
        element.ChildElements.FirstOrDefault(_ => _.LocalName.EndsWith("Pr", StringComparison.Ordinal))?
            .ChildElements.FirstOrDefault(_ => _.LocalName == name)?
            .AttributeValue("val");

    // An on/off property: present without a value, or with one that is not off.
    static bool IsOn(OpenXmlElement element, string name)
    {
        var property = element.ChildElements.FirstOrDefault(_ => _.LocalName.EndsWith("Pr", StringComparison.Ordinal))?
            .ChildElements.FirstOrDefault(_ => _.LocalName == name);
        return property != null &&
               property.AttributeValue("val") is null or "1" or "on" or "true";
    }

    static void Operator(StringBuilder builder, string text, string? attributes = null)
    {
        builder.Append("<mo");
        if (attributes != null)
        {
            builder.Append(' ').Append(attributes);
        }

        builder.Append('>').Append(WebUtility.HtmlEncode(text)).Append("</mo>");
    }

    static void Write(StringBuilder builder, OpenXmlElement element)
    {
        switch (element.LocalName)
        {
            case "r":
                WriteRun(builder, element);
                break;
            case "f":
                builder.Append(Property(element, "type") == "noBar" ? "<mfrac linethickness=\"0\">" : "<mfrac>");
                Row(builder, Child(element, "num"));
                Row(builder, Child(element, "den"));
                builder.Append("</mfrac>");
                break;
            case "sSub":
                builder.Append("<msub>");
                Row(builder, Child(element, "e"));
                Row(builder, Child(element, "sub"));
                builder.Append("</msub>");
                break;
            case "sSup":
                builder.Append("<msup>");
                Row(builder, Child(element, "e"));
                Row(builder, Child(element, "sup"));
                builder.Append("</msup>");
                break;
            case "sSubSup":
                builder.Append("<msubsup>");
                Row(builder, Child(element, "e"));
                Row(builder, Child(element, "sub"));
                Row(builder, Child(element, "sup"));
                builder.Append("</msubsup>");
                break;
            case "sPre":
                builder.Append("<mmultiscripts>");
                Row(builder, Child(element, "e"));
                builder.Append("<mprescripts/>");
                Row(builder, Child(element, "sub"));
                Row(builder, Child(element, "sup"));
                builder.Append("</mmultiscripts>");
                break;
            case "rad":
                if (IsOn(element, "degHide") ||
                    Child(element, "deg") is not {HasChildren: true})
                {
                    builder.Append("<msqrt>");
                    Row(builder, Child(element, "e"));
                    builder.Append("</msqrt>");
                }
                else
                {
                    builder.Append("<mroot>");
                    Row(builder, Child(element, "e"));
                    Row(builder, Child(element, "deg"));
                    builder.Append("</mroot>");
                }

                break;
            case "nary":
                WriteNary(builder, element);
                break;
            case "d":
                WriteDelimiter(builder, element);
                break;
            case "func":
                builder.Append("<mrow>");
                Row(builder, Child(element, "fName"));
                Operator(builder, "⁡");
                Row(builder, Child(element, "e"));
                builder.Append("</mrow>");
                break;
            case "limLow":
                builder.Append("<munder>");
                Row(builder, Child(element, "e"));
                Row(builder, Child(element, "lim"));
                builder.Append("</munder>");
                break;
            case "limUpp":
                builder.Append("<mover>");
                Row(builder, Child(element, "e"));
                Row(builder, Child(element, "lim"));
                builder.Append("</mover>");
                break;
            case "acc":
                builder.Append("<mover accent=\"true\">");
                Row(builder, Child(element, "e"));
                Operator(builder, Property(element, "chr") ?? "̂");
                builder.Append("</mover>");
                break;
            case "bar":
                var barBelow = Property(element, "pos") != "top";
                builder.Append(barBelow ? "<munder>" : "<mover>");
                Row(builder, Child(element, "e"));
                Operator(builder, barBelow ? "_" : "¯", "stretchy=\"true\"");
                builder.Append(barBelow ? "</munder>" : "</mover>");
                break;
            case "groupChr":
                var groupAbove = Property(element, "pos") == "top";
                builder.Append(groupAbove ? "<mover>" : "<munder>");
                Row(builder, Child(element, "e"));
                Operator(builder, Property(element, "chr") ?? "⏟", "stretchy=\"true\"");
                builder.Append(groupAbove ? "</mover>" : "</munder>");
                break;
            case "m":
                builder.Append("<mtable>");
                foreach (var row in element.ChildElements.Where(_ => _.LocalName == "mr"))
                {
                    builder.Append("<mtr>");
                    foreach (var cell in row.ChildElements.Where(_ => _.LocalName == "e"))
                    {
                        builder.Append("<mtd>");
                        Row(builder, cell);
                        builder.Append("</mtd>");
                    }

                    builder.Append("</mtr>");
                }

                builder.Append("</mtable>");
                break;
            case "eqArr":
                builder.Append("<mtable>");
                foreach (var line in element.ChildElements.Where(_ => _.LocalName == "e"))
                {
                    builder.Append("<mtr><mtd>");
                    Row(builder, line);
                    builder.Append("</mtd></mtr>");
                }

                builder.Append("</mtable>");
                break;
            case "borderBox":
                builder.Append("<menclose notation=\"box\">");
                Row(builder, Child(element, "e"));
                builder.Append("</menclose>");
                break;
            case "phant":
                if (IsOn(element, "show"))
                {
                    Row(builder, Child(element, "e"));
                }
                else
                {
                    builder.Append("<mphantom>");
                    Row(builder, Child(element, "e"));
                    builder.Append("</mphantom>");
                }

                break;
            default:
                // A property, or a container (m:box, m:e, a nested m:oMath): what it holds, as a row.
                if (!element.LocalName.EndsWith("Pr", StringComparison.Ordinal) &&
                    element.HasChildren)
                {
                    Row(builder, element);
                }

                break;
        }
    }

    // m:nary: a big operator, its limits under and over it (undOvr) or as scripts (subSup).
    static void WriteNary(StringBuilder builder, OpenXmlElement element)
    {
        var symbol = Property(element, "chr") ?? "∫";
        var hideSub = IsOn(element, "subHide");
        var hideSup = IsOn(element, "supHide");
        var integral = symbol is "∫" or "∬" or "∭" or "∮" or "∯" or "∰";
        var underOver = Property(element, "limLoc") is { } location
            ? location == "undOvr"
            : !integral;
        builder.Append("<mrow>");
        var (open, close) = (hideSub, hideSup, underOver) switch
        {
            (true, true, _) => ("", ""),
            (false, true, true) => ("<munder>", "</munder>"),
            (true, false, true) => ("<mover>", "</mover>"),
            (false, false, true) => ("<munderover>", "</munderover>"),
            (false, true, false) => ("<msub>", "</msub>"),
            (true, false, false) => ("<msup>", "</msup>"),
            _ => ("<msubsup>", "</msubsup>")
        };
        builder.Append(open);
        Operator(builder, symbol, "largeop=\"true\"");
        if (!hideSub)
        {
            Row(builder, Child(element, "sub"));
        }

        if (!hideSup)
        {
            Row(builder, Child(element, "sup"));
        }

        builder.Append(close);
        Row(builder, Child(element, "e"));
        builder.Append("</mrow>");
    }

    // m:d: its m:e arguments between fences, divided by its separator.
    static void WriteDelimiter(StringBuilder builder, OpenXmlElement element)
    {
        var begin = Property(element, "begChr") ?? "(";
        var end = Property(element, "endChr") ?? ")";
        var separator = Property(element, "sepChr") ?? "|";
        builder.Append("<mrow>");
        if (begin.Length > 0)
        {
            Operator(builder, begin, "fence=\"true\"");
        }

        var first = true;
        foreach (var argument in element.ChildElements.Where(_ => _.LocalName == "e"))
        {
            if (!first)
            {
                Operator(builder, separator, "separator=\"true\"");
            }

            Row(builder, argument);
            first = false;
        }

        if (end.Length > 0)
        {
            Operator(builder, end, "fence=\"true\"");
        }

        builder.Append("</mrow>");
    }

    // m:r: its text as numbers, identifiers and operators; normal text (m:nor) as mtext. A plain-style
    // (m:sty="p") identifier is upright.
    static void WriteRun(StringBuilder builder, OpenXmlElement run)
    {
        var text = string.Concat(run.ChildElements.Where(_ => _.LocalName == "t").Select(_ => _.InnerText));
        if (text.Length == 0)
        {
            return;
        }

        var properties = run.ChildElements.FirstOrDefault(_ => _.LocalName == "rPr");
        var normalText = properties?.ChildElements.FirstOrDefault(_ => _.LocalName == "nor") is { } normal &&
                         normal.AttributeValue("val") is null or "1" or "on" or "true";
        if (normalText)
        {
            builder.Append("<mtext>").Append(WebUtility.HtmlEncode(text)).Append("</mtext>");
            return;
        }

        var upright = properties?.ChildElements.FirstOrDefault(_ => _.LocalName == "sty")?.AttributeValue("val") == "p";
        var index = 0;
        while (index < text.Length)
        {
            var ch = text[index];
            if (char.IsDigit(ch))
            {
                var start = index;
                while (index < text.Length &&
                       (char.IsDigit(text[index]) || text[index] == '.' && index + 1 < text.Length && char.IsDigit(text[index + 1])))
                {
                    index++;
                }

                builder.Append("<mn>").Append(WebUtility.HtmlEncode(text[start..index])).Append("</mn>");
                continue;
            }

            if (char.IsWhiteSpace(ch))
            {
                index++;
                continue;
            }

            // Upright letters in a row are one name: a function's "sin", a unit's "kg".
            if (upright &&
                char.IsLetter(ch))
            {
                var start = index;
                while (index < text.Length &&
                       char.IsLetter(text[index]))
                {
                    index++;
                }

                builder.Append("<mi mathvariant=\"normal\">").Append(WebUtility.HtmlEncode(text[start..index])).Append("</mi>");
                continue;
            }

            // A surrogate pair (a mathematical alphanumeric) is one identifier.
            var length = char.IsHighSurrogate(ch) && index + 1 < text.Length ? 2 : 1;
            var token = text.Substring(index, length);
            index += length;
            if (char.IsLetter(ch) || char.IsHighSurrogate(ch))
            {
                builder.Append(upright ? "<mi mathvariant=\"normal\">" : "<mi>").Append(WebUtility.HtmlEncode(token)).Append("</mi>");
            }
            else
            {
                Operator(builder, token);
            }
        }
    }
}
