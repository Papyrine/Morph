namespace Morph;

partial class RtfImport
{
    // The styles of each kind by their numbers. 0 is the paragraph style of a paragraph that names none, and no
    // style of the other two kinds.
    readonly Dictionary<int, RtfStyle> styles = [];
    readonly Dictionary<int, RtfStyle> characterStyles = [];
    readonly Dictionary<int, RtfStyle> tableStyles = [];

    // What a paragraph is formatted against in a file that defines no Normal: the look of Word's own, whose font it
    // says all the same.
    RtfStyle WordNormal =>
        new(
            "Normal",
            Plain with
            {
                Font = RtfCharacter.Unsaid,
                HighFont = RtfCharacter.Unsaid
            },
            RtfParagraph.WordNormal);

    // What the file says of the defaults under all of its styles, which Word writes and others leave out
    RtfCharacter? defaultCharacter;
    RtfParagraph? defaultParagraph;

    // A \defchp's or a \defpap's group
    void ReadDefaults(bool isCharacter)
    {
        var outside = state;
        state = new(Plain, PlainParagraph);
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    reader.SkipGroup();
                    break;
                case RtfToken.Word:
                    Format();
                    break;
            }
        }

        if (isCharacter)
        {
            defaultCharacter = state.Character;
        }
        else
        {
            defaultParagraph = state.Paragraph;
        }

        state = outside;
    }

    void ReadStyles()
    {
        var outside = (state, outerRow, nestedRow);
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            if (reader.Token == RtfToken.Open)
            {
                ReadStyle();
            }
        }

        (state, outerRow, nestedRow) = outside;
    }

    void ReadStyle()
    {
        state = new(Plain, PlainParagraph);
        var (of, number) = (styles, 0);
        var name = new ArrayBufferWriter<byte>();
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    // The key it is given by
                    reader.SkipGroup();
                    break;
                case RtfToken.Text or RtfToken.Byte:
                    name.Write(reader.Bytes);
                    break;
                case RtfToken.Word when reader.Word is "s" or "cs" or "ts":
                    of = reader.Word switch
                    {
                        "cs" => characterStyles,
                        "ts" => tableStyles,
                        _ => styles
                    };
                    number = Number;
                    break;
                case RtfToken.Word:
                    Format();
                    break;
            }
        }

        // Its other names are after commas
        var known = EncodingOf(new("")).GetString(name.WrittenSpan);
        var style = new RtfStyle(known.Split(';', ',')[0].Trim(), state.Character, state.Paragraph);
        var parts = state.Paragraph.TableParts;
        if (parts != RtfTableParts.None &&
            of.TryGetValue(number, out var whole))
        {
            whole.Parts[parts] = (style.Character, style.Paragraph);
        }
        else
        {
            of[number] = style;
        }
    }

    void WriteStyles()
    {
        if (facesPages)
        {
            draft.Settings.Markup.Append("<w:evenAndOddHeaders/>");
        }

        var markup = draft.Styles.Markup;
        var character = defaultCharacter ?? Plain;
        var paragraph = defaultParagraph ?? PlainParagraph;
        markup.Append("<w:docDefaults><w:rPrDefault><w:rPr>");
        look.AppendCharacter(markup, character, new());
        markup.Append("</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>");
        look.AppendParagraph(markup, paragraph, new());
        markup.Append("</w:pPr></w:pPrDefault></w:docDefaults>");
        styles.TryAdd(0, WordNormal);
        foreach (var (number, style) in styles)
        {
            Append("paragraph", $"S{number}{(number == 0 ? "\" w:default=\"1" : "")}", style);
            AppendLooks(style.Character, style.Paragraph, character, paragraph);
            markup.Append("</w:style>");
        }

        foreach (var (number, style) in characterStyles)
        {
            Append("character", $"C{number}", style);
            AppendLooks(style.Character, PlainParagraph, Plain, PlainParagraph);
            markup.Append("</w:style>");
        }

        foreach (var (number, style) in tableStyles)
        {
            if (style.IsPlainTable)
            {
                continue;
            }

            Append("table", $"T{number}", style);
            AppendLooks(style.Character, style.Paragraph, character, paragraph);
            foreach (var (parts, part) in style.Parts)
            {
                if (Enum.GetName(parts) is { } name)
                {
                    markup.Append($"""<w:tblStylePr w:type="{char.ToLowerInvariant(name[0])}{name[1..]}">""");
                    AppendLooks(part.Character, part.Paragraph, Plain, part.Paragraph);
                    markup.Append("</w:tblStylePr>");
                }
            }

            markup.Append("</w:style>");
        }

        void Append(string type, string id, RtfStyle style) =>
            markup.Append($"""<w:style w:type="{type}" w:styleId="{id}"><w:name w:val="{MarkupText.Escape(style.Name)}"/>""");

        void AppendLooks(RtfCharacter own, RtfParagraph format, RtfCharacter below, RtfParagraph under)
        {
            markup.Append("<w:pPr>");
            look.AppendParagraph(markup, format, under);
            markup.Append("</w:pPr><w:rPr>");
            look.AppendCharacter(markup, own, below);
            markup.Append("</w:rPr>");
        }
    }
}
