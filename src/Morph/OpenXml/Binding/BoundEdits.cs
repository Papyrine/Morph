using W14 = DocumentFormat.OpenXml.Office2010.Word;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

/// <summary>
/// Writes what an edit leaves in a bound content control back to the XML it is bound to, as Word does when
/// the reader leaves the control. The XML is what is shown when the file is next read
/// (<see cref="ContentBindings"/>), so an edit of the control's text alone would be undone by it.
/// </summary>
/// <remarks>
/// Only a control the edit changed is written: one whose text was out of date before keeps its own value.
/// </remarks>
sealed class BoundEdits
{
    readonly WordprocessingDocument document;
    readonly List<(SdtElement Control, SdtProperties Properties, BindingPath Path, string Held)> controls = [];

    BoundEdits(WordprocessingDocument document) =>
        this.document = document;

    /// <summary>The bound controls of the parts an edit may change, or null when there are none.</summary>
    public static BoundEdits? Before(WordprocessingDocument document)
    {
        if (document.MainDocumentPart is not { } main)
        {
            return null;
        }

        var edits = new BoundEdits(document);
        edits.Add(main);
        foreach (var part in main.HeaderParts
                     .Concat<OpenXmlPart>(main.FooterParts)
                     .Concat(new OpenXmlPart?[] {main.FootnotesPart, main.EndnotesPart}.OfType<OpenXmlPart>()))
        {
            // One that is not loaded is only loaded for a control it has: what is loaded is written out again
            if (part.IsRootElementLoaded ||
                Mentions(part, "dataBinding"u8))
            {
                edits.Add(part);
            }
        }

        return edits.controls.Count == 0 ? null : edits;
    }

    void Add(OpenXmlPart part)
    {
        if (part.RootElement is not { } root)
        {
            return;
        }

        foreach (var control in root.Descendants<SdtElement>())
        {
            if (control.SdtProperties is { } properties &&
                BindingPath.Of(properties) is { } path &&
                properties.GetFirstChild<SdtContentPicture>() == null &&
                properties.GetFirstChild<W14.SdtContentCheckBox>() == null &&
                properties.GetFirstChild<W15.SdtRepeatedSection>() == null)
            {
                controls.Add((control, properties, path, Held(control, path)));
            }
        }
    }

    static bool Mentions(OpenXmlPart part, ReadOnlySpan<byte> name)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        var buffer = ArrayPool<byte>.Shared.Rent(32 << 10);
        try
        {
            // The end of each stretch is kept for a name that runs into the next
            var kept = 0;
            for (var read = stream.Read(buffer); read > 0; read = stream.Read(buffer, kept, buffer.Length - kept))
            {
                var length = kept + read;
                if (buffer.AsSpan(0, length).IndexOf(name) >= 0)
                {
                    return true;
                }

                kept = Math.Min(name.Length - 1, length);
                buffer.AsSpan(length - kept, kept).CopyTo(buffer);
            }

            return false;
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    // A control of formatted text is changed by its look too
    static string Held(SdtElement control, BindingPath path)
    {
        if (ContentBindings.ContentOf(control) is not { } content)
        {
            return "";
        }

        return path.IsRich ? ContentBindings.Markup(content.ChildElements) : ContentBindings.HeldText(content);
    }

    /// <summary>Writes those the edit changed.</summary>
    public void Follow()
    {
        DataStoreWriter? writer = null;
        foreach (var (control, properties, path, held) in controls)
        {
            // Not one the edit took out, whose value stays for whatever else shows it
            if (control.Parent == null ||
                control.Ancestors().LastOrDefault() is not OpenXmlPartRootElement ||
                properties.GetFirstChild<ShowingPlaceholder>().IsOn() ||
                Held(control, path) == held)
            {
                continue;
            }

            writer ??= new(document);
            if (writer.ValueOf(path) is { } value &&
                ValueOf(control, properties, path, value) is { } changed &&
                changed != value)
            {
                writer.Write(path, changed);
            }
        }
    }

    // What a control's node says for the control to show what it now holds: the value of the item a list
    // shows, a date as XML spells it, and otherwise the text.
    static string? ValueOf(SdtElement control, SdtProperties properties, BindingPath path, string value)
    {
        if (ContentBindings.ContentOf(control) is not { } content)
        {
            return null;
        }

        if (path.IsRich &&
            ContentBindings.IsFormatted(value))
        {
            return FormattedText.WithBody(value, content);
        }

        var text = ContentBindings.HeldText(content);
        OpenXmlElement? list = properties.GetFirstChild<SdtContentDropDownList>();
        list ??= properties.GetFirstChild<SdtContentComboBox>();
        if (list?.Elements<ListItem>().FirstOrDefault(_ => _.DisplayText?.Value == text) is {Value.Value: { } item})
        {
            return item;
        }

        if (properties.GetFirstChild<SdtContentDate>() is { } date &&
            date.SdtDateMappingType?.Val?.InnerText is var mapping and not "text")
        {
            return BoundDate.Unwrite(text, date.DateFormat?.Val?.Value, date.LanguageId?.Val?.Value, mapping == "date") ?? text;
        }

        return text;
    }
}
