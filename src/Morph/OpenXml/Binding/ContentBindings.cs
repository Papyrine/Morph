using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using W14 = DocumentFormat.OpenXml.Office2010.Word;
using W15 = DocumentFormat.OpenXml.Office2013.Word;
using OoxmlParagraphProperties = DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties;
using OoxmlRun = DocumentFormat.OpenXml.Wordprocessing.Run;
using OoxmlRunProperties = DocumentFormat.OpenXml.Wordprocessing.RunProperties;
using OoxmlTableCell = DocumentFormat.OpenXml.Wordprocessing.TableCell;
using OoxmlTableCellProperties = DocumentFormat.OpenXml.Wordprocessing.TableCellProperties;

/// <summary>
/// Fills a document's bound content controls (<c>w:dataBinding</c>, <c>w15:dataBinding</c>) with what their
/// data stores hold, as Word does when it opens the file: what stands in the markup is only what Word showed
/// when it saved it, and a program that writes a template's XML part leaves it stale.
/// </summary>
/// <remarks>
/// Measured off Word's XPS of a probe for each rule (Word 16, compatibility mode 15, 2026-12-25). The text of
/// the node takes the place of the control's content wherever the two differ, set in the control's own
/// <c>w:sdtPr/w:rPr</c> over the paragraph's style, whatever look the text it replaces had. Where they are
/// alike nothing changes, so a control the file keeps up to date keeps its look and its runs. An XPath that
/// finds nothing leaves the control as it is.
/// <para>
/// The control's tree is changed, before the parser reads it, so every output shows the same; the runs put in
/// are the parse's own, which the editor's source index leaves unmapped.
/// </para>
/// </remarks>
sealed class ContentBindings(WordprocessingDocument document, BindingBudget budget) : IDisposable
{
    const string main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string word2010 = "http://schemas.microsoft.com/office/word/2010/wordml";

    // An element made of a line break or a tab takes about what so many characters of text do
    const int elementCharacters = 16;

    readonly DataStores stores = new(document, budget);
    readonly PlaceholderParts placeholders = new(document, budget);
    readonly Dictionary<OpenXmlElement, BoundPicture> pictures = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<string, BoundPicture?> picturesRead = new(StringComparer.Ordinal);

    // Loads the formatted text of w15:dataBinding
    PartLoader? loader;

    public BindingBudget Budget => budget;

    /// <summary>The picture a <c>a:blip</c> shows instead of the one it names, if a binding gives it one.</summary>
    public BoundPicture? PictureOf(OpenXmlElement blip) =>
        pictures.GetValueOrDefault(blip);

    /// <summary>
    /// Fills the bound controls under <paramref name="root"/>, whose pictures are <paramref name="host"/>'s.
    /// When <paramref name="restore"/> is given, how to undo each change is added to it.
    /// </summary>
    public void Fill(OpenXmlElement root, OpenXmlPart host, List<Action>? restore)
    {
        var controls = new List<SdtElement>();
        Collect(root, controls);
        foreach (var control in controls)
        {
            Fill(control, host, restore);
        }
    }

    // The controls that stand in no other one. Each is filled before those in it, which its value may replace.
    static void Collect(OpenXmlElement parent, List<SdtElement> controls)
    {
        foreach (var child in parent.ChildElements)
        {
            if (child is SdtElement control)
            {
                controls.Add(control);
                continue;
            }

            if (child.HasChildren)
            {
                Collect(child, controls);
            }
        }
    }

    void Fill(SdtElement control, OpenXmlPart host, List<Action>? restore)
    {
        if (ContentOf(control) is not { } content)
        {
            return;
        }

        if (control.SdtProperties is { } properties &&
            BindingPath.Of(properties) is { } path)
        {
            if (properties.GetFirstChild<W15.SdtRepeatedSection>() != null)
            {
                MatchItems(content, path, new(restore));
            }
            else if (Show(control, properties, content, path, host, new(restore)))
            {
                return;
            }
        }

        Fill(content, host, restore);
    }

    /// <summary>What a control holds.</summary>
    public static OpenXmlElement? ContentOf(SdtElement control) =>
        control.ChildElements.FirstOrDefault(_ => _.LocalName == "sdtContent");

    // True once the control shows its node, false when it is left as it is.
    bool Show(
        SdtElement control,
        SdtProperties properties,
        OpenXmlElement content,
        BindingPath path,
        OpenXmlPart host,
        TreeChanges changes)
    {
        // A row, whose cells no text can stand for: Word refuses a file that binds one with w:dataBinding.
        if (control is not (SdtBlock or SdtRun or SdtCell) ||
            stores.ValueOf(path) is not { } value)
        {
            return false;
        }

        if (properties.GetFirstChild<SdtContentPicture>() != null)
        {
            ShowPicture(content, host, value, changes);
            return false;
        }

        if (properties.GetFirstChild<W14.SdtContentCheckBox>() is { } checkBox)
        {
            return ShowCheckBox(control, content, properties, checkBox, value, changes);
        }

        var isShowing = properties.GetFirstChild<ShowingPlaceholder>().IsOn();
        var text = TextOf(properties, path, value, changes);
        if (text.Length == 0)
        {
            return ShowPlaceholder(control, content, properties, isShowing, changes);
        }

        if (path.IsRich &&
            Formatted(value) is { } blocks)
        {
            return ShowFormatted(control, content, blocks, isShowing, changes);
        }

        if (!isShowing &&
            HeldText(content) == text)
        {
            return false;
        }

        return ShowText(control, content, properties, text, changes);
    }

    // A drop-down list or combo box shows the text of the item the node names by its value, if one does; a
    // date control the date in its format. A line stays a line in a control of several lines and in one of
    // formatted text, and the lines run together in any other.
    static string TextOf(SdtProperties properties, BindingPath path, string value, TreeChanges changes)
    {
        OpenXmlElement? list = properties.GetFirstChild<SdtContentDropDownList>();
        list ??= properties.GetFirstChild<SdtContentComboBox>();
        if (list?.Elements<ListItem>().FirstOrDefault(_ => _.Value?.Value == value) is { } item)
        {
            return item.DisplayText?.Value ?? value;
        }

        if (properties.GetFirstChild<SdtContentDate>() is { } date &&
            date.SdtDateMappingType?.Val?.InnerText != "text" &&
            BoundDate.Read(value) is { } day)
        {
            // What the HTML export's date input is set to
            changes.SetAttribute(date, "w", "fullDate", main, day.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture) + "Z");
            return BoundDate.Write(day, date.DateFormat?.Val?.Value, date.LanguageId?.Val?.Value);
        }

        var lines = value.Replace("\r\n", "\n").Replace('\r', '\n');
        return path.IsRich || properties.GetFirstChild<SdtContentText>()?.MultiLine?.Value == true
            ? lines
            : lines.Replace("\n", "");
    }

    bool ShowText(SdtElement control, OpenXmlElement content, SdtProperties properties, string text, TreeChanges changes)
    {
        var broken = text.Count(_ => _ is '\n' or '\t');
        return budget.TakeText(text.Length + (long) broken * elementCharacters) &&
               Put(control, content, [], [TextRun(text, LookOf(properties))], changes);
    }

    static OoxmlRunProperties? LookOf(SdtProperties properties) =>
        properties.GetFirstChild<OoxmlRunProperties>()?.CloneNode(true) as OoxmlRunProperties;

    static OoxmlRun TextRun(string text, OoxmlRunProperties? look)
    {
        var run = new OoxmlRun();
        if (look != null)
        {
            run.AppendChild(look);
        }

        var from = 0;
        for (var i = 0; i <= text.Length; i++)
        {
            if (i < text.Length &&
                text[i] is not ('\n' or '\t'))
            {
                continue;
            }

            if (i > from)
            {
                run.AppendChild(
                    new Text(text[from..i])
                    {
                        Space = SpaceProcessingModeValues.Preserve
                    });
            }

            if (i < text.Length)
            {
                run.AppendChild<OpenXmlElement>(text[i] == '\n' ? new Break() : new TabChar());
            }

            from = i + 1;
        }

        return run;
    }

    // Blank XML shows the control's placeholder: the text it holds, when that is it, or else the building
    // block it names, in the block's own look. Without one Word leaves five spaces.
    bool ShowPlaceholder(SdtElement control, OpenXmlElement content, SdtProperties properties, bool isShowing, TreeChanges changes)
    {
        if (isShowing &&
            HeldText(content).Length > 0)
        {
            return false;
        }

        var name = properties.GetFirstChild<SdtPlaceholder>()?.DocPartReference?.Val?.Value;
        var part = string.IsNullOrEmpty(name) ? null : placeholders.Named(name);
        if (part?.Blocks is [.., Paragraph last] held &&
            (control is not SdtRun || held.Count == 1) &&
            budget.TakeElements(part.Size))
        {
            // Those before its last paragraph stand as they are, and the last one's text goes in the
            // control's own paragraph.
            return Put(
                control,
                content,
                held.Take(held.Count - 1).Select(_ => _.CloneNode(true)).ToList(),
                Inlines(last).Select(_ => _.CloneNode(true)).ToList(),
                changes);
        }

        return Put(control, content, [], [TextRun("     ", LookOf(properties))], changes);
    }

    static IEnumerable<OpenXmlElement> Inlines(Paragraph paragraph) =>
        paragraph.ChildElements.Where(_ => _ is not OoxmlParagraphProperties);

    // "true" and "1" are checked and all else is not. The mark is the control's own for that state, in its
    // own font; a control in that state already keeps its content.
    static bool ShowCheckBox(
        SdtElement control,
        OpenXmlElement content,
        SdtProperties properties,
        W14.SdtContentCheckBox checkBox,
        string value,
        TreeChanges changes)
    {
        var isChecked = value is "true" or "1";
        if (isChecked == checkBox.IsChecked())
        {
            return false;
        }

        OpenXmlElement? state = isChecked ? checkBox.CheckedState : checkBox.UncheckedState;
        var font = state?.AttributeValue("font") ?? "MS Gothic";
        var mark = int.TryParse(state?.AttributeValue("val"), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var code) && Rune.IsValid(code)
            ? new Rune(code).ToString()
            : isChecked ? "☒" : "☐";
        var look = LookOf(properties) ?? new();
        look.RunFonts = new()
        {
            Ascii = font,
            HighAnsi = font,
            EastAsia = font,
            ComplexScript = font,
            Hint = FontTypeHintValues.EastAsia
        };
        if (!Put(control, content, [], [TextRun(mark, look)], changes))
        {
            return false;
        }

        // What the HTML export's input is
        if (checkBox.Checked is { } held)
        {
            changes.SetAttribute(held, "w14", "val", word2010, isChecked ? "1" : "0");
        }
        else
        {
            changes.InsertAfter(
                checkBox,
                null,
                new W14.Checked
                {
                    Val = isChecked ? W14.OnOffValues.One : W14.OnOffValues.Zero
                });
        }

        return true;
    }

    // The picture is fitted in the box of the one the control holds, whose anchor, line and effects stay:
    // 80x20 in a 60pt square is 60x15 there, 20x80 is 15x60 and 8x8 is 60x60. Word draws a picture of its own
    // for a blank node, "click here to add a picture"; the picture held stays in Morph.
    void ShowPicture(OpenXmlElement content, OpenXmlPart host, string value, TreeChanges changes)
    {
        if (content.Descendants<A.Blip>().FirstOrDefault() is not { } blip ||
            content.Descendants<DW.Extent>().FirstOrDefault() is not {Cx.Value: > 0, Cy.Value: > 0} extent ||
            PictureIn(value) is not { } picture ||
            IsHeld(blip, host, picture))
        {
            return;
        }

        var scale = Math.Min(extent.Cx.Value / picture.WidthPoints, extent.Cy.Value / picture.HeightPoints);
        var width = Emus(picture.WidthPoints);
        var height = Emus(picture.HeightPoints);
        SetSize(extent);
        foreach (var held in content.Descendants<A.Extents>())
        {
            SetSize(held);
        }

        foreach (var crop in content.Descendants<A.SourceRectangle>().ToList())
        {
            changes.Remove(crop);
        }

        pictures[blip] = picture;
        return;

        string Emus(double points) =>
            Math.Max((long) Math.Round(points * scale), 1).ToString(CultureInfo.InvariantCulture);

        void SetSize(OpenXmlElement size)
        {
            changes.SetAttribute(size, "", "cx", "", width);
            changes.SetAttribute(size, "", "cy", "", height);
        }
    }

    BoundPicture? PictureIn(string value)
    {
        if (value.Length == 0)
        {
            return null;
        }

        if (!picturesRead.TryGetValue(value, out var picture))
        {
            picture = budget.TakePicture(value.Length) ? BoundPicture.Read(value) : null;
            picturesRead[value] = picture;
        }

        return picture;
    }

    static bool IsHeld(A.Blip blip, OpenXmlPart host, BoundPicture picture)
    {
        if (host.PartOrNull(blip.Embed?.Value) is not ImagePart part)
        {
            return false;
        }

        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        return EmbeddedBytes.Read(stream, picture.Data.Length) is { } held &&
               held.AsSpan().SequenceEqual(picture.Data);
    }

    /// <summary>Whether a node's text is formatted text.</summary>
    public static bool IsFormatted(string value) =>
        value.Contains("http://schemas.microsoft.com/office/2006/xmlPackage", StringComparison.Ordinal);

    // The blocks of formatted text a node holds as Flat OPC, which Word writes for a w15:dataBinding, or null
    // when the text is not that: Word then shows it as text, whatever markup it looks like.
    List<OpenXmlElement>? Formatted(string value)
    {
        if (!IsFormatted(value))
        {
            return null;
        }

        try
        {
            using var reader = XmlReader.Create(
                new StringReader(value),
                new()
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null
                });
            if (!reader.ReadToFollowing("document", main))
            {
                return null;
            }

            var root = new ElementStart(reader);
            if (!reader.ReadToDescendant("body", main))
            {
                return null;
            }

            loader ??= new();
            var body = loader.Load(root, _ => _.WriteNode(reader, true)).Body;
            var blocks = body?.ChildElements.Where(_ => _.IsBlock()).ToList();
            return blocks is {Count: > 0} && budget.TakeElements(blocks.Sum(budget.SizeOf)) ? blocks : null;
        }
        catch (Exception exception) when (exception is XmlException or InvalidOperationException)
        {
            return null;
        }
    }

    // Formatted text that names parts of the package it was saved in, a picture or a list, is left out: the
    // control keeps what it holds, which is what Word last showed.
    static bool ShowFormatted(SdtElement control, OpenXmlElement content, List<OpenXmlElement> blocks, bool isShowing, TreeChanges changes)
    {
        if (!isShowing &&
            Markup(content.ChildElements) == Markup(blocks) ||
            ForeignMarkup.Shows(blocks))
        {
            return false;
        }

        foreach (var block in blocks)
        {
            block.Remove();
            ForeignMarkup.Remove(block);
        }

        if (control is SdtRun)
        {
            if (blocks is not [Paragraph paragraph])
            {
                return false;
            }

            var inlines = Inlines(paragraph).ToList();
            foreach (var inline in inlines)
            {
                inline.Remove();
            }

            return Put(control, content, [], inlines, changes);
        }

        var container = BlocksOf(control, content);
        if (container == null)
        {
            return false;
        }

        var held = container.ChildElements.Where(_ => _ is not OoxmlTableCellProperties).ToList();
        if (held.Any(HoldsSection))
        {
            return false;
        }

        Replace(container, held, blocks, changes);
        return true;
    }

    // What a control's blocks stand in: itself, or the cell it is of
    static OpenXmlElement? BlocksOf(SdtElement control, OpenXmlElement content) =>
        control is SdtCell ? content.GetFirstChild<OoxmlTableCell>() : content;

    static bool HoldsSection(OpenXmlElement block) =>
        block is SectionProperties ||
        block.Descendants<SectionProperties>().Any();

    // Puts inlines in the place of a control's content. A control of one paragraph keeps the paragraph and its
    // properties, and one of several is left a plain one; the blocks go before it.
    static bool Put(
        SdtElement control,
        OpenXmlElement content,
        List<OpenXmlElement> blocks,
        List<OpenXmlElement> inlines,
        TreeChanges changes)
    {
        if (control is SdtRun)
        {
            Replace(content, content.ChildElements.Where(IsText).ToList(), inlines, changes);
            return true;
        }

        if (BlocksOf(control, content) is not { } container)
        {
            return false;
        }

        var held = container.ChildElements.Where(_ => _ is not OoxmlTableCellProperties).ToList();
        if (held.Where(_ => _.IsBlock()).ToList() is [Paragraph paragraph])
        {
            Replace(paragraph, paragraph.ChildElements.Where(_ => _ is not OoxmlParagraphProperties && IsText(_)).ToList(), inlines, changes);
            var before = paragraph.PreviousSibling();
            foreach (var block in blocks)
            {
                changes.InsertAfter(container, before, block);
                before = block;
            }

            return true;
        }

        if (held.Any(HoldsSection))
        {
            return false;
        }

        Replace(container, held, [.. blocks, new Paragraph(inlines)], changes);
        return true;
    }

    // Anchors stay where they are, for the links and comments that name them
    static bool IsText(OpenXmlElement element) =>
        element is not (BookmarkStart or BookmarkEnd or CommentRangeStart or CommentRangeEnd);

    static void Replace(OpenXmlElement parent, List<OpenXmlElement> held, List<OpenXmlElement> added, TreeChanges changes)
    {
        var before = held.Count > 0 ? held[0].PreviousSibling() : parent.LastChild;
        foreach (var element in held)
        {
            changes.Remove(element);
        }

        foreach (var element in added)
        {
            changes.InsertAfter(parent, before, element);
            before = element;
        }
    }

    /// <summary>The text a control's content shows, to be compared with its node's.</summary>
    public static string HeldText(OpenXmlElement content)
    {
        var text = new StringBuilder();
        var paragraphs = 0;
        foreach (var element in content.Descendants())
        {
            switch (element)
            {
                case Paragraph:
                    if (paragraphs > 0)
                    {
                        text.Append('\n');
                    }

                    paragraphs++;
                    break;
                case Text held:
                    text.Append(SourceRuns.EffectiveText(held.Text, held.Space?.Value));
                    break;
                case TabChar:
                    text.Append('\t');
                    break;
                case CarriageReturn:
                case Break lineBreak when SourceRuns.IsLineBreak(lineBreak):
                    text.Append('\n');
                    break;
                case NoBreakHyphen:
                    text.Append('‑');
                    break;
            }
        }

        return text.ToString();
    }

    /// <summary>
    /// The text of blocks and the looks set in it, to be compared: unlike plain text, formatted text whose
    /// words the control holds already still gives it its own look.
    /// </summary>
    public static string Markup(IEnumerable<OpenXmlElement> blocks)
    {
        var markup = new StringBuilder();
        var look = "";
        foreach (var element in blocks.SelectMany(_ => _.Descendants().Prepend(_)))
        {
            switch (element)
            {
                case Paragraph paragraph:
                    look = "";
                    markup.Append('\n').Append(paragraph.ParagraphProperties?.InnerXml).Append('\n');
                    break;
                case OoxmlRun run when (run.RunProperties?.InnerXml ?? "") != look:
                    look = run.RunProperties?.InnerXml ?? "";
                    markup.Append('\n').Append(look).Append('\n');
                    break;
                case Text text:
                    markup.Append(text.Text);
                    break;
                case TabChar or Break:
                    markup.Append('\t');
                    break;
            }
        }

        return markup.ToString();
    }

    // A repeating section has an item for each node its XPath finds. Those over the number go, and those
    // missing are copies of the last, bound to their own nodes; an XPath that finds none changes nothing.
    void MatchItems(OpenXmlElement content, BindingPath path, TreeChanges changes)
    {
        var items = content.ChildElements.OfType<SdtElement>()
            .Where(_ => _.SdtProperties?.GetFirstChild<W15.SdtRepeatedSectionItem>() != null)
            .ToList();
        if (items.Count == 0)
        {
            return;
        }

        var count = stores.CountOf(path);
        if (count == 0)
        {
            return;
        }

        foreach (var item in items.Skip(count))
        {
            if (!HoldsSection(item))
            {
                changes.Remove(item);
            }
        }

        if (count <= items.Count)
        {
            return;
        }

        var last = items[^1];
        var size = budget.SizeOf(last);
        OpenXmlElement before = last;
        for (var number = items.Count + 1; number <= count && budget.TakeElements(size); number++)
        {
            var item = last.CloneNode(true);
            ForeignMarkup.RemoveAnchors(item);
            Renumber(item, path.Path, number);
            changes.InsertAfter(content, before, item);
            before = item;
        }
    }

    // A control in an item is bound to its node's own (/list[1]/entry[3]/name[1], in the section of
    // /list[1]/entry), so a copy's says its own number instead.
    static void Renumber(OpenXmlElement item, string section, int number)
    {
        foreach (var binding in item.Descendants().Where(BindingPath.IsBinding).ToList())
        {
            var held = binding.GetAttributes();
            for (var index = 0; index < held.Count; index++)
            {
                var attribute = held[index];
                if (attribute.LocalName != "xpath" ||
                    attribute.Value is not { } path ||
                    !path.StartsWith(section, StringComparison.Ordinal))
                {
                    continue;
                }

                var rest = path.AsSpan(section.Length);
                var end = rest.IndexOf(']');
                if (end > 1 &&
                    rest[0] == '[' &&
                    int.TryParse(rest[1..end], NumberStyles.None, CultureInfo.InvariantCulture, out _))
                {
                    binding.SetAttribute(
                        new(
                            attribute.Prefix,
                            attribute.LocalName,
                            attribute.NamespaceUri,
                            $"{section}[{number}]{rest[(end + 1)..]}"));
                }
            }
        }
    }

    public void Dispose() =>
        loader?.Dispose();
}
