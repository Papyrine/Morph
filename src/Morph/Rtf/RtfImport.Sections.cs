namespace Morph;

partial class RtfImport
{
    // What the file says of every section's page, before the first of them
    RtfSection page = new();

    RtfSection? section;

    // The section's headers and footers, by the word each begins with
    readonly Dictionary<string, string> bands = [];
    bool facesPages;

    // Whether a \footnote's note is at the foot of the page. RTF puts them all at the end of the section unless the
    // file says otherwise, which Word makes endnotes of (Word 16, 2026-12-24).
    bool notesAtFoot;

    int notes;

    RtfSection Section => section ?? page;

    bool FormatSection()
    {
        var known = Section;
        switch (reader.Word)
        {
            case "sectd":
                section = page;
                return true;
            case "ftnbj" or "ftntj" or "sftnbj" or "sftntj":
                notesAtFoot = true;
                return true;
            case "facingp":
                facesPages = IsOn;
                return true;
            case "paperw":
                page = page with {Width = Positive};
                return true;
            case "paperh":
                page = page with {Height = Positive};
                return true;
            case "margl":
                page = page with {Left = Length};
                return true;
            case "margr":
                page = page with {Right = Length};
                return true;
            case "margt":
                page = page with {Top = Length};
                return true;
            case "margb":
                page = page with {Bottom = Length};
                return true;
            case "gutter":
                page = page with {Gutter = Length};
                return true;
            case "landscape":
                page = page with {Landscape = true};
                return true;
            case "pgwsxn":
                known = known with {Width = Positive};
                break;
            case "pghsxn":
                known = known with {Height = Positive};
                break;
            case "marglsxn":
                known = known with {Left = Length};
                break;
            case "margrsxn":
                known = known with {Right = Length};
                break;
            case "margtsxn":
                known = known with {Top = Length};
                break;
            case "margbsxn":
                known = known with {Bottom = Length};
                break;
            case "guttersxn":
                known = known with {Gutter = Length};
                break;
            case "lndscpsxn":
                known = known with {Landscape = true};
                break;
            case "headery":
                known = known with {Header = Length};
                break;
            case "footery":
                known = known with {Footer = Length};
                break;
            case "cols":
                known = known with {Columns = Math.Clamp(reader.Parameter ?? 1, 1, 45)};
                break;
            case "colsx":
                known = known with {ColumnSpacing = Math.Max(Length, 0)};
                break;
            case "linebetcol":
                known = known with {LineBetween = true};
                break;
            case "titlepg":
                known = known with {TitlePage = true};
                break;
            case "sbknone":
                known = known with {Break = "continuous"};
                break;
            case "sbkcol":
                known = known with {Break = "nextColumn"};
                break;
            case "sbkpage":
                known = known with {Break = "nextPage"};
                break;
            case "sbkeven":
                known = known with {Break = "evenPage"};
                break;
            case "sbkodd":
                known = known with {Break = "oddPage"};
                break;
            case "vertalt":
                known = known with {Alignment = null};
                break;
            case "vertalc":
                known = known with {Alignment = "center"};
                break;
            case "vertalj":
                known = known with {Alignment = "both"};
                break;
            case "vertalb":
                known = known with {Alignment = "bottom"};
                break;
            case "pgnrestart":
                known = known with {FirstNumber = known.FirstNumber ?? 1};
                break;
            case "pgnstarts":
                known = known with {FirstNumber = Math.Clamp(Number, 0, 32767)};
                break;
            case "pgndec":
                known = known with {NumberFormat = null};
                break;
            case "pgnucrm":
                known = known with {NumberFormat = "upperRoman"};
                break;
            case "pgnlcrm":
                known = known with {NumberFormat = "lowerRoman"};
                break;
            case "pgnucltr":
                known = known with {NumberFormat = "upperLetter"};
                break;
            case "pgnlcltr":
                known = known with {NumberFormat = "lowerLetter"};
                break;
            default:
                return false;
        }

        section = known;
        return true;
    }

    int Positive => Math.Max(Length, 1);

    // The end of a section, which is the mark of a paragraph too
    void EndSection()
    {
        // One in a header or a note, where there is none
        if (story.Above != null)
        {
            EndParagraph(0);
            return;
        }

        EndParagraph(0, SectionMarkup());
        bands.Clear();
    }

    string SectionMarkup()
    {
        var known = Section;
        var markup = new StringBuilder("<w:sectPr>");
        foreach (var (word, id) in bands)
        {
            var type = word[^1] switch
            {
                'f' => "first",
                'l' => "even",
                _ => "default"
            };
            markup.Append($"""<w:{(word.StartsWith('h') ? "header" : "footer")}Reference w:type="{type}" r:id="{id}"/>""");
        }

        markup.Append($"""<w:type w:val="{known.Break}"/><w:pgSz w:w="{known.Width}" w:h="{known.Height}"{(known.Landscape ? " w:orient=\"landscape\"" : "")}/>""");
        markup.Append($"""<w:pgMar w:top="{known.Top}" w:right="{known.Right}" w:bottom="{known.Bottom}" w:left="{known.Left}" w:header="{known.Header}" w:footer="{known.Footer}" w:gutter="{known.Gutter}"/>""");
        if (known.NumberFormat != null ||
            known.FirstNumber != null)
        {
            markup.Append($"""<w:pgNumType w:fmt="{known.NumberFormat ?? "decimal"}"{(known.FirstNumber is { } first ? $" w:start=\"{first}\"" : "")}/>""");
        }

        markup.Append($"""<w:cols w:num="{known.Columns}" w:space="{known.ColumnSpacing}"{(known.LineBetween ? " w:sep=\"1\"" : "")}/>""");
        if (known.Alignment != null)
        {
            markup.Append($"""<w:vAlign w:val="{known.Alignment}"/>""");
        }

        if (known.TitlePage)
        {
            markup.Append("<w:titlePg/>");
        }

        return markup.Append("</w:sectPr>").ToString();
    }

    // A header or a footer, of the section's own. One of the even pages is there only where the pages face one another.
    bool StartBand(string word)
    {
        if (story.Above != null ||
            (word[^1] == 'l' && !facesPages))
        {
            return false;
        }

        var isHeader = word.StartsWith('h');
        var (part, id) = draft.AddBand(isHeader);
        bands[word is "headerr" or "footerr" ? word[..^1] : word] = id;
        StartStory(new(part, story));
        return true;
    }

    // A note, whose number stands in the text before it as a rule. One without is marked by the text it has there.
    bool StartNote()
    {
        if (story.Above != null)
        {
            return false;
        }

        // Only a \ftnalt says it is an endnote, once the notes are at the foot of the page
        reader.Read();
        var isEndnote = !notesAtFoot || reader is {Token: RtfToken.Word, Word: "ftnalt"};
        reader.Unread();
        var kind = isEndnote ? "endnote" : "footnote";
        var id = ++notes;
        var mark = story.NoteMark;
        story.NoteMark = null;
        var text = state;
        state = state with
        {
            Character = mark ?? state.Character
        };
        AddMark($"""<w:{kind}Reference{(mark == null ? " w:customMarkFollows=\"1\"" : "")} w:id="{id}"/>""");
        state = text;
        var part = isEndnote ? draft.Endnotes : draft.Footnotes;
        part.Markup.Append($"""<w:{kind} w:id="{id}">""");
        StartStory(
            new(part, story)
            {
                Wrapping = $"</w:{kind}>",
                NoteNumber = $"<w:{kind}Ref/>"
            });
        return true;
    }

    void StartStory(RtfStory started)
    {
        story = started;
        state = state with
        {
            Ending = RtfEnding.Story,
            Link = null,
            Paragraph = state.Paragraph with
            {
                Nesting = 0
            }
        };
    }

    // The number of a note: in the note it is written there, and in the text it goes where the note after it is
    // made, in the look it has here
    void AddNoteMark()
    {
        if (story.NoteNumber != null)
        {
            AddMark(story.NoteNumber);
        }
        else
        {
            story.NoteMark = state.Character;
        }
    }
}
