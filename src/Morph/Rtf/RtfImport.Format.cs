namespace Morph;

partial class RtfImport
{
    // The most tab stops a paragraph has, Word's own limit
    const int maxTabs = 64;

    // The font of text nothing is said of
    int defaultFont;

    bool widowControl;

    // Text and a paragraph nothing is said of, which are 12pt and single spaced
    RtfCharacter Plain =>
        new()
        {
            Font = defaultFont,
            HighFont = defaultFont,
            Size = 24
        };

    RtfParagraph PlainParagraph =>
        new()
        {
            WidowControl = widowControl
        };

    bool FormatDocument()
    {
        switch (reader.Word)
        {
            case "deff":
                defaultFont = Number;
                state = state with
                {
                    Character = Plain,
                    TextFont = defaultFont
                };
                break;
            case "ansicpg":
                codePage = Number;
                break;
            case "mac":
                codePage = 10000;
                break;
            case "pc":
                codePage = 437;
                break;
            case "pca":
                codePage = 850;
                break;
            case "widowctrl":
                widowControl = IsOn;
                state = state with
                {
                    Paragraph = state.Paragraph with
                    {
                        WidowControl = widowControl
                    }
                };
                break;
            default:
                return false;
        }

        return true;
    }

    bool FormatCharacter()
    {
        var character = state.Character;
        switch (reader.Word)
        {
            case "plain":
                state = state with
                {
                    Character = Plain with
                    {
                        Deleted = character.Deleted
                    },
                    TextFont = defaultFont,
                    FontSlot = null,
                    Complex = false
                };
                return true;
            case "f":
                SetFont();
                return true;
            case "af":
                SetAssociatedFont();
                return true;
            case "loch" or "hich" or "dbch":
                state = state with
                {
                    FontSlot = reader.Word
                };
                return true;
            case "fcs":
                state = state with
                {
                    Complex = Number == 1,
                    FontSlot = null
                };
                return true;
            case "ltrch" or "rtlch":
                state = state with
                {
                    FontSlot = null,
                    Character = character with
                    {
                        RightToLeft = reader.Word == "rtlch"
                    }
                };
                return true;
            case "cs":
                character = character with {Style = Number};
                break;
            case "fs":
                character = character with {Size = Math.Clamp(reader.Parameter ?? 24, 1, 3276)};
                break;
            case "afs":
                character = character with {ComplexSize = Math.Clamp(reader.Parameter ?? 24, 1, 3276)};
                break;
            case "b":
                character = character with {Bold = IsOn};
                break;
            case "ab":
                character = character with {ComplexBold = IsOn};
                break;
            case "i":
                character = character with {Italic = IsOn};
                break;
            case "ai":
                character = character with {ComplexItalic = IsOn};
                break;
            case "caps":
                character = character with {Caps = IsOn};
                break;
            case "scaps":
                character = character with {SmallCaps = IsOn};
                break;
            case "strike":
                character = character with {Strike = IsOn};
                break;
            case "striked":
                character = character with {DoubleStrike = IsOn};
                break;
            case "outl":
                character = character with {Outline = IsOn};
                break;
            case "shad":
                character = character with {Shadow = IsOn};
                break;
            case "embo":
                character = character with {Emboss = IsOn};
                break;
            case "impr":
                character = character with {Imprint = IsOn};
                break;
            case "v":
                character = character with {Hidden = IsOn};
                break;
            case "deleted":
                character = character with {Deleted = IsOn};
                break;
            case "cf":
                character = character with {Color = Number};
                break;
            case "expnd":
                // In quarters of a point
                character = character with {Spacing = Math.Clamp(Number, -6000, 6000) * 5};
                break;
            case "expndtw":
                character = character with {Spacing = Math.Clamp(Number, -31680, 31680)};
                break;
            case "charscalex":
                character = character with {Scale = Math.Clamp(reader.Parameter ?? 100, 1, 600)};
                break;
            case "kerning":
                character = character with {Kerning = Math.Clamp(Number, 0, 3276)};
                break;
            case "up":
                character = character with {Position = Math.Clamp(reader.Parameter ?? 6, 0, 3168)};
                break;
            case "dn":
                character = character with {Position = -Math.Clamp(reader.Parameter ?? 6, 0, 3168)};
                break;
            case "super":
                character = character with {Vertical = IsOn ? "superscript" : null};
                break;
            case "sub":
                character = character with {Vertical = IsOn ? "subscript" : null};
                break;
            case "nosupersub":
                character = character with {Vertical = null};
                break;
            case "highlight":
                character = character with {Highlight = Number};
                break;
            case "chcbpat":
                character = character with {Shading = character.Shading with {Fill = Number}};
                break;
            case "chcfpat":
                character = character with {Shading = character.Shading with {Pattern = Number}};
                break;
            case "chshdng":
                character = character with {Shading = character.Shading with {Percent = Number}};
                break;
            case "ulc":
                character = character with {UnderlineColor = Number};
                break;
            default:
                if (UnderlineOf(reader.Word) is { } underline)
                {
                    character = character with {Underline = IsOn && underline != "none" ? underline : null};
                }
                else if (reader.Word.StartsWith("ch", StringComparison.Ordinal) &&
                         RtfShading.HatchOf(reader.Word[2..]) is { } hatch)
                {
                    character = character with {Shading = character.Shading with {Hatch = hatch}};
                }
                else
                {
                    return false;
                }

                break;
        }

        state = state with
        {
            Character = character
        };
        return true;
    }

    // A font alone is the font of all of the text, but for that of a complex script: Word writes one of East Asian
    // text only beside the others. One after \loch, \hich or \dbch is that of the letters under 128, of those over
    // it, or of the East Asian ones.
    void SetFont()
    {
        var font = Number;
        var character = state.Character;
        character = state.FontSlot switch
        {
            "loch" => character with {Font = font},
            "hich" => character with {HighFont = font},
            "dbch" => character with {EastAsiaFont = font},
            _ => character with
            {
                Font = font,
                HighFont = font,
                EastAsiaFont = look.FontOf(font).Charset is >= 128 and <= 136 ? font : character.EastAsiaFont
            }
        };
        state = state with
        {
            Character = character,
            TextFont = font
        };
    }

    void SetAssociatedFont()
    {
        var font = Number;
        var character = state.Character;
        character = (state.Complex ? null : state.FontSlot) switch
        {
            "loch" => character with {Font = font},
            "hich" => character with {HighFont = font},
            "dbch" => character with {EastAsiaFont = font},
            _ => character with {ComplexFont = font}
        };
        state = state with
        {
            Character = character
        };
    }

    static string? UnderlineOf(string word) =>
        word switch
        {
            "ul" => "single",
            "uld" => "dotted",
            "uldash" => "dash",
            "uldashd" => "dotDash",
            "uldashdd" => "dotDotDash",
            "uldb" => "double",
            "ulhwave" => "wavyHeavy",
            "ulldash" => "dashLong",
            "ulth" => "thick",
            "ulthd" => "dottedHeavy",
            "ulthdash" => "dashedHeavy",
            "ulthdashd" => "dashDotHeavy",
            "ulthdashdd" => "dashDotDotHeavy",
            "ulthldash" => "dashLongHeavy",
            "ululdbwave" => "wavyDouble",
            "ulw" => "words",
            "ulwave" => "wave",
            "ulnone" => "none",
            _ => null
        };

    bool FormatParagraph()
    {
        var format = state.Paragraph;
        switch (reader.Word)
        {
            case "pard":
                format = PlainParagraph;
                break;
            case "s":
                format = format with {Style = Number};
                break;
            case "ql":
                format = format with {Alignment = format.RightToLeft ? "right" : "left"};
                break;
            case "qr":
                // To the right is where a paragraph that runs to the left starts, and OOXML's left
                format = format with {Alignment = format.RightToLeft ? "left" : "right"};
                break;
            case "qc":
                format = format with {Alignment = "center"};
                break;
            case "qj":
                format = format with {Alignment = "both"};
                break;
            case "qd":
                format = format with {Alignment = "distribute"};
                break;
            case "li" or "lin":
                format = format with {Left = Length};
                break;
            case "ri" or "rin":
                format = format with {Right = Length};
                break;
            case "fi":
                format = format with {First = Length};
                break;
            case "sb":
                format = format with {Before = Math.Max(Length, 0)};
                break;
            case "sa":
                format = format with {After = Math.Max(Length, 0)};
                break;
            case "sbauto":
                format = format with {BeforeAuto = Number == 1};
                break;
            case "saauto":
                format = format with {AfterAuto = Number == 1};
                break;
            case "sl":
                format = format with {Line = Length};
                break;
            case "slmult":
                format = format with {LineIsMultiple = Number == 1};
                break;
            case "keep":
                format = format with {KeepLines = IsOn};
                break;
            case "keepn":
                format = format with {KeepNext = IsOn};
                break;
            case "pagebb":
                format = format with {PageBreakBefore = IsOn};
                break;
            case "widctlpar":
                format = format with {WidowControl = IsOn};
                break;
            case "nowidctlpar":
                format = format with {WidowControl = false};
                break;
            case "contextualspace":
                format = format with {Contextual = IsOn};
                break;
            case "rtlpar":
                format = format with {RightToLeft = true};
                break;
            case "ltrpar":
                format = format with {RightToLeft = false};
                break;
            case "noline":
                format = format with {NoLineNumbers = IsOn};
                break;
            case "hyphpar":
                format = format with {NoHyphens = !IsOn};
                break;
            case "outlinelevel":
                format = format with {OutlineLevel = Math.Clamp(Number, 0, 9)};
                break;
            case "ls":
                format = format with {List = Number is > 0 and < oldLists ? Number : 0};
                break;
            case "ilvl":
                format = format with {ListLevel = Math.Clamp(Number, 0, 8)};
                break;
            case "intbl":
                format = format with {Nesting = IsOn ? Math.Max(format.Nesting, 1) : 0};
                break;
            case "itap":
                format = format with {Nesting = Math.Clamp(Number, 0, maxTables)};
                break;
            case "yts":
                format = format with {TableStyle = Number};
                break;
            case "cbpat":
                format = format with {Shading = format.Shading with {Fill = Number}};
                break;
            case "cfpat":
                format = format with {Shading = format.Shading with {Pattern = Number}};
                break;
            case "shading":
                format = format with {Shading = format.Shading with {Percent = Number}};
                break;
            case "tx":
                AddTab(tabKind);
                return true;
            case "tb":
                AddTab("bar");
                return true;
            default:
                if (TabKindOf(reader.Word) is { } kind)
                {
                    tabKind = kind;
                    return true;
                }

                if (TabLeaderOf(reader.Word) is { } leader)
                {
                    tabLeader = leader;
                    return true;
                }

                if (TablePartOf(reader.Word) is var part and not RtfTableParts.None)
                {
                    format = format with {TableParts = format.TableParts | part};
                    break;
                }

                if (RtfShading.HatchOf(reader.Word) is not { } hatch)
                {
                    return false;
                }

                format = format with {Shading = format.Shading with {Hatch = hatch}};
                break;
        }

        state = state with
        {
            Paragraph = format
        };
        return true;
    }

    // What a paper is wide, Word's own limit for an indent, a stop or a space
    int Length => Math.Clamp(Number, -31680, 31680);

    // What the words before a stop say of it
    string tabKind = "left";
    string? tabLeader;

    void AddTab(string kind)
    {
        var tabs = state.Paragraph.Tabs;
        var tab = new RtfTab(Length, kind, tabLeader);
        (tabKind, tabLeader) = ("left", null);
        if (tabs.Count >= maxTabs)
        {
            return;
        }

        state = state with
        {
            Paragraph = state.Paragraph with
            {
                Tabs =
                [
                    .. tabs
                        .Where(_ => _.Position != tab.Position)
                        .Append(tab)
                        .OrderBy(_ => _.Position)
                ]
            }
        };
    }

    static string? TabKindOf(string word) =>
        word switch
        {
            "tqr" => "right",
            "tqc" => "center",
            "tqdec" => "decimal",
            _ => null
        };

    static string? TabLeaderOf(string word) =>
        word switch
        {
            "tldot" => "dot",
            "tlmdot" => "middleDot",
            "tlhyph" => "hyphen",
            "tlul" => "underscore",
            "tlth" => "heavy",
            _ => null
        };

    static RtfTableParts TablePartOf(string word) =>
        word switch
        {
            "tscfirstrow" => RtfTableParts.FirstRow,
            "tsclastrow" => RtfTableParts.LastRow,
            "tscfirstcol" => RtfTableParts.FirstCol,
            "tsclastcol" => RtfTableParts.LastCol,
            "tscbandhorzodd" => RtfTableParts.Band1Horz,
            "tscbandhorzeven" => RtfTableParts.Band2Horz,
            "tscbandvertodd" => RtfTableParts.Band1Vert,
            "tscbandverteven" => RtfTableParts.Band2Vert,
            "tscnwcell" => RtfTableParts.NwCell,
            "tscnecell" => RtfTableParts.NeCell,
            "tscswcell" => RtfTableParts.SwCell,
            "tscsecell" => RtfTableParts.SeCell,
            _ => RtfTableParts.None
        };

    // Which border the words after it are of, by the word that begins it
    string borderWord = "";

    bool FormatBorder()
    {
        var word = reader.Word;
        switch (word)
        {
            case "brdrt" or "brdrl" or "brdrb" or "brdrr" or "brdrbtw" or "box" or "chbrdr" or
                "clbrdrt" or "clbrdrl" or "clbrdrb" or "clbrdrr" or "cldglu" or "cldgll" or
                "trbrdrt" or "trbrdrl" or "trbrdrb" or "trbrdrr" or "trbrdrh" or "trbrdrv" or
                "tsbrdrt" or "tsbrdrl" or "tsbrdrb" or "tsbrdrr" or "tsbrdrh" or "tsbrdrv" or "tsbrdrdgl" or "tsbrdrdgr" or
                "pgbrdrt" or "pgbrdrl" or "pgbrdrb" or "pgbrdrr" or "brdrbar":
                borderWord = word;
                EditBorder(_ => new());
                break;
            case "brdrw":
                EditBorder(_ => _ with {Width = Math.Clamp(Number, 0, 255)});
                break;
            case "brdrcf":
                EditBorder(_ => _ with {Color = Number});
                break;
            case "brsp":
                EditBorder(_ => _ with {Space = Math.Clamp(Number, 0, 620)});
                break;
            case "brdrnone" or "brdrnil" or "brdrtbl":
                EditBorder(_ => _ with {Kind = null});
                break;
            case "brdrth":
                // A single line of twice the width
                EditBorder(_ => _ with {Kind = "thick"});
                break;
            default:
                if (BorderKindOf(word) is not { } kind)
                {
                    return false;
                }

                EditBorder(_ => _ with {Kind = kind});
                break;
        }

        return true;
    }

    // A row's borders are left alone: Word goes by the cells' own, and draws none for a cell that has none in a row
    // that says it has (Word 16, 2026-12-24).
    void EditBorder(Func<RtfBorder, RtfBorder> edit)
    {
        var format = state.Paragraph;
        var cell = Row.Next;
        switch (borderWord)
        {
            case "brdrt":
                format = format with {Top = Edit(format.Top)};
                break;
            case "brdrl":
                format = format with {LeftSide = Edit(format.LeftSide)};
                break;
            case "brdrb":
                format = format with {Bottom = Edit(format.Bottom)};
                break;
            case "brdrr":
                format = format with {RightSide = Edit(format.RightSide)};
                break;
            case "brdrbtw":
                format = format with {Between = Edit(format.Between)};
                break;
            case "box":
                var side = Edit(format.Top);
                format = format with {Top = side, LeftSide = side, Bottom = side, RightSide = side};
                break;
            case "chbrdr":
                state = state with
                {
                    Character = state.Character with {Border = Edit(state.Character.Border)}
                };
                return;
            case "clbrdrt":
                cell = cell with {Top = Edit(cell.Top)};
                break;
            case "clbrdrl":
                cell = cell with {Left = Edit(cell.Left)};
                break;
            case "clbrdrb":
                cell = cell with {Bottom = Edit(cell.Bottom)};
                break;
            case "clbrdrr":
                cell = cell with {Right = Edit(cell.Right)};
                break;
            case "cldglu":
                cell = cell with {Falling = Edit(cell.Falling)};
                break;
            case "cldgll":
                cell = cell with {Rising = Edit(cell.Rising)};
                break;
            default:
                return;
        }

        if (borderWord.StartsWith("cl", StringComparison.Ordinal))
        {
            Row = Row with
            {
                Next = cell
            };
            return;
        }

        state = state with
        {
            Paragraph = format
        };

        RtfBorder Edit(RtfBorder? border) =>
            edit(border ?? new());
    }

    static string? BorderKindOf(string word) =>
        word switch
        {
            "brdrs" or "brdrsh" or "brdrhair" => "single",
            "brdrdb" => "double",
            "brdrdot" => "dotted",
            "brdrdash" => "dashed",
            "brdrdashsm" => "dashSmallGap",
            "brdrdashd" or "brdrdashdot" => "dotDash",
            "brdrdashdd" or "brdrdashdotdot" => "dotDotDash",
            "brdrdashdotstr" => "dashDotStroked",
            "brdrtriple" => "triple",
            "brdrtnthsg" => "thinThickSmallGap",
            "brdrthtnsg" => "thickThinSmallGap",
            "brdrtnthtnsg" => "thinThickThinSmallGap",
            "brdrtnthmg" => "thinThickMediumGap",
            "brdrthtnmg" => "thickThinMediumGap",
            "brdrtnthtnmg" => "thinThickThinMediumGap",
            "brdrtnthlg" => "thinThickLargeGap",
            "brdrthtnlg" => "thickThinLargeGap",
            "brdrtnthtnlg" => "thinThickThinLargeGap",
            "brdrwavy" => "wave",
            "brdrwavydb" => "doubleWave",
            "brdremboss" => "threeDEmboss",
            "brdrengrave" => "threeDEngrave",
            "brdroutset" => "outset",
            "brdrinset" => "inset",
            _ => null
        };
}
