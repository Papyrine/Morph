using static EmbeddedFile;

/// <summary>
/// An RTF file embedded in a document (<c>w:altChunk</c>) prints its content, in the look Word gives it. The lines
/// here are what Word 16 printed of the same files, read off its XPS (2026-12-24).
/// </summary>
public class EmbeddedRtfTests
{
    const string rtf = "application/rtf";

    // The document's text is Calibri 16 in red, 5pt apart, and the file's first font is Georgia.
    static readonly string documentStyles = Defaults(Font("Calibri") + Size(16), After(5)) + Normal(Color("C00000"));

    const string head = @"{\rtf1\ansi\ansicpg1252\deff0" + fonts + colors;
    const string fonts = @"{\fonttbl{\f0\froman\fcharset0 Georgia;}{\f1\fnil\fcharset2 Symbol;}{\f2\fmodern\fcharset0 Courier New;}{\f3\fswiss\fcharset204 Arial Cyr;}{\f4\fnil\fcharset128 MS Gothic;}{\f5\fnil\fcharset238 Arial CE;}}";
    const string colors = @"{\colortbl ;\red255\green0\blue0;\red0\green128\blue0;\red255\green255\blue0;\red0\green0\blue255;}";

    // A cell's borders, 2pt and red
    const string line = @"\clbrdrt\brdrs\brdrw40\brdrcf1\clbrdrl\brdrs\brdrw40\brdrcf1\clbrdrb\brdrs\brdrw40\brdrcf1\clbrdrr\brdrs\brdrw40\brdrcf1";
    const string row = @"\pard\intbl a\cell b\cell\row";

    // What the file says is set directly over the document's own look, and what it does not say is the document's:
    // text of no paragraph properties is single spaced with nothing after, as RTF has it.
    [Test]
    public async Task Text_HasTheLookTheFileGivesIt()
    {
        await Prints(
            Host(@"bare text\par second\par"),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 111.1 Georgia 16 C00000 baretext
            1 72.1 129.1 Georgia 16 C00000 second
            1 72.1 148.3 Calibri 16 C00000 after
            """);
        await Prints(
            Host(@"\pard\sa400\sb200\sl480\slmult1\qr\f2\fs40\cf1\b one\b0\par\pard\f0\fs24\cf0 two\par\pard\sl-600\slmult0 exact\par\pard\sl600\slmult0 atleast\par\pard\li720\fi-360\ri1440 indented\par"),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 504.5 118.3 Courier New bold 20 FF0000 one
            1 72.1 181.3 Georgia 16 C00000 two
            1 72.1 208.9 Georgia 16 C00000 exact
            1 72.1 241.4 Georgia 16 C00000 atleast
            1 90.1 259.4 Georgia 16 C00000 indented
            1 72.1 279.2 Calibri 16 C00000 after
            """);
    }

    // A style of the document's by the same name is the document's, one of the file's alone comes with it, and a
    // word that says what the style does says nothing of its own.
    [Test]
    public async Task AStyle_IsTheDocumentsOrComesWithTheFile()
    {
        const string sheet = @"{\stylesheet{\ql\sa100\f0\fs22\cf4 Normal;}{\s1\sb240\sa60\b\f2\fs32 heading 1;}{\s2\ql\sa200\f2\fs30\cf2\sbasedon0 Own Style;}{\s3\qc\f2\fs18 Shared;}{\*\cs10\additive\i\cf1 Strong Own;}}";
        const string text = @"\pard\plain\s0\ql\sa100\f0\fs22\cf4 normal\par\pard\plain\s1\sb240\sa60\b\f2\fs32 head\par\pard\plain\s2\ql\sa200\f2\fs30\cf2 own {\cs10\i\cf1 char} rest\par\pard\plain\s3\qc\f2\fs18 shared\par\pard\plain\s3\ql\f2\fs18\cf1 shareddirect\par\pard\plain\sa500\f0\fs22\cf4 normaldirect\par\pard\plain\ql\sa100\f0\fs22\cf4 last\par";
        var styles = documentStyles + Style("Heading1", "heading 1", run: Size(20)) + Style("Shared", "Shared", run: Size(28));
        await Prints(
            Host(sheet + text, styles),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 112.3 Calibri 16 C00000 normal
            1 72.1 140.5 Calibri 20 C00000 head
            1 72.1 163.3 Courier New 15 008000 owncharrest
            1 72.1 204.2 Calibri 28 C00000 shared
            1 72.1 243.2 Calibri 28 FF0000 shareddirect
            1 72.1 270.8 Calibri 16 C00000 normaldirect
            1 72.1 316.4 Calibri 16 C00000 last
            1 72.1 340.4 Calibri 16 C00000 after
            """);
    }

    [Test]
    [Arguments(@"\b x", "bold")]
    [Arguments(@"\b\b0\i x", "italic")]
    [Arguments(@"\ul x", "Single")]
    [Arguments(@"\uldb x", "Double")]
    [Arguments(@"\ul\ulnone\strike x", "strike")]
    [Arguments(@"\striked1 x", "strike2")]
    [Arguments(@"\caps x", "caps")]
    [Arguments(@"\scaps x", "smallcaps")]
    [Arguments(@"\sub x", "Subscript")]
    [Arguments(@"\super x", "Superscript")]
    [Arguments(@"\super\nosupersub x", "")]
    [Arguments(@"\up10 x", "raised 5")]
    [Arguments(@"\dn10 x", "raised -5")]
    [Arguments(@"\expndtw60 x", "spaced 3")]
    [Arguments(@"\charscalex150 x", "wide 150")]
    [Arguments(@"\highlight3 x", "on FFFF00")]
    [Arguments(@"\chcbpat3 x", "on FFFF00")]
    [Arguments(@"\cb3 x", "")]
    [Arguments(@"\b\cf1\fs40\plain x", "")]
    [Arguments(@"\b\i{\deleted gone}x", "bold italic")]
    public async Task ARunsLook_IsRead(string text, string expected)
    {
        var look = Paragraphs(Host(text + @"\par"))[1].Runs.Single(_ => _.Text == "x").Properties;
        List<string> words = [];
        Add(look.Bold, "bold");
        Add(look.Italic, "italic");
        Add(look.Underline, $"{look.UnderlineStyle}");
        Add(look.Strikethrough, "strike");
        Add(look.DoubleStrikethrough, "strike2");
        Add(look.AllCaps, "caps");
        Add(look.SmallCaps, "smallcaps");
        Add(look.VerticalAlignment != VerticalRunAlignment.Baseline, $"{look.VerticalAlignment}");
        Add(look.BaselineShiftPoints != 0, $"raised {look.BaselineShiftPoints}");
        Add(look.CharacterSpacingPoints != 0, $"spaced {look.CharacterSpacingPoints}");
        Add(look.CharacterScalePercent != 100, $"wide {look.CharacterScalePercent}");
        Add(look.BackgroundColorHex != null, $"on {look.BackgroundColorHex}");
        await Assert.That(string.Join(' ', words)).IsEqualTo(expected);

        void Add(bool holds, string word)
        {
            if (holds)
            {
                words.Add(word);
            }
        }
    }

    // Letters are by name, by their number in Unicode with what stands in for it after them, or in the code page of
    // the character set their font names.
    [Test]
    [Arguments(@"nb\~sp soft\-hy nb\_hy em\emdash en\endash bul\bullet lq\lquote rq\rquote ldq\ldblquote rdq\rdblquote a\{b\}c\\d", "nb\u00A0sp soft\u00ADhy nb\u2011hy em—en–bul•lq‘rq’ldq“rdq”a{b}c\\d")]
    [Arguments(@"\uc1 a\u233?b\u8364\'80c {\uc0\u1055 x}{\uc2\u12354\'82\'a0y} \u55357?\u56832?z", "aéb€c Пxあy 😀z")]
    [Arguments(@"\'e9\'80 {\f3\'cf\'f0\'e8\'e2\'e5\'f2} {\f4\'93\'fa\'96\'7b} {\f5\'e8\'9a}", "é€ Привет 日本 čš")]
    [Arguments("one\\\ntwo\\\r\nthree\r\nfour", "one|two|threefour")]
    [Arguments(@"kept{\deleted gone}{\revised new}", "keptnew")]
    [Arguments(@"{\info{\title hidden}{\author me}}{\*\generator Riched20;}{\*\unknown dest {\b nested}}{\unknownword kept} \unknownword2 text{\xe index}{\comment c}", "kept textindex")]
    [Arguments(@"{\upr{plain \'e9}{\*\ud{unicode \u8364 ?}}}{\*\htmltag <b>}", "unicode €")]
    [Arguments(@"{\field{\*\fldinst HYPERLINK ""http://example.com/""}{\fldrslt link}} {\field{\*\fldinst DATE}{\fldrslt then}} {\field{\*\fldinst {REF x }{\field{\*\fldinst PAGE}{\fldrslt 5}}}{\fldrslt nested}}", "link then nested")]
    public async Task Letters_AreRead(string text, string expected) =>
        await Assert.That(Between(Host(text + @"\par"))).IsEqualTo(expected);

    // The file's own code page, for text whose font names no character set. Word goes by that of the Windows it
    // runs on instead.
    [Test]
    [Arguments(@"{\rtf1\ansi\ansicpg1251\deff0{\fonttbl{\f0 Georgia;}}\'cf\'f0\'e8\'e2\'e5\'f2\par}", "Привет")]
    [Arguments(@"{\rtf1\mac\deff0{\fonttbl{\f0 Georgia;}}\'8e\par}", "é")]
    [Arguments(@"{\rtf1\pc\deff0{\fonttbl{\f0 Georgia;}}\'82\par}", "é")]
    [Arguments(@"{\rtf\ansi\deff0{\fonttbl\f0\froman Georgia;\f1 Arial;}{\f1 old}\par}", "old")]
    [Arguments(@"{\rtf1\ansi no\par end", "no|end")]
    [Arguments(@"{\rtf1\ansi one {\b two\par three", "one two|three")]
    [Arguments(@"{\rtf1\ansi one\par}} two\par}", "one")]
    public async Task AFilesCodePageAndBraces_AreItsOwn(string file, string expected) =>
        await Assert.That(Between(Document(P("before") + Chunk + P("after"), documentStyles, file: Encoding.Latin1.GetBytes(file), fileType: rtf))).IsEqualTo(expected);

    [Test]
    public async Task ABreak_StartsAPage() =>
        await Prints(
            Host(@"one\page two\par\pard\pagebb three\par\pard last\par"),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 111.1 Georgia 16 C00000 one
            2 72.1 86.5 Georgia 16 C00000 two
            3 72.1 86.5 Georgia 16 C00000 three
            3 72.1 104.5 Georgia 16 C00000 last
            3 72.1 124.3 Calibri 16 C00000 after
            """);

    // A file of several sections has pages of its own between the document's, with their headers and footers. One
    // on a page of another size does not go on down the page before.
    [Test]
    public async Task Sections_AreTheFiles()
    {
        await Prints(
            Host(@"\sectd{\header\pard HEADER\par}{\footer\pard FOOTER\par}first\par\sect\sectd second\par", section: ""),
            """
            1 72.1 49.8 Georgia 16 C00000 HEADER
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 111.1 Georgia 16 C00000 first
            1 72.1 803.4 Georgia 16 C00000 FOOTER
            2 72.1 49.8 Georgia 16 C00000 HEADER
            2 72.1 86.5 Georgia 16 C00000 second
            2 72.1 105.7 Calibri 16 C00000 after
            2 72.1 803.4 Georgia 16 C00000 FOOTER
            """);
        await Prints(
            Host(@"\sectd first\par\sect\sectd\sbknone\cols2 second\par\sect\sectd\sbkpage third\par"),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 111.1 Georgia 16 C00000 first
            2 72.1 86.5 Georgia 16 C00000 second
            3 72.1 86.5 Georgia 16 C00000 third
            3 72.1 105.7 Calibri 16 C00000 after
            """);
    }

    // A list of the list table goes by its definition; an old one, or WordPad's, is numbered by what its
    // paragraphs say, and the text a reader that knows no lists is to print in its place is not printed too.
    [Test]
    public async Task Lists_AreNumbered()
    {
        const string table = @"{\*\listtable{\list\listtemplateid1\listsimple{\listlevel\levelnfc0\levelnfcn0\leveljc0\leveljcn0\levelfollow0\levelstartat3\levelspace0\levelindent0{\leveltext\'02\'00.;}{\levelnumbers\'01;}\cf1\fi-360\li720}{\listname ;}\listid99}{\list\listtemplateid2{\listlevel\levelnfc23\levelnfcn23\leveljc0\levelfollow0\levelstartat1{\leveltext\'01\u-3913 ?;}{\levelnumbers;}\f1\fi-360\li1080}{\listname ;}\listid98}}{\*\listoverridetable{\listoverride\listid99\listoverridecount0\ls1}{\listoverride\listid98\listoverridecount0\ls2}}";
        const string items = @"\pard{\listtext 3.\tab}\ls1\ilvl0\fi-360\li720 three\par{\listtext 4.\tab}four\par\pard{\listtext\f1\'b7\tab}\ls2\fi-360\li1080 dot\par\pard last\par";
        await Prints(
            Host(table + items),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 90.1 111.1 Georgia 16 FF0000 3.three
            1 90.1 129.1 Georgia 16 FF0000 4.four
            1 108.1 148.9 Morph Bullets 16 C00000 •dot
            1 72.1 166.9 Georgia 16 C00000 last
            1 72.1 186.2 Calibri 16 C00000 after
            """);
        await Prints(
            Host(@"\viewkind4\uc1\pard\sa200\sl276\slmult1\lang9\f0\fs22 wordpad\par\pard{\pntext\f1\'B7\tab}{\*\pn\pnlvlblt\pnf1\pnindent0{\pntxtb\'B7}}\fi-360\li720\sa200\sl276\slmult1 bullet\par{\pntext\f1\'B7\tab}bullet two\par\pard\sa200\sl276\slmult1\par\pard{\pntext\f0 1.\tab}{\*\pn\pnlvlbody\pnf0\pnindent0\pnstart1\pndec{\pntxta.}}\fi-360\li720 number\par{\pntext\f0 2.\tab}number two\par\pard tail\par"),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 106.9 Georgia 11 C00000 wordpad
            1 90.1 132.1 Morph Bullets 11 C00000 •bullet
            1 90.1 157.3 Morph Bullets 11 C00000 •bullettwo
            1 90.1 205.9 Georgia 11 C00000 1.number
            1 90.1 218.6 Georgia 11 C00000 2.numbertwo
            1 72.1 231.2 Georgia 11 C00000 tail
            1 72.1 249.2 Calibri 16 C00000 after
            """);
    }

    // A row's cells end where it says, its text stands in from the row's start by half the gap between cells, and
    // a border's width is under the text beside it.
    [Test]
    public async Task ATable_StandsWhereItsRowsSay()
    {
        await Tabled(@"\trowd\trgaph108\cellx2000\cellx5000" + row, "77.5 129.1 Georgia 16 C00000 a; 177.5 129.1 Georgia 16 C00000 b; 72.1 147.1 Georgia 16 C00000 y");
        await Tabled(@"\trowd\trgaph200\trleft720\cellx2000\cellx5000" + row, "118.3 129.1 Georgia 16 C00000 a; 182.1 129.1 Georgia 16 C00000 b; 72.1 147.1 Georgia 16 C00000 y");
        await Tabled(
            $@"\trowd\trgaph108\trleft0{line}\clcbpat3\cellx2000{line}\clvertalc\cellx5000\pard\intbl a\cell b\par b2\cell\row",
            "77.5 131.5 Georgia 16 C00000 a; 177.5 131.5 Georgia 16 C00000 b; 177.5 149.5 Georgia 16 C00000 b2; 72.1 169.3 Georgia 16 C00000 y");

        // The row's words after its cells, as Word writes them again and WordPad does not
        await Tabled($@"\pard\intbl a\cell b\cell\trowd\trgaph108\trleft0{line}\cellx2000{line}\cellx5000\row", "77.5 131.5 Georgia 16 C00000 a; 177.5 131.5 Georgia 16 C00000 b; 72.1 151.3 Georgia 16 C00000 y");
    }

    // \trleft is where the first cell's edge is, whatever its border and the document's mode; with \tblind the row is
    // indented as a table of Word's own is, by the outer edge of its border or, before mode 15, by its text (Word 16,
    // 2026-12-25).
    [Test]
    [Arguments(0, "", 77.475, 77.475)]
    [Arguments(40, @"\trleft0", 77.475, 77.475)]
    [Arguments(120, @"\trleft0", 77.475, 77.475)]
    [Arguments(120, @"\trleft720", 113.5, 113.5)]
    [Arguments(40, @"\trleft0\tblind0\tblindtype3", 78.675, 72.075)]
    [Arguments(120, @"\trleft0\tblind0\tblindtype3", 80.475, 72.075)]
    [Arguments(120, @"\trleft720\tblind720\tblindtype3", 116.52, 108.1)]
    [Arguments(120, @"\trleft-108\tblind0\tblindtype3", 80.475, 72.075)]
    [Arguments(120, @"\trleft0\trqr", 242.63, 251.05)]
    [Arguments(0, @"\trleft0\trqr", 245.65, 251.05)]
    [Arguments(120, @"\trleft0\trqc", 161.55, 161.55)]
    public async Task ARowsStart_IsItsCellsEdge(int border, string start, double inMode15, double before)
    {
        var borders = border == 0 ? "" : string.Concat("tlbr".Select(_ => $@"\clbrdr{_}\brdrs\brdrw{border}\brdrcf1"));
        var file = $@"{head}\trowd\trgaph108{start}{borders}\cellx3000{borders}\cellx6000{row}\pard y\par}}";
        foreach (var (mode, expected) in new[] {(12, before), (14, before), (15, inMode15)})
        {
            var docx = Document(P("before") + Chunk + P("after"), file: Encoding.Latin1.GetBytes(file), fileType: rtf, mode: mode);
            var text = Placed(LayOut(docx).Pages[0].Items).SelectMany(_ => _.Runs).First(_ => _.Text == "a");
            await Assert.That((double) text.X).IsEqualTo(expected).Within(0.65).Because($"mode {mode}");
        }
    }

    // Cells joined across are the first's and what the others hold is not printed; those joined down are the top's.
    [Test]
    public async Task JoinedCells_AreOne()
    {
        var file =
            $@"\trowd\trgaph108\trleft0{line}\clvmgf\cellx2000{line}\clmgf\cellx4000{line}\clmrg\cellx6000\pard\intbl a\cell b\cell gone\cell\row" +
            $@"\trowd\trgaph108\trleft0{line}\clvmrg\cellx2000{line}\cellx4000{line}\cellx6000\pard\intbl hidden\cell e\cell f\cell\row";
        await Tabled(
            file,
            "77.5 131.5 Georgia 16 C00000 a; 177.5 131.5 Georgia 16 C00000 b; 177.5 151.3 Georgia 16 C00000 e; 277.5 151.3 Georgia 16 C00000 f; 72.1 171.7 Georgia 16 C00000 y");
        var table = (TableElement) WrappedContent.Parse(Tabled(file)).Elements[2];
        await Assert.That(string.Join(' ', table.Rows.Select(_ => string.Join(',', _.Cells.Select(cell => $"{cell.Properties.GridSpan}{cell.Properties.VerticalMerge}"))))).IsEqualTo("1Restart,2None 1Continue,1None,1None");
    }

    [Test]
    public async Task ACellsPaddingAndColours_AreItsOwn()
    {
        // The words for the left and the top of a cell are the wrong way round, in Word as in what it writes
        var file = $@"\trowd\trgaph108\trpaddl300\trpaddfl3\trpaddt200\trpaddft3\trpaddr100\trpaddfr3\trpaddb100\trpaddfb3{line}\clcbpat3\cellx2000{line}\clpadl600\clpadfl3\clpadt500\clpadft3\cellx5000{row}";
        await Tabled(file, "87.1 161.5 Georgia 16 C00000 a; 197.1 161.5 Georgia 16 C00000 b; 72.1 186.2 Georgia 16 C00000 y");
        var cell = ((TableElement) WrappedContent.Parse(Tabled(file)).Elements[2]).Rows[0].Cells[0];
        await Assert.That($"{cell.Properties.BackgroundColorHex} {cell.Properties.Borders?.Top?.ColorHex} {cell.Properties.Borders?.Top?.WidthPoints}").IsEqualTo("FFFF00 FF0000 2");
    }

    // The paragraph that a reader of older RTF is to print in its place is not printed.
    [Test]
    public async Task ATableInATable_StandsInItsCell()
    {
        var file = $@"\trowd\trgaph108\trleft0{line}\cellx6000\pard\intbl outer\par\pard\intbl\itap2 n1\nestcell n2\nestcell{{\*\nesttableprops\trowd\trgaph108\trleft0{line}\cellx1500{line}\cellx3000\nestrow}}{{\nonesttables\par}}\pard\intbl\itap1 tail\cell\row";
        await Assert.That(WrappedContent.Describe(WrappedContent.Parse(Tabled(file)).Elements)).IsEqualTo("[before] [x] table(outer+tail) [y] [after]");
        var lines = LayOut(Tabled(file)).Pages[0].Items.SelectMany(_ => Placed([_]));
        float[] word = [87.7f, 111.1f, 131.5f, 151.3f, 151.3f, 171.7f, 191.6f, 211.3f];
        foreach (var (line, baseline) in lines.Zip(word))
        {
            await Assert.That(line.Baseline).IsEqualTo(baseline).Within(1);
        }
    }

    // Notes are at the foot of the page only where the file says so; otherwise they are endnotes, as is one that
    // says it is.
    [Test]
    [Arguments(@"\ftnbj ", "", "1", 716.4)]
    [Arguments(@"\ftnbj ", @"\ftnalt", "i", 168.1)]
    [Arguments(@"\fet0 ", "", "i", 168.1)]
    public async Task ANote_StandsWhereTheFileSays(string where, string kind, string mark, double y)
    {
        var docx = Host($@"{where}text{{\super\chftn}}{{\footnote{kind}\pard\plain\f0\fs20 {{\super\chftn}} the note}} more\par");
        await Assert.That(Between(docx)).IsEqualTo($"text{mark} more");
        var note = LayOut(docx).Pages.SelectMany(_ => Placed(_.Items)).Single(_ => string.Concat(_.Runs.Select(run => run.Text)).Contains("the note"));
        await Assert.That(note.Baseline).IsEqualTo((float) y).Within(2);
    }

    // A picture is as large as it is to be, scaled, less what is cut off it; one of no kind is not printed, nor the
    // second of a pair that hold the same.
    [Test]
    [Arguments(@"{\pict\pngblip\picwgoal1200\pichgoal900 PNG}", "60x45")]
    [Arguments(@"{\pict\pngblip\picwgoal1200\pichgoal900\picscalex50\picscaley200 PNG}", "30x90")]
    [Arguments(@"{\pict\pngblip\picwgoal1200\pichgoal900\piccropl600\piccropt300 PNG}", "30x30")]
    [Arguments(@"{\pict\jpegblip\picwgoal1200\pichgoal900 PNG}", "60x45")]
    [Arguments(@"{\pict\picwgoal1200\pichgoal900 PNG}", "")]
    [Arguments(@"{\pict\pngblip\picwgoal1200\pichgoal900 00112233}", "")]
    [Arguments(@"{\*\shppict{\pict{\*\picprop{\sp{\sn shapeType}{\sv 75}}}\pngblip\picwgoal1200\pichgoal900{\*\blipuid 0123456789abcdef}PNG}}{\nonshppict{\pict\pngblip\picwgoal2400\pichgoal900 PNG}}", "60x45")]
    [Arguments(@"{\pict\wmetafile8\picw2117\pich1588\picwgoal1200\pichgoal900 WMF}", "60x45")]
    [Arguments(@"{\pict\wmetafile8\picw2117\pich1588 WMF}", "60x45")]
    [Arguments(@"{\pict\dibitmap0\picw2\pich1\picwgoal1200\pichgoal900 DIB}", "60x45")]
    [Arguments(@"{\field{\*\fldinst INCLUDEPICTURE ""http://example.com/x.png""}{\fldrslt {\pict\pngblip\picwgoal1200\pichgoal900 PNG}}}", "60x45")]
    public async Task APicture_IsPrinted(string picture, string size)
    {
        var docx = Host(
            "x" + picture
                .Replace("PNG", Convert.ToHexStringLower(png).Insert(40, "\r\n"))
                .Replace("WMF", Convert.ToHexString(metafile))
                .Replace("DIB", Convert.ToHexString(bitmap)) + @"y\par");
        await Assert.That(string.Join(' ', Paragraphs(docx).SelectMany(_ => _.Runs).Where(_ => _.InlineImageData != null).Select(SizeOf))).IsEqualTo(size);
        await Assert.That(Between(docx)?.Replace("\uFFFC", "")).IsEqualTo("xy");
    }

    // What is cut off one is off its picture, a metafile's too, and it is whole in a line of an exact height, where
    // Word cuts one of DrawingML (Word 16's PDF of an EMF and a PNG, 2026-12-25).
    [Test]
    [Arguments("pngblip", "PNG")]
    [Arguments("wmetafile8", "WMF")]
    public async Task APicture_IsCropped_AndNotCutToItsLine(string kind, string data)
    {
        var docx = Host(
            ($@"\pard\sl-600\slmult0 {{\pict\{kind}\picw2117\pich1588\picwgoal1200\pichgoal900\piccropl600\piccropb-300 {data}}}\par")
            .Replace("PNG", Convert.ToHexString(png))
            .Replace("WMF", Convert.ToHexString(metafile)));
        var run = Paragraphs(docx).SelectMany(_ => _.Runs).Single(_ => _.InlineImageData != null);

        await Assert.That(SizeOf(run)).IsEqualTo("30x60");
        await Assert.That(run.InlineImageCrop!.Left).IsEqualTo(0.5);
        await Assert.That(run.InlineImageCrop.Bottom).IsEqualTo(-1 / 3d).Within(1e-4);
        await Assert.That(run.InlineImageUncut).IsTrue();
    }

    // The bytes of a picture may stand in the file as they are, braces, backslashes and all.
    [Test]
    public async Task APictureInBytes_IsPrinted()
    {
        byte[] file = [.. Encoding.Latin1.GetBytes($@"{head}x{{\pict\pngblip\picwgoal1200\pichgoal900\bin{png.Length} "), .. png, .. "}y\\par}"u8];
        var docx = Document(P("before") + Chunk + P("after"), documentStyles, file: file, fileType: rtf);
        var picture = Paragraphs(docx).SelectMany(_ => _.Runs).Single(_ => _.InlineImageData != null);
        await Assert.That(SizeOf(picture)).IsEqualTo("60x45");
        await Assert.That(picture.InlineImageData!.SequenceEqual(png)).IsTrue();
        await Assert.That(Between(docx)?.Replace("\uFFFC", "")).IsEqualTo("xy");
    }

    // A drawing beside the text stands from the page's margins where the file does not say from what, and its
    // properties say so only where its words leave it to them.
    [Test]
    [Arguments("", "272 82 150x80 FFFFFF 000000 0.75")]
    [Arguments(@"\shpbxpage\shpbypage", "200 10 150x80 FFFFFF 000000 0.75")]
    [Arguments(@"\shpbxcolumn\shpbypara", "272 131.1 150x80 FFFFFF 000000 0.75")]
    [Arguments(@"\shpbxcolumn\shpbypara{\sp{\sn posrelh}{\sv 1}}{\sp{\sn posrelv}{\sv 1}}", "272 131.1 150x80 FFFFFF 000000 0.75")]
    [Arguments(@"\shpbxcolumn\shpbxignore\shpbypara\shpbyignore{\sp{\sn posrelh}{\sv 1}}{\sp{\sn posrelv}{\sv 1}}", "200 10 150x80 FFFFFF 000000 0.75")]
    [Arguments(@"\shpbxmargin\shpbymargin{\sp{\sn posh}{\sv 3}}{\sp{\sn posv}{\sv 3}}", "390 640 150x80 FFFFFF 000000 0.75")]
    [Arguments(@"{\sp{\sn fillColor}{\sv 65535}}{\sp{\sn lineColor}{\sv 255}}{\sp{\sn lineWidth}{\sv 38100}}", "272 82 150x80 FFFF00 FF0000 3")]
    [Arguments(@"{\sp{\sn fillOpacity}{\sv 32768}}{\sp{\sn fLine}{\sv 0}}", "272 82 150x80 FFFFFF  ")]
    [Arguments(@"{\sp{\sn rotation}{\sv 1966080}}", "272 82 150x80 FFFFFF 000000 0.75 turned 30")]
    [Arguments(@"{\sp{\sn rotation}{\sv 2949120}}", "307 47 80x150 FFFFFF 000000 0.75 turned 45")]
    [Arguments(@"{\sp{\sn fHidden}{\sv 1}}", "")]
    [Arguments(@"{\sp{\sn shapeType}{\sv 0}}", "")]
    public async Task AShape_StandsBesideTheText(string words, string expected)
    {
        var docx = Host($@"{{\stylesheet{{\snext0 Normal;}}}}\pard\plain x\par{{\shp{{\*\shpinst\shpleft4000\shptop200\shpright7000\shpbottom1800\shpwr3{words}}}{{\shprslt RESULT\par}}}}one line\par y\par");
        var shapes = LayOut(docx).Pages.SelectMany(_ => _.Items).OfType<PlacedShape>().Select(_ => string.Create(
            CultureInfo.InvariantCulture,
            $"{_.X:0.#} {_.Y:0.#} {_.Width:0}x{_.Height:0} {_.Shape.FillColorHex} {_.Shape.LineColorHex} {_.Shape.LineWidthPoints}{(_.Shape.RotationDegrees == 0 ? "" : $" turned {_.Shape.RotationDegrees}")}"));
        await Assert.That(string.Join("; ", shapes)).IsEqualTo(expected);
        await Assert.That(Between(docx)?.Replace("\uFFFC", "")).IsEqualTo("x|one line|y");
    }

    // Its text stands in from its edges, and a picture is another of its properties.
    [Test]
    public async Task AShapesTextAndPicture_AreInIt()
    {
        const string place = @"\shpleft4000\shptop200\shpright7000\shpbottom1800\shpbxcolumn\shpbypara\shpwr3";
        await Prints(
            Host($@"{{\stylesheet{{\snext0 Normal;}}}}\pard\plain x\par{{\shp{{\*\shpinst{place}{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt\pard\plain\fs32 boxed\par}}}}}}one line\par y\par"),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 112.3 Calibri 16 C00000 x
            1 72.1 136.9 Calibri 16 C00000 oneline
            1 279.9 150.1 Calibri 16 C00000 boxed
            1 72.1 161.5 Calibri 16 C00000 y
            1 72.1 186.2 Calibri 16 C00000 after
            """);
        var picture = LayOut(Host($@"\pard x\par{{\shp{{\*\shpinst{place}{{\sp{{\sn shapeType}}{{\sv 75}}}}{{\sp{{\sn pib}}{{\sv {{\pict\pngblip\picwgoal1200\pichgoal900 {Convert.ToHexString(png)}}}}}}}}}}}one\par"))
            .Pages.SelectMany(_ => Images(_.Items)).Single();
        await Assert.That($"{picture.X:0} {picture.Width:0}x{picture.Height:0}").IsEqualTo("272 150x80");
    }

    [Test]
    public async Task AFile_IsReadInACellAndAHeader()
    {
        const string cell = $"<w:tbl><w:tblPr><w:tblW w:w=\"5000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"5000\" w:type=\"dxa\"/></w:tcPr>{Chunk}</w:tc></w:tr></w:tbl>";
        var file = Encoding.Latin1.GetBytes(head + @"\pard one\par two\par}");
        await Prints(
            Document(cell.Replace(Chunk, P("cell") + Chunk + P("end")) + P("after"), documentStyles, file: file, fileType: rtf),
            """
            1 72.7 87.7 Calibri 16 C00000 cell
            1 72.7 111.1 Georgia 16 C00000 one
            1 72.7 129.1 Georgia 16 C00000 two
            1 72.7 148.3 Calibri 16 C00000 end
            1 72.1 172.9 Calibri 16 C00000 after
            """);
        const string withHeader = "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"h1\"/></w:sectPr>";
        var header = Document(P("body"), documentStyles, section: withHeader, headers: [Chunk + P("after")], file: file, fileType: rtf);
        await Assert.That(WrappedContent.Describe(WrappedContent.Parse(header).Header!.Elements)).IsEqualTo("[one] [two] [after]");
    }

    [Test]
    public async Task AnEmptyFile_LeavesAParagraph() =>
        await Assert.That(Between(Host(""))).IsEqualTo("");

    // Cut short anywhere, a file says what it said until there, and the document around it is whole.
    [Test]
    public async Task ADamagedFile_LeavesTheDocumentWhole()
    {
        var good =
            head + $@"{{\stylesheet{{\s1\b head;}}}}{{\*\listtable{{\list{{\listlevel\levelnfc0{{\leveltext\'02\'00.;}}{{\levelnumbers\'01;}}}}\listid9}}}}{{\*\listoverridetable{{\listoverride\listid9\ls1}}}}" +
            $@"\pard\ls1 a\u233?\'e9\par\trowd{line}\cellx2000\cellx5000{row}{{\field{{\*\fldinst PAGE}}{{\fldrslt 1}}}}{{\footnote n}}{{\pict\pngblip 89504e47\bin9 a}}{{\shp{{\*\shpinst\shpright900\shpbottom900{{\sp{{\sn a}}{{\sv 1}}}}{{\shptxt t\par}}}}}}\sect{{\header h\par}}\par}}";
        for (var length = 0; length <= good.Length; length += 3)
        {
            await Whole(good[..length]);
        }

        // Every other one of its braces and words gone or there twice, and its numbers far too large or below nothing
        for (var i = 0; i < good.Length; i += 2)
        {
            if (good[i] is '{' or '}' or '\\')
            {
                await Whole(good.Remove(i, 1));
                await Whole(good.Insert(i, good[i].ToString()));
            }
            else if (char.IsAsciiDigit(good[i]))
            {
                await Whole(good.Insert(i, "99999999999"));
                await Whole(good.Insert(i, "-"));
            }
        }

        static async Task Whole(string file)
        {
            var docx = Document(P("before") + Chunk + P("after"), file: Encoding.Latin1.GetBytes(file), fileType: rtf);
            var paragraphs = Paragraphs(docx);
            await Assert.That((paragraphs[0].Runs.Text(), paragraphs[^1].Runs.Text())).IsEqualTo(("before", "after"));

            // What is read can be laid out too, which takes as long again
            if (file.Length % 4 == 0)
            {
                LayOut(docx);
            }
        }
    }

    // A file nested deeper than any writer's, or that comes to far more than its bytes, is left out.
    [Test]
    public async Task AFileOutOfBounds_IsLeftOut()
    {
        await Assert.That(Between(Host(Nested("{", 900, "}")))).IsEqualTo("deep");
        await Assert.That(Between(Host(Nested("{", 1100, "}")))).IsNull();
        await Assert.That(Between(Host(Nested("{", 200_000, "")))).IsNull();
        await Assert.That(Between(Host(@"\pard\itap2000000000 deep\par"))).IsEqualTo("deep");
        await Assert.That(Between(Host(Nested(@"{\shpgrp{\*\shpinst", 300, "}}") + "x"))).IsEqualTo("x");

        // Each two bytes of it a paragraph that says all this
        var said = string.Concat(Enumerable.Range(1, 60).Select(_ => $@"\tx{_ * 100}"));
        await Assert.That(Between(Host(@"\pard" + said + " " + string.Concat(Enumerable.Repeat("x\\\n", 100_000))))).IsNull();

        static string Nested(string open, int depth, string close) =>
            string.Concat(Enumerable.Repeat(open, depth)) + (open == "{" ? "deep" : "") + string.Concat(Enumerable.Repeat(close, depth));
    }

    static byte[] Host(string text, string? styles = null, string section = Letter) =>
        Document(P("before") + Chunk + P("after"), styles ?? documentStyles, section: section, file: Encoding.Latin1.GetBytes(head + text + "}"), fileType: rtf);

    static byte[] Tabled(string table) =>
        Host($@"\pard x\par{table}\pard y\par");

    // The lines between the ones above and below the table, on the first page
    static async Task Tabled(string table, string expected)
    {
        var lines = expected.Split("; ").Select(_ => $"1 {_}");
        var last = expected.Split(' ')[^5];
        await Prints(
            Tabled(table),
            $"1 72.1 87.7 Calibri 16 C00000 before\n1 72.1 111.1 Georgia 16 C00000 x\n{string.Join('\n', lines)}\n1 72.1 {(double.Parse(last, CultureInfo.InvariantCulture) + 19.4).ToString("0.0", CultureInfo.InvariantCulture)} Calibri 16 C00000 after");
    }

    static string SizeOf(Run picture) =>
        string.Create(CultureInfo.InvariantCulture, $"{picture.InlineImageWidthPoints:0}x{picture.InlineImageHeightPoints:0}");

    static List<ParagraphElement> Paragraphs(byte[] docx) =>
        [.. WrappedContent.Parse(docx).Elements.OfType<ParagraphElement>()];

    // The text of the paragraphs the file made between the document's two, null for none
    static string? Between(byte[] docx)
    {
        var paragraphs = Paragraphs(docx);
        return paragraphs.Count == 2 ? null : string.Join('|', paragraphs[1..^1].Select(_ => _.Runs.Text()));
    }

    static IEnumerable<PlacedImage> Images(IEnumerable<PlacedItem> items) =>
        items.SelectMany(_ => _ switch
        {
            PlacedImage image => [image],
            PlacedClipGroup group => Images(group.Items),
            _ => []
        });

    // A pixel of nothing much
    static readonly byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    // A red rectangle over a window of 100 by 100
    static readonly byte[] metafile = Convert.FromHexString(
        "010009000003240000000100" + "07000000" + "0000" +
        "05000000" + "0B02" + "00000000" + "05000000" + "0C02" + "64006400" +
        "07000000" + "FC02" + "0000" + "FF000000" + "0000" + "04000000" + "2D01" + "0000" +
        "07000000" + "1B04" + "64003200" + "00000000" + "03000000" + "0000");

    // Two pixels of 24 bits as they are in memory, with no file's header
    static readonly byte[] bitmap = Convert.FromHexString("28000000" + "02000000" + "01000000" + "0100" + "1800" + "00000000" + "08000000" + "00000000" + "00000000" + "00000000" + "00000000" + "0000FF0000FF0000");
}
