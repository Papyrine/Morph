/// <summary>
/// The fonts Word 16 borrowed each character from, read off its PDFs (2026-12-22 and 23): beside Calibri
/// and beside Times New Roman, one character of each kind. The first of <see cref="GlyphLenders"/>' list that
/// has the character has to be that font, so a block put out of order, which the search would miss, shows
/// here too.
/// </summary>
public class GlyphLendersTests
{
    [Test]
    [Arguments("Ω", "Calibri", "Cambria")]
    [Arguments("ǽ", "Calibri", "Cambria")]
    [Arguments("ɐ", "Arial", "Times New Roman")]
    [Arguments("Ա", "Sylfaen", "Sylfaen")]
    [Arguments("ש", "Arial", "Times New Roman")]
    [Arguments("न", "Nirmala UI", "Nirmala UI")]
    [Arguments("ส", "Leelawadee UI", "Leelawadee UI")]
    [Arguments("ሃ", "Ebrima", "Ebrima")]
    [Arguments("Ꭰ", "Gadugi", "Gadugi")]
    [Arguments("ᚠ", "Segoe UI Historic", "Segoe UI Historic")]
    [Arguments("※", "MS Gothic", "MS Mincho")]
    [Arguments("‿", "Segoe UI Symbol", "Segoe UI Symbol")]
    [Arguments("⁰", "Cambria Math", "Cambria Math")]
    [Arguments("⇒", "Cambria Math", "Cambria Math")]
    [Arguments("∑", "Cambria Math", "Cambria Math")]
    [Arguments("①", "Cambria Math", "Cambria Math")]
    [Arguments("Ⅳ", "MS Gothic", "MS Mincho")]
    [Arguments("■", "Arial", "Times New Roman")]
    [Arguments("★", "Segoe UI Symbol", "Segoe UI Symbol")]
    [Arguments("✓", "Segoe UI Symbol", "Segoe UI Symbol")]
    [Arguments("❷", "Cambria Math", "Cambria Math")]
    [Arguments("⠿", "Segoe UI Symbol", "Segoe UI Symbol")]
    [Arguments("ⵣ", "Ebrima", "Ebrima")]
    [Arguments("⺀", "Yu Gothic", "Yu Gothic")]
    [Arguments("。", "MS Mincho", "MS Mincho")]
    [Arguments("か", "MS Mincho", "MS Mincho")]
    [Arguments("ㄱ", "Malgun Gothic", "Batang")]
    [Arguments("中", "MS Mincho", "MS Mincho")]
    [Arguments("ꀀ", "Microsoft Yi Baiti", "Microsoft Yi Baiti")]
    [Arguments("가", "Malgun Gothic", "Batang")]
    [Arguments("︰", "Yu Gothic", "Yu Gothic")]
    [Arguments("Ａ", "MS Mincho", "MS Mincho")]
    [Arguments("𝐀", "Cambria Math", "Cambria Math")]
    [Arguments("🂡", "Segoe UI Symbol", "Segoe UI Symbol")]
    [Arguments("𠀀", "MingLiU-ExtB", "MingLiU-ExtB")]
    // A block of nobody's own.
    [Arguments("𐎀", "Sans Serif Collection", "Sans Serif Collection")]
    public async Task The_first_lender_is_Words(string character, string besideSans, string besideSerif)
    {
        var codepoint = char.ConvertToUtf32(character, 0);

        await Assert.That(GlyphLenders.For(codepoint, FontKind.Sans)[0]).IsEqualTo(besideSans);
        await Assert.That(GlyphLenders.For(codepoint, FontKind.Serif)[0]).IsEqualTo(besideSerif);
    }

    [Test]
    public async Task Beside_a_face_of_one_width_letters_are_too() =>
        await Assert.That(GlyphLenders.For('Ω', FontKind.Fixed)[0]).IsEqualTo("Courier New");

    [Test]
    [Arguments("中", true)]
    [Arguments("か", true)]
    [Arguments("한", true)]
    [Arguments("、", true)]
    [Arguments("Ａ", true)]
    [Arguments("𠀀", true)]
    [Arguments("A", false)]
    [Arguments("①", false)]
    [Arguments("■", false)]
    [Arguments("—", false)]
    public async Task East_Asian_characters_are_those_set_in_the_font_named_for_them(string character, bool expected) =>
        await Assert.That(GlyphLenders.IsEastAsian(char.ConvertToUtf32(character, 0))).IsEqualTo(expected);

    [Test]
    [Arguments("Calibri", nameof(FontKind.Sans))]
    [Arguments("Arial", nameof(FontKind.Sans))]
    [Arguments("Times New Roman", nameof(FontKind.Serif))]
    [Arguments("Rockwell", nameof(FontKind.Serif))]
    [Arguments("Comic Sans MS", nameof(FontKind.Serif))]
    [Arguments("Consolas", nameof(FontKind.Fixed))]
    [Arguments("Courier New", nameof(FontKind.Fixed))]
    // Of one width for its ideographs, which is not what counts.
    [Arguments("MS Gothic", nameof(FontKind.Sans))]
    public async Task A_fonts_kind_is_read_from_its_classification(string family, string expected) =>
        await Assert.That(LayoutTestFonts.Resolve(family, false, false)!.Kind.ToString()).IsEqualTo(expected);
}
