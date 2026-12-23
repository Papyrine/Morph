namespace Morph;

/// <summary>
/// Shared base for the per-format export options records (<see cref="HtmlExportOptions"/>,
/// <see cref="MarkdownExportOptions"/>, <see cref="PdfExportOptions"/>, <see cref="ImageExportOptions"/>).
/// Properties here apply to every output format; format-specific knobs live on the derived records.
/// </summary>
public abstract record ExportOptions
{
    /// <summary>
    /// Optional path to a directory containing the font files to use for measurement / embedding.
    /// When set, only fonts from this directory (searched recursively) are used; system/user/Office
    /// font caches and OS-level fallbacks are ignored. Use this to make rendering deterministic
    /// across machines.
    /// </summary>
    public string? FontDirectory { get; init; }

    /// <summary>
    /// Optional delegate to resolve missing fonts. Called with the font family name that could not
    /// be found; return an alternative family, or null to fall through to the curated alias map,
    /// the platform resolver, and finally <see cref="DefaultFont"/>. The family returned is looked up
    /// in the same places plus the Aptos faces embedded in Morph.dll, so <c>_ => "Aptos"</c> resolves
    /// on any host, including one with no fonts installed.
    /// <para>
    /// Consulted only once <see cref="FontDirectory"/> / the bundled faces and the host's installed
    /// fonts have both missed, so a family the machine can already serve never reaches it.
    /// </para>
    /// <para>
    /// Shared rather than raster-only because a workbook resolves fonts at PARSE time: Excel's
    /// column-width unit is a glyph of the body font, so the grid every format is built on — HTML
    /// and Markdown included — is sized by whichever face this maps to.
    /// </para>
    /// </summary>
    public Func<string, string?>? FontFallback { get; init; }

    /// <summary>
    /// Overrides the fallback font family used when the source document does not declare a default
    /// run font. When <c>null</c>, a customized <see cref="DefaultFontSettings.DefaultFont"/> is
    /// used, and with that left at its factory default such documents get the parser's built-in
    /// (see <c>DocumentParser.builtInDefaultFontFamily</c>).
    /// </summary>
    public string? DefaultFont { get; init; }

    /// <summary>
    /// The paper to fall back on when the source document states none — a worksheet with no
    /// <c>pageSetup/@paperSize</c>, or a docx with no <c>w:pgSz</c>. <c>true</c> is US Letter,
    /// <c>false</c> is A4.
    ///
    /// When <c>null</c> the machine's region decides, which is what Word and Excel do (Letter in
    /// North America, A4 elsewhere) but makes the rendered page size depend on where the render
    /// runs. Pin it for output that has to be reproducible across machines — snapshot tests most
    /// of all, since a workbook stating no paper size is the common case rather than the rare one.
    /// </summary>
    public bool? UseLetterPageSize { get; init; }

    /// <summary>
    /// The culture a workbook's or chart's system short date (Excel's built-in number format 14,
    /// stored as <c>m/d/yyyy</c>) is shown in, as Office shows it in the machine's own date order:
    /// en-AU shows 1 May 2002 as <c>1/05/2002</c>, en-US as <c>5/1/2002</c>. So are the system long
    /// date and time, which a format code asks for with <c>[$-F800]</c> and <c>[$-F400]</c>. Every
    /// other number format is fixed by the document.
    ///
    /// Defaults to <see cref="CultureInfo.InvariantCulture"/>, which keeps the codes as written, so output
    /// does not depend on where the conversion runs; pass <see cref="CultureInfo.CurrentCulture"/> to
    /// follow the machine as Office does.
    /// </summary>
    public CultureInfo Culture { get; init; } = CultureInfo.InvariantCulture;

    /// <summary>
    /// The moment a workbook is printed at: what a sheet's header and footer show for Excel's
    /// <c>&amp;D</c> and <c>&amp;T</c> codes, in <see cref="Culture"/>'s short date and short time.
    ///
    /// When <c>null</c> it is the moment of the conversion, as Excel prints the moment of printing,
    /// which makes such a header depend on when the render runs. Pin it for output that has to be
    /// reproducible.
    /// </summary>
    public DateTime? PrintTime { get; init; }

    /// <summary>
    /// Whether a Word document's comments are shown. Off by default, which leaves them out of every
    /// format.
    /// <para>
    /// On, an image or a PDF is drawn as Word prints with All Markup: each page shrunk to the left to
    /// make room for a grey pane down its right side, the commented text highlighted, and each comment
    /// in a balloon in the pane tied to its text by a dotted line. Every page of a document with an
    /// anchored comment is drawn so, as Word draws it. HTML and Markdown follow the commented text with
    /// the comments' text.
    /// </para>
    /// </summary>
    public bool ShowComments { get; init; }

    /// <summary>
    /// Invoked for every feature the source document contained that couldn't be fully represented
    /// in the chosen output format — unsupported elements, missing fonts, inline images that
    /// failed to decode, etc. Null disables warning emission entirely.
    /// </summary>
    public Action<ExportWarning>? OnWarning { get; init; }
}
