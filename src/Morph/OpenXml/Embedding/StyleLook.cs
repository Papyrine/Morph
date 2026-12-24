namespace Morph;

/// <summary>
/// One style as the parser reads it, out of each of the tables it keeps its styles in, so that it can be put
/// in another parser's under another id: a file embedded in a document is set in the document's styles, and
/// the document's later files in the styles it brings.
/// </summary>
sealed record StyleLook
{
    public RunProperties? Run { get; init; }

    public DeclaredRunProperties? DeclaredRun { get; init; }

    public ParagraphProperties? Paragraph { get; init; }

    /// <summary>What the style and those it is based on state of spacing and indents, as a paragraph style.</summary>
    public StyleParagraphSpacing? DeclaredSpacing { get; init; }

    /// <summary>The same as a table style, for the paragraphs in its cells.</summary>
    public StyleParagraphSpacing? TableSpacing { get; init; }

    public TableStyleBorderInfo? Table { get; init; }

    public (int NumberingId, int Level)? Numbering { get; init; }

    /// <summary>What of the indent the style states itself, at or above the one that numbers it.</summary>
    public (bool Left, bool Hanging, bool FirstLine) IndentBeforeList { get; init; }

    /// <summary>Whether the style's indent goes with its numbering, and what is left of it then.</summary>
    public bool IndentIsNumberings { get; init; }

    public (double Left, double FirstLine, double Hanging, double Right)? UnnumberedIndent { get; init; }

    public string? EastAsiaFont { get; init; }

    /// <summary>
    /// The style as a file read in its own look has it where the document has one of the name: the list it
    /// puts a paragraph in, and what a table style draws of the table itself, are the document's.
    /// </summary>
    public StyleLook Within(StyleLook document) =>
        this with
        {
            Numbering = document.Numbering,
            Table = document.Table == null || Table == null ? Table : Table.DrawnAs(document.Table)
        };

    /// <summary>
    /// The style as a document with other defaults takes it in: it states what of the defaults it was made
    /// over differs, which it only stood on before, so that a table's style no longer comes between the two.
    /// Word writes the difference into each such style it adds (2026-12-24): a file's own 9 point style, in a
    /// cell of a 24 point table style, stays at 9, and at 24 when the two documents have the same defaults.
    /// </summary>
    public StyleLook WithDefaults(StyleDefaults own, StyleDefaults document)
    {
        if (DeclaredSpacing != null)
        {
            return this with
            {
                DeclaredRun = own.Under(DeclaredRun, document),
                DeclaredSpacing = own.Under(DeclaredSpacing, document)
            };
        }

        if (Table != null)
        {
            return this with
            {
                Table = Table with
                {
                    RunProperties = own.Under(Table.RunProperties, document)
                },
                TableSpacing = own.Under(TableSpacing ?? new(), document)
            };
        }

        return this;
    }
}
