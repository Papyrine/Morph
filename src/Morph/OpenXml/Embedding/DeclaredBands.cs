namespace Morph;

/// <summary>
/// The headers and footers a section names itself, before it takes the rest from the sections above it
/// (<see cref="Over"/>). Null for a kind it does not name; a <see cref="Band"/> of nothing for one it names
/// an empty part for.
/// </summary>
sealed record DeclaredBands
{
    public Band? Header { get; init; }

    public Band? Footer { get; init; }

    public Band? FirstPageHeader { get; init; }

    public Band? FirstPageFooter { get; init; }

    public Band? EvenPageHeader { get; init; }

    public Band? EvenPageFooter { get; init; }

    /// <summary>
    /// The section's bands, with the previous section's of each kind it does not name.
    /// </summary>
    public SectionBands Over(SectionBands previous) =>
        previous with
        {
            Header = Header == null ? previous.Header : Header.Content,
            Footer = Footer == null ? previous.Footer : Footer.Content,
            FirstPageHeader = FirstPageHeader == null ? previous.FirstPageHeader : FirstPageHeader.Content,
            FirstPageFooter = FirstPageFooter == null ? previous.FirstPageFooter : FirstPageFooter.Content,
            EvenPageHeader = EvenPageHeader == null ? previous.EvenPageHeader : EvenPageHeader.Content,
            EvenPageFooter = EvenPageFooter == null ? previous.EvenPageFooter : EvenPageFooter.Content
        };

    /// <summary>
    /// These bands with those of an embedded file's first section after them, an empty paragraph between the
    /// two.
    /// </summary>
    public DeclaredBands With(DeclaredBands embedded, IReadOnlyList<DocumentElement> between) =>
        new()
        {
            Header = Join(Header, embedded.Header, between),
            Footer = Join(Footer, embedded.Footer, between),
            FirstPageHeader = Join(FirstPageHeader, embedded.FirstPageHeader, between),
            FirstPageFooter = Join(FirstPageFooter, embedded.FirstPageFooter, between),
            EvenPageHeader = Join(EvenPageHeader, embedded.EvenPageHeader, between),
            EvenPageFooter = Join(EvenPageFooter, embedded.EvenPageFooter, between)
        };

    static Band? Join(Band? band, Band? embedded, IReadOnlyList<DocumentElement> between)
    {
        if (band?.Content == null)
        {
            return embedded ?? band;
        }

        if (embedded?.Content == null)
        {
            return band;
        }

        return new(
            new()
            {
                Elements = [.. band.Content.Elements, .. between, .. embedded.Content.Elements]
            });
    }

    /// <summary>A header or footer a section names, null when its part is empty.</summary>
    public sealed record Band(HeaderFooterContent? Content);
}
