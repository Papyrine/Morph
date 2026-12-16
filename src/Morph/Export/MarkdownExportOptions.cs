namespace Morph;

/// <summary>
/// Options for the Markdown exporter.
/// </summary>
public sealed record MarkdownExportOptions : ExportOptions
{
    /// <summary>
    /// Optional callback that decides how each image is referenced in the output. Receives the
    /// image bytes and metadata; returns the value to place between the parentheses of an
    /// <c>![]()</c> reference. When null, images are inlined as base64 <c>data:</c> URIs. It is asked
    /// once per distinct picture: one repeated at the same size and type reuses the first answer.
    /// </summary>
    public Func<EmbeddedImage, string>? ImageHandler { get; init; }

    /// <summary>
    /// The most characters the export writes (default 256 million), as
    /// <see cref="HtmlExportOptions.MaxOutputCharacters"/> is for HTML. Once the output passes it,
    /// the blocks, list items and table rows after are left out, with a
    /// <see cref="WarningKind.LimitExceeded"/> warning, and so is an image that embedding would take
    /// past it: a small document that repeats a large image can otherwise produce an output many
    /// times its size. Null for no limit.
    /// </summary>
    public long? MaxOutputCharacters { get; init; } = 256L * 1024 * 1024;

    // The export's cancellation, set by the converters from their own cancel parameter and checked
    // before each block, list item and table row is written.
    internal Cancel Cancellation { get; init; }
}
