namespace Morph;

/// <summary>
/// What kind of file a <c>w:altChunk</c>'s part holds, by the content type the package gives it: Word itself
/// refuses a document whose embedded file is not what its type says.
/// </summary>
static class EmbeddedKinds
{
    // Word opens a host whose Word file has one of the first two types there are for one, and Flat OPC as
    // application/xml alone, whose web archive is message/rfc822 and whose rich text is application/rtf. It calls the
    // host corrupt for the template and macro kinds and for the other names of a web archive and of rich text (probed
    // over COM, Word 16, 2026-12-24), which hold the same and are read here all the same.
    static readonly Dictionary<string, EmbeddedKind> kinds = new(StringComparer.OrdinalIgnoreCase)
    {
        ["text/html"] = EmbeddedKind.Html,
        ["application/xhtml+xml"] = EmbeddedKind.Html,
        ["text/plain"] = EmbeddedKind.Text,
        ["message/rfc822"] = EmbeddedKind.WebArchive,
        ["multipart/related"] = EmbeddedKind.WebArchive,
        ["application/x-mimearchive"] = EmbeddedKind.WebArchive,
        ["application/vnd.openxmlformats-officedocument.wordprocessingml.document"] = EmbeddedKind.Word,
        ["application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"] = EmbeddedKind.Word,
        ["application/vnd.openxmlformats-officedocument.wordprocessingml.template"] = EmbeddedKind.Word,
        ["application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"] = EmbeddedKind.Word,
        ["application/vnd.ms-word.document.macroEnabled.12"] = EmbeddedKind.Word,
        ["application/vnd.ms-word.document.macroEnabled.main+xml"] = EmbeddedKind.Word,
        ["application/vnd.ms-word.template.macroEnabledTemplate.12"] = EmbeddedKind.Word,
        ["application/vnd.ms-word.template.macroEnabled.12"] = EmbeddedKind.Word,
        ["application/vnd.ms-word.template.macroEnabledTemplate.main+xml"] = EmbeddedKind.Word,
        ["application/rtf"] = EmbeddedKind.Rtf,
        ["application/x-rtf"] = EmbeddedKind.Rtf,
        ["text/rtf"] = EmbeddedKind.Rtf,
        ["text/richtext"] = EmbeddedKind.Rtf,
        ["application/xml"] = EmbeddedKind.Word,
        ["text/xml"] = EmbeddedKind.Word
    };

    public static EmbeddedKind Of(MimeHeader contentType) =>
        kinds.GetValueOrDefault(contentType.Value);
}
