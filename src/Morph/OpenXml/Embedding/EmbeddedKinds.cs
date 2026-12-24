namespace Morph;

/// <summary>
/// What kind of file a <c>w:altChunk</c>'s part holds, by the content type the package gives it: Word itself
/// refuses a document whose embedded file is not what its type says.
/// </summary>
static class EmbeddedKinds
{
    // Word opens a host whose file has one of the first two types, and Flat OPC as application/xml alone. It
    // calls the host corrupt for the template and macro kinds (probed over COM, Word 16, 2026-12-24), which
    // hold the same parts and are read here all the same.
    static readonly Dictionary<string, EmbeddedKind> kinds = new(StringComparer.OrdinalIgnoreCase)
    {
        ["text/html"] = EmbeddedKind.Html,
        ["text/plain"] = EmbeddedKind.Html,
        ["application/xhtml+xml"] = EmbeddedKind.Html,
        ["application/vnd.openxmlformats-officedocument.wordprocessingml.document"] = EmbeddedKind.Word,
        ["application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"] = EmbeddedKind.Word,
        ["application/vnd.openxmlformats-officedocument.wordprocessingml.template"] = EmbeddedKind.Word,
        ["application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"] = EmbeddedKind.Word,
        ["application/vnd.ms-word.document.macroEnabled.12"] = EmbeddedKind.Word,
        ["application/vnd.ms-word.document.macroEnabled.main+xml"] = EmbeddedKind.Word,
        ["application/vnd.ms-word.template.macroEnabledTemplate.12"] = EmbeddedKind.Word,
        ["application/vnd.ms-word.template.macroEnabled.12"] = EmbeddedKind.Word,
        ["application/vnd.ms-word.template.macroEnabledTemplate.main+xml"] = EmbeddedKind.Word,
        ["application/xml"] = EmbeddedKind.Word,
        ["text/xml"] = EmbeddedKind.Word
    };

    public static EmbeddedKind Of(string contentType)
    {
        var parameters = contentType.IndexOf(';');
        var type = parameters < 0 ? contentType : contentType[..parameters];
        return kinds.GetValueOrDefault(type.Trim());
    }
}
