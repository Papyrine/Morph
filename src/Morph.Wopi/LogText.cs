/// <summary>
/// Text from outside as the log takes it: a user's name, a file's URL, an id a page sent, a reason the host
/// or a document gave. A line break in one would start a line of its own, which reads as an entry nobody
/// logged; an escape sequence can hide or rewrite lines in the terminal the log is read in, and a
/// direction override can reorder one. Each such character becomes U+FFFD, so that it shows there was one.
/// </summary>
static partial class LogText
{
    public static string Clean(string? text) =>
        Unprintable.Replace(text ?? "", "\uFFFD");

    // The control characters, the two separators that are not among them, and the bidirectional controls.
    // The joiners stay, which names in some scripts are written with.
    [GeneratedRegex(@"[\p{Cc}\p{Zl}\p{Zp}\u061C\u200E\u200F\u202A-\u202E\u2066-\u2069]")]
    private static partial Regex Unprintable { get; }
}
