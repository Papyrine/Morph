// What the coauthoring sessions make of text from outside before they log it.

public class LogTextTests
{
    [Test]
    // Line breaks of every kind, an escape sequence, and a direction override.
    [Arguments("a\r\nb", "a\uFFFD\uFFFDb")]
    [Arguments("a\u0085b\u2028c\u2029d", "a\uFFFDb\uFFFDc\uFFFDd")]
    [Arguments("a\u001b[2Kb\0", "a\uFFFD[2Kb\uFFFD")]
    [Arguments("a\u202eb\u2066c", "a\uFFFDb\uFFFDc")]
    // Names as people write them: accents, a non-joiner, an emoji made with joiners.
    [Arguments("Zoë O'Brien", "Zoë O'Brien")]
    [Arguments("علی\u200cرضا", "علی\u200cرضا")]
    [Arguments("👩\u200d💻", "👩\u200d💻")]
    [Arguments(null, "")]
    public async Task Clean_TakesOutOnlyWhatBreaksOrReordersALine(string? text, string expected) =>
        await Assert.That(LogText.Clean(text)).IsEqualTo(expected);
}
