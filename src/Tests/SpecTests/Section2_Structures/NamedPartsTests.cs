// Morph finds a package's parts itself, since the SDK's own way froze the app compiled ahead of time
// (NamedParts says how). It has to find the same ones, in the same order. That the app no longer freezes only
// the AOT build can show: Morph.Web.Tests' SnapshotTests.FaultyFiles.
public class NamedPartsTests
{
    [Test]
    public async Task The_parts_are_those_the_SDK_finds()
    {
        var found = 0;
        foreach (var directory in ScenarioInputs.AllDirectories())
        {
            var file = ScenarioInputs.InputFile(directory);
            using var package = Open(file);

            // A part both the package and another part refer to comes twice from the SDK
            var expected = package.GetAllParts().Distinct().Select(_ => _.Uri.OriginalString);
            var parts = NamedParts.Find(package).Select(_ => _.Uri.OriginalString).ToList();
            await Assert.That(string.Join(' ', parts)).IsEqualTo(string.Join(' ', expected)).Because(file);
            found += parts.Count;
        }

        await Assert.That(found).IsGreaterThan(5000);
    }

    static OpenXmlPackage Open(string file) =>
        Path.GetExtension(file) switch
        {
            ".docx" => WordprocessingDocument.Open(file, false),
            ".xlsx" => SpreadsheetDocument.Open(file, false),
            ".pptx" => PresentationDocument.Open(file, false),
            _ => throw new($"No package: {file}")
        };
}
