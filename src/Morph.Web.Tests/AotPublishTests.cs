// What Morph.Blazor.targets gives an app that publishes with RunAOTCompilation, asked of the project itself:
// an AOT publish takes minutes, and only the deploy makes one.
public class AotPublishTests
{
    // Without it a garbage collection can freeze the page for good (dotnet/runtime#134743)
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task PreciseMarking_IsTurnedOffForAot_AndOnlyThere(bool aot)
    {
        var project = ProjectFiles.ProjectDirectory + ".." + "Morph.Web" + "Morph.Web.csproj";
        var start = new ProcessStartInfo("dotnet")
        {
            UseShellExecute = false,
            RedirectStandardOutput = true
        };
        foreach (var argument in (string[])
                 [
                     "msbuild",
                     project.FullPath,
                     "-getItem:WasmEnvironmentVariable",
                     $"-p:RunAOTCompilation={(aot ? "true" : "false")}"
                 ])
        {
            start.ArgumentList.Add(argument);
        }

        using var process = Process.Start(start)!;
        // language=json
        var output = await process.StandardOutput.ReadToEndAsync();
        await process.WaitForExitAsync();
        await Assert.That(process.ExitCode).IsEqualTo(0).Because(output);

        using var items = JsonDocument.Parse(output);
        var set = items.RootElement
            .GetProperty("Items")
            .GetProperty("WasmEnvironmentVariable")
            .EnumerateArray()
            .Any(_ => _.GetProperty("Identity").GetString() == "MONO_INTERPRETER_OPTIONS" &&
                      _.GetProperty("Value").GetString()!.Split(',').Contains("-precise"));
        await Assert.That(set).IsEqualTo(aot);
    }
}
