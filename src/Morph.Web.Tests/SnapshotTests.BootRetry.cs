using System.Collections.Concurrent;

// index.html starts the app through BlazorBoot, which fetches a framework file again when its download fails:
// a dropped connection or a host swapping files mid-deploy otherwise stopped the whole start, until a reload.
// Playwright fails the downloads here as the network would.
public partial class SnapshotTests
{
    // Every framework file's first download fails, as a network error, and the app still starts: each file
    // was fetched again.
    [Test]
    public async Task Boot_RetriesAFailedDownload()
    {
        var page = await browser!.NewPageAsync();
        var requests = new ConcurrentDictionary<string, int>();
        await page.RouteAsync(
            "**/_framework/*.wasm",
            async route =>
            {
                var count = requests.AddOrUpdate(route.Request.Url, 1, (_, previous) => previous + 1);
                if (count == 1)
                {
                    await route.AbortAsync("failed");
                    return;
                }

                await route.ContinueAsync();
            });

        await page.GotoAsync($"http://localhost:{port}/");
        await SettleAsync(page);

        await Assert.That(requests.Count).IsGreaterThan(0);
        await Assert.That(requests.Values.All(_ => _ == 2)).IsTrue();
    }

    // A file that never downloads is tried four times in all, then the loading screen says why it stopped.
    [Test]
    public async Task Boot_GivesUpAfterRetries()
    {
        var page = await browser!.NewPageAsync();
        var requests = 0;
        await page.RouteAsync(
            "**/_framework/SixLabors.Fonts.*.wasm",
            async route =>
            {
                Interlocked.Increment(ref requests);
                await route.AbortAsync("failed");
            });

        await page.GotoAsync($"http://localhost:{port}/");
        await page.WaitForSelectorAsync(
            ".blazor-boot-failed",
            timeout: 60000);

        var message = await page.TextContentAsync(".blazor-boot-message");
        await Assert.That(message).IsEqualTo("Morph could not start");
        await Assert.That(requests).IsEqualTo(4);
    }
}
