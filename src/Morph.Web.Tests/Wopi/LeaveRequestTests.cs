// morph.js's request as the page goes away (unlockOnLeave), in a real browser: what reaches the host on
// pagehide, as the host receives it. A plain page imports the published module, so no WebAssembly runtime
// boots, and the host records each request's headers and bytes at /leave/{name}.
public class LeaveRequestTests
{
    static WebApplication? app;
    static string origin = "";
    static IPlaywright? playwright;
    static IBrowser? browser;

    record Received(string? ContentType, IReadOnlyDictionary<string, string> Headers, byte[] Body);

    static readonly ConcurrentDictionary<string, TaskCompletionSource<Received>> received = new();

    static TaskCompletionSource<Received> Arrival(string name) =>
        received.GetOrAdd(name, _ => new(TaskCreationOptions.RunContinuationsAsynchronously));

    [Before(Class)]
    public static async Task StartHost()
    {
        origin = $"http://localhost:{FreePort()}";
        var wwwroot = Path.Combine(Path.GetDirectoryName(typeof(LeaveRequestTests).Assembly.Location)!, "..", "blazor-publish", "wwwroot");

        var builder = WebApplication.CreateBuilder();
        builder.WebHost.UseUrls(origin);
        builder.Logging.ClearProviders();
        app = builder.Build();
        app.UseStaticFiles(
            new StaticFileOptions
            {
                FileProvider = new PhysicalFileProvider(Path.GetFullPath(wwwroot))
            });
        app.MapGet("/page", () => Results.Content("<!doctype html><title>Page</title>", "text/html"));
        app.MapGet("/gone", () => Results.Content("<!doctype html><title>Gone</title>", "text/html"));
        app.MapPost(
            "/leave/{name}",
            async (string name, HttpRequest request) =>
            {
                using var body = new MemoryStream();
                await request.Body.CopyToAsync(body);
                var headers = request.Headers.ToDictionary(_ => _.Key, _ => _.Value.ToString(), StringComparer.OrdinalIgnoreCase);
                Arrival(name).TrySetResult(new(request.ContentType, headers, body.ToArray()));
                return Results.Ok();
            });
        await app.StartAsync();

        playwright = await Playwright.CreateAsync();
        browser = await playwright.Chromium.LaunchAsync();
    }

    [After(Class)]
    public static async Task StopHost()
    {
        if (browser != null)
        {
            await browser.CloseAsync();
        }

        playwright?.Dispose();
        if (app != null)
        {
            await app.StopAsync();
            await app.DisposeAsync();
        }
    }

    static int FreePort()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        return ((IPEndPoint) listener.LocalEndpoint).Port;
    }

    // Opens the plain page, runs `script` with morph.js as `morph` and `args` as `args`, then leaves the page.
    static async Task LeaveAsync(string script, object args)
    {
        var page = await browser!.NewPageAsync();
        try
        {
            await page.GotoAsync($"{origin}/page");
            await page.EvaluateAsync(
                $"async args => {{ const morph = await import('/{MorphAssets.Script}'); {script} }}",
                args);
            await page.GotoAsync($"{origin}/gone");
        }
        finally
        {
            await page.CloseAsync();
        }
    }

    static Task LeaveAsync(string url, Dictionary<string, string> fields, Dictionary<string, string> headers, string? body) =>
        LeaveAsync(
            "morph.unlockOnLeave(args.url, args.fields, args.headers, args.body);",
            new
            {
                url,
                fields,
                headers,
                body
            });

    static Task<Received> ArrivedAsync(string name) =>
        Arrival(name).Task.WaitAsync(TimeSpan.FromSeconds(15));

    static string Name() =>
        Guid.NewGuid().ToString("N");

    // A body is posted byte for byte as it was given, with its headers, by a fetch that outlives the page.
    [Test]
    public async Task ABody_ArrivesByteForByte_WithItsHeaders()
    {
        var name = Name();

        await LeaveAsync($"/leave/{name}", [], SoapLeave.Headers, SoapLeave.Body);

        var request = await ArrivedAsync(name);
        await Assert.That(request.Body).IsEquivalentTo(Encoding.UTF8.GetBytes(SoapLeave.Body));
        await Assert.That(request.ContentType).IsEqualTo(SoapLeave.Headers["Content-Type"]);
        await Assert.That(request.Headers["SOAPAction"]).IsEqualTo(SoapLeave.Headers["SOAPAction"]);
    }

    // Fields alone are still a beacon's form, with no headers of the host's.
    [Test]
    public async Task FieldsOnly_ArriveAsABeaconsForm()
    {
        var name = Name();

        await LeaveAsync(
            $"/leave/{name}",
            new()
            {
                ["lock"] = "mine"
            },
            [],
            null);

        var request = await ArrivedAsync(name);
        await Assert.That(request.ContentType).StartsWith("multipart/form-data; boundary=");
        var form = Encoding.UTF8.GetString(request.Body);
        await Assert.That(form).Contains("name=\"lock\"\r\n\r\nmine\r\n");
    }

    // Headers alone are still a fetch with no body.
    [Test]
    public async Task HeadersOnly_ArriveWithNoBody()
    {
        var name = Name();

        await LeaveAsync(
            $"/leave/{name}",
            [],
            new()
            {
                ["X-RequestDigest"] = "digest"
            },
            null);

        var request = await ArrivedAsync(name);
        await Assert.That(request.Headers["X-RequestDigest"]).IsEqualTo("digest");
        await Assert.That(request.Body).IsEmpty();
    }

    // A request forgotten is not sent: the page goes, a listener added after it is heard, and it is not.
    [Test]
    public async Task AForgottenLeave_IsNotSent()
    {
        var forgotten = Name();
        var heard = Name();

        await LeaveAsync(
            """
            morph.unlockOnLeave(args.forgotten, {}, {}, 'forgotten');
            morph.forgetLeave();
            window.addEventListener('pagehide', () => navigator.sendBeacon(args.heard));
            """,
            new
            {
                forgotten = $"/leave/{forgotten}",
                heard = $"/leave/{heard}"
            });

        await ArrivedAsync(heard);
        // Listeners run in the order they were added, so the forgotten one, had it run, sent first.
        await Task.Delay(250);
        await Assert.That(received.ContainsKey(forgotten)).IsFalse();
    }
}
