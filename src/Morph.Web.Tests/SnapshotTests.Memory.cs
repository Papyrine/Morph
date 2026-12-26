// How much memory the browser holds while the viewer shows a document: opened, then scrolled through to
// its last page, which leaves the viewer's 24 pages drawn. The figures are the private bytes of the
// browser's processes, read by a sampler every 250 ms; WebKit's web process is the page's own, holding
// the DOM and the WebAssembly runtime's heap, and its three other processes stay about 250 MB each
// whatever the page does. Each document gets a browser of its own, so its processes start clean.
//
// Explicit, like Benchmark_Editor, and only runs on one machine, back to back, compare. Build Release
// and run
//
//   dotnet src/Morph.Web.Tests/bin/Release/net11.0/Morph.Web.Tests.dll --treenode-filter "/*/*/SnapshotTests/Benchmark_Memory"
//
// then read benchmarks/memory-*.md beside the test assembly. MORPH_BENCH_BROWSER=chromium measures
// Chromium rather than WebKit (its largest process standing in for the page's); MORPH_BENCH_DOCUMENTS=x30
// runs only the documents whose names have one of those in them. To compare two builds of the app, swap
// each build's wwwroot into bin/Release/blazor-publish, as Benchmark_Editor says.
//
// Measured 2026-12-05 this way, the SVG pictures drawn as paths rather than bitmaps, and the label
// sheet's repeated pictures written once (src/Morph.Blazor/readme.md, "Pages drawn as SVG").

using Lock = System.Threading.Lock;

public partial class SnapshotTests
{
    // The illustrated documents, alone and repeated over 30 copies with a page break between, which
    // leaves the viewer as many pages as it keeps drawn and more.
    static IEnumerable<(string Name, byte[] Bytes)> MemoryDocuments()
    {
        (string Name, byte[] Bytes)[] documents =
        [
            ("The app's sample", Sample.DocxBytes),
            ("One large illustration (resumes/02)", ProjectFiles.corpus.resume_illustration_docx.ReadAllBytes()),
            ("30 illustrated labels (labels/13)", ProjectFiles.corpus.labels_illustrated_docx.ReadAllBytes())
        ];
        foreach (var (name, bytes) in documents)
        {
            yield return (name, bytes);
        }

        foreach (var (name, bytes) in documents)
        {
            yield return ($"{name} x30", Repeated(bytes, 30));
        }
    }

    // The body of a document written out as many times as asked, a page break between the copies; every
    // other part as it is.
    static byte[] Repeated(byte[] document, int count)
    {
        const string pageBreak = "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"20\" w:lineRule=\"exact\"/></w:pPr><w:r><w:br w:type=\"page\"/></w:r></w:p>";
        using var source = new ZipArchive(new MemoryStream(document), ZipArchiveMode.Read);
        using var output = new MemoryStream();
        using (var target = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in source.Entries)
            {
                using var reader = entry.Open();
                using var buffer = new MemoryStream();
                reader.CopyTo(buffer);
                var bytes = buffer.ToArray();
                if (entry.FullName == "word/document.xml")
                {
                    var text = Encoding.UTF8.GetString(bytes);
                    var open = text.IndexOf("<w:body>", StringComparison.Ordinal) + "<w:body>".Length;
                    var close = text.LastIndexOf("</w:body>", StringComparison.Ordinal);
                    var section = text.LastIndexOf("<w:sectPr", close, close - open, StringComparison.Ordinal);
                    var body = string.Join(pageBreak, Enumerable.Repeat(text[open..section], count));
                    bytes = Encoding.UTF8.GetBytes(text[..open] + body + text[section..]);
                }

                using var writer = target.CreateEntry(entry.FullName).Open();
                writer.Write(bytes);
            }
        }

        return output.ToArray();
    }

    [Test]
    [Explicit]
    public async Task Benchmark_Memory()
    {
        var kind = Environment.GetEnvironmentVariable("MORPH_BENCH_BROWSER") ?? "webkit";
        var named = (Environment.GetEnvironmentVariable("MORPH_BENCH_DOCUMENTS") ?? "")
            .Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
        var directory = Path.Combine(AppContext.BaseDirectory, "benchmarks");
        Directory.CreateDirectory(directory);
        var path = Path.Combine(directory, $"memory-{DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture)}.md");
        var rows = new StringBuilder();
        var version = "";
        foreach (var (name, bytes) in MemoryDocuments())
        {
            if (named.Length > 0 && !named.Any(_ => name.Contains(_, StringComparison.OrdinalIgnoreCase)))
            {
                continue;
            }

            var before = BrowserProcesses(kind).Select(_ => _.Id).ToHashSet();
            var launched = kind == "chromium" ? playwright!.Chromium : playwright!.Webkit;
            await using var own = await launched.LaunchAsync();
            version = $"{(kind == "chromium" ? "Chromium" : "WebKit")} {own.Version}";
            using var sampler = new MemorySampler(kind, before);
            var page = await own.NewPageAsync();
            await page.GotoAsync($"http://localhost:{port}/view");
            await page.WaitForSelectorAsync(
                ".viewer-open input[type=file]",
                state: WaitForSelectorState.Attached,
                timeout: 120000);
            await page.WaitForTimeoutAsync(1500);
            var booted = sampler.Now();
            await page.SetInputFilesAsync(
                ".viewer-open input[type=file]",
                new FilePayload
                {
                    Name = "memory.docx",
                    MimeType = ConversionService.Find(InputFormat.Docx).ContentType,
                    Buffer = bytes
                });
            await page.WaitForSelectorAsync(
                ".viewer-page[data-current][data-rendered-dpi]",
                timeout: 600000);
            await page.WaitForTimeoutAsync(1500);
            var opened = sampler.Now();
            var count = await page.Locator(".viewer-page").CountAsync();
            for (var index = 1; index <= count; index++)
            {
                await page.EvaluateAsync($"() => document.querySelector('.viewer-page[data-page-number=\"{index}\"]').scrollIntoView({{ block: 'center' }})");
                await page.WaitForSelectorAsync(
                    $".viewer-page[data-page-number=\"{index}\"][data-rendered-dpi]",
                    timeout: 600000);
            }

            await page.WaitForTimeoutAsync(4000);
            var settled = sampler.Now();
            var stats = await page.EvaluateAsync<JsonElement>(
                """
                () => {
                    let heap = -1;
                    const runtime = globalThis.Blazor?.runtime;
                    try { heap = runtime.localHeapViewU8().length; } catch { try { heap = runtime.Module.HEAPU8.length; } catch { } }
                    let markup = 0;
                    for (const svg of document.querySelectorAll('.viewer-page svg')) {
                        if (!svg.parentElement.closest('svg')) {
                            markup += svg.outerHTML.length;
                        }
                    }

                    return {
                        heap,
                        elements: document.getElementsByTagName('*').length,
                        drawn: document.querySelectorAll('.viewer-page[data-rendered-dpi]').length,
                        markup
                    };
                }
                """);
            var peak = sampler.Peak;
            rows.AppendLine(
                CultureInfo.InvariantCulture,
                $"| {name} | {count} | {stats.GetProperty("drawn").GetInt32()} | {Mb(peak.Web)} | {Mb(settled.Web)} | {Mb(booted.Total)} | {Mb(opened.Total)} | {Mb(peak.Total)} | {Mb(settled.Total)} | {Mb(stats.GetProperty("heap").GetInt64())} | {stats.GetProperty("elements").GetInt32()} | {stats.GetProperty("markup").GetInt64() / 1000} | {sampler.Breakdown()} |");
            Console.WriteLine($"{name}: done");
            await File.WriteAllTextAsync(path, MemoryReport(version, rows));
        }

        Console.WriteLine(MemoryReport(version, rows));
        Console.WriteLine($"Written to {path}");
    }

    static string MemoryReport(string version, StringBuilder rows)
    {
        var builder = new StringBuilder();
        builder.AppendLine("# Memory benchmark");
        builder.AppendLine();
        builder.AppendLine(
            $"{version}, {Environment.ProcessorCount} logical cores, {DateTime.Now:yyyy-MM-dd HH:mm}. MB of private bytes: the web process " +
            "(the page's own: its DOM and the WebAssembly heap) at its peak and once the last page is drawn, and all the browser's processes " +
            "once the app is up, once the document is open, at their peak and once the last page is drawn. The heap is the WebAssembly " +
            "runtime's, which only grows; elements and markup are the page's, the markup the SVG of the pages drawn.");
        builder.AppendLine();
        builder.AppendLine("| Document | Pages | Drawn | Web peak | Web settled | Booted | Opened | Peak | Settled | Wasm heap | Elements | Markup kchars | Settled by process |");
        builder.AppendLine("| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | --- |");
        builder.Append(rows);
        return builder.ToString();
    }

    static string Mb(long bytes) =>
        (bytes / 1048576.0).ToString("0", CultureInfo.InvariantCulture);

    static List<Process> BrowserProcesses(string kind)
    {
        string[] names = kind == "chromium" ? ["chrome-headless-shell", "chrome"] : ["WebKitWebProcess", "WebKitGPUProcess", "WebKitNetworkProcess", "Playwright"];
        return names.SelectMany(Process.GetProcessesByName).ToList();
    }

    // Reads the private bytes of the processes a browser started (those not running before it), every
    // 250 ms, keeping the peak.
    sealed class MemorySampler : IDisposable
    {
        string kind;
        HashSet<int> excluded;
        CancelSource cancel = new();
        Task loop;
        Lock gate = new();
        (long Total, long Web) peak;

        public MemorySampler(string kind, HashSet<int> excluded)
        {
            this.kind = kind;
            this.excluded = excluded;
            loop = Task.Run(async () =>
            {
                while (!cancel.IsCancellationRequested)
                {
                    var now = Now();
                    lock (gate)
                    {
                        peak = (Math.Max(peak.Total, now.Total), Math.Max(peak.Web, now.Web));
                    }

                    try
                    {
                        await Task.Delay(250, cancel.Token);
                    }
                    catch (OperationCanceledException)
                    {
                        return;
                    }
                }
            });
        }

        public (long Total, long Web) Peak
        {
            get
            {
                lock (gate)
                {
                    return peak;
                }
            }
        }

        // The total of the browser's processes, and its web process: WebKit's own, or Chromium's largest.
        public (long Total, long Web) Now()
        {
            long total = 0;
            long web = 0;
            foreach (var (name, bytes) in Sizes())
            {
                total += bytes;
                if (kind == "chromium" || name == "WebKitWebProcess")
                {
                    web = Math.Max(web, bytes);
                }
            }

            return (total, web);
        }

        public string Breakdown() =>
            string.Join(
                ", ",
                Sizes()
                    .GroupBy(_ => _.Name)
                    .OrderBy(_ => _.Key, StringComparer.Ordinal)
                    .Select(_ => $"{_.Key} {Mb(_.Sum(size => size.Bytes))}"));

        List<(string Name, long Bytes)> Sizes()
        {
            var sizes = new List<(string Name, long Bytes)>();
            foreach (var process in BrowserProcesses(kind))
            {
                using (process)
                {
                    if (excluded.Contains(process.Id))
                    {
                        continue;
                    }

                    try
                    {
                        sizes.Add((process.ProcessName, process.PrivateMemorySize64));
                    }
                    catch (InvalidOperationException)
                    {
                    }
                }
            }

            return sizes;
        }

        public void Dispose()
        {
            cancel.Cancel();
            loop.Wait();
            cancel.Dispose();
        }
    }
}
