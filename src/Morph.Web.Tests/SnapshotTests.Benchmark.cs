using static EditFixtures;

// How quickly MorphEditor answers the reader, timed on the real WebAssembly runtime in a real browser.
// The runtime is single-threaded: everything .NET does — writing an edit into the file, laying the
// document out again, painting its pages — runs on the browser's one main thread, between the keys the
// reader presses. So what is timed is not only how long each step takes but how long the page cannot
// answer a key while it runs: a long task is one of more than 50 ms, and nothing is typed during one.
//
// Explicit, so it never runs in the suite: the figures are the machine's as much as the code's, and
// only runs on one machine, back to back, compare. Build Release (what is deployed) and run
//
//   dotnet src/Morph.Web.Tests/bin/Release/net11.0/Morph.Web.Tests.dll --treenode-filter "/*/*/SnapshotTests/Benchmark_Editor"
//
// then read the report it names (benchmarks/editor-*.md beside the test assembly, with the raw figures
// in a .json beside it). MORPH_BENCH_THROTTLE=4 slows the browser's CPU fourfold, as a slower machine
// would be; MORPH_BENCH_PROFILE=1 also records a CPU profile of each document's first round, to open in
// DevTools' Performance panel; MORPH_BENCH_PAGES=svg opens the editor with its pages drawn as SVG
// (MorphViewer.VectorPages); MORPH_BENCH_DOCUMENTS=plain,table runs only the documents whose names have
// one of those in them, the long ones taking minutes each, and MORPH_BENCH_ROUNDS=1 makes one round of
// each rather than three (0 none, which times the opening alone).
//
// To compare two builds of the app back to back: the app is served from blazor-publish beside the
// directory this assembly is in, so a copy of one build's bin/Release/blazor-publish, with a copy of this
// build's bin/Release/net11.0 beside it, is that build under this benchmark. Run the assembly in each.
//
// Each document opens in a page of its own, and then, three rounds over:
//   - a paragraph is clicked: the time until its editor is up;
//   - a sentence is typed into it, each key timed from the browser receiving it to the end of the frame
//     that shows it, and the editor's own handling of it (beforeinput) timed apart;
//   - a second paragraph is clicked, which hands the first in — the file is written and laid out again
//     — before the second opens: the time until it is up;
//   - twenty characters are typed into the second at once, while the pages the first edit changed are
//     still being painted;
//   - the second is handed in with Escape: the time until its page is drawn again, and until the main
//     thread has been free of long tasks for a second.
//
// The two hand-ins are timed twice: from the test process, across Playwright's waits, and in the page,
// from the press to the change that ends the step (morphBenchmark.arm). A wait polls in animation
// frames, which do not come while .NET holds the thread drawing the other pages, then crosses to the
// test process: on the app's sample the hand-in's ended some 40 ms after its box went, with noise of
// its own, and over five rounds hid a 9 ms gain the in-page times showed (2026-12-05). Compare builds
// on the in-page times.
public partial class SnapshotTests
{
    const string benchmarkText = "The quick brown fox jumps over the lazy dog. ";

    // How long a step may take before the benchmark gives it up, in milliseconds: an edit to a document
    // hundreds of pages long lays all of it out again, which the browser's runtime takes minutes over.
    const float slowStep = 600000;

    // MORPH_BENCH_ROUNDS: three, or as many as it says; none times the opening alone.
    static int Rounds { get; } = int.TryParse(Environment.GetEnvironmentVariable("MORPH_BENCH_ROUNDS"), out var rounds) && rounds >= 0 ? rounds : 3;

    // Installed before the app loads. Long tasks and long animation frames come from the browser's own
    // observers; a key's latency is measured here, because the browser reports only those over 16 ms.
    const string instrument =
        """
        (() => {
            const benchmark = window.morphBenchmark = { keys: [], tasks: [], frames: [], lastTaskEnd: 0 };
            let pending = null;
            // The key's handlers run, then the next frame's callbacks, then its style, layout and paint,
            // and only then a message posted from those callbacks.
            addEventListener('keydown', event => {
                if (event.key.length !== 1) {
                    pending = null;
                    return;
                }

                const key = { start: event.timeStamp, delay: performance.now() - event.timeStamp, script: 0, latency: 0 };
                pending = key;
                requestAnimationFrame(() => {
                    const channel = new MessageChannel();
                    channel.port1.onmessage = () => {
                        key.latency = performance.now() - key.start;
                        benchmark.keys.push(key);
                    };
                    channel.port2.postMessage(null);
                });
            }, true);
            // The editor takes every key at beforeinput, on its box: between the window's capture and its
            // bubble is the editor's handling, model to DOM to ribbon.
            addEventListener('beforeinput', () => {
                if (pending) {
                    pending.from = performance.now();
                }
            }, true);
            addEventListener('beforeinput', () => {
                if (pending?.from) {
                    pending.script = performance.now() - pending.from;
                    delete pending.from;
                }
            });
            const observe = (type, take) => {
                try {
                    new PerformanceObserver(list => list.getEntries().forEach(take)).observe({ type, buffered: true });
                } catch {
                    // A kind of entry this browser does not report.
                }
            };
            observe('longtask', entry => {
                benchmark.tasks.push({ start: entry.startTime, duration: entry.duration });
                benchmark.lastTaskEnd = Math.max(benchmark.lastTaskEnd, entry.startTime + entry.duration);
            });
            observe('long-animation-frame', entry => benchmark.frames.push({
                start: entry.startTime,
                duration: entry.duration,
                layout: entry.styleAndLayoutStart > 0 ? entry.startTime + entry.duration - entry.styleAndLayoutStart : 0,
                scripts: entry.scripts.map(_ => ({
                    invoker: _.invoker,
                    source: _.sourceURL,
                    name: _.sourceFunctionName,
                    duration: _.duration
                }))
            }));
            // Steps timed in the page, from the press that starts them to the change in the page that
            // ends them. A wait from the test polls in animation frames, which do not come while .NET
            // holds the thread, and crosses to the test process, so it can end long after the change it
            // waits for; a mutation observer's callback runs as the page changes. The test arms a step
            // before it acts: the step starts at the next pointer down or key, and ends when its test
            // first holds.
            const steps = benchmark.steps = {};
            const tests = {
                // An editor up on a paragraph other than the one open when the step was armed.
                opened: session => document.querySelector(`.edit-box[contenteditable=true]:not([data-edit-session='${session}'])`) !== null,
                // The open paragraph handed in: its box gone, which waits for its page to be drawn again,
                // and the current page's text layer ready.
                redrawn: () => document.querySelector('.edit-box') === null &&
                    document.querySelector('.viewer-page[data-current][data-rendered-dpi] .text-layer[data-text-state=ready]') !== null
            };
            benchmark.arm = (name, test, argument) => {
                steps[name] = { test, argument, start: null, end: null };
            };
            const press = event => {
                for (const step of Object.values(steps)) {
                    if (step.start === null) {
                        step.start = event.timeStamp;
                    }
                }
            };
            addEventListener('pointerdown', press, true);
            addEventListener('keydown', press, true);
            new MutationObserver(() => {
                const now = performance.now();
                for (const step of Object.values(steps)) {
                    if (step.start !== null && step.end === null && tests[step.test](step.argument)) {
                        step.end = now;
                    }
                }
            }).observe(document, {
                subtree: true,
                childList: true,
                attributes: true,
                attributeFilter: ['contenteditable', 'data-edit-session', 'data-rendered-dpi', 'data-text-state', 'data-current']
            });
        })();
        """;

    // A paragraph of two hundred runs, a word each, bold and italic in turn: the editor draws a span
    // for each run every time a key is pressed.
    static byte[] Runs { get; } = Build(
        P("", R("Opening paragraph, plain.")) +
        P("", Enumerable.Range(0, 200).Select(_ => R($"word{_} ", _ % 2 == 0 ? "<w:b/>" : "<w:i/>")).ToArray()) +
        P("", R("Closing paragraph, plain.")));

    // The second paragraph of each is above the first: the editor open on the first grows down the page
    // as it is typed in, over what follows it, and a click there would land in the editor.
    static IEnumerable<BenchmarkDocument> BenchmarkDocuments()
    {
        yield return new("Three short paragraphs", Paragraphs, "Third and last", "First paragraph");
        yield return new("A paragraph of 200 runs", Runs, "word0 word1", "Opening paragraph");
        yield return new("The app's sample", Sample.DocxBytes, "The Board, new", "The minutes were");
        yield return new("60 plain paragraphs", Plain(60), "Paragraph 4 of", "Paragraph 2 of");
        yield return new("300 plain paragraphs", Plain(300), "Paragraph 4 of", "Paragraph 2 of");
        yield return new("Business plan", ProjectFiles.corpus.business_plan_docx.ReadAllBytes(), "If capital is", "Creating an extensive");

        // Hundreds of pages each (LongDocuments), where laying the whole document out again is most of
        // what an edit costs. Each opens with the same numbered paragraphs.
        yield return new("4,000 plain paragraphs", LongDocuments.Text(4000), "Paragraph 4 of", "Paragraph 2 of");
        yield return new("150 tables of 50 rows", LongDocuments.Tables(150, 50), "Paragraph 4 of", "Paragraph 2 of");
        yield return new("One table of 1,200 rows", LongDocuments.OneTable(1200), "Paragraph 4 of", "Paragraph 2 of");
        yield return new("60 chapters and their contents", LongDocuments.Contents(60, 60), "Paragraph 4 of", "Paragraph 2 of");
    }

    // MORPH_BENCH_DOCUMENTS: all of them, or those named.
    static IEnumerable<BenchmarkDocument> ChosenDocuments()
    {
        var named = (Environment.GetEnvironmentVariable("MORPH_BENCH_DOCUMENTS") ?? "")
            .Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
        if (named.Length == 0)
        {
            return BenchmarkDocuments();
        }

        return BenchmarkDocuments().Where(_ => named.Any(name => _.Name.Contains(name, StringComparison.OrdinalIgnoreCase)));
    }

    // Paragraphs of plain text, each several lines long and numbered so that one can be found.
    static byte[] Plain(int count)
    {
        var filler = string.Concat(Enumerable.Repeat(benchmarkText, 11));
        return Build(string.Concat(Enumerable.Range(1, count).Select(_ => P("", R($"Paragraph {_} of the benchmark. {filler}")))));
    }

    [Test]
    [Explicit]
    public async Task Benchmark_Editor()
    {
        var throttle = double.TryParse(Environment.GetEnvironmentVariable("MORPH_BENCH_THROTTLE"), CultureInfo.InvariantCulture, out var rate) ? rate : 1;
        var profile = Environment.GetEnvironmentVariable("MORPH_BENCH_PROFILE") == "1";
        var directory = Path.Combine(AppContext.BaseDirectory, "benchmarks");
        Directory.CreateDirectory(directory);
        var stamp = DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture);

        // A document that fails is reported as failed and the rest still run; the report is written
        // after each, so that a run stopped part way still says what it found.
        var path = Path.Combine(directory, $"editor-{stamp}.md");
        var results = new List<DocumentTimings>();
        foreach (var document in ChosenDocuments())
        {
            var profilePath = profile ? Path.Combine(directory, $"editor-{stamp}-{results.Count + 1}.cpuprofile") : null;
            try
            {
                results.Add(await BenchmarkAsync(document, throttle, profilePath));
            }
            catch (Exception exception)
            {
                results.Add(new(document.Name, 0, double.NaN, double.NaN, double.NaN, [], [], 0, 0, [], exception.Message.Split('\n')[0]));
            }

            Console.WriteLine($"{document.Name}: {results[^1].Error ?? "done"}");
            await File.WriteAllTextAsync(path, Report(results, throttle));
            await File.WriteAllTextAsync(Path.ChangeExtension(path, ".json"), JsonSerializer.Serialize(results, reportJson));
        }

        Console.WriteLine(Report(results, throttle));
        Console.WriteLine($"Written to {path}");
        await Assert.That(results.Where(_ => _.Error != null).Select(_ => $"{_.Name}: {_.Error}")).IsEmpty();
    }

    static async Task<DocumentTimings> BenchmarkAsync(BenchmarkDocument document, double throttle, string? profile)
    {
        var page = await browser!.NewPageAsync();
        try
        {
            await page.AddInitScriptAsync(instrument);
            var devTools = await page.Context.NewCDPSessionAsync(page);
            if (throttle > 1)
            {
                await devTools.SendAsync(
                    "Emulation.setCPUThrottlingRate",
                    new()
                    {
                        ["rate"] = throttle
                    });
            }

            var pagesMode = Environment.GetEnvironmentVariable("MORPH_BENCH_PAGES");
            await page.GotoAsync(string.IsNullOrEmpty(pagesMode) ? $"http://localhost:{port}/edit" : $"http://localhost:{port}/edit?pages={pagesMode}");
            await page.WaitForSelectorAsync(
                ".viewer-open input[type=file]",
                state: WaitForSelectorState.Attached,
                timeout: 120000);
            await QuietAsync(page);

            var opening = await NowAsync(page);
            var watch = Stopwatch.StartNew();
            await page.SetInputFilesAsync(
                ".viewer-open input[type=file]",
                new FilePayload
                {
                    Name = "benchmark.docx",
                    MimeType = ConversionService.Find(InputFormat.Docx).ContentType,
                    Buffer = document.Bytes
                });
            // The first page drawn, or the viewer saying why it never will be: the document could not be
            // opened, or a page could not be painted.
            await page.WaitForSelectorAsync(
                ".viewer-page[data-current][data-rendered-dpi] .text-layer[data-text-state=ready], .error, .viewer-page-message",
                timeout: 600000);
            var opened = watch.Elapsed.TotalMilliseconds;
            var shown = await NowAsync(page);
            if (await page.QuerySelectorAsync(".error, .viewer-page-message") is { } error)
            {
                throw new InvalidOperationException($"The editor could not show the document: {await error.InnerTextAsync()}");
            }

            await page.WaitForSelectorAsync(".viewer[data-edit=on]");
            var openIdle = Math.Max(0, await QuietAsync(page) - opening);
            var pages = await page.Locator(".viewer-page").CountAsync();

            // How long the page answered nothing while the file opened, and for how long at a stretch:
            // read now that it is quiet, a long task being reported a little after it ends.
            var openTasks = (await ReadAsync<List<LongTask>>(page, "morphBenchmark.tasks"))
                .Where(_ => Overlaps(_, opening, shown))
                .ToList();
            var openBlocked = Blocked(openTasks, opening, shown);
            var openLong = openTasks
                .Select(_ => _ with
                {
                    Start = _.Start - opening
                })
                .ToList();

            var editing = await NowAsync(page);
            var rounds = new List<RoundTimings>();
            for (var round = 0; round < Rounds; round++)
            {
                var profiling = profile != null &&
                                round == 0;
                if (profiling)
                {
                    await devTools.SendAsync("Profiler.enable");
                    await devTools.SendAsync(
                        "Profiler.setSamplingInterval",
                        new()
                        {
                            ["interval"] = 200
                        });
                    await devTools.SendAsync("Profiler.start");
                }

                rounds.Add(await RoundAsync(page, document));
                if (profiling)
                {
                    var stopped = await devTools.SendAsync("Profiler.stop");
                    await File.WriteAllTextAsync(profile!, stopped!.Value.GetProperty("profile").GetRawText());
                }
            }

            var frames = (await ReadAsync<List<LongFrame>>(page, "morphBenchmark.frames"))
                .Where(_ => _.Start >= editing)
                .ToList();
            return new(
                document.Name,
                pages,
                opened,
                openIdle,
                openBlocked,
                openLong,
                rounds,
                frames.Sum(_ => _.Duration),
                frames.Sum(_ => _.Layout),
                Attribute(frames));
        }
        finally
        {
            await page.CloseAsync();
        }
    }

    static async Task<RoundTimings> RoundAsync(IPage page, BenchmarkDocument document)
    {
        await QuietAsync(page);

        // Into the first paragraph.
        var point = await PointAtAsync(page, document.First);
        var watch = Stopwatch.StartNew();
        await page.Mouse.ClickAsync(point[0], point[1]);
        var first = await page.WaitForSelectorAsync(
            editor,
            timeout: slowStep);
        var openParagraph = watch.Elapsed.TotalMilliseconds;
        var session = await first!.GetAttributeAsync("data-edit-session");
        await page.Keyboard.PressAsync("Control+End");
        await QuietAsync(page);

        // Typing, with nothing else going on.
        var typingFrom = await NowAsync(page);
        var typing = await TypeTimedAsync(page, benchmarkText);
        var typingTo = await NowAsync(page);

        // On to the second paragraph, which hands the first in before it opens.
        point = await PointAtAsync(page, document.Second);
        await page.EvaluateAsync("session => morphBenchmark.arm('next', 'opened', session)", session);
        watch.Restart();
        await page.Mouse.ClickAsync(point[0], point[1]);
        await page.WaitForSelectorAsync(
            $".edit-box[contenteditable=true]:not([data-edit-session='{session}'])",
            timeout: slowStep);
        var nextParagraph = watch.Elapsed.TotalMilliseconds;
        var nextParagraphInPage = await StepAsync(page, "next");

        // Typing at once, while the pages the first edit changed are painted again — at the paragraph's
        // end, so that the text it is found by stays whole.
        await page.Keyboard.PressAsync("Control+End");
        var hurried = await TypeTimedAsync(page, benchmarkText[..20]);
        await QuietAsync(page);

        // Handing the second in.
        var handingFrom = await NowAsync(page);
        await page.EvaluateAsync("() => morphBenchmark.arm('handIn', 'redrawn')");
        watch.Restart();
        await HandInAsync(page, slowStep);
        var handIn = watch.Elapsed.TotalMilliseconds;
        var handInInPage = await StepAsync(page, "handIn");
        var idleAt = await QuietAsync(page);

        var tasks = await ReadAsync<List<LongTask>>(page, "morphBenchmark.tasks");
        var handInTasks = tasks
            .Where(_ => Overlaps(_, handingFrom, idleAt))
            .Select(_ => _ with
            {
                Start = _.Start - handingFrom
            })
            .ToList();
        return new(
            openParagraph,
            typing,
            Blocked(tasks, typingFrom, typingTo),
            nextParagraph,
            nextParagraphInPage,
            hurried,
            handIn,
            handInInPage,
            Math.Max(0, idleAt - handingFrom),
            Blocked(tasks, handingFrom, idleAt),
            handInTasks);
    }

    // Types text a key at a time, and reads back each key's timing once the frame showing it is done.
    static async Task<List<KeyTiming>> TypeTimedAsync(IPage page, string text)
    {
        var from = await page.EvaluateAsync<int>("() => morphBenchmark.keys.length");
        await page.Keyboard.TypeAsync(
            text,
            delay: 30);
        await page.WaitForFunctionAsync(
            "count => morphBenchmark.keys.length >= count",
            from + text.Length,
            timeout: slowStep);
        return await ReadAsync<List<KeyTiming>>(page, $"morphBenchmark.keys.slice({from})");
    }

    // The middle of the first character of some text, on whichever page has it first, scrolled into
    // view — once that page's text layer has been built.
    static async Task<float[]> PointAtAsync(IPage page, string text)
    {
        try
        {
            return await FindPointAsync(page, text);
        }
        catch (TimeoutException exception)
        {
            var state = await page.EvaluateAsync<string>(
                """
                () => [...document.querySelectorAll('.viewer-page')].map(_ =>
                    `${_.dataset.pageNumber}: text ${_.dataset.textState} dpi ${_.dataset.renderedDpi} '${_.querySelector('.text-layer')?.textContent.slice(0, 200)}'`).join('\n')
                """);
            throw new TimeoutException($"No page has the text '{text}':\n{state}", exception);
        }
    }

    static async Task<float[]> FindPointAsync(IPage page, string text)
    {
        var found = await page.WaitForFunctionAsync(
            """
            text => {
                for (const element of document.querySelectorAll('.viewer-page[data-text-state=ready]')) {
                    const walker = document.createTreeWalker(element.querySelector('.text-layer'), NodeFilter.SHOW_TEXT);
                    const nodes = [];
                    let all = '';
                    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
                        nodes.push([node, all.length]);
                        all += node.data;
                    }

                    const offset = all.indexOf(text);
                    if (offset < 0) {
                        continue;
                    }

                    for (const [node, start] of nodes) {
                        if (offset < start + node.data.length) {
                            node.parentElement.scrollIntoView({ block: 'center' });
                            const range = document.createRange();
                            range.setStart(node, offset - start);
                            range.setEnd(node, offset - start + 1);
                            const box = range.getBoundingClientRect();
                            const x = box.left + box.width / 2;
                            const y = box.top + box.height / 2;
                            return document.elementFromPoint(x, y)?.closest('.edit-box') ? 'covered' : [x, y];
                        }
                    }
                }

                return null;
            }
            """,
            text,
            timeout: slowStep);
        var point = await found.JsonValueAsync<JsonElement>();
        if (point.ValueKind != JsonValueKind.Array)
        {
            throw new InvalidOperationException($"The text '{text}' is under the open editor, so a click there would not leave it.");
        }

        return point.Deserialize<float[]>()!;
    }

    // Waits until the main thread has run no long task for a second, and says when its last one ended,
    // on the page's clock. A long task is reported a little after it ends, so the quiet has to hold
    // over several looks rather than one.
    static async Task<double> QuietAsync(IPage page)
    {
        var watch = Stopwatch.StartNew();
        var quiet = 0;
        while (true)
        {
            var state = await page.EvaluateAsync<double[]>("() => [performance.now(), morphBenchmark.lastTaskEnd]");
            quiet = state[0] - state[1] >= 1000 ? quiet + 1 : 0;
            if (quiet >= 5)
            {
                return state[1];
            }

            if (watch.Elapsed > TimeSpan.FromMinutes(3))
            {
                throw new TimeoutException("The page never went a second without a long task.");
            }

            await Task.Delay(100);
        }
    }

    static Task<double> NowAsync(IPage page) =>
        page.EvaluateAsync<double>("() => performance.now()");

    // A step armed in the page (morphBenchmark.arm), from its press to the change that ended it; NaN
    // when the page saw no press or no end.
    static async Task<double> StepAsync(IPage page, string name)
    {
        var length = await page.EvaluateAsync<double?>(
            "name => { const step = morphBenchmark.steps[name]; return step && step.start !== null && step.end !== null ? step.end - step.start : null; }",
            name);
        return length ?? double.NaN;
    }

    static readonly JsonSerializerOptions pageJson = new(JsonSerializerDefaults.Web);

    static readonly JsonSerializerOptions reportJson = new()
    {
        WriteIndented = true,
        NumberHandling = JsonNumberHandling.AllowNamedFloatingPointLiterals
    };

    static async Task<T> ReadAsync<T>(IPage page, string expression)
    {
        var json = await page.EvaluateAsync<string>($"() => JSON.stringify({expression})");
        return JsonSerializer.Deserialize<T>(json, pageJson)!;
    }

    static bool Overlaps(LongTask task, double from, double to) =>
        task.Start < to &&
        task.Start + task.Duration > from;

    // How long the main thread was held by long tasks between two times.
    static double Blocked(List<LongTask> tasks, double from, double to) =>
        tasks.Sum(_ => Math.Max(0, Math.Min(_.Start + _.Duration, to) - Math.Max(_.Start, from)));

    // What ran in the long frames, by script, longest first.
    static List<ScriptTime> Attribute(List<LongFrame> frames) =>
        frames
            .SelectMany(_ => _.Scripts)
            .GroupBy(_ => $"{FileOf(_.Source)} {_.Name} ← {_.Invoker}".Trim())
            .Select(_ => new ScriptTime(_.Key, _.Count(), _.Sum(script => script.Duration)))
            .OrderByDescending(_ => _.Duration)
            .Take(8)
            .ToList();

    static string FileOf(string? url)
    {
        if (url == null)
        {
            return "";
        }

        return url[(url.LastIndexOf('/') + 1)..];
    }

    static string Report(List<DocumentTimings> results, double throttle)
    {
#if DEBUG
        const string configuration = "Debug";
#else
        const string configuration = "Release";
#endif
        var builder = new StringBuilder();
        builder.AppendLine("# Editor benchmark");
        builder.AppendLine();
        builder.AppendLine(
            $"Chromium {browser!.Version}, {Environment.ProcessorCount} logical cores, CPU throttled {throttle}x, " +
            $"{configuration} build, pages {Environment.GetEnvironmentVariable("MORPH_BENCH_PAGES") ?? "svg (the default)"}, {DateTime.Now:yyyy-MM-dd HH:mm}. Milliseconds; a step's time is the median of {Rounds} rounds, " +
            "a key's the percentile over all of them. A key is timed from the browser receiving it to the end of the frame " +
            "that shows it; its handler is the editor's own beforeinput. A long task is one over 50 ms, during which the page answers nothing. " +
            "A step is timed from the test process, across Playwright's waits, which poll in animation frames that do not come while " +
            ".NET holds the thread; \"in the page\" times it from the press that starts it to the change in the page that ends it.");
        builder.AppendLine();
        builder.AppendLine("## Typing");
        builder.AppendLine();
        builder.AppendLine("| Document | Pages | Click → editor | Key p50 | Key p95 | Key max | Handler p50 | Handler max | Blocked while typing | Keys after moving on: p50 | p95 | max |");
        builder.AppendLine("| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |");
        foreach (var result in results)
        {
            var keys = result.Rounds.SelectMany(_ => _.Typing).ToList();
            var latencies = keys.Select(_ => _.Latency).ToList();
            var handlers = keys.Select(_ => _.Script).ToList();
            var hurried = result.Rounds.SelectMany(_ => _.Hurried).Select(_ => _.Latency).ToList();
            builder.AppendLine(
                $"| {result.Name} | {result.Pages} | {Ms(Median(result.Rounds.Select(_ => _.OpenParagraph)))} | " +
                $"{Ms(Percentile(latencies, 0.5))} | {Ms(Percentile(latencies, 0.95))} | {Ms(Percentile(latencies, 1))} | " +
                $"{Ms(Percentile(handlers, 0.5))} | {Ms(Percentile(handlers, 1))} | {Ms(result.Rounds.Sum(_ => _.BlockedWhileTyping))} | " +
                $"{Ms(Percentile(hurried, 0.5))} | {Ms(Percentile(hurried, 0.95))} | {Ms(Percentile(hurried, 1))} |");
        }

        // While a file opens the work takes turns with the browser (Pacer), so the time until its first
        // page is one thing and how long the page answered nothing another.
        builder.AppendLine();
        builder.AppendLine("## Opening");
        builder.AppendLine();
        builder.AppendLine("| Document | Pages | Open → first page | Open → idle | Long tasks until the first page | Longest task |");
        builder.AppendLine("| --- | ---: | ---: | ---: | ---: | ---: |");
        foreach (var result in results)
        {
            builder.AppendLine(
                $"| {result.Name} | {result.Pages} | {Ms(result.Open)} | {Ms(result.OpenIdle)} | {Ms(result.OpenBlocked)} | {Ms(result.OpenLongest)} |");
        }

        // The turns the work takes are long tasks too, each a little over the turn's length. What stands
        // out of them is work that is still one piece: reading the file, or a part of it not yet in steps.
        builder.AppendLine();
        builder.AppendLine("## The longest tasks while opening");
        builder.AppendLine();
        builder.AppendLine("Each of a fifth of a second or more, as its start after the file was chosen, then its length.");
        builder.AppendLine();
        foreach (var result in results)
        {
            var tasks = result.OpenTasks.Where(_ => _.Duration >= 200).Select(_ => $"{Ms(_.Start)}+{Ms(_.Duration)}");
            builder.AppendLine($"- {result.Name}: {string.Join(", ", tasks)}");
        }

        builder.AppendLine();
        builder.AppendLine("## Edits");
        builder.AppendLine();
        builder.AppendLine("| Document | Open → first page | Open → idle | Click next paragraph → editor | in the page | Hand in → page redrawn | in the page | Hand in → idle | Long tasks after hand in | Longest task |");
        builder.AppendLine("| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |");
        foreach (var result in results)
        {
            builder.AppendLine(
                $"| {result.Name} | {Ms(result.Open)} | {Ms(result.OpenIdle)} | {Ms(Median(result.Rounds.Select(_ => _.NextParagraph)))} | " +
                $"{Ms1(Median(result.Rounds.Select(_ => _.NextParagraphInPage)))} | " +
                $"{Ms(Median(result.Rounds.Select(_ => _.HandIn)))} | {Ms1(Median(result.Rounds.Select(_ => _.HandInInPage)))} | " +
                $"{Ms(Median(result.Rounds.Select(_ => _.HandInIdle)))} | " +
                $"{Ms(Median(result.Rounds.Select(_ => _.HandInBlocked)))} | {Ms(Median(result.Rounds.Select(_ => _.HandInLongest)))} |");
        }

        // Each step .NET takes runs as a task of its own — the edit written into the file, the file laid
        // out again, each page painted — so the long tasks after a hand in, in order, are its steps.
        builder.AppendLine();
        builder.AppendLine("## Long tasks after the last hand in");
        builder.AppendLine();
        builder.AppendLine("Each as its start after Escape, then its length.");
        builder.AppendLine();
        foreach (var result in results.Where(_ => _.Rounds.Count > 0))
        {
            var tasks = result.Rounds[^1].HandInTasks.Select(_ => $"{Ms(_.Start)}+{Ms(_.Duration)}");
            builder.AppendLine($"- {result.Name}: {string.Join(", ", tasks)}");
        }

        builder.AppendLine();
        builder.AppendLine("## Long animation frames while editing");
        foreach (var result in results)
        {
            builder.AppendLine();
            builder.AppendLine($"**{result.Name}**: {Ms(result.FrameTotal)} ms in long frames, {Ms(result.FrameLayout)} of it style, layout and paint.");
            builder.AppendLine();
            foreach (var script in result.Scripts)
            {
                builder.AppendLine($"- {Ms(script.Duration)} ms, {script.Count}×: `{script.Script}`");
            }
        }

        var failed = results.Where(_ => _.Error != null).ToList();
        if (failed.Count > 0)
        {
            builder.AppendLine();
            builder.AppendLine("## Failed");
            builder.AppendLine();
            foreach (var result in failed)
            {
                builder.AppendLine($"- {result.Name}: {result.Error}");
            }
        }

        return builder.ToString();
    }

    static double Median(IEnumerable<double> values) =>
        Percentile(values.ToList(), 0.5);

    // Nearest rank.
    static double Percentile(List<double> values, double fraction)
    {
        if (values.Count == 0)
        {
            return double.NaN;
        }

        var sorted = values.Order().ToList();
        return sorted[Math.Clamp((int) Math.Ceiling(fraction * sorted.Count) - 1, 0, sorted.Count - 1)];
    }

    static string Ms(double value)
    {
        if (double.IsNaN(value))
        {
            return "–";
        }

        return value.ToString("0", CultureInfo.InvariantCulture);
    }

    // To a tenth: a step timed in the page is exact enough for one.
    static string Ms1(double value)
    {
        if (double.IsNaN(value))
        {
            return "–";
        }

        return value.ToString("0.0", CultureInfo.InvariantCulture);
    }

    record BenchmarkDocument(string Name, byte[] Bytes, string First, string Second);

    // Every timing is written to the report's JSON, which ReSharper does not see as a read.
    // ReSharper disable NotAccessedPositionalProperty.Local
    record KeyTiming(double Start, double Delay, double Script, double Latency);
    // ReSharper restore NotAccessedPositionalProperty.Local

    record LongTask(double Start, double Duration);

    record LongFrame(double Start, double Duration, double Layout, List<FrameScript> Scripts);

    record FrameScript(string? Invoker, string? Source, string? Name, double Duration);

    record ScriptTime(string Script, int Count, double Duration);

    record RoundTimings(
        double OpenParagraph,
        List<KeyTiming> Typing,
        double BlockedWhileTyping,
        double NextParagraph,
        double NextParagraphInPage,
        List<KeyTiming> Hurried,
        double HandIn,
        double HandInInPage,
        double HandInIdle,
        double HandInBlocked,
        List<LongTask> HandInTasks)
    {
        public double HandInLongest => HandInTasks.Select(_ => _.Duration).DefaultIfEmpty(0).Max();
    }

    record DocumentTimings(
        string Name,
        int Pages,
        double Open,
        double OpenIdle,
        double OpenBlocked,
        List<LongTask> OpenTasks,
        List<RoundTimings> Rounds,
        double FrameTotal,
        double FrameLayout,
        List<ScriptTime> Scripts,
        string? Error = null)
    {
        public double OpenLongest => OpenTasks.Select(_ => _.Duration).DefaultIfEmpty(0).Max();
    }
}
