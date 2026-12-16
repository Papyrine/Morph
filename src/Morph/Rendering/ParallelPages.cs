/// <summary>
/// Paints the pages of a laid-out document on several threads at once and hands them to the caller in
/// page order (<see cref="ImageExportOptions.MaxDegreeOfParallelism"/>).
///
/// Painting is the cheap half to split: the tree is already paginated, so a page's pixels depend on
/// nothing but its own items. What is not shareable is the render context — its font, paint and image
/// caches are plain dictionaries, and the reusable paints it hands out are mutated per draw — so each
/// worker paints with one of its own, and they are disposed when the painting is done. Pages are
/// encoded into memory as they finish and delivered in order once their batch is painted: all of them
/// for a document laid out whole, and a few for each worker at a time for pages that come as the
/// layout finishes them (<see cref="PaintStream{TContext}"/>).
/// </summary>
static class ParallelPages
{
    // How many pages of a stream of them each worker paints a batch: enough that a worker is seldom
    // left waiting for the others at a batch's end, and few enough that a batch's images take little
    // memory.
    const int batchPerWorker = 8;

    public static void Paint<TContext>(
        IReadOnlyList<LaidOutPage> pages,
        int degreeOfParallelism,
        Func<TContext> createContext,
        Action<TContext, LaidOutPage, Action<Action<Stream>>> paintPage,
        Action<Action<Stream>> pageCallback,
        Cancel cancel = default,
        ProgressReports.Painting? progress = null)
        where TContext : IDisposable
    {
        using var contexts = new Contexts<TContext>(createContext);
        PaintBatch(pages, degreeOfParallelism, contexts, paintPage, pageCallback, cancel, progress);
    }

    /// <summary>
    /// Paints the pages as they come, a batch at a time, each batch handed over in page order once it
    /// is painted, and the next taken only then: a page is held from when it comes until its batch is
    /// handed over. Returns how many pages there were.
    /// </summary>
    public static int PaintStream<TContext>(
        IEnumerable<LaidOutPage> pages,
        int degreeOfParallelism,
        Func<TContext> createContext,
        Action<TContext, LaidOutPage, Action<Action<Stream>>> paintPage,
        Action<Action<Stream>> pageCallback,
        Cancel cancel = default,
        ProgressReports.Painting? progress = null)
        where TContext : IDisposable
    {
        using var contexts = new Contexts<TContext>(createContext);
        var count = 0;
        foreach (var batch in pages.Chunk(degreeOfParallelism * batchPerWorker))
        {
            PaintBatch(batch, degreeOfParallelism, contexts, paintPage, pageCallback, cancel, progress);
            count += batch.Length;
        }

        return count;
    }

    static void PaintBatch<TContext>(
        IReadOnlyList<LaidOutPage> pages,
        int degreeOfParallelism,
        Contexts<TContext> contexts,
        Action<TContext, LaidOutPage, Action<Action<Stream>>> paintPage,
        Action<Action<Stream>> pageCallback,
        Cancel cancel,
        ProgressReports.Painting? progress)
        where TContext : IDisposable
    {
        var encoded = new byte[pages.Count][];
        Parallel.For(
            0,
            pages.Count,
            new()
            {
                MaxDegreeOfParallelism = degreeOfParallelism,
                CancellationToken = cancel
            },
            contexts.Take,
            (index, _, context) =>
            {
                paintPage(
                    context,
                    pages[index],
                    write =>
                    {
                        using var buffer = new MemoryStream();
                        write(buffer);
                        encoded[index] = buffer.ToArray();
                    });
                progress?.Painted();
                return context;
            },
            contexts.Return);

        foreach (var page in encoded)
        {
            pageCallback(_ => _.Write(page));
        }
    }

    // The render contexts the workers paint with: each made when a worker finds none free, taken by
    // one worker at a time, and kept for the next batch's, until all are disposed together.
    sealed class Contexts<TContext>(Func<TContext> create) : IDisposable
        where TContext : IDisposable
    {
        readonly ConcurrentBag<TContext> free = [];
        readonly ConcurrentBag<TContext> made = [];

        public TContext Take()
        {
            if (free.TryTake(out var context))
            {
                return context;
            }

            context = create();
            made.Add(context);
            return context;
        }

        public void Return(TContext context) =>
            free.Add(context);

        public void Dispose()
        {
            foreach (var context in made)
            {
                context.Dispose();
            }
        }
    }
}
