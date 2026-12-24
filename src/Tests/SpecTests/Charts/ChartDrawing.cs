/// <summary>
/// What <see cref="ChartComposer"/> drew for a chart: its shapes and its text apart, each as it lands on
/// the page. A shape inside a clip is given with the box it is clipped to.
/// </summary>
sealed class ChartDrawing
{
    public required IReadOnlyList<PlacedShape> Shapes { get; init; }

    public required IReadOnlyList<ChartLabel> Labels { get; init; }

    /// <summary>The box a shape is clipped to, for those that are.</summary>
    public required IReadOnlyDictionary<PlacedShape, PlacedClipGroup> Clips { get; init; }

    public IEnumerable<string> Texts => Labels.Select(_ => _.Text);

    public ChartLabel Label(string text) => Labels.Single(_ => _.Text == text);

    /// <summary>The shapes filled with a colour, in the order they are drawn.</summary>
    public List<PlacedShape> Filled(string color) =>
        [.. Shapes.Where(_ => _.Shape.FillColorHex == color)];

    /// <summary>
    /// The faces of a 3-D chart in one of the test colours, a full red, green or blue, whatever the light on them, in
    /// the order they are drawn.
    /// </summary>
    public List<PlacedShape> Faces(string color) =>
        [.. Shapes.Where(_ => _.Shape.FillColorHex is { } fill && Hue(fill) == Hue(color))];

    /// <summary>Which of a colour's channels is the greatest: red (0), green or blue.</summary>
    public static int Hue(string color) =>
        Enumerable.Range(0, 3).MaxBy(_ => Convert.ToInt32(color.Substring(_ * 2, 2), 16));

    /// <summary>The straight strokes in a colour, from each one's start to its end.</summary>
    public List<((float X, float Y) From, (float X, float Y) To)> Strokes(string color) =>
    [
        .. Shapes
            .Where(_ => _.Shape is {FillColorHex: null, Subpaths: [{Count: 2}]} && _.Shape.LineColorHex == color)
            .Select(_ => (Place(_, 0), Place(_, 1)))
    ];

    static (float X, float Y) Place(PlacedShape shape, int point)
    {
        var (x, y) = shape.Shape.Subpaths![0][point];
        return ((float) (shape.X + x * shape.Width), (float) (shape.Y + y * shape.Height));
    }

    /// <summary>A shape's outline in page points.</summary>
    public static List<(float X, float Y)> Outline(PlacedShape shape) =>
        [.. Enumerable.Range(0, shape.Shape.Subpaths![0].Count).Select(_ => Place(shape, _))];

    public static ChartDrawing Of(ChartModel chart, float width, float height, double scale = 1)
    {
        // Each label stands in the tree as an empty shape of its own, so the groups around it are known.
        var texts = new Dictionary<PlacedItem, (string Text, RunProperties Properties)>(ReferenceEqualityComparer.Instance);
        var composer = new ChartComposer(LayoutTestFonts.Measurer, (elements, x, y, boxWidth, boxHeight, _) =>
        {
            var paragraphs = elements.OfType<ParagraphElement>().ToList();
            var text = string.Join('\n', paragraphs.Select(_ => string.Concat(_.Runs.Select(run => run.Text))));
            var item = new PlacedShape(x, y, boxWidth, boxHeight, new()
            {
                WidthPoints = boxWidth,
                HeightPoints = boxHeight
            });
            texts[item] = (text, paragraphs[0].Runs[0].Properties);
            return [item];
        });

        var shapes = new List<PlacedShape>();
        var labels = new List<ChartLabel>();
        var clips = new Dictionary<PlacedShape, PlacedClipGroup>(ReferenceEqualityComparer.Instance);

        void Collect(PlacedItem item, PlacedClipGroup? clip, double rotation)
        {
            switch (item)
            {
                case PlacedClipGroup group:
                    foreach (var child in group.Items)
                    {
                        Collect(child, group, rotation);
                    }

                    break;
                case PlacedRotatedGroup group:
                    foreach (var child in group.Items)
                    {
                        Collect(child, clip, group.RotationDegrees);
                    }

                    break;
                case PlacedShape when texts.TryGetValue(item, out var text):
                    labels.Add(new(text.Text, item.X, item.Y, item.Width, item.Height, rotation, text.Properties));
                    break;
                case PlacedShape shape:
                    shapes.Add(shape);
                    if (clip != null)
                    {
                        clips[shape] = clip;
                    }

                    break;
            }
        }

        foreach (var item in composer.Compose(chart, 0, 0, width, height, scale))
        {
            Collect(item, null, 0);
        }

        return new()
        {
            Shapes = shapes,
            Labels = labels,
            Clips = clips
        };
    }
}
