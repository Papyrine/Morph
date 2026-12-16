using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using OoxmlEmbeddedObject = DocumentFormat.OpenXml.Wordprocessing.EmbeddedObject;
using OoxmlRun = DocumentFormat.OpenXml.Wordprocessing.Run;

/// <summary>
/// What <see cref="DocumentParser"/> reads off the body beside its block structure: the fields, the
/// tracked changes, the comment and bookmark anchors, the embedded objects, the feature flags, and each
/// block's section properties and anchored drawings. Each was a whole-body walk of its own, a dozen in all;
/// here each of the body's elements is walked once, as the parse comes to it (<see cref="Read"/>), so a
/// body read a stretch at a time (<see cref="BodyReader"/>) is walked as it is read. What the parse needs
/// of the whole body before it starts is <see cref="BodyOutline"/>'s.
///
/// It keeps what it finds of each, never the body's paragraphs or runs at large, which a parse lets go of
/// as it reads them (<c>DocumentParser.ParseElements</c>): the field codes are read here, and each anchor's
/// paragraph is numbered as the walk meets it.
/// </summary>
sealed class BodyScan(Cancel cancel)
{
    public List<SimpleField> SimpleFields { get; } = [];
    public List<InsertedRun> Insertions { get; } = [];
    public List<DeletedRun> Deletions { get; } = [];

    /// <summary>The section properties of the element last read, in document order.</summary>
    public List<SectionProperties> BlockSections { get; } = [];

    /// <summary>Whether the element last read anchors a drawing.</summary>
    public bool BlockHasAnchors { get; private set; }

    // Paragraph: the ordinal, among the body's paragraphs in document order, of the innermost one the
    // range starts in. Null for a start that stands outside any.
    public List<(CommentRangeStart Start, int? Paragraph)> CommentStarts { get; } = [];

    // The innermost comment range each run of the element last read stands in, by the order the walk
    // meets the range's start, the run and the range's end, a range started in an earlier element
    // included. A run in no range is absent.
    public Dictionary<OoxmlRun, string> CommentedRuns { get; } = [];

    // Paragraph as for CommentStarts.
    public List<(BookmarkStart Start, int? Paragraph)> BookmarkStarts { get; } = [];
    public List<OoxmlEmbeddedObject> EmbeddedObjects { get; } = [];

    // The complex fields (w:fldChar ... w:instrText ... w:fldChar) of the body's runs, in document order.
    public FieldParser.ComplexFields Fields { get; } = new();

    bool hasCharts;
    bool hasSmartArt;
    bool hasMath;
    bool hasGradients;
    bool hasBezier;
    bool has3d;
    bool hasConnectors;
    bool hasDuotone;

    // The paragraph the walk last met and those it stands in, outermost first, with their ordinals. A
    // walk in document order meets a paragraph before anything in it, so whatever paragraph an element
    // stands in is among these when the walk meets the element.
    readonly List<(Paragraph Paragraph, int Ordinal)> open = [];
    int paragraphs;

    // The comment ranges open where the walk is, innermost last.
    readonly List<string> openComments = [];

    /// <summary>
    /// Reads the next of the body's elements, which are read in document order, checking the
    /// cancellation at each paragraph.
    /// </summary>
    public void Read(OpenXmlElement block)
    {
        BlockSections.Clear();
        BlockHasAnchors = false;
        CommentedRuns.Clear();
        Visit(block);
        foreach (var element in block.Descendants())
        {
            Visit(element);
        }
    }

    void Visit(OpenXmlElement element)
    {
        switch (element)
        {
            case Paragraph paragraph:
                cancel.ThrowIfCancellationRequested();
                Enter(paragraph);
                break;
            case OoxmlRun run:
                Fields.Read(run);
                if (openComments.Count > 0)
                {
                    CommentedRuns[run] = openComments[^1];
                }

                break;
            case CommentRangeEnd end:
                if (end.Id?.Value is { } endId)
                {
                    openComments.Remove(endId);
                }

                break;
            case SectionProperties section:
                BlockSections.Add(section);
                break;
            case SimpleField field:
                SimpleFields.Add(field);
                break;
            case InsertedRun inserted:
                Insertions.Add(inserted);
                break;
            case DeletedRun deleted:
                Deletions.Add(deleted);
                break;
            case CommentRangeStart start:
                CommentStarts.Add((start, OrdinalOfParagraphAround(start)));
                if (start.Id?.Value is { } startId)
                {
                    openComments.Add(startId);
                }

                break;
            case BookmarkStart start:
                BookmarkStarts.Add((start, OrdinalOfParagraphAround(start)));
                break;
            case OoxmlEmbeddedObject embedded:
                EmbeddedObjects.Add(embedded);
                break;
            case DW.Anchor:
                BlockHasAnchors = true;
                break;
            default:
                Detect(element);
                break;
        }
    }

    // The paragraph just met stands in those of the open ones up to the innermost it stands in, and the
    // rest are closed.
    void Enter(Paragraph paragraph)
    {
        var around = InnermostParagraph(paragraph);
        var kept = around == null ? 0 : IndexOfOpen(around) + 1;
        open.RemoveRange(kept, open.Count - kept);
        open.Add((paragraph, paragraphs++));
    }

    int? OrdinalOfParagraphAround(OpenXmlElement element)
    {
        if (InnermostParagraph(element) is not { } around)
        {
            return null;
        }

        var index = IndexOfOpen(around);
        if (index < 0)
        {
            return null;
        }

        return open[index].Ordinal;
    }

    int IndexOfOpen(Paragraph paragraph)
    {
        for (var index = open.Count - 1; index >= 0; index--)
        {
            if (ReferenceEquals(open[index].Paragraph, paragraph))
            {
                return index;
            }
        }

        return -1;
    }

    static Paragraph? InnermostParagraph(OpenXmlElement element)
    {
        for (var current = element.Parent; current != null; current = current.Parent)
        {
            if (current is Paragraph paragraph)
            {
                return paragraph;
            }
        }

        return null;
    }

    // hasWatermark is determined from the header parts, extracted alongside the watermark list.
    public DocumentFeatures Features(bool hasWatermark) =>
        new()
        {
            HasCharts = hasCharts,
            HasSmartArt = hasSmartArt,
            HasMath = hasMath,
            HasWatermarks = hasWatermark,
            HasGradientFills = hasGradients,
            HasBezierShapes = hasBezier,
            Has3dEffects = has3d,
            HasConnectors = hasConnectors,
            HasDuotoneEffects = hasDuotone
        };

    void Detect(OpenXmlElement element)
    {
        switch (element.LocalName)
        {
            case "oMath":
            case "oMathPara":
                hasMath = true;
                break;
            case "graphicData":
                var uri = element.AttributeValue("uri");
                if (uri == "http://schemas.openxmlformats.org/drawingml/2006/chart")
                {
                    hasCharts = true;
                }
                else if (uri == "http://schemas.openxmlformats.org/drawingml/2006/diagram")
                {
                    hasSmartArt = true;
                }

                break;
            case "gradFill":
                hasGradients = true;
                break;
            case "custGeom":
                hasBezier = true;
                break;
            case "sp3d":
            case "scene3d":
                has3d = true;
                break;
            case "cxnSp":
                hasConnectors = true;
                break;
            case "duotone":
            case "clrChange":
                hasDuotone = true;
                break;
        }
    }
}
