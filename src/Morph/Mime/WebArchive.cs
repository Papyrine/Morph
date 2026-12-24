using AngleSharp.Html.Dom;

namespace Morph;

/// <summary>
/// A web page saved with its pictures in one file (MHTML, "Single File Web Page"). Whatever the page asks for is
/// looked for among the parts of the file and nowhere else.
/// </summary>
static class WebArchive
{
    // What the addresses of a page that does not say where it was are relative to (RFC 2557)
    static readonly Uri nowhere = new("thismessage:/");

    /// <summary>
    /// The page, with its pictures and its style sheets in it, or null where the file holds none. It is the first page
    /// of the file, whatever part the file says to start at: Word 16 passes that over (2026-12-24).
    /// </summary>
    public static IHtmlDocument? Read(byte[] file, EmbeddedBudget budget)
    {
        var parts = MimeReader.Read(file);
        if (parts.Find(_ => _.Type.Is("text/html", "application/xhtml+xml")) is not { } first)
        {
            return null;
        }

        var page = HtmlParser.ReadPage(EmbeddedCharset.ReadPage(first.Decode(), first.Type.Parameters.GetValueOrDefault("charset")));
        var around = Absolute(first.Location, nowhere) ?? nowhere;
        var place = Absolute(page.QuerySelector("base")?.GetAttribute("href"), around) ?? around;
        var byId = new Dictionary<string, MimePart>();
        var byAddress = new Dictionary<string, MimePart>(StringComparer.OrdinalIgnoreCase);
        foreach (var part in parts)
        {
            if (part.Id != null)
            {
                byId.TryAdd(part.Id, part);
            }

            if (Absolute(part.Location, around) is { } location)
            {
                byAddress.TryAdd(location.AbsoluteUri, part);
            }
        }

        foreach (var image in page.QuerySelectorAll("img[src]"))
        {
            // Each use of a picture is read into the page, so that a small file can ask for a great deal.
            if (Find(image.GetAttribute("src")) is { } part &&
                budget.Take(part.Encoded.Length))
            {
                Fill(image, part.Type.Value, part.Decode());
            }
        }

        foreach (var link in page.QuerySelectorAll("link[href]"))
        {
            if (link.GetAttribute("rel")?.Contains("stylesheet", StringComparison.OrdinalIgnoreCase) == true &&
                Find(link.GetAttribute("href")) is { } part &&
                budget.Take(part.Encoded.Length))
            {
                var style = page.CreateElement("style");
                style.TextContent = EmbeddedCharset.ReadText(part.Decode(), part.Type.Parameters.GetValueOrDefault("charset"));
                link.Replace(style);
            }
        }

        return page;

        MimePart? Find(string? address)
        {
            const string id = "cid:";
            if (address?.Trim() is { } name &&
                name.StartsWith(id, StringComparison.OrdinalIgnoreCase))
            {
                return byId.GetValueOrDefault(Uri.UnescapeDataString(name[id.Length..]));
            }

            return Absolute(address, place) is { } wanted ? byAddress.GetValueOrDefault(wanted.AbsoluteUri) : null;
        }
    }

    // A side the page does not size, or sizes in percent, is the picture's own at its own resolution, and not the
    // other in proportion as it is of a picture written into its page: Word stands one of 40 by 30 pixels with
    // width=80 60pt wide and 22.5pt high (2026-12-24).
    static void Fill(IElement image, string type, byte[] picture)
    {
        image.SetAttribute("src", $"data:{type};base64,{Convert.ToBase64String(picture)}");
        if (!ImageHeader.TryReadSizePoints(picture, out var width, out var height))
        {
            return;
        }

        foreach (var (name, points) in new[] {("width", width), ("height", height)})
        {
            if (HtmlLength.Dimension(image.GetAttribute(name)).Points == null)
            {
                image.SetAttribute(name, (points / HtmlLength.PixelsToPoints).ToString(CultureInfo.InvariantCulture));
            }
        }
    }

    static Uri? Absolute(string? address, Uri around) =>
        address != null &&
        Uri.TryCreate(around, address.Trim(), out var uri)
            ? uri
            : null;
}
