using System.Buffers.Binary;
using static EmbeddedFile;

/// <summary>
/// A web page saved in one file (MHT) and embedded in a document (<c>w:altChunk</c>) prints as the page does, with
/// the pictures the file holds, and nothing is fetched. The lines here are what Word 16 printed of the same files,
/// read off its XPS (2026-12-24).
/// </summary>
public class EmbeddedArchiveTests
{
    const string archive = "message/rfc822";
    const string pageType = "Content-Type: text/html; charset=\"us-ascii\"";

    // The document's text is Calibri 16 in red, 5pt apart.
    static readonly string documentStyles = Defaults(Font("Calibri") + Size(16), After(5)) + Normal(Color("C00000"));

    // A picture of 40 by 30 pixels, and the same at 192 dots to the inch
    static readonly byte[] red = Png(40, 30);
    static readonly byte[] dense = Png(40, 30, dotsPerMetre: 7559);

    [Test]
    public async Task APage_IsPrintedInItsPlace() =>
        await Prints(
            Host(Message("Content-Type: text/html; charset=\"utf-8\"\r\nContent-Transfer-Encoding: quoted-printable", "<html><head><meta http-equiv=\"Content-Type\" content=\"text/html; charset=utf-8\"></head><body><p>=C3=A9=E2=82=ACx</p></body></html>")),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 117.1 Times New Roman 12 000000 é€x
            1 72.1 148.9 Calibri 16 C00000 after
            """);

    // The page's own word for its encoding is the one Word goes by. What the headers alone say Word passes over,
    // and reads the page as the Windows it runs on would; here they are taken at their word.
    [Test]
    [Arguments("", "windows-1251", "<meta charset=\"utf-8\">", "utf-8")]
    [Arguments("", "utf-8", "<meta http-equiv=\"Content-Type\" content=\"text/html; charset=windows-1251\">", "windows-1251")]
    [Arguments("; charset=\"windows-1251\"", "windows-1251", "", null)]
    [Arguments("; charset=KOI8-R", "koi8-r", "", null)]
    [Arguments("; charset=nonsense", "utf-8", "", null)]
    [Arguments("", "utf-8", "", null)]
    public async Task APagesEncoding_IsTheOneItSays(string header, string encoding, string head, string? own)
    {
        var bytes = EncodingOf(own ?? encoding).GetBytes($"<html><head>{head}</head><body><p>Привет</p></body></html>");
        await Assert.That(Text(Message($"Content-Type: text/html{header}\r\nContent-Transfer-Encoding: base64", Lines(bytes)))).IsEqualTo("before Привет after");
    }

    // A page that names no encoding and is not UTF-8 is windows-1252, in an archive and by itself.
    [Test]
    public async Task APageOfNoNamedEncoding_IsWindows1252()
    {
        byte[] page = [.. "<p>caf"u8, 0xE9, (byte) ' ', 0x80, .. "5</p>"u8];
        await Assert.That(Text([.. "MIME-Version: 1.0\r\nContent-Type: text/html\r\nContent-Transfer-Encoding: 8bit\r\n\r\n"u8, .. page])).IsEqualTo("before café €5 after");
        await Assert.That(Text(page, "text/html")).IsEqualTo("before café €5 after");
        await Assert.That(Text([.. "<meta charset=windows-1251>"u8, .. page], "text/html")).IsEqualTo("before cafй Ђ5 after");
        await Assert.That(Text([0xFF, 0xFE, .. Encoding.Unicode.GetBytes("<p>Привет</p>")], "text/html")).IsEqualTo("before Привет after");
    }

    // Seven-bit text has no escapes in it, and an equals sign at the end of a quoted line joins it to the next.
    [Test]
    public async Task ATransferEncoding_IsUndone()
    {
        await Assert.That(Text(Message(pageType, "<p>a=20=3D</p>"))).IsEqualTo("before a=20=3D after");
        await Assert.That(Text(Message($"{pageType}\r\nContent-Transfer-Encoding: quoted-printable", "<p>so=\r\nft =3D brea= \r\nk =zz</p>"))).IsEqualTo("before soft = break =zz after");
        await Assert.That(Text(Message($"{pageType}\r\nContent-Transfer-Encoding: BASE64", Lines("<p>base64</p>"u8.ToArray())))).IsEqualTo("before base64 after");
    }

    [Test]
    [Arguments("cid:red@x", "Content-ID: <red@x>")]
    [Arguments("cid:red%40x", "Content-ID: <red@x>")]
    [Arguments("file:///C:/page_files/image001.png", "Content-Location: file:///C:/page_files/image001.png")]
    [Arguments("page_files/image001.png", "Content-Location: file:///C:/page_files/image001.png")]
    [Arguments("image001.png", "Content-Location: image001.png")]
    public async Task APicture_IsFoundInTheFile(string source, string header) =>
        await Prints(
            Host(Related($"<html><body><p>a<img src=\"{source}\">b</p></body></html>", (header, red))),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 128.5 Times New Roman 12 000000 ab
            1 72.1 160.3 Calibri 16 C00000 after
            """);

    // What the file does not hold is not looked for.
    [Test]
    [Arguments("cid:blue@x")]
    [Arguments("http://localhost:9/image001.png")]
    [Arguments("file:///C:/Windows/Web/Wallpaper/Windows/img0.jpg")]
    public async Task APictureThatIsNotInTheFile_IsLeftOut(string source)
    {
        var paragraphs = Paragraphs(Related($"<html><body><p>a<img src=\"{source}\">b</p></body></html>", ("Content-ID: <red@x>", red)));
        await Assert.That(paragraphs[1].Runs.Any(_ => _.InlineImageData != null)).IsFalse();
        await Assert.That(paragraphs[1].Runs.Text()).IsEqualTo("ab");
    }

    // Word's own measures of these, in points, off the document it made of the page.
    [Test]
    [Arguments("", 40, "30x22.5")]
    [Arguments("", 80, "15x11.25")]
    [Arguments("width=80", 40, "60x22.5")]
    [Arguments("height=90", 40, "30x67.5")]
    [Arguments("width=80 height=90", 40, "60x67.5")]
    [Arguments("width=50%", 40, "30x22.5")]
    public async Task APicture_StandsAtItsOwnSize(string attributes, int width, string expected)
    {
        var paragraphs = Paragraphs(Related($"<html><body><p>a<img src=\"cid:it\" {attributes}>b</p></body></html>", ("Content-ID: <it>", width == 40 ? red : dense)));
        var picture = paragraphs[1].Runs.Single(_ => _.InlineImageData != null);
        await Assert.That(string.Create(CultureInfo.InvariantCulture, $"{picture.InlineImageWidthPoints:0.##}x{picture.InlineImageHeightPoints:0.##}")).IsEqualTo(expected);
    }

    // The page is the first there is, whichever part the file says to start at and however deep it is.
    [Test]
    [Arguments("Content-Type: multipart/related; boundary=\"x\"; start=\"<two>\"\r\n\r\n--x\r\nContent-ID: <one>\r\nContent-Type: text/html\r\n\r\n<p>one</p>\r\n--x\r\nContent-ID: <two>\r\nContent-Type: text/html\r\n\r\n<p>two</p>\r\n--x--\r\n")]
    [Arguments("Content-Type: multipart/alternative; boundary=\"x\"\r\n\r\n--x\r\nContent-Type: text/plain\r\n\r\nplain\r\n--x\r\nContent-Type: text/html\r\n\r\n<p>one</p>\r\n--x--\r\n")]
    [Arguments("Content-Type: multipart/mixed; boundary=\"m\"\r\n\r\n--m\r\nContent-Type: multipart/related; boundary=\"r\"\r\n\r\n--r\r\nContent-Type: multipart/alternative; boundary=\"a\"\r\n\r\n--a\r\nContent-Type: text/plain\r\n\r\nplain\r\n--a\r\nContent-Type: text/html\r\n\r\n<p>one</p>\r\n--a--\r\n--r--\r\n--m\r\nContent-Type: text/html\r\n\r\n<p>attached</p>\r\n--m--\r\n")]
    [Arguments("content-type: MULTIPART/RELATED;\r\n\ttype=\"text/html\";\r\n\tboundary=\"x y\"\r\n\r\n--x y\r\nCONTENT-TYPE: text/html;\r\n charset=us-ascii\r\n\r\n<p>one</p>\r\n--x y--\r\n")]
    [Arguments("Content-Type: multipart/related; boundary=x\r\n\r\n--x  \r\nContent-Type: text/html\r\n\r\n<p>one</p>\r\n--xy\r\n")]
    public async Task ThePage_IsTheFirstThereIs(string message)
    {
        await Assert.That(Text(Encoding.Latin1.GetBytes("MIME-Version: 1.0\r\n" + message))).StartsWith("before one");
        await Assert.That(Text(Encoding.Latin1.GetBytes("MIME-Version: 1.0\r\n" + message).Where(_ => _ != '\r').ToArray())).StartsWith("before one");
    }

    // The page's style sheets go with it, as its pictures do.
    [Test]
    public async Task AStyleSheet_IsPutInThePage()
    {
        var message = Related(
            "<html><head><link rel=stylesheet href=\"page_files/a.css\"><link rel=stylesheet href=\"b.css\"><link rel=icon href=\"page_files/a.css\"></head><body><p class=red>styled</p></body></html>",
            ("Content-Location: file:///C:/page_files/a.css\r\nContent-Type: text/css", ".red{color:red}"u8.ToArray()));
        var page = WebArchive.Read(message, new())!;
        await Assert.That(page.Head!.InnerHtml).IsEqualTo("<style>.red{color:red}</style><link rel=\"stylesheet\" href=\"b.css\"><link rel=\"icon\" href=\"page_files/a.css\">");
    }

    // A paragraph in Word's own Normal is in the document's, whatever the page has that look like, as Word prints it
    // of an archive and of a page alike.
    [Test]
    [Arguments(archive)]
    [Arguments("text/html")]
    public async Task AParagraphInWordsNormal_IsInTheDocuments(string type)
    {
        const string page = "<html><head><style>p.MsoNormal {margin:0cm;font-size:20pt;font-family:Georgia;color:green}</style></head><body><p class=MsoNormal>one</p><p class=MsoNormal>two</p><p>three</p><p class=\"MsoNormal\" style=\"margin-bottom:30pt\"><b>four</b></p></body></html>";
        await Prints(
            Host(type == archive ? Message(pageType, page) : Encoding.ASCII.GetBytes(page), type),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 112.3 Calibri 16 C00000 one
            1 72.1 136.9 Calibri 16 C00000 two
            1 72.1 166.3 Times New Roman 12 000000 three
            1 72.1 198.2 Calibri bold 16 C00000 four
            1 72.1 247.4 Calibri 16 C00000 after
            """);
    }

    [Test]
    [Arguments("multipart/related")]
    [Arguments("application/x-mimearchive")]
    public async Task EachNameOfAnArchive_IsRead(string type) =>
        await Assert.That(Text(Message(pageType, "<p>one</p>"), type)).IsEqualTo("before one after");

    // Whatever is wrong with a file, the document prints without it.
    [Test]
    public async Task ADamagedFile_IsLeftOut()
    {
        string[] files =
        [
            "nothing of the kind",
            "MIME-Version: 1.0\r\nContent-Type: text/plain\r\n\r\ntext",
            "MIME-Version: 1.0\r\nContent-Type: multipart/related\r\n\r\n--\r\nContent-Type: text/html\r\n\r\n<p>one</p>",
            "MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary=\"\r\n\r\n--x\r\n",
            "MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary",
            ":\r\n:\r\n\r\n"
        ];
        foreach (var file in files)
        {
            await Assert.That(Text(Encoding.ASCII.GetBytes(file))).IsEqualTo("before after");
        }

        // One cut short prints as far as it goes, at whatever byte that is.
        var whole = Related("<html><body><p>one<img src=\"cid:red@x\"></p></body></html>", ("Content-ID: <red@x>", red));
        for (var length = 0; length < whole.Length; length += 7)
        {
            await Assert.That(Text(whole[..length])).StartsWith("before ");
        }
    }

    // Parts in parts end, and so does a page that asks for one picture over and over.
    [Test]
    public async Task WhatAFileAsksFor_IsBounded()
    {
        var nested = string.Concat(Enumerable.Range(0, 20_000).Select(_ => $"Content-Type: multipart/mixed; boundary=\"b{_}\"\r\n\r\n--b{_}\r\n"));
        await Assert.That(Text(Encoding.ASCII.GetBytes(nested + "Content-Type: text/html\r\n\r\n<p>one</p>"))).IsEqualTo("before after");

        var big = new byte[2 << 20];
        red.CopyTo(big, 0);
        var asks = string.Concat(Enumerable.Range(0, 300).Select(_ => "<img src=\"cid:big\">"));
        var page = WebArchive.Read(Related($"<html><body><p>one{asks}</p></body></html>", ("Content-ID: <big>", big)), new())!;
        await Assert.That(page.QuerySelectorAll("img[src^='data:']").Length).IsBetween(1, 128);
    }

    static byte[] Host(byte[] file, string type = archive) =>
        Document(P("before") + Chunk + P("after"), documentStyles, file: file, fileType: type);

    static List<ParagraphElement> Paragraphs(byte[] file, string type = archive) =>
        [.. WrappedContent.Parse(Host(file, type)).Elements.OfType<ParagraphElement>()];

    static string Text(byte[] file, string type = archive) =>
        string.Join(' ', Paragraphs(file, type).Select(_ => _.Runs.Text()));

    static byte[] Message(string headers, string body) =>
        Encoding.UTF8.GetBytes($"MIME-Version: 1.0\r\n{headers}\r\n\r\n{body}");

    // A page saved at C:\page.htm and the parts it asks for
    static byte[] Related(string page, params (string Headers, byte[] Data)[] parts)
    {
        var message = new StringBuilder("MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary=\"----=_Next\"; type=\"text/html\"\r\n\r\nThis is a multi-part message.\r\n\r\n");
        message.Append($"------=_Next\r\nContent-Location: file:///C:/page.htm\r\n{pageType}\r\n\r\n{page}");
        foreach (var (headers, data) in parts)
        {
            var type = headers.Contains("Content-Type") ? "" : "\r\nContent-Type: image/png";
            message.Append($"\r\n\r\n------=_Next\r\n{headers}{type}\r\nContent-Transfer-Encoding: base64\r\n\r\n{Lines(data)}");
        }

        return Encoding.ASCII.GetBytes(message.Append("\r\n------=_Next--\r\n").ToString());
    }

    static string Lines(byte[] data) =>
        Convert.ToBase64String(data, Base64FormattingOptions.InsertLineBreaks);

    static Encoding EncodingOf(string name) =>
        CodePagesEncodingProvider.Instance.GetEncoding(name) ?? Encoding.GetEncoding(name);

    static byte[] Png(int width, int height, int dotsPerMetre = 0)
    {
        var picture = new MemoryStream();
        picture.Write([0x89, .. "PNG\r\n\u001a\n"u8]);
        Part("IHDR", [.. Number(width), .. Number(height), 8, 0, 0, 0, 0]);
        if (dotsPerMetre > 0)
        {
            Part("pHYs", [.. Number(dotsPerMetre), .. Number(dotsPerMetre), 1]);
        }

        var packed = new MemoryStream();
        using (var zlib = new ZLibStream(packed, CompressionLevel.Fastest, leaveOpen: true))
        {
            zlib.Write(new byte[(width + 1) * height]);
        }

        Part("IDAT", packed.ToArray());
        Part("IEND", []);
        return picture.ToArray();

        void Part(string name, byte[] data)
        {
            byte[] content = [.. Encoding.ASCII.GetBytes(name), .. data];
            picture.Write(Number(data.Length));
            picture.Write(content);
            var check = ~content.Aggregate(~0u, (sum, value) => Enumerable.Range(0, 8).Aggregate(sum ^ value, (rest, _) => (rest & 1) == 0 ? rest >> 1 : (rest >> 1) ^ 0xEDB88320));
            picture.Write(Number((int) check));
        }

        static byte[] Number(int value)
        {
            var bytes = new byte[4];
            BinaryPrimitives.WriteInt32BigEndian(bytes, value);
            return bytes;
        }
    }
}
