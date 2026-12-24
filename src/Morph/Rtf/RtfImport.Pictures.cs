namespace Morph;

partial class RtfImport
{
    const int emusToTwip = 635;

    void ReadPicture()
    {
        if (ReadPictureData() is not var (picture, extension, width, height, crop) ||
            state.Character.Deleted)
        {
            return;
        }

        if (width > 0 &&
            height > 0)
        {
            AddPicture(picture, extension, Math.Min(width, 31680), Math.Min(height, 31680), crop);
        }
    }

    // The picture of the group the last word begins, read to its end: its bytes, their kind, and its size in twips
    // with what is cut off its sides. Null for one that is no picture.
    (byte[] Data, string Extension, long Width, long Height, string Crop)? ReadPictureData()
    {
        var data = new MemoryStream();
        var high = -1;
        string? kind = null;
        int width = 0, height = 0, goalWidth = 0, goalHeight = 0, scaleX = 100, scaleY = 100;
        int cropLeft = 0, cropRight = 0, cropTop = 0, cropBottom = 0;
        var depth = 1;
        while (depth > 0 &&
               reader.Read())
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    // What the picture is in Word, and the number it goes by
                    reader.SkipGroup();
                    break;
                case RtfToken.Close:
                    depth--;
                    break;
                case RtfToken.Text:
                    AddHex(reader.Bytes);
                    break;
                case RtfToken.Binary:
                    data.Write(reader.Bytes);
                    break;
                case RtfToken.Word:
                    switch (reader.Word)
                    {
                        case "pngblip" or "jpegblip" or "emfblip" or "wmetafile" or "dibitmap":
                            kind = reader.Word;
                            break;
                        case "picw":
                            width = Number;
                            break;
                        case "pich":
                            height = Number;
                            break;
                        case "picwgoal":
                            goalWidth = Number;
                            break;
                        case "pichgoal":
                            goalHeight = Number;
                            break;
                        case "picscalex":
                            scaleX = Number;
                            break;
                        case "picscaley":
                            scaleY = Number;
                            break;
                        case "piccropl":
                            cropLeft = Length;
                            break;
                        case "piccropr":
                            cropRight = Length;
                            break;
                        case "piccropt":
                            cropTop = Length;
                            break;
                        case "piccropb":
                            cropBottom = Length;
                            break;
                    }

                    break;
            }
        }

        // Word prints no picture whose kind is not named, whatever it is (2026-12-24)
        if (kind == null)
        {
            return null;
        }

        var (picture, extension) = PictureOf(data.ToArray(), kind);
        if (extension == null)
        {
            return null;
        }

        if (goalWidth <= 0 ||
            goalHeight <= 0)
        {
            (goalWidth, goalHeight) = NaturalSize(picture, extension, width, height);
        }

        return
        (
            picture,
            extension,
            (goalWidth - (long) cropLeft - cropRight) * Math.Clamp(scaleX, 0, 10_000) / 100,
            (goalHeight - (long) cropTop - cropBottom) * Math.Clamp(scaleY, 0, 10_000) / 100,
            $"""<a:srcRect l="{Share(cropLeft, goalWidth)}" t="{Share(cropTop, goalHeight)}" r="{Share(cropRight, goalWidth)}" b="{Share(cropBottom, goalHeight)}"/>"""
        );

        static long Share(int crop, int whole) =>
            whole <= 0 ? 0 : crop * 100_000L / whole;

        void AddHex(ReadOnlySpan<byte> text)
        {
            foreach (var letter in text)
            {
                if (!char.IsAsciiHexDigit((char) letter))
                {
                    continue;
                }

                var digit = letter <= '9' ? letter - '0' : (letter | 0x20) - 'a' + 10;
                if (high < 0)
                {
                    high = digit;
                }
                else
                {
                    data.WriteByte((byte) (high << 4 | digit));
                    high = -1;
                }
            }
        }
    }

    // A metafile goes in as the picture an embedded object is drawn as, which is played as one is
    void AddPicture(byte[] picture, string extension, long width, long height, string crop)
    {
        var id = draft.AddPicture(story.Part, picture, extension);
        if (extension is "emf" or "wmf")
        {
            AddApart(string.Create(CultureInfo.InvariantCulture, $"""<w:object><v:shape style="width:{width / 20d}pt;height:{height / 20d}pt" filled="f" stroked="f"><v:imagedata r:id="{id}"/></v:shape></w:object>"""));
            return;
        }

        var extent = $"""cx="{width * emusToTwip}" cy="{height * emusToTwip}" """;
        AddApart(
            $"""<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent {extent}/><wp:docPr id="{++pictures}" name=""/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="{pictures}" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{id}"/>{crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext {extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>""");
    }

    int pictures;

    // What the bytes are, whatever they are called: Word goes by them, for a PNG called a JPEG
    static (byte[] Picture, string? Extension) PictureOf(byte[] data, string kind) =>
        data switch
        {
            [0x89, (byte) 'P', (byte) 'N', (byte) 'G', ..] => (data, "png"),
            [0xFF, 0xD8, 0xFF, ..] => (data, "jpeg"),
            [(byte) 'G', (byte) 'I', (byte) 'F', (byte) '8', ..] => (data, "gif"),
            [(byte) 'B', (byte) 'M', ..] => (data, "bmp"),
            [1, 0, 0, 0, ..] when data.Length > 44 && data.AsSpan(40, 4).SequenceEqual(" EMF"u8) => (data, "emf"),
            [0xD7, 0xCD, 0xC6, 0x9A, ..] or [1 or 2, 0, 9, 0, ..] => (data, "wmf"),
            _ when kind == "dibitmap" && WithFileHeader(data) is { } bitmap => (bitmap, "bmp"),
            _ => (data, null)
        };

    // A bitmap as it is in memory, given the header it has in a file, which says where its pixels start
    static byte[]? WithFileHeader(byte[] data)
    {
        const int fileHeader = 14;
        if (data.Length < 40)
        {
            return null;
        }

        var header = BinaryPrimitives.ReadUInt32LittleEndian(data);
        if (header < 40 ||
            header > data.Length)
        {
            return null;
        }

        var depth = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(14));
        var compression = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(16));
        long colors = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(32));
        if (colors == 0 &&
            depth <= 8)
        {
            colors = 1 << depth;
        }

        // The masks of a bitmap of BI_BITFIELDS, which only the first kind of header has after it
        var masks = compression == 3 && header == 40 ? 12 : 0;
        var pixels = fileHeader + header + masks + colors * 4;
        if (pixels >= fileHeader + data.Length)
        {
            return null;
        }

        var file = new byte[fileHeader + data.Length];
        file[0] = (byte) 'B';
        file[1] = (byte) 'M';
        BinaryPrimitives.WriteInt32LittleEndian(file.AsSpan(2), file.Length);
        BinaryPrimitives.WriteUInt32LittleEndian(file.AsSpan(10), (uint) pixels);
        data.CopyTo(file, fileHeader);
        return file;
    }

    // The size, in twips, of a picture given none: a metafile's in hundredths of a millimetre, and another's by its
    // pixels and its resolution.
    static (int Width, int Height) NaturalSize(byte[] picture, string extension, int width, int height)
    {
        if (extension is "emf" or "wmf")
        {
            return (ToTwips(width), ToTwips(height));
        }

        if (!ImageHeader.TryReadSizePoints(picture, out var widthPoints, out var heightPoints))
        {
            // Pixels of 96 to the inch
            return (Math.Clamp(width, 0, 100_000) * 15, Math.Clamp(height, 0, 100_000) * 15);
        }

        return ((int) Math.Min(widthPoints * 20, 1e6), (int) Math.Min(heightPoints * 20, 1e6));

        static int ToTwips(int hundredths) =>
            (int) (Math.Clamp(hundredths, 0, 100_000) * 1440L / 2540);
    }
}
