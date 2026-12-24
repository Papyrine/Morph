/// <summary>
/// A Windows metafile picture (EMF or WMF) as an SVG document a browser can draw. No browser draws a
/// metafile, so an exported <c>&lt;img&gt;</c> of one showed only its alt text: letters/10's signature,
/// an EMF of a single run of script text, read "Image of signature". The drawing is
/// <see cref="MetafileReader"/>'s, in the unit square of the frame, scaled here to the frame's own size.
/// </summary>
static class MetafileSvg
{
    /// <summary>The SVG for <paramref name="data"/> drawn at the frame's size, or null when the
    /// reader takes nothing from it.</summary>
    public static string? Write(byte[] data, double widthPoints, double heightPoints) =>
        MetafileReader.Read(data) is { } drawing ? Write(drawing, widthPoints, heightPoints) : null;

    /// <summary>The SVG for a drawing that has been read, or null for a frame of no size.</summary>
    public static string? Write(MetafileDrawing drawing, double widthPoints, double heightPoints)
    {
        if (widthPoints <= 0 ||
            heightPoints <= 0)
        {
            return null;
        }

        var builder = new StringBuilder();
        builder.Append("<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 ")
            .Append(Number(widthPoints)).Append(' ').Append(Number(heightPoints))
            .Append("\" preserveAspectRatio=\"none\" width=\"").Append(Number(widthPoints)).Append("pt\" height=\"")
            .Append(Number(heightPoints)).Append("pt\">");
        var clips = 0;
        foreach (var (clip, part) in drawing.Parts())
        {
            if (clip != null)
            {
                builder.Append("<clipPath id=\"c").Append(++clips).Append("\"><path d=\"");
                foreach (var figure in clip.Figures ?? [[(clip.Left, clip.Top), (clip.Right, clip.Top), (clip.Right, clip.Bottom), (clip.Left, clip.Bottom)]])
                {
                    AppendFigure(builder, figure, widthPoints, heightPoints, true);
                }

                builder.Append("\"/></clipPath><g clip-path=\"url(#c").Append(clips).Append(")\">");
            }

            foreach (var item in part.Items)
            {
                switch (item)
                {
                    case MetafilePath path:
                        AppendPath(builder, path, widthPoints, heightPoints);
                        break;
                    case MetafileText text:
                        AppendText(builder, text, widthPoints, heightPoints, drawing.Aspect);
                        break;
                }
            }

            if (clip != null)
            {
                builder.Append("</g>");
            }
        }

        builder.Append("</svg>");
        return builder.ToString();
    }

    static void AppendFigure(StringBuilder builder, IReadOnlyList<(double X, double Y)> figure, double width, double height, bool closed)
    {
        for (var index = 0; index < figure.Count; index++)
        {
            builder.Append(index == 0 ? 'M' : 'L')
                .Append(Number(figure[index].X * width)).Append(' ')
                .Append(Number(figure[index].Y * height)).Append(' ');
        }

        if (closed)
        {
            builder.Append("Z ");
        }
    }

    static void AppendPath(StringBuilder builder, MetafilePath path, double width, double height)
    {
        builder.Append("<path d=\"");
        foreach (var figure in path.Figures)
        {
            AppendFigure(builder, figure, width, height, path.Closed);
        }

        builder.Append("\" fill=\"").Append(path.FillHex is { } fill ? $"#{fill}" : "none").Append('"');
        if (path.EvenOdd)
        {
            builder.Append(" fill-rule=\"evenodd\"");
        }

        if (path.LineHex is { } line)
        {
            builder.Append(" stroke=\"#").Append(line).Append("\" stroke-width=\"")
                .Append(Number(Math.Max(path.LineWidth * height, 0.25))).Append('"');
        }

        builder.Append("/>");
    }

    static void AppendText(StringBuilder builder, MetafileText text, double width, double height, double aspect)
    {
        var (size, widened, degrees) = text.In(width, height, aspect);
        var x = text.X * width;
        var y = text.Y * height;
        builder.Append("<text x=\"").Append(Number(x)).Append("\" y=\"").Append(Number(y))
            .Append("\" font-family=\"").Append(Encode(text.FontFamily))
            .Append("\" font-size=\"").Append(Number(size))
            .Append("\" fill=\"#").Append(text.ColorHex).Append('"');
        if (text.Bold)
        {
            builder.Append(" font-weight=\"bold\"");
        }

        if (text.Italic)
        {
            builder.Append(" font-style=\"italic\"");
        }

        if (text.Underline)
        {
            builder.Append(" text-decoration=\"underline\"");
        }

        var anchor = text.Horizontal switch
        {
            MetafileTextAlign.Centre => "middle",
            MetafileTextAlign.Right => "end",
            _ => "start"
        };
        var baseline = text.Vertical switch
        {
            MetafileTextBaseline.Top => "text-before-edge",
            MetafileTextBaseline.Bottom => "text-after-edge",
            _ => "alphabetic"
        };
        builder.Append(" text-anchor=\"").Append(anchor).Append("\" dominant-baseline=\"").Append(baseline).Append('"');
        var turned = Math.Abs(degrees) > 0.01;
        if (turned ||
            widened != 1)
        {
            builder.Append(" transform=\"");
            if (turned)
            {
                // The escapement turns anticlockwise; SVG's rotate turns clockwise.
                builder.Append("rotate(").Append(Number(-degrees)).Append(' ')
                    .Append(Number(x)).Append(' ').Append(Number(y)).Append(')');
            }

            if (widened != 1)
            {
                builder.Append(turned ? " " : "")
                    .Append("translate(").Append(Number(x)).Append(") scale(").Append(Number(widened)).Append(" 1) translate(").Append(Number(-x)).Append(')');
            }

            builder.Append('"');
        }

        builder.Append('>').Append(Encode(text.Text)).Append("</text>");
    }

    // A metafile may draw any character, a NUL among them, and a document with one that XML has no place for
    // does not open at all: those are left out.
    static string Encode(string text) =>
        WebUtility.HtmlEncode(string.Concat(text.Where(_ => XmlConvert.IsXmlChar(_) || char.IsSurrogate(_))));

    static string Number(double value) => value.ToString("0.###", CultureInfo.InvariantCulture);
}
