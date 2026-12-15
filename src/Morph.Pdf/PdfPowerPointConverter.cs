namespace Morph;

/// <summary>
/// Converts PowerPoint presentations to vector-text PDF using Krilla, one PDF page per slide. For
/// parse-once / export-many workflows, prefer <see cref="PowerPointDocument"/> plus its
/// <c>ExportToPdf</c> extension.
/// </summary>
public sealed class PdfPowerPointConverter
{
    /// <summary>Converts a PPTX file to a PDF byte array.</summary>
    public static byte[] ConvertToPdf(string pptxPath, PdfExportOptions? options = null) =>
        ConvertToPdf(pptxPath, options, Cancel.None);

    /// <summary>Converts a PPTX file to a PDF byte array, stopping when <paramref name="cancel"/> is cancelled.</summary>
    public static byte[] ConvertToPdf(string pptxPath, PdfExportOptions? options, Cancel cancel)
    {
        using var stream = File.OpenRead(pptxPath);
        return ConvertToPdf(stream, options, cancel);
    }

    /// <summary>Converts a PPTX stream to a PDF byte array.</summary>
    public static byte[] ConvertToPdf(Stream pptxStream, PdfExportOptions? options = null) =>
        ConvertToPdf(pptxStream, options, Cancel.None);

    /// <summary>Converts a PPTX stream to a PDF byte array, stopping when <paramref name="cancel"/> is cancelled.</summary>
    public static byte[] ConvertToPdf(Stream pptxStream, PdfExportOptions? options, Cancel cancel) =>
        PdfRenderer.Render(Parse(pptxStream, options, cancel), options, cancel);

    /// <summary>
    /// Converts a PPTX file to a PDF written to <paramref name="outputPdfPath"/>, without holding it as a
    /// byte array. The file is created once the PDF is complete, so a conversion that fails or is
    /// cancelled leaves none.
    /// </summary>
    public static void ConvertToPdf(string pptxPath, string outputPdfPath, PdfExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(pptxPath);
        PdfRenderer.Render(Parse(stream, options, cancel), options, outputPdfPath, cancel);
    }

    /// <summary>
    /// Converts a PPTX stream to a PDF written to <paramref name="output"/>, without holding it as a byte
    /// array.
    /// </summary>
    public static void ConvertToPdf(Stream pptxStream, Stream output, PdfExportOptions? options = null, Cancel cancel = default) =>
        PdfRenderer.Render(Parse(pptxStream, options, cancel), options, output, cancel);

    static ParsedDocument Parse(Stream pptxStream, PdfExportOptions? options, Cancel cancel)
    {
        cancel.ThrowIfCancellationRequested();
        return PowerPointConverter.Parse(pptxStream, options?.DefaultFont, options?.Culture);
    }
}
