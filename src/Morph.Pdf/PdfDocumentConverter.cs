namespace Morph;

/// <summary>
/// Converts DOCX documents to vector-text PDF using Krilla. For parse-once / export-many
/// workflows, prefer <see cref="WordDocument"/> plus its <c>ExportToPdf</c> extension.
/// </summary>
public sealed class PdfDocumentConverter
{
    /// <summary>Converts a DOCX file to a PDF byte array.</summary>
    public static byte[] ConvertToPdf(string docxPath, PdfExportOptions? options = null) =>
        ConvertToPdf(docxPath, options, Cancel.None);

    /// <summary>Converts a DOCX file to a PDF byte array, stopping when <paramref name="cancel"/> is cancelled.</summary>
    public static byte[] ConvertToPdf(string docxPath, PdfExportOptions? options, Cancel cancel)
    {
        using var stream = File.OpenRead(docxPath);
        return ConvertToPdf(stream, options, cancel);
    }

    /// <summary>Converts a DOCX stream to a PDF byte array.</summary>
    public static byte[] ConvertToPdf(Stream docxStream, PdfExportOptions? options = null) =>
        ConvertToPdf(docxStream, options, Cancel.None);

    /// <summary>Converts a DOCX stream to a PDF byte array, stopping when <paramref name="cancel"/> is cancelled.</summary>
    public static byte[] ConvertToPdf(Stream docxStream, PdfExportOptions? options, Cancel cancel) =>
        PdfRenderer.Render(Parse(docxStream, options, cancel), options, cancel);

    /// <summary>
    /// Converts a DOCX file and writes the resulting PDF to <paramref name="outputPdfPath"/>, without
    /// holding it as a byte array. The file is created once the PDF is complete, so a conversion that
    /// fails or is cancelled leaves none.
    /// </summary>
    public static void ConvertToPdf(string docxPath, string outputPdfPath, PdfExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(docxPath);
        PdfRenderer.Render(Parse(stream, options, cancel), options, outputPdfPath, cancel);
    }

    /// <summary>
    /// Converts a DOCX stream and writes the resulting PDF to <paramref name="output"/>, without holding
    /// it as a byte array.
    /// </summary>
    public static void ConvertToPdf(Stream docxStream, Stream output, PdfExportOptions? options = null, Cancel cancel = default) =>
        PdfRenderer.Render(Parse(docxStream, options, cancel), options, output, cancel);

    static ParsedDocument Parse(Stream docxStream, PdfExportOptions? options, Cancel cancel)
    {
        cancel.ThrowIfCancellationRequested();
        return new DocumentParser(options?.DefaultFont ?? DefaultFontSettings.CustomizedDefaultFont, culture: options?.Culture).Parse(docxStream);
    }
}
