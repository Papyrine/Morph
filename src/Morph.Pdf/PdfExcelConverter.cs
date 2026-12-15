namespace Morph;

/// <summary>
/// Converts Excel workbooks to vector-text PDF using Krilla. For parse-once / export-many
/// workflows, prefer <see cref="ExcelDocument"/> plus its <c>ExportToPdf</c> extension.
/// </summary>
public sealed class PdfExcelConverter
{
    /// <summary>Converts an XLSX file to a PDF byte array.</summary>
    public static byte[] ConvertToPdf(string xlsxPath, PdfExportOptions? options = null) =>
        ConvertToPdf(xlsxPath, options, Cancel.None);

    /// <summary>Converts an XLSX file to a PDF byte array, stopping when <paramref name="cancel"/> is cancelled.</summary>
    public static byte[] ConvertToPdf(string xlsxPath, PdfExportOptions? options, Cancel cancel)
    {
        using var stream = File.OpenRead(xlsxPath);
        return ConvertToPdf(stream, options, cancel);
    }

    /// <summary>Converts an XLSX stream to a PDF byte array.</summary>
    public static byte[] ConvertToPdf(Stream xlsxStream, PdfExportOptions? options = null) =>
        ConvertToPdf(xlsxStream, options, Cancel.None);

    /// <summary>Converts an XLSX stream to a PDF byte array, stopping when <paramref name="cancel"/> is cancelled.</summary>
    public static byte[] ConvertToPdf(Stream xlsxStream, PdfExportOptions? options, Cancel cancel) =>
        PdfRenderer.Render(Parse(xlsxStream, options, cancel), options, cancel);

    /// <summary>
    /// Converts an XLSX file to a PDF written to <paramref name="outputPdfPath"/>, without holding it as
    /// a byte array. The file is created once the PDF is complete, so a conversion that fails or is
    /// cancelled leaves none.
    /// </summary>
    public static void ConvertToPdf(string xlsxPath, string outputPdfPath, PdfExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(xlsxPath);
        PdfRenderer.Render(Parse(stream, options, cancel), options, outputPdfPath, cancel);
    }

    /// <summary>
    /// Converts an XLSX stream to a PDF written to <paramref name="output"/>, without holding it as a
    /// byte array.
    /// </summary>
    public static void ConvertToPdf(Stream xlsxStream, Stream output, PdfExportOptions? options = null, Cancel cancel = default) =>
        PdfRenderer.Render(Parse(xlsxStream, options, cancel), options, output, cancel);

    static ParsedDocument Parse(Stream xlsxStream, PdfExportOptions? options, Cancel cancel)
    {
        cancel.ThrowIfCancellationRequested();
        return ExcelConverter.Parse(xlsxStream, options);
    }
}
