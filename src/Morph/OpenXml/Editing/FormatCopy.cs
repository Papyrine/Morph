using OoxmlParagraphProperties = OfficeOpenXml.Wordprocessing.ParagraphProperties;
using OoxmlRunProperties = OfficeOpenXml.Wordprocessing.RunProperties;

/// <summary>
/// What Format Painter picked up (<see cref="DocumentEditor.CopyFormat"/>): a run's character
/// formatting and its paragraph's, as copies of their properties.
/// </summary>
sealed record FormatCopy(OoxmlRunProperties Run, OoxmlParagraphProperties Paragraph);
