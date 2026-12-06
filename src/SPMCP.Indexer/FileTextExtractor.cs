using DocumentFormat.OpenXml.Packaging;
using Microsoft.Extensions.Logging;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using UglyToad.PdfPig;
using DocumentFormat.OpenXml.Wordprocessing;
using DocumentFormat.OpenXml.Spreadsheet;
using UglyToad.PdfPig.Content;

namespace SPMCP.Indexer
{
    public static class FileTextExtractor
    {
        // Returns null when extraction fails or the extension is unsupported; callers
        // (IndexerWorker) skip the file on a null result instead of indexing a
        // placeholder error string or raw-decoded binary content.
        public static string? ExtractText(string name, byte[] data, ILogger logger)
        {
            var ext = Path.GetExtension(name).ToLowerInvariant();
            try
            {
                return ext switch
                {
                    ".docx" => ExtractDocx(data),
                    ".pdf" => ExtractPdf(data),
                    ".xlsx" => ExtractXlsx(data),
                    ".pptx" => ExtractPptx(data),
                    _ => SkipUnsupported(name, ext, logger)
                };
            }
            catch (Exception ex)
            {
                logger.LogWarning(ex, "Text extraction failed for {FileName}", name);
                return null;
            }
        }

        private static string? SkipUnsupported(string name, string ext, ILogger logger)
        {
            logger.LogWarning("Skipping {FileName}: unsupported extension {Extension}", name, ext);
            return null;
        }

        private static string ExtractDocx(byte[] data)
        {
            using var doc = WordprocessingDocument.Open(new MemoryStream(data), false);
            var sb = new StringBuilder();
            if (doc.MainDocumentPart?.Document.Body != null) foreach (var p in doc.MainDocumentPart.Document.Body.Descendants<Paragraph>()) sb.AppendLine(p.InnerText);
            return sb.ToString();
        }

        private static string ExtractXlsx(byte[] data)
        {
            using var doc = SpreadsheetDocument.Open(new MemoryStream(data), false);
            var wbPart = doc.WorkbookPart;
            if (wbPart == null) return "";
            var sharedStrings = wbPart.GetPartsOfType<SharedStringTablePart>().FirstOrDefault()?.SharedStringTable;
            var sb = new StringBuilder();
            foreach (var sheet in wbPart.Workbook.Descendants<Sheet>())
            {
                if (sheet.Id?.Value == null) continue;
                if (wbPart.GetPartById(sheet.Id.Value!) is not WorksheetPart wsPart) continue;
                foreach (var row in wsPart.Worksheet.Descendants<Row>())
                {
                    var cells = row.Descendants<Cell>().Select(c => GetCellValue(c, sharedStrings));
                    sb.AppendLine(string.Join("\t", cells));
                }
            }
            return sb.ToString();
        }

        private static string GetCellValue(Cell cell, SharedStringTable? sharedStrings)
        {
            var raw = cell.CellValue?.InnerText ?? "";
            if (cell.DataType?.Value == CellValues.SharedString && sharedStrings != null && int.TryParse(raw, out var idx))
            {
                var item = sharedStrings.ElementAtOrDefault(idx) as SharedStringItem;
                return item?.InnerText ?? raw;
            }
            return raw;
        }

        private static string ExtractPptx(byte[] data)
        {
            using var doc = PresentationDocument.Open(new MemoryStream(data), false);
            var sb = new StringBuilder();
            var presentationPart = doc.PresentationPart;
            if (presentationPart == null) return "";
            foreach (var slidePart in presentationPart.SlideParts)
            {
                var texts = slidePart.Slide.Descendants<DocumentFormat.OpenXml.Drawing.Text>().Select(t => t.Text);
                sb.AppendLine(string.Join(" ", texts));
            }
            return sb.ToString();
        }

        private static string ExtractPdf(byte[] data)
        {
            using var doc = PdfDocument.Open(data); var sb = new StringBuilder();
            foreach (var page in doc.GetPages())
            {
                var text = TryContentOrderExtractor(page) ?? LettersFallback(page);
                if (!string.IsNullOrWhiteSpace(text)) sb.AppendLine(text);
            }
            return sb.ToString();
        }
        private static string? TryContentOrderExtractor(UglyToad.PdfPig.Content.Page page)
        {
            try
            {
                var type = Type.GetType("UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor.ContentOrderTextExtractor, UglyToad.PdfPig", false);
                if (type == null) return null;
                return type.GetMethod("GetText", new[] { typeof(UglyToad.PdfPig.Content.Page) })?.Invoke(null, new object[] { page }) as string;
            }
            catch { return null; }
        }
        private static string LettersFallback(UglyToad.PdfPig.Content.Page page)
        {
            var sb = new StringBuilder(); var letters = page.Letters; double? prevBottom = null, prevRight = null;
            double avgWidth = letters.Any() ? letters.Average(l => l.GlyphRectangle.Width) : 0.0;
            foreach (var l in letters)
            {
                if (prevBottom.HasValue && Math.Abs(l.GlyphRectangle.Bottom - prevBottom.Value) > (avgWidth * 1.5)) sb.AppendLine();
                else if (prevRight.HasValue) { var gap = l.GlyphRectangle.Left - prevRight.Value; if (gap > avgWidth * 0.6) sb.Append(' '); }
                sb.Append(l.Value); prevRight = l.GlyphRectangle.Right; prevBottom = l.GlyphRectangle.Bottom;
            }
            return sb.ToString();
        }
    }

}
