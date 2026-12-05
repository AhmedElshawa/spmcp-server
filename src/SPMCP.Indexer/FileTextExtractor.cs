using DocumentFormat.OpenXml.Packaging;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using UglyToad.PdfPig;
using DocumentFormat.OpenXml.Wordprocessing;
using UglyToad.PdfPig.Content;

namespace SPMCP.Indexer
{
    static class FileTextExtractor
    {
        public static string ExtractText(string name, byte[] data)
        {
            var ext = Path.GetExtension(name).ToLowerInvariant();
            if (ext == ".docx") return ExtractDocx(data);
            if (ext == ".pdf") return ExtractPdf(data);
            return Encoding.UTF8.GetString(data);
        }
        private static string ExtractDocx(byte[] data)
        {
            try
            {
                using var doc = WordprocessingDocument.Open(new MemoryStream(data), false);
                var sb = new StringBuilder();
                if (doc.MainDocumentPart?.Document.Body != null) foreach (var p in doc.MainDocumentPart.Document.Body.Descendants<Paragraph>()) sb.AppendLine(p.InnerText);
                return sb.ToString();
            }
            catch { return "[DOCX ERROR]"; }
        }
        private static string ExtractPdf(byte[] data)
        {
            try
            {
                using var doc = PdfDocument.Open(data); var sb = new StringBuilder();
                foreach (var page in doc.GetPages())
                {
                    var text = TryContentOrderExtractor(page) ?? LettersFallback(page);
                    if (!string.IsNullOrWhiteSpace(text)) sb.AppendLine(text);
                }
                return sb.ToString();
            }
            catch { return "[PDF ERROR]"; }
        }
        private static string? TryContentOrderExtractor(Page page)
        {
            try
            {
                var type = Type.GetType("UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor.ContentOrderTextExtractor, UglyToad.PdfPig", false);
                if (type == null) return null;
                return type.GetMethod("GetText", new[] { typeof(Page) })?.Invoke(null, new object[] { page }) as string;
            }
            catch { return null; }
        }
        private static string LettersFallback(Page page)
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
