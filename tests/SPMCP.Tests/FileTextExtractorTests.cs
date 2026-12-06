using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Extensions.Logging;
using SPMCP.Indexer;

namespace SPMCP.Tests;

internal sealed class RecordingLogger : ILogger
{
    public List<(LogLevel Level, string Message)> Entries { get; } = new();

    public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;
    public bool IsEnabled(LogLevel logLevel) => true;
    public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter) =>
        Entries.Add((logLevel, formatter(state, exception)));
}

public class FileTextExtractorTests
{
    private static byte[] BuildDocx(string text)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(new Paragraph(new Run(new Text(text)))));
            mainPart.Document.Save();
        }
        return ms.ToArray();
    }

    private static byte[] BuildXlsxWithSharedStrings(string a1, string b1)
    {
        using var ms = new MemoryStream();
        using (var doc = SpreadsheetDocument.Create(ms, SpreadsheetDocumentType.Workbook))
        {
            var wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new DocumentFormat.OpenXml.Spreadsheet.Workbook();

            var sstPart = wbPart.AddNewPart<SharedStringTablePart>();
            sstPart.SharedStringTable = new DocumentFormat.OpenXml.Spreadsheet.SharedStringTable(
                new DocumentFormat.OpenXml.Spreadsheet.SharedStringItem(new DocumentFormat.OpenXml.Spreadsheet.Text(a1)),
                new DocumentFormat.OpenXml.Spreadsheet.SharedStringItem(new DocumentFormat.OpenXml.Spreadsheet.Text(b1)));
            sstPart.SharedStringTable.Save();

            var wsPart = wbPart.AddNewPart<WorksheetPart>();
            var row = new DocumentFormat.OpenXml.Spreadsheet.Row();
            row.Append(new DocumentFormat.OpenXml.Spreadsheet.Cell
            {
                CellReference = "A1",
                DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString,
                CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("0")
            });
            row.Append(new DocumentFormat.OpenXml.Spreadsheet.Cell
            {
                CellReference = "B1",
                DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString,
                CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("1")
            });
            wsPart.Worksheet = new DocumentFormat.OpenXml.Spreadsheet.Worksheet(new DocumentFormat.OpenXml.Spreadsheet.SheetData(row));
            wsPart.Worksheet.Save();

            var sheets = wbPart.Workbook.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.Sheets());
            sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet
            {
                Id = wbPart.GetIdOfPart(wsPart),
                SheetId = 1,
                Name = "Sheet1"
            });
            wbPart.Workbook.Save();
        }
        return ms.ToArray();
    }

    private static byte[] BuildPptx(string slideText)
    {
        using var ms = new MemoryStream();
        using (var doc = PresentationDocument.Create(ms, PresentationDocumentType.Presentation))
        {
            var presPart = doc.AddPresentationPart();
            presPart.Presentation = new DocumentFormat.OpenXml.Presentation.Presentation();

            var slidePart = presPart.AddNewPart<SlidePart>();
            slidePart.Slide = new DocumentFormat.OpenXml.Presentation.Slide(
                new DocumentFormat.OpenXml.Presentation.CommonSlideData(
                    new DocumentFormat.OpenXml.Presentation.ShapeTree(
                        new DocumentFormat.OpenXml.Presentation.Shape(
                            new DocumentFormat.OpenXml.Presentation.ShapeProperties(),
                            new DocumentFormat.OpenXml.Presentation.TextBody(
                                new DocumentFormat.OpenXml.Drawing.BodyProperties(),
                                new DocumentFormat.OpenXml.Drawing.Paragraph(
                                    new DocumentFormat.OpenXml.Drawing.Run(
                                        new DocumentFormat.OpenXml.Drawing.Text(slideText))))))));
            slidePart.Slide.Save();

            var slideIdList = presPart.Presentation.AppendChild(new DocumentFormat.OpenXml.Presentation.SlideIdList());
            slideIdList.Append(new DocumentFormat.OpenXml.Presentation.SlideId { Id = 256, RelationshipId = presPart.GetIdOfPart(slidePart) });
            presPart.Presentation.Save();
        }
        return ms.ToArray();
    }

    [Fact]
    public void Docx_ExtractsParagraphText()
    {
        var bytes = BuildDocx("Hello Docx");
        var logger = new RecordingLogger();

        var text = FileTextExtractor.ExtractText("sample.docx", bytes, logger);

        Assert.Equal("Hello Docx\r\n", text);
        Assert.Empty(logger.Entries);
    }

    [Fact]
    public void Xlsx_ExtractsSharedStringCells_TabSeparated()
    {
        var bytes = BuildXlsxWithSharedStrings("Hello", "World");
        var logger = new RecordingLogger();

        var text = FileTextExtractor.ExtractText("sample.xlsx", bytes, logger);

        Assert.Equal("Hello\tWorld\r\n", text);
        Assert.Empty(logger.Entries);
    }

    [Fact]
    public void Pptx_ExtractsSlideRunText()
    {
        var bytes = BuildPptx("Hello Pptx");
        var logger = new RecordingLogger();

        var text = FileTextExtractor.ExtractText("sample.pptx", bytes, logger);

        Assert.Contains("Hello Pptx", text);
        Assert.Empty(logger.Entries);
    }

    [Fact]
    public void CorruptedBytes_ReturnsNullAndLogsWarning()
    {
        var corrupted = new byte[] { 0x00, 0x01, 0x02, 0x03, 0x04 };
        var logger = new RecordingLogger();

        var text = FileTextExtractor.ExtractText("broken.docx", corrupted, logger);

        Assert.Null(text);
        Assert.Single(logger.Entries);
        Assert.Equal(LogLevel.Warning, logger.Entries[0].Level);
        Assert.Contains("broken.docx", logger.Entries[0].Message);
    }

    [Fact]
    public void UnsupportedExtension_SkipsWithWarning_NoUtf8Decode()
    {
        var bytes = new byte[] { 0x80, 0x81, 0x82 }; // not valid UTF-8
        var logger = new RecordingLogger();

        var text = FileTextExtractor.ExtractText("notes.bin", bytes, logger);

        Assert.Null(text);
        Assert.Single(logger.Entries);
        Assert.Equal(LogLevel.Warning, logger.Entries[0].Level);
    }
}
