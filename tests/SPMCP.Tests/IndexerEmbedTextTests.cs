namespace SPMCP.Tests;

public class IndexerEmbedTextTests
{
    [Fact]
    public void BuildEmbedText_PrependsFilenameStem_BeforeChunk()
    {
        var result = IndexerWorker.BuildEmbedText("Report.docx", "some chunk");

        Assert.Equal("Report\nsome chunk", result);
    }

    [Fact]
    public void BuildEmbedText_StripsExtension_ForVariousFileTypes()
    {
        Assert.Equal("Policy\ntext", IndexerWorker.BuildEmbedText("Policy.pdf", "text"));
        Assert.Equal("Deck\ntext", IndexerWorker.BuildEmbedText("Deck.pptx", "text"));
    }
}
