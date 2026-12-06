using Microsoft.ML.Tokenizers;

namespace SPMCP.Tests;

public class BertTokenizationTests
{
    private static string VocabPath => Path.Combine(AppContext.BaseDirectory, "Fixtures", "bert-wordpiece-vocab.sample.txt");

    [Fact]
    public void IndexerEncoding_WrapsWithClsAndSep()
    {
        var tokenizer = SPMCP.Indexer.BertEngine.CreateTokenizer(VocabPath);
        var ids = SPMCP.Indexer.BertEngine.EncodeWithSpecialTokens(tokenizer, "Project Omega مشروع");

        Assert.Equal(101, ids[0]);
        Assert.Equal(102, ids[^1]);
    }

    [Fact]
    public void ServerEncoding_WrapsWithClsAndSep()
    {
        var tokenizer = BertEngine.CreateTokenizer(VocabPath);
        var ids = BertEngine.EncodeWithSpecialTokens(tokenizer, "Project Omega مشروع");

        Assert.Equal(101, ids[0]);
        Assert.Equal(102, ids[^1]);
    }

    [Fact]
    public void Encoding_PreservesCasing_OmegaAndLowercaseOmegaDiffer()
    {
        var tokenizer = SPMCP.Indexer.BertEngine.CreateTokenizer(VocabPath);
        var upper = SPMCP.Indexer.BertEngine.EncodeWithSpecialTokens(tokenizer, "Omega");
        var lower = SPMCP.Indexer.BertEngine.EncodeWithSpecialTokens(tokenizer, "omega");

        Assert.NotEqual(upper, lower);
    }
}
