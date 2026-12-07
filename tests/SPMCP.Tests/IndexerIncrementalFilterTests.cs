using Qdrant.Client.Grpc;

namespace SPMCP.Tests;

public class IndexerIncrementalFilterTests
{
    [Fact]
    public void DocumentUrlFilter_MatchesExactUrlKeyword()
    {
        var expected = new Filter { Must = { Conditions.MatchKeyword("url", "Documents/A.pdf") } };

        var actual = IndexerWorker.DocumentUrlFilter("Documents/A.pdf");

        Assert.Equal(expected, actual);
    }

    [Fact]
    public void DocumentUrlFilter_DiffersPerUrl()
    {
        var a = IndexerWorker.DocumentUrlFilter("Documents/A.pdf");
        var b = IndexerWorker.DocumentUrlFilter("Documents/B.pdf");

        Assert.NotEqual(a, b);
    }

    [Fact]
    public void ExcessChunkFilter_MatchesUrlAndChunkIndexAtOrAboveNewCount()
    {
        var expected = new Filter
        {
            Must =
            {
                Conditions.MatchKeyword("url", "Documents/A.pdf"),
                Conditions.Range("chunk_index", new Qdrant.Client.Grpc.Range { Gte = 3 })
            }
        };

        var actual = IndexerWorker.ExcessChunkFilter("Documents/A.pdf", 3);

        Assert.Equal(expected, actual);
    }

    [Fact]
    public void ExcessChunkFilter_DiffersFromDocumentUrlFilter()
    {
        var excess = IndexerWorker.ExcessChunkFilter("Documents/A.pdf", 2);
        var wholeDoc = IndexerWorker.DocumentUrlFilter("Documents/A.pdf");

        Assert.NotEqual(excess, wholeDoc);
    }
}
