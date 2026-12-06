namespace SPMCP.Tests;

public class IndexerPointIdTests
{
    [Fact]
    public void ComputePointId_IsDeterministic_ForSameInput()
    {
        var a = IndexerWorker.ComputePointId("/sites/team/Shared Documents/Report.docx", 3);
        var b = IndexerWorker.ComputePointId("/sites/team/Shared Documents/Report.docx", 3);

        Assert.Equal(a, b);
    }

    [Fact]
    public void ComputePointId_IsDistinct_PerChunkIndex()
    {
        var url = "/sites/team/Shared Documents/Report.docx";

        var chunk0 = IndexerWorker.ComputePointId(url, 0);
        var chunk1 = IndexerWorker.ComputePointId(url, 1);

        Assert.NotEqual(chunk0, chunk1);
    }

    [Fact]
    public void ComputePointId_IsDistinct_PerUrl()
    {
        var a = IndexerWorker.ComputePointId("/sites/team/Shared Documents/A.docx", 0);
        var b = IndexerWorker.ComputePointId("/sites/team/Shared Documents/B.docx", 0);

        Assert.NotEqual(a, b);
    }
}
