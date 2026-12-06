using Qdrant.Client.Grpc;

namespace SPMCP.Tests;

public class IndexerStalePointFilterTests
{
    [Fact]
    public void LegacyCleanupFilter_MatchesPointsWithoutRunId()
    {
        var expected = new Filter { Must = { Conditions.IsEmpty("run_id") } };

        var actual = IndexerWorker.LegacyCleanupFilter();

        Assert.Equal(expected, actual);
    }

    [Fact]
    public void StaleCleanupFilter_MatchesPointsFromAnyOtherRun()
    {
        var runId = Guid.NewGuid();
        var expected = new Filter { MustNot = { Conditions.MatchKeyword("run_id", runId.ToString()) } };

        var actual = IndexerWorker.StaleCleanupFilter(runId);

        Assert.Equal(expected, actual);
    }

    [Fact]
    public void StaleCleanupFilter_DiffersPerRunId()
    {
        var filterA = IndexerWorker.StaleCleanupFilter(Guid.NewGuid());
        var filterB = IndexerWorker.StaleCleanupFilter(Guid.NewGuid());

        Assert.NotEqual(filterA, filterB);
    }
}
