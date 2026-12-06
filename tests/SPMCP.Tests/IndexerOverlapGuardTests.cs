namespace SPMCP.Tests;

public class IndexerOverlapGuardTests
{
    [Fact]
    public void EmptySecureSiteUrl_NeverOverlaps()
    {
        Assert.False(IndexerWorker.CrawlRootOverlapsSecureSite("https://tenant.sharepoint.com/sites/public", ""));
        Assert.False(IndexerWorker.CrawlRootOverlapsSecureSite("https://tenant.sharepoint.com/sites/public", null));
    }

    [Fact]
    public void IdenticalSites_Overlap()
    {
        Assert.True(IndexerWorker.CrawlRootOverlapsSecureSite(
            "https://tenant.sharepoint.com/sites/secure",
            "https://tenant.sharepoint.com/sites/secure"));
    }

    [Fact]
    public void SecureSiteIsSubsiteOfCrawlRoot_Overlaps()
    {
        Assert.True(IndexerWorker.CrawlRootOverlapsSecureSite(
            "https://tenant.sharepoint.com/sites/public",
            "https://tenant.sharepoint.com/sites/public/secure-sub"));
    }

    [Fact]
    public void CrawlRootIsSubsiteOfSecureSite_Overlaps()
    {
        Assert.True(IndexerWorker.CrawlRootOverlapsSecureSite(
            "https://tenant.sharepoint.com/sites/secure/public-sub",
            "https://tenant.sharepoint.com/sites/secure"));
    }

    [Fact]
    public void UnrelatedSites_DoNotOverlap()
    {
        Assert.False(IndexerWorker.CrawlRootOverlapsSecureSite(
            "https://tenant.sharepoint.com/sites/public",
            "https://tenant.sharepoint.com/sites/secure"));
    }
}
