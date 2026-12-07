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

    // SecureSiteUrl nested under SiteUrl (e.g. root site collection + a secured subsite) is the
    // normal, safe topology: every REST call in SharePointClient is relative to SiteUrl's own
    // "_api/web" and cannot reach a different site/web, so the secured subsite's content is never
    // actually enumerable through the crawl root. Only SiteUrl being inside/equal to SecureSiteUrl
    // is a real risk (see CrawlRootIsSubsiteOfSecureSite_Overlaps below).
    [Fact]
    public void SecureSiteIsSubsiteOfCrawlRoot_DoesNotOverlap()
    {
        Assert.False(IndexerWorker.CrawlRootOverlapsSecureSite(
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
