using Microsoft.Extensions.Caching.Memory;

namespace SPMCP.Tests;

public class SecureLinkServiceTests
{
    private static SecureLinkService MakeService() => new(new MemoryCache(new MemoryCacheOptions()));

    [Fact]
    public void TryRetrieve_ReturnsFalse_ForWrongOid()
    {
        var svc = MakeService();
        var id = svc.StoreData("payload", "owner-oid", "https://example/secure-view/x");

        var ok = svc.TryRetrieve(id, "someone-else-oid", out var data);

        Assert.False(ok);
        Assert.Equal(string.Empty, data);
    }

    [Fact]
    public void TryRetrieve_IsSingleUse_ForCorrectOid()
    {
        var svc = MakeService();
        var id = svc.StoreData("payload", "owner-oid", "https://example/secure-view/x");

        var firstOk = svc.TryRetrieve(id, "owner-oid", out var firstData);
        var secondOk = svc.TryRetrieve(id, "owner-oid", out var secondData);

        Assert.True(firstOk);
        Assert.Equal("payload", firstData);
        Assert.False(secondOk);
        Assert.Equal(string.Empty, secondData);
    }

    [Fact]
    public void TryAuthorizeAndConsume_DoesNotConsumeEntry_WhenOidMissing()
    {
        var svc = MakeService();
        var id = svc.StoreData("payload", "owner-oid", "https://example/secure-view/x");

        var ok = SecureViewAccess.TryAuthorizeAndConsume(svc, oid: null, id, out var data);

        Assert.False(ok);
        Assert.Equal(string.Empty, data);

        // The entry must still be retrievable afterward — proves TryRetrieve was never called
        // (and so nothing was consumed) when the principal had no oid.
        var secondOk = svc.TryRetrieve(id, "owner-oid", out var secondData);
        Assert.True(secondOk);
        Assert.Equal("payload", secondData);
    }

    // Note (Stage 7, per task spec "otherwise skip expiry and note it"): StoreData hardcodes a
    // TimeSpan.FromMinutes(5) absolute expiry directly against IMemoryCache with no injectable
    // clock. Testing real expiry would require either a multi-minute test sleep or adding a clock
    // abstraction to SecureLinkService, which is a behavioral refactor outside Stage 7's scope
    // (test-only changes). Expiry behavior is therefore not covered here.
}
