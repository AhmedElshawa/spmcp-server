using System.Security.Claims;

namespace SPMCP.Tests;

public class TokenValidationRulesTests
{
    private static ClaimsPrincipal MakePrincipal(string? oid, string? idtyp, string? scp)
    {
        var claims = new List<Claim>();
        if (oid != null) claims.Add(new Claim("oid", oid));
        if (idtyp != null) claims.Add(new Claim("idtyp", idtyp));
        if (scp != null) claims.Add(new Claim("scp", scp));
        return new ClaimsPrincipal(new ClaimsIdentity(claims, "TestAuth"));
    }

    [Fact]
    public void Rejects_MissingOid()
    {
        var principal = MakePrincipal(oid: null, idtyp: null, scp: "access_as_user");
        var ok = TokenValidationRules.IsAcceptable(principal, out var reason);
        Assert.False(ok);
        Assert.Contains("oid", reason, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Rejects_AppOnlyToken()
    {
        var principal = MakePrincipal(oid: "user-oid", idtyp: "app", scp: "access_as_user");
        var ok = TokenValidationRules.IsAcceptable(principal, out var reason);
        Assert.False(ok);
        Assert.Contains("App-only", reason);
    }

    [Fact]
    public void Rejects_MissingScope()
    {
        var principal = MakePrincipal(oid: "user-oid", idtyp: "user", scp: null);
        var ok = TokenValidationRules.IsAcceptable(principal, out var reason);
        Assert.False(ok);
        Assert.Contains("access_as_user", reason);
    }

    [Fact]
    public void Accepts_ValidUserPrincipal()
    {
        var principal = MakePrincipal(oid: "user-oid", idtyp: "user", scp: "openid access_as_user");
        var ok = TokenValidationRules.IsAcceptable(principal, out var reason);
        Assert.True(ok);
        Assert.Equal("", reason);
    }

    [Fact]
    public void Accepts_OidUnderLongClaimUri()
    {
        // v1.0 Entra tokens (and MapInboundClaims=false with no remapping) emit the long-form URI
        // instead of the short "oid" name; ClaimNames.FindOid must still find it.
        var claims = new List<Claim>
        {
            new("http://schemas.microsoft.com/identity/claims/objectidentifier", "user-oid"),
            new("scp", "openid access_as_user"),
        };
        var principal = new ClaimsPrincipal(new ClaimsIdentity(claims, "TestAuth"));

        var ok = TokenValidationRules.IsAcceptable(principal, out var reason);
        Assert.True(ok);
        Assert.Equal("", reason);
    }

    [Fact]
    public void Accepts_OidUnderShortClaimName()
    {
        var principal = MakePrincipal(oid: "user-oid", idtyp: "user", scp: "access_as_user");
        var ok = TokenValidationRules.IsAcceptable(principal, out var reason);
        Assert.True(ok);
        Assert.Equal("", reason);
    }
}
