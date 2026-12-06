using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Authorization.Infrastructure;

namespace SPMCP.Tests;

public class SecureViewAuthorizationPolicyTests
{
    [Fact]
    public void Apply_RegistersPolicy_WithCookieAndOpenIdConnectSchemes()
    {
        var options = new AuthorizationOptions();

        SecureViewAuthorizationPolicy.Apply(options);

        var policy = options.GetPolicy(SecureViewAuthorizationPolicy.Name);
        Assert.NotNull(policy);
        Assert.Contains(CookieAuthenticationDefaults.AuthenticationScheme, policy!.AuthenticationSchemes);
        Assert.Contains(OpenIdConnectDefaults.AuthenticationScheme, policy.AuthenticationSchemes);
        Assert.Contains(policy.Requirements, r => r is DenyAnonymousAuthorizationRequirement);
    }
}
