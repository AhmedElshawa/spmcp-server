using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Routing;

namespace SPMCP.Tests;

public class DebugRetrieveEndpointTests
{
    [Fact]
    public void Map_RegistersDebugRetrieveEndpoint_RequiringMcpUserPolicy()
    {
        var app = WebApplication.CreateBuilder().Build();

        DebugRetrieveEndpoint.Map(app);

        var endpoint = ((IEndpointRouteBuilder)app).DataSources
            .SelectMany(ds => ds.Endpoints)
            .OfType<RouteEndpoint>()
            .Single(e => e.RoutePattern.RawText == "/debug/retrieve");

        var authData = endpoint.Metadata.GetOrderedMetadata<IAuthorizeData>();
        Assert.Contains(authData, a => a.Policy == DebugRetrieveEndpoint.RequiredPolicy);
        Assert.Equal("McpUser", DebugRetrieveEndpoint.RequiredPolicy);
    }
}
