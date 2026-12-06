using Microsoft.Extensions.Options;

namespace SPMCP.Tests;

public class ConfigLoginNameMapperTests
{
    private static ConfigLoginNameMapper MakeMapper(Dictionary<string, string>? domainMap = null, string? format = null)
    {
        var opt = new SpmcpServerOptions
        {
            UpnDomainToNetbios = domainMap ?? new Dictionary<string, string> { ["contoso.com"] = "CONTOSO" },
        };
        if (format != null) opt.LoginNameFormat = format;
        return new ConfigLoginNameMapper(Options.Create(opt));
    }

    [Fact]
    public void KnownDomain_MapsToExpectedLoginName()
    {
        var mapper = MakeMapper();

        var login = mapper.MapUpnToLogin("ahmed@contoso.com");

        Assert.Equal("i:0#.w|CONTOSO\\ahmed", login);
    }

    [Fact]
    public void UnknownDomain_ReturnsNull()
    {
        var mapper = MakeMapper();

        var login = mapper.MapUpnToLogin("ahmed@unknown-domain.example");

        Assert.Null(login);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("not-an-upn")]
    public void MalformedUpn_ReturnsNull(string? upn)
    {
        var mapper = MakeMapper();

        Assert.Null(mapper.MapUpnToLogin(upn));
    }
}
