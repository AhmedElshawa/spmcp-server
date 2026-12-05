namespace SPMCP.Tests;

public class BasePermissionsParserTests
{
    [Fact]
    public void Low1_CanReadListItems()
    {
        Assert.True(BasePermissionsParser.CanViewListItems("1"));
    }

    [Fact]
    public void Low0_CannotReadListItems()
    {
        Assert.False(BasePermissionsParser.CanViewListItems("0"));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("not-a-number")]
    public void Invalid_Low_CannotReadListItems(string? low)
    {
        Assert.False(BasePermissionsParser.CanViewListItems(low));
    }

    [Fact]
    public void High_ValueIsIgnored_OnlyLowBit0Matters()
    {
        // Low=1 (ViewListItems) regardless of what High would be; parser only ever receives Low.
        Assert.True(BasePermissionsParser.CanViewListItems("1"));
        // A Low value with other bits set but bit 0 clear is still "cannot view".
        Assert.False(BasePermissionsParser.CanViewListItems("2"));
    }
}
