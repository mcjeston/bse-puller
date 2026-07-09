using BsePuller.Modules.Exports;
using Xunit;

namespace BsePuller.Tests;

public class AccountingCsvFormatterTests
{
    [Fact]
    public void BuildRows_PutsPositiveAmountInChargeAmount()
    {
        var sourceRows = new List<Dictionary<string, string?>>
        {
            new(StringComparer.OrdinalIgnoreCase)
            {
                ["amount"] = "123.4500"
            }
        };

        var rows = AccountingCsvFormatter.BuildRows(sourceRows);

        Assert.Equal("123.45", rows[0]["Charge Amount"]);
        Assert.Equal(string.Empty, rows[0]["Credit Amount"]);
    }

    [Fact]
    public void BuildRows_PutsNegativeAmountInCreditAmount()
    {
        var sourceRows = new List<Dictionary<string, string?>>
        {
            new(StringComparer.OrdinalIgnoreCase)
            {
                ["amount"] = "-123.4500"
            }
        };

        var rows = AccountingCsvFormatter.BuildRows(sourceRows);

        Assert.Equal(string.Empty, rows[0]["Charge Amount"]);
        Assert.Equal("123.45", rows[0]["Credit Amount"]);
    }
}
