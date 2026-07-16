using BsePuller.Core.Exports;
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

    [Fact]
    public void BuildRows_PreservesExpectedHeaderOrder()
    {
        var expected = new[]
        {
            "* Credit Card",
            "Include",
            "* Transaction#",
            "* Description",
            "* Payee",
            "Charge Amount",
            "Credit Amount",
            "* Posted Date",
            "Notes",
            "* Account",
            "Subaccount",
            "Job",
            "Phase",
            "Job Cost Code",
            "Job Cost Type",
            "Equipment",
            "Equipment Cost Code",
            "Equipment Cost Type"
        };

        Assert.Equal(expected, AccountingCsvFormatter.Headers);
    }

    [Fact]
    public void BuildRows_MapsCoreAccountingFields()
    {
        var sourceRows = new List<Dictionary<string, string?>>
        {
            new(StringComparer.OrdinalIgnoreCase)
            {
                ["updatedTime"] = "2026-07-09T10:11:12Z",
                ["userName"] = "Alex",
                ["Notes"] = "Concrete",
                ["merchantName"] = "Supply House",
                ["amount"] = "42.5",
                ["authorizedTime"] = "2026-07-10T00:00:00Z",
                ["Sage General Ledger Account"] = "5000",
                ["Sage Vehicle and Equipment List"] = "Truck 1",
                ["budgetName"] = "123 - Project",
                ["2 - Sage Job Cost Codes"] = "010",
                ["3 - Sage Cost Types"] = "L"
            }
        };

        var rows = AccountingCsvFormatter.BuildRows(sourceRows);

        Assert.Equal("1 - Bill Spend & Expense", rows[0]["* Credit Card"]);
        Assert.Equal("Include", rows[0]["Include"]);
        Assert.Equal("2026-07-09T10:11:12", rows[0]["* Transaction#"]);
        Assert.Equal("Alex - Concrete", rows[0]["* Description"]);
        Assert.Equal("Supply House", rows[0]["* Payee"]);
        Assert.Equal("07/10/26", rows[0]["* Posted Date"]);
        Assert.Equal("5000", rows[0]["* Account"]);
        Assert.Equal("Truck 1", rows[0]["Subaccount"]);
        Assert.Equal("123 - Project", rows[0]["Job"]);
        Assert.Equal("010", rows[0]["Job Cost Code"]);
        Assert.Equal("L", rows[0]["Job Cost Type"]);
    }
}
