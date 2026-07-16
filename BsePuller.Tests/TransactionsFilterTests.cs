using System.Text.Json;
using BsePuller.Core.Transactions;
using Xunit;

namespace BsePuller.Tests;

public class TransactionsFilterTests
{
    [Fact]
    public void CountDuplicateTransactionIds_ReturnsDuplicateCount()
    {
        using var doc1 = JsonDocument.Parse("""{"id":"1"}""");
        using var doc2 = JsonDocument.Parse("""{"id":"1"}""");
        using var doc3 = JsonDocument.Parse("""{"id":"2"}""");

        var duplicates = TransactionsApiClient.CountDuplicateTransactionIds(new[]
        {
            doc1.RootElement,
            doc2.RootElement,
            doc3.RootElement
        });

        Assert.Equal(1, duplicates);
    }

    [Fact]
    public void IsExportableTransaction_RequiresClearTransaction()
    {
        using var doc = JsonDocument.Parse("""
            {
              "id": "1",
              "transactionType": "PENDING",
              "reviewers": [{ "approverType": "ADMIN", "status": "APPROVED" }],
              "accountingIntegrationTransactions": []
            }
            """);

        Assert.False(TransactionsApiClient.IsExportableTransaction(doc.RootElement));
    }

    [Fact]
    public void IsExportableTransaction_RequiresApprovedAdminReviewer()
    {
        using var doc = JsonDocument.Parse("""
            {
              "id": "1",
              "transactionType": "CLEAR",
              "reviewers": [{ "approverType": "MANAGER", "status": "APPROVED" }],
              "accountingIntegrationTransactions": []
            }
            """);

        Assert.False(TransactionsApiClient.IsExportableTransaction(doc.RootElement));
    }

    [Fact]
    public void IsExportableTransaction_SkipsSyncedAccountingIntegrationTransactions()
    {
        using var doc = JsonDocument.Parse("""
            {
              "id": "1",
              "transactionType": "CLEAR",
              "reviewers": [{ "approverType": "ADMIN", "status": "APPROVED" }],
              "accountingIntegrationTransactions": [{ "syncStatus": "synced" }]
            }
            """);

        Assert.False(TransactionsApiClient.IsExportableTransaction(doc.RootElement));
    }

    [Fact]
    public void IsExportableTransaction_AllowsApprovedClearUnsyncedTransactions()
    {
        using var doc = JsonDocument.Parse("""
            {
              "id": "1",
              "transactionType": "CLEAR",
              "reviewers": [{ "approverType": "ADMIN", "status": "APPROVED" }],
              "accountingIntegrationTransactions": []
            }
            """);

        Assert.True(TransactionsApiClient.IsExportableTransaction(doc.RootElement));
    }

    [Fact]
    public void BuildExportRowForTest_MergesSingleGeneralLedgerValue()
    {
        using var doc = JsonDocument.Parse("""
            {
              "id": "1",
              "transactionType": "CLEAR",
              "reviewers": [{ "approverType": "ADMIN", "status": "APPROVED" }],
              "accountingIntegrationTransactions": [],
              "customFields": [
                { "name": "Sage General Ledger Account", "selectedValues": [{ "value": "5000" }] },
                { "name": "1 - Sage Direct Expense GL Accounts", "selectedValues": [{ "value": "5000" }] }
              ]
            }
            """);

        var row = TransactionsApiClient.BuildExportRowForTest(doc.RootElement);

        Assert.Equal("5000", row["Sage General Ledger Account"]);
        Assert.False(row.ContainsKey("1 - Sage Direct Expense GL Accounts"));
    }
}
