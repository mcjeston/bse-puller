using System.Text.Json;
using BsePuller.Modules.Transactions;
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
}
