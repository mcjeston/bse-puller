namespace BsePuller.Core.Transactions;

public sealed class TransactionsService
{
    private readonly string _apiToken;

    public TransactionsService(string apiToken)
    {
        _apiToken = apiToken;
    }

    public async Task<TransactionPullResult> GetFilteredTransactionsAsync(IProgress<string>? progress, CancellationToken cancellationToken)
    {
        using var client = new TransactionsApiClient(_apiToken);
        return await client.GetFilteredTransactionsAsync(progress, cancellationToken);
    }
}
