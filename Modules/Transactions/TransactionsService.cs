namespace BsePuller.Modules.Transactions;

internal sealed class TransactionsService
{
    private readonly TransactionsApiClient _client;

    public TransactionsService(TransactionsApiClient client)
    {
        _client = client;
    }

    public Task<TransactionPullResult> GetFilteredTransactionsAsync(IProgress<string>? progress, CancellationToken cancellationToken)
    {
        return _client.GetFilteredTransactionsAsync(progress, cancellationToken);
    }
}
