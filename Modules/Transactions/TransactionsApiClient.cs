using System.Globalization;
using System.Net;
using System.Text;
using System.Text.Json;

using BsePuller.Modules.Settings;

namespace BsePuller.Modules.Transactions;

internal sealed record TransactionPullResult(
    IReadOnlyList<Dictionary<string, string?>> Rows,
    bool HitPageLimit);

internal sealed class TransactionsApiClient : IDisposable
{
    private readonly HttpClient _httpClient;
    private const int MaxTransactionPages = 10;
    private const string TransactionsApiFilter =
        "type:eq:CLEAR,syncStatus:ne:SYNCED";

    public TransactionsApiClient()
    {
        _httpClient = new HttpClient
        {
            BaseAddress = BseSettings.BaseUri,
            Timeout = TimeSpan.FromMinutes(2)
        };

        _httpClient.DefaultRequestHeaders.TryAddWithoutValidation("apiToken", BseSettings.ApiToken);
        _httpClient.DefaultRequestHeaders.Accept.Add(new System.Net.Http.Headers.MediaTypeWithQualityHeaderValue("application/json"));
    }

    public async Task<TransactionPullResult> GetFilteredTransactionsAsync(
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        var rows = new List<Dictionary<string, string?>>();
        var seenIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var skippedDuplicates = 0;
        var skippedNonClear = 0;
        var skippedSyncedAccountingIntegrations = 0;
        var skippedUnapprovedAdmin = 0;
        string? pageToken = null;
        var pageNumber = 0;
        var seenPages = new HashSet<string>(StringComparer.Ordinal);
        var hitPageLimit = false;

        while (true)
        {
            if (pageNumber >= MaxTransactionPages)
            {
                hitPageLimit = true;
                progress?.Report($"Stopped after {MaxTransactionPages} pages to avoid an endless pagination loop.");
                break;
            }

            pageNumber++;
            progress?.Report(pageNumber == 1
                ? "Requesting first page from BILL..."
                : $"Requesting page {pageNumber} from BILL...");

            var uri = BuildTransactionsUri(pageToken);
            var body = await GetResponseBodyWithRetriesAsync(uri, progress, cancellationToken);

            using var document = JsonDocument.Parse(body);
            var root = document.RootElement;

            progress?.Report($"Processing page {pageNumber}...");

            foreach (var transaction in ExtractListElements(root))
            {
                if (HasSyncedAccountingIntegrationTransactions(transaction))
                {
                    skippedSyncedAccountingIntegrations++;
                    continue;
                }

                var transactionType = GetObjectString(transaction, "transactionType");
                if (!string.Equals(transactionType, "CLEAR", StringComparison.OrdinalIgnoreCase))
                {
                    skippedNonClear++;
                    continue;
                }

                if (!HasApprovedAdminReviewer(transaction))
                {
                    skippedUnapprovedAdmin++;
                    continue;
                }

                var id = GetObjectString(transaction, "id");
                if (!string.IsNullOrWhiteSpace(id) && !seenIds.Add(id))
                {
                    skippedDuplicates++;
                    continue;
                }

                var row = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
                BuildRowFromPayload(transaction, row);

                var mergeErrorMessage = MergeGeneralLedgerAccountColumns(row, id);

                if (!string.IsNullOrWhiteSpace(mergeErrorMessage))
                {
                    progress?.Report(mergeErrorMessage);
                }

                rows.Add(row);
            }

            pageToken = GetNextPageToken(root);
            if (string.IsNullOrWhiteSpace(pageToken))
            {
                progress?.Report("No more pages returned by BILL.");
                break;
            }

            if (!seenPages.Add(pageToken))
            {
                progress?.Report("BILL returned the same nextPage token more than once. Stopping pagination.");
                break;
            }
        }

        if (skippedDuplicates > 0)
        {
            progress?.Report($"Skipped {skippedDuplicates} duplicate transaction(s) by id.");
        }

        if (skippedNonClear > 0)
        {
            progress?.Report($"Skipped {skippedNonClear} transaction(s) that were not CLEAR.");
        }

        if (skippedSyncedAccountingIntegrations > 0)
        {
            progress?.Report($"Skipped {skippedSyncedAccountingIntegrations} transaction(s) already synced in accounting integrations.");
        }

        if (skippedUnapprovedAdmin > 0)
        {
            progress?.Report($"Skipped {skippedUnapprovedAdmin} transaction(s) without an ADMIN reviewer in APPROVED status.");
        }

        return new TransactionPullResult(
            rows,
            hitPageLimit);
    }

    private static Uri BuildTransactionsUri(string? pageToken)
    {
        var query = new StringBuilder();
        if (!string.IsNullOrWhiteSpace(pageToken))
        {
            AppendQuery(query, "nextPage", pageToken);
        }
        else
        {
            AppendQuery(query, "filters", TransactionsApiFilter);
        }

        AppendQuery(query, "max", BseSettings.PageSize.ToString(System.Globalization.CultureInfo.InvariantCulture));

        var builder = new UriBuilder(new Uri(BseSettings.BaseUri, BseSettings.TransactionsPath))
        {
            Query = query.ToString().TrimStart('?')
        };

        return builder.Uri;
    }

    private async Task<string> GetResponseBodyWithRetriesAsync(
        Uri uri,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        const int maxAttempts = 5;
        var lastStatus = string.Empty;
        var lastBody = string.Empty;

        for (var attempt = 1; attempt <= maxAttempts; attempt++)
        {
            using var response = await _httpClient.GetAsync(uri, cancellationToken);
            var body = await response.Content.ReadAsStringAsync(cancellationToken);

            if (response.IsSuccessStatusCode)
            {
                return body;
            }

            lastStatus = $"{(int)response.StatusCode} {response.ReasonPhrase}";
            lastBody = body;

            if (response.StatusCode == HttpStatusCode.TooManyRequests)
            {
                var delay = GetRetryDelay(response) ?? TimeSpan.FromSeconds(60);
                if (delay < TimeSpan.FromSeconds(1))
                {
                    delay = TimeSpan.FromSeconds(1);
                }

                progress?.Report($"BILL rate limit reached. Waiting {Math.Ceiling(delay.TotalSeconds)} seconds before retrying...");
                await Task.Delay(delay, cancellationToken);
                continue;
            }

            break;
        }

        throw new InvalidOperationException(
            $"BILL API request failed with {lastStatus}.{Environment.NewLine}{lastBody}");
    }

    private async Task<string> SendJsonWithRetriesAsync(
        HttpMethod method,
        Uri uri,
        string json,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        const int maxAttempts = 5;
        var lastStatus = string.Empty;
        var lastBody = string.Empty;

        for (var attempt = 1; attempt <= maxAttempts; attempt++)
        {
            using var request = new HttpRequestMessage(method, uri)
            {
                Content = new StringContent(json, Encoding.UTF8, "application/json")
            };

            using var response = await _httpClient.SendAsync(request, cancellationToken);
            var body = await response.Content.ReadAsStringAsync(cancellationToken);

            if (response.IsSuccessStatusCode)
            {
                return body;
            }

            lastStatus = $"{(int)response.StatusCode} {response.ReasonPhrase}";
            lastBody = body;

            if (response.StatusCode == HttpStatusCode.TooManyRequests)
            {
                var delay = GetRetryDelay(response) ?? TimeSpan.FromSeconds(60);
                if (delay < TimeSpan.FromSeconds(1))
                {
                    delay = TimeSpan.FromSeconds(1);
                }

                progress?.Report($"BILL rate limit reached. Waiting {Math.Ceiling(delay.TotalSeconds)} seconds before retrying...");
                await Task.Delay(delay, cancellationToken);
                continue;
            }

            break;
        }

        throw new InvalidOperationException(
            $"BILL API request failed with {lastStatus}.{Environment.NewLine}{lastBody}");
    }

    private static TimeSpan? GetRetryDelay(HttpResponseMessage response)
    {
        var retryAfter = response.Headers.RetryAfter;
        if (retryAfter is null)
        {
            return null;
        }

        if (retryAfter.Delta.HasValue)
        {
            return retryAfter.Delta.Value;
        }

        if (retryAfter.Date.HasValue)
        {
            var delay = retryAfter.Date.Value - DateTimeOffset.UtcNow;
            return delay > TimeSpan.Zero ? delay : TimeSpan.Zero;
        }

        return null;
    }

    private static void AppendQuery(StringBuilder builder, string name, string value)
    {
        if (builder.Length > 0)
        {
            builder.Append('&');
        }

        builder.Append(Uri.EscapeDataString(name));
        builder.Append('=');
        builder.Append(Uri.EscapeDataString(value));
    }

    private static string? ExtractFirstIdFromBody(string body)
    {
        try
        {
            using var document = JsonDocument.Parse(body);
            var root = document.RootElement;

            if (root.ValueKind == JsonValueKind.Object)
            {
                var direct = GetObjectString(root, "uuid") ?? GetObjectString(root, "id");
                if (!string.IsNullOrWhiteSpace(direct))
                {
                    return direct;
                }
            }

            foreach (var item in ExtractListElements(root))
            {
                var id = GetObjectString(item, "uuid") ?? GetObjectString(item, "id");
                if (!string.IsNullOrWhiteSpace(id))
                {
                    return id;
                }
            }
        }
        catch
        {
        }

        return null;
    }

    private static IEnumerable<JsonElement> ExtractListElements(JsonElement root)
    {
        if (root.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in root.EnumerateArray())
            {
                yield return item;
            }

            yield break;
        }

        if (root.ValueKind == JsonValueKind.Object)
        {
            foreach (var propertyName in new[] { "results", "reimbursements", "transactions", "items", "data", "records" })
            {
                if (root.TryGetProperty(propertyName, out var array) && array.ValueKind == JsonValueKind.Array)
                {
                    foreach (var item in array.EnumerateArray())
                    {
                        yield return item;
                    }

                    yield break;
                }
            }

            foreach (var property in root.EnumerateObject())
            {
                if (property.Value.ValueKind == JsonValueKind.Array)
                {
                    foreach (var item in property.Value.EnumerateArray())
                    {
                        yield return item;
                    }

                    yield break;
                }
            }

            yield return root;
        }
    }

    private static string? GetNextPageToken(JsonElement root)
    {
        if (root.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        if (root.TryGetProperty("nextPage", out var nextPage) && nextPage.ValueKind == JsonValueKind.String)
        {
            return nextPage.GetString();
        }

        if (root.TryGetProperty("nextPageToken", out var nextPageToken) && nextPageToken.ValueKind == JsonValueKind.String)
        {
            return nextPageToken.GetString();
        }

        return null;
    }

    private static void BuildRowFromPayload(JsonElement transaction, IDictionary<string, string?> row)
    {
        if (transaction.ValueKind != JsonValueKind.Object)
        {
            return;
        }

        foreach (var property in transaction.EnumerateObject())
        {
            if (string.Equals(property.Name, "tags", StringComparison.OrdinalIgnoreCase))
            {
                AddTagColumns(property.Value, row);
                continue;
            }

            if (string.Equals(property.Name, "customFields", StringComparison.OrdinalIgnoreCase))
            {
                AddCustomFieldColumns(property.Value, row);
                continue;
            }

            FlattenJson(property.Value, property.Name, row);
        }
    }

    internal static int CountDuplicateTransactionIds(IEnumerable<JsonElement> transactions)
    {
        var seenIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var duplicates = 0;

        foreach (var transaction in transactions)
        {
            var id = GetObjectString(transaction, "id");
            if (string.IsNullOrWhiteSpace(id))
            {
                continue;
            }

            if (!seenIds.Add(id))
            {
                duplicates++;
            }
        }

        return duplicates;
    }

    private static bool HasApprovedAdminReviewer(JsonElement transaction)
    {
        if (transaction.ValueKind != JsonValueKind.Object ||
            !transaction.TryGetProperty("reviewers", out var reviewers) ||
            reviewers.ValueKind != JsonValueKind.Array)
        {
            return false;
        }

        foreach (var reviewer in reviewers.EnumerateArray())
        {
            if (reviewer.ValueKind != JsonValueKind.Object)
            {
                continue;
            }

            var approverType = GetObjectString(reviewer, "approverType");
            var status = GetObjectString(reviewer, "status");

            if (string.Equals(approverType, "ADMIN", StringComparison.OrdinalIgnoreCase) &&
                string.Equals(status, "APPROVED", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    private static bool HasSyncedAccountingIntegrationTransactions(JsonElement transaction)
    {
        if (transaction.ValueKind != JsonValueKind.Object)
        {
            return false;
        }

        if (!transaction.TryGetProperty("accountingIntegrationTransactions", out var value))
        {
            return false;
        }

        return value.ValueKind switch
        {
            JsonValueKind.Array => value.EnumerateArray().Any(IsSyncedAccountingIntegrationEntry),
            JsonValueKind.Object => IsSyncedAccountingIntegrationEntry(value),
            _ => false
        };
    }

    private static bool IsSyncedAccountingIntegrationEntry(JsonElement entry)
    {
        if (entry.ValueKind != JsonValueKind.Object)
        {
            return false;
        }

        var syncStatus = GetObjectString(entry, "syncStatus");
        return string.Equals(syncStatus, "synced", StringComparison.OrdinalIgnoreCase);
    }

    private static string? GetObjectString(JsonElement element, params string[] path)
    {
        var current = element;

        foreach (var segment in path)
        {
            if (current.ValueKind != JsonValueKind.Object || !current.TryGetProperty(segment, out current))
            {
                return null;
            }
        }

        return current.ValueKind switch
        {
            JsonValueKind.String => current.GetString(),
            JsonValueKind.Number => current.GetRawText(),
            JsonValueKind.True => "true",
            JsonValueKind.False => "false",
            _ => null
        };
    }

    private static void AddTagColumns(JsonElement tags, IDictionary<string, string?> row)
    {
        if (tags.ValueKind != JsonValueKind.Array)
        {
            return;
        }

        foreach (var tag in tags.EnumerateArray())
        {
            if (tag.ValueKind != JsonValueKind.Object)
            {
                continue;
            }

            var tagName = GetObjectString(tag, "tagType", "name")
                ?? GetObjectString(tag, "name");

            if (string.IsNullOrWhiteSpace(tagName))
            {
                continue;
            }

            var selectedValues = new List<string>();
            if (tag.TryGetProperty("selectedTagValues", out var selectedTagValues) &&
                selectedTagValues.ValueKind == JsonValueKind.Array)
            {
                foreach (var value in selectedTagValues.EnumerateArray())
                {
                    var text = value.ValueKind switch
                    {
                        JsonValueKind.String => value.GetString(),
                        JsonValueKind.Number => value.GetRawText(),
                        JsonValueKind.True => "true",
                        JsonValueKind.False => "false",
                        JsonValueKind.Object => GetObjectString(value, "value") ?? GetObjectString(value, "name"),
                        _ => null
                    };

                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        selectedValues.Add(text);
                    }
                }
            }

            row[tagName] = string.Join("; ", selectedValues);
        }
    }

    private static void AddCustomFieldColumns(JsonElement customFields, IDictionary<string, string?> row)
    {
        if (customFields.ValueKind != JsonValueKind.Array)
        {
            return;
        }

        foreach (var field in customFields.EnumerateArray())
        {
            if (field.ValueKind != JsonValueKind.Object)
            {
                continue;
            }

            var fieldName = GetObjectString(field, "name");
            if (string.IsNullOrWhiteSpace(fieldName))
            {
                continue;
            }

            var values = new List<string>();

            if (field.TryGetProperty("selectedValues", out var selectedValues) &&
                selectedValues.ValueKind == JsonValueKind.Array)
            {
                foreach (var value in selectedValues.EnumerateArray())
                {
                    var text = ExtractDisplayValue(value);
                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        values.Add(text);
                    }
                }
            }
            else
            {
                var singleValue =
                    GetObjectString(field, "value") ??
                    GetObjectString(field, "selectedValue", "value") ??
                    GetObjectString(field, "selectedValue", "name");

                if (!string.IsNullOrWhiteSpace(singleValue))
                {
                    values.Add(singleValue);
                }
            }

            row[fieldName] = string.Join("; ", values);
        }
    }

    private static string? ExtractDisplayValue(JsonElement value)
    {
        return value.ValueKind switch
        {
            JsonValueKind.String => value.GetString(),
            JsonValueKind.Number => value.GetRawText(),
            JsonValueKind.True => "true",
            JsonValueKind.False => "false",
            JsonValueKind.Object => GetObjectString(value, "value") ?? GetObjectString(value, "name"),
            _ => null
        };
    }

    private static string? MergeGeneralLedgerAccountColumns(
        IDictionary<string, string?> row,
        string? transactionId)
    {
        var populatedSources = new List<string>();
        var distinctValues = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        CollectGeneralLedgerValues(populatedSources, distinctValues, "Sage General Ledger Account", GetRowValue(row, "Sage General Ledger Account"));
        CollectGeneralLedgerValues(populatedSources, distinctValues, "1 - Sage Direct Expense GL Accounts", GetRowValue(row, "1 - Sage Direct Expense GL Accounts"));
        CollectGeneralLedgerValues(populatedSources, distinctValues, "Sage Vehicle and Equipment GL Accounts", GetRowValue(row, "Sage Vehicle and Equipment GL Accounts"));

        if (distinctValues.Count == 1)
        {
            row["Sage General Ledger Account"] = distinctValues.First();
            row.Remove("1 - Sage Direct Expense GL Accounts");
            row.Remove("Sage Vehicle and Equipment GL Accounts");
            return null;
        }
        else if (distinctValues.Count > 1)
        {
            row["Sage General Ledger Account"] = string.Empty;
            var transactionLabel = string.IsNullOrWhiteSpace(transactionId) ? "(missing id)" : transactionId;
            var details = string.Join("; ", populatedSources);
            row.Remove("1 - Sage Direct Expense GL Accounts");
            row.Remove("Sage Vehicle and Equipment GL Accounts");
            return $"Error: transaction {transactionLabel} has multiple values across the Sage General Ledger Account merge fields. Details: {details}.";
        }
        else
        {
            row.Remove("Sage General Ledger Account");
            row.Remove("1 - Sage Direct Expense GL Accounts");
            row.Remove("Sage Vehicle and Equipment GL Accounts");
            return null;
        }
    }

    private static string? GetRowValue(IDictionary<string, string?> row, string key)
    {
        return row.TryGetValue(key, out var value) ? value : null;
    }

    private static void CollectGeneralLedgerValues(
        ICollection<string> populatedSources,
        ISet<string> distinctValues,
        string sourceName,
        string? sourceValue)
    {
        var values = SplitMultiValueCell(sourceValue).ToArray();
        if (values.Length == 0)
        {
            return;
        }

        populatedSources.Add($"{sourceName} = {string.Join(" | ", values)}");
        foreach (var value in values)
        {
            distinctValues.Add(value);
        }
    }

    private static IEnumerable<string> SplitMultiValueCell(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            yield break;
        }

        foreach (var item in value.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            if (!string.IsNullOrWhiteSpace(item))
            {
                yield return item;
            }
        }
    }

    private static void FlattenJson(JsonElement element, string prefix, IDictionary<string, string?> values)
    {
        switch (element.ValueKind)
        {
            case JsonValueKind.Object:
                foreach (var property in element.EnumerateObject())
                {
                    var nextPrefix = string.IsNullOrEmpty(prefix)
                        ? property.Name
                        : $"{prefix}.{property.Name}";

                    FlattenJson(property.Value, nextPrefix, values);
                }
                break;

            case JsonValueKind.Array:
                values[prefix] = JoinArrayValues(element);
                break;

            case JsonValueKind.String:
                values[prefix] = element.GetString();
                break;

            case JsonValueKind.Number:
                values[prefix] = element.GetRawText();
                break;

            case JsonValueKind.True:
            case JsonValueKind.False:
                values[prefix] = element.GetBoolean().ToString();
                break;

            case JsonValueKind.Null:
            case JsonValueKind.Undefined:
                values[prefix] = string.Empty;
                break;

            default:
                values[prefix] = element.GetRawText();
                break;
        }
    }

    private static string JoinArrayValues(JsonElement element)
    {
        var values = new List<string>();

        foreach (var item in element.EnumerateArray())
        {
            var text = item.ValueKind switch
            {
                JsonValueKind.String => item.GetString(),
                JsonValueKind.Number => item.GetRawText(),
                JsonValueKind.True or JsonValueKind.False => item.GetBoolean().ToString(),
                JsonValueKind.Object when item.TryGetProperty("value", out var valueProperty) && valueProperty.ValueKind == JsonValueKind.String => valueProperty.GetString(),
                JsonValueKind.Object when item.TryGetProperty("name", out var nameProperty) && nameProperty.ValueKind == JsonValueKind.String => nameProperty.GetString(),
                _ => item.GetRawText()
            };

            if (!string.IsNullOrWhiteSpace(text))
            {
                values.Add(text);
            }
        }

        return string.Join("; ", values);
    }

    public void Dispose()
    {
        _httpClient.Dispose();
    }
}
