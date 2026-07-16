using System.Text.Json;

namespace BsePuller.Core.Settings;

public sealed class BseSettingsStore
{
    private const string TokenPlaceholder = "PUT_YOUR_BILL_API_TOKEN_HERE";
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };
    private readonly BseAppPaths _paths;
    private AppUserSettings? _cachedSettings;

    public BseSettingsStore(BseAppPaths paths)
    {
        _paths = paths;
    }

    public static Uri BaseUri { get; } = new("https://gateway.prod.bill.com/connect/");

    public const string TransactionsPath = "v3/spend/transactions";
    public const int PageSize = 50;

    public string ApiToken => Load().ApiToken;

    public bool IsConfigured =>
        !string.IsNullOrWhiteSpace(ApiToken) &&
        !ApiToken.Equals(TokenPlaceholder, StringComparison.OrdinalIgnoreCase);

    public DateTimeOffset? GetLastUpdateCheckUtc()
    {
        return Load().LastUpdateCheckUtc;
    }

    public void SaveLastUpdateCheckUtc(DateTimeOffset checkedAtUtc)
    {
        var settings = Load();
        settings.LastUpdateCheckUtc = checkedAtUtc.ToUniversalTime();
        Save(settings);
    }

    public void SaveApiToken(string apiToken)
    {
        var cleanToken = apiToken?.Trim() ?? string.Empty;
        var settings = Load();
        settings.ApiToken = cleanToken;
        Save(settings);
    }

    public void ClearApiToken()
    {
        var settings = Load();
        settings.ApiToken = string.Empty;

        if (settings.LastUpdateCheckUtc is not null)
        {
            Save(settings);
            return;
        }

        DeleteSettingsFile();
        _cachedSettings = new AppUserSettings();
    }

    public void Reload()
    {
        _cachedSettings = null;
    }

    private AppUserSettings Load()
    {
        if (_cachedSettings is not null)
        {
            return _cachedSettings;
        }

        var path = _paths.GetUserSettingsPath();
        if (!File.Exists(path))
        {
            _cachedSettings = new AppUserSettings();
            return _cachedSettings;
        }

        try
        {
            var json = File.ReadAllText(path);
            var settings = JsonSerializer.Deserialize<AppUserSettings>(json, JsonOptions) ?? new AppUserSettings();
            settings.ApiToken = NormalizeToken(settings.ApiToken);
            _cachedSettings = settings;
            return settings;
        }
        catch
        {
            _cachedSettings = new AppUserSettings();
            return _cachedSettings;
        }
    }

    private void Save(AppUserSettings settings)
    {
        Directory.CreateDirectory(_paths.GetUserSettingsFolder());
        File.WriteAllText(_paths.GetUserSettingsPath(), JsonSerializer.Serialize(settings, JsonOptions));
        _cachedSettings = settings;
    }

    private void DeleteSettingsFile()
    {
        var settingsPath = _paths.GetUserSettingsPath();
        if (File.Exists(settingsPath))
        {
            File.Delete(settingsPath);
        }

        var settingsFolder = _paths.GetUserSettingsFolder();
        if (Directory.Exists(settingsFolder) &&
            !Directory.EnumerateFileSystemEntries(settingsFolder).Any())
        {
            Directory.Delete(settingsFolder);
        }
    }

    private static string NormalizeToken(string? token)
    {
        var cleanToken = token?.Trim() ?? string.Empty;
        return string.Equals(cleanToken, TokenPlaceholder, StringComparison.OrdinalIgnoreCase)
            ? string.Empty
            : cleanToken;
    }

    private sealed class AppUserSettings
    {
        public string ApiToken { get; set; } = string.Empty;
        public DateTimeOffset? LastUpdateCheckUtc { get; set; }
    }
}
