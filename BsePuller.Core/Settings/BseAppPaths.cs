namespace BsePuller.Core.Settings;

public sealed class BseAppPaths
{
    private readonly AppPlatform _platform;
    private readonly string _baseDirectory;
    private readonly string? _homeDirectory;

    public BseAppPaths(AppPlatform platform, string? baseDirectory = null, string? homeDirectory = null)
    {
        _platform = platform;
        _baseDirectory = baseDirectory ?? AppContext.BaseDirectory;
        _homeDirectory = homeDirectory;
    }

    public string GetExportsFolder()
    {
        if (_platform == AppPlatform.Mac)
        {
            var adjacentFolder = Path.Combine(_baseDirectory, "CSV exports");
            return CanUseFolderBesideApp(adjacentFolder)
                ? adjacentFolder
                : Path.Combine(GetUserSettingsFolder(), "CSV exports");
        }

        return Path.Combine(_baseDirectory, "CSV exports");
    }

    public string GetInstalledAppFolder()
    {
        if (_platform == AppPlatform.Mac)
        {
            return "/Applications/BSE Puller.app";
        }

        return Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Programs",
            "BsePuller");
    }

    public string GetUserSettingsFolder()
    {
        if (_platform == AppPlatform.Mac)
        {
            return Path.Combine(GetHomeDirectory(), "Library", "Application Support", "BsePuller");
        }

        return Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "BsePuller");
    }

    public string GetUserSettingsPath()
    {
        return Path.Combine(GetUserSettingsFolder(), "settings.json");
    }

    public string GetTempFolder()
    {
        return Path.Combine(GetUserSettingsFolder(), "Temp");
    }

    public string GetLogFolder()
    {
        return Path.Combine(GetUserSettingsFolder(), "Logs");
    }

    public bool IsRunningInstalledCopy()
    {
        if (_platform == AppPlatform.Mac)
        {
            return _baseDirectory.Contains(".app/Contents", StringComparison.OrdinalIgnoreCase);
        }

        var currentDirectory = NormalizePath(_baseDirectory);
        var installedDirectory = NormalizePath(GetInstalledAppFolder());
        return string.Equals(currentDirectory, installedDirectory, StringComparison.OrdinalIgnoreCase);
    }

    private string GetHomeDirectory()
    {
        if (!string.IsNullOrWhiteSpace(_homeDirectory))
        {
            return _homeDirectory;
        }

        var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        return string.IsNullOrWhiteSpace(home) ? Environment.GetEnvironmentVariable("HOME") ?? string.Empty : home;
    }

    private static bool CanUseFolderBesideApp(string folder)
    {
        try
        {
            var parent = Directory.GetParent(folder)?.FullName;
            return !string.IsNullOrWhiteSpace(parent) && Directory.Exists(parent);
        }
        catch
        {
            return false;
        }
    }

    private static string NormalizePath(string path)
    {
        return Path.GetFullPath(path).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
    }
}
