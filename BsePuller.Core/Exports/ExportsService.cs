namespace BsePuller.Core.Exports;

public sealed class ExportsService
{
    private readonly Action<string> _log;
    private readonly Func<string> _exportsFolderFactory;

    public ExportsService(Func<string> exportsFolderFactory, Action<string> log)
    {
        _exportsFolderFactory = exportsFolderFactory;
        _log = log;
    }

    public string EnsureExportsFolder()
    {
        var exportsFolder = _exportsFolderFactory();
        Directory.CreateDirectory(exportsFolder);
        return exportsFolder;
    }

    public void TrimPreviousExportFiles(string exportsFolder, string searchPattern, string label, int keepCount = 4)
    {
        var existingFiles = new DirectoryInfo(exportsFolder)
            .GetFiles(searchPattern, SearchOption.TopDirectoryOnly)
            .OrderByDescending(file => file.CreationTimeUtc)
            .ThenByDescending(file => file.LastWriteTimeUtc)
            .ThenByDescending(file => file.Name, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (existingFiles.Count == 0)
        {
            _log($"No previous {label} file(s) were found.");
            return;
        }

        if (existingFiles.Count <= keepCount)
        {
            _log($"Found {existingFiles.Count} previous {label} file(s). Keeping them as backups.");
            return;
        }

        var filesToDelete = existingFiles.Skip(keepCount).ToList();
        var deletedCount = 0;
        var failedCount = 0;

        foreach (var file in filesToDelete)
        {
            try
            {
                file.Delete();
                deletedCount++;
            }
            catch (Exception ex)
            {
                failedCount++;
                _log($"Warning: could not delete old export {file.Name}. {ex.Message}");
            }
        }

        _log($"Found {existingFiles.Count} previous {label} file(s). Kept the newest {keepCount} backup file(s), deleted {deletedCount}, and left {failedCount} undeleted because they were unavailable.");
    }
}
