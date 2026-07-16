using System.Diagnostics;
using System.Globalization;
using System.Text;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Input.Platform;
using Avalonia.Layout;
using Avalonia.Media;
using BsePuller.Core.Exports;
using BsePuller.Core.Settings;
using BsePuller.Core.Transactions;

namespace BsePuller.Mac;

internal sealed class MainWindow : Window
{
    private const string TransactionsIssuerAccount = "21010 - Bill Spend & Expense";
    private const string TransactionsCreditCardLabel = "1 - Bill Spend & Expense";

    private readonly Button _pullButton;
    private readonly Button _pullReimbursementsButton;
    private readonly Button _openExportsButton;
    private readonly Button _settingsButton;
    private readonly TextBox _logBox;
    private readonly TextBlock _statusLabel;
    private readonly MenuItem _checkUpdatesMenuItem;
    private readonly MenuItem _resetApiKeyMenuItem;
    private readonly MenuItem _downloadLogMenuItem;
    private readonly MenuItem _uninstallMenuItem;
    private readonly BseAppPaths _paths;
    private readonly BseSettingsStore _settings;
    private readonly ExportsService _exportsService;
    private bool _isUpdateCheckRunning;
    private bool _startupUpdateCheckStarted;

    public MainWindow()
    {
        Title = "BSE Puller";
        Width = 752;
        Height = 555;
        MinWidth = 752;
        MinHeight = 555;
        Background = new SolidColorBrush(Color.FromRgb(244, 246, 248));

        _paths = new BseAppPaths(AppPlatform.Mac);
        _settings = new BseSettingsStore(_paths);
        _exportsService = new ExportsService(_paths.GetExportsFolder, AppendLog);

        _pullButton = CreatePrimaryButton("PULL TRANSACTIONS");
        _pullButton.Click += async (_, _) => await PullTransactionsAsync();

        _pullReimbursementsButton = CreateButton("PULL REIMBURSEMENTS", Color.FromRgb(124, 130, 137), Colors.White);
        _pullReimbursementsButton.IsEnabled = false;

        _openExportsButton = CreateButton("PREVIOUS EXPORTS", Colors.White, Color.FromRgb(50, 50, 50));
        _openExportsButton.Click += (_, _) => OpenExportsFolder();

        _checkUpdatesMenuItem = new MenuItem { Header = "Check for Updates" };
        _checkUpdatesMenuItem.Click += async (_, _) => await CheckForUpdatesAsync(isManual: true);
        _resetApiKeyMenuItem = new MenuItem { Header = "Reset API Key" };
        _resetApiKeyMenuItem.Click += async (_, _) => await ResetApiKeyAsync();
        _downloadLogMenuItem = new MenuItem { Header = "Download Log File" };
        _downloadLogMenuItem.Click += (_, _) => DownloadLog();
        _uninstallMenuItem = new MenuItem { Header = "Uninstall" };
        _uninstallMenuItem.Click += async (_, _) => await ShowUninstallInstructionsAsync();

        _settingsButton = CreateButton("Settings", Colors.White, Color.FromRgb(90, 94, 102));
        _settingsButton.ContextMenu = new ContextMenu
        {
            Items =
            {
                _checkUpdatesMenuItem,
                _resetApiKeyMenuItem,
                _downloadLogMenuItem,
                _uninstallMenuItem
            }
        };
        _settingsButton.Click += (_, _) => _settingsButton.ContextMenu?.Open(_settingsButton);

        _statusLabel = new TextBlock
        {
            Text = "Progress, warnings, and export details appear here.",
            Foreground = new SolidColorBrush(Color.FromRgb(70, 74, 82)),
            VerticalAlignment = VerticalAlignment.Center,
            Margin = new Thickness(12, 0, 0, 0)
        };

        _logBox = new TextBox
        {
            IsReadOnly = true,
            AcceptsReturn = true,
            TextWrapping = TextWrapping.NoWrap,
            FontFamily = new FontFamily("Menlo, Consolas, monospace"),
            FontSize = 13,
            Background = Brushes.White,
            Foreground = new SolidColorBrush(Color.FromRgb(32, 32, 32)),
            BorderBrush = Brushes.Transparent
        };

        Content = BuildLayout();
        Opened += async (_, _) => await RunStartupUpdateCheckIfNeededAsync();

        AppendLog("Ready.");
        if (!_settings.IsConfigured)
        {
            AppendLog("Warning: the API token has not been set for this user yet.");
            _statusLabel.Text = "Enter your BILL API token when prompted on first pull.";
        }
    }

    private Control BuildLayout()
    {
        var root = new Grid
        {
            Margin = new Thickness(20),
            RowDefinitions = new RowDefinitions("82,Auto,*")
        };

        var header = CreateCard();
        var headerGrid = new Grid
        {
            ColumnDefinitions = new ColumnDefinitions("6,*,Auto"),
            Margin = new Thickness(0)
        };
        headerGrid.Children.Add(new Border { Background = new SolidColorBrush(Color.FromRgb(255, 122, 0)) });
        var title = new TextBlock
        {
            Text = "BILL Spend and Expense Puller",
            FontSize = 28,
            FontWeight = FontWeight.SemiBold,
            Foreground = new SolidColorBrush(Color.FromRgb(28, 28, 30)),
            VerticalAlignment = VerticalAlignment.Center,
            Margin = new Thickness(16, 0, 0, 0)
        };
        Grid.SetColumn(title, 1);
        Grid.SetColumn(_settingsButton, 2);
        headerGrid.Children.Add(title);
        headerGrid.Children.Add(_settingsButton);
        header.Child = headerGrid;

        var actions = CreateCard();
        actions.Margin = new Thickness(0, 14, 0, 14);
        var actionsGrid = new Grid
        {
            RowDefinitions = new RowDefinitions("45,18,45"),
            ColumnDefinitions = new ColumnDefinitions("*,*")
        };
        _pullButton.Margin = new Thickness(0, 0, 8, 0);
        _pullReimbursementsButton.Margin = new Thickness(8, 0, 0, 0);
        var comingSoon = new TextBlock
        {
            Text = "Coming Soon",
            HorizontalAlignment = HorizontalAlignment.Center,
            Foreground = new SolidColorBrush(Color.FromRgb(120, 124, 130)),
            FontSize = 12
        };
        Grid.SetColumn(_pullReimbursementsButton, 1);
        Grid.SetColumn(comingSoon, 1);
        Grid.SetRow(comingSoon, 1);
        Grid.SetRow(_openExportsButton, 2);
        Grid.SetColumnSpan(_openExportsButton, 2);
        actionsGrid.Children.Add(_pullButton);
        actionsGrid.Children.Add(_pullReimbursementsButton);
        actionsGrid.Children.Add(comingSoon);
        actionsGrid.Children.Add(_openExportsButton);
        actions.Child = actionsGrid;

        var activity = CreateCard();
        var activityGrid = new Grid
        {
            RowDefinitions = new RowDefinitions("30,*")
        };
        var activityHeader = new StackPanel
        {
            Orientation = Orientation.Horizontal
        };
        activityHeader.Children.Add(new TextBlock
        {
            Text = "Activity",
            FontWeight = FontWeight.SemiBold,
            Foreground = new SolidColorBrush(Color.FromRgb(28, 28, 30)),
            VerticalAlignment = VerticalAlignment.Center
        });
        activityHeader.Children.Add(_statusLabel);
        var logHost = new Border
        {
            Background = Brushes.White,
            BorderBrush = new SolidColorBrush(Color.FromRgb(226, 230, 235)),
            BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(10),
            Padding = new Thickness(10),
            Child = _logBox
        };
        Grid.SetRow(logHost, 1);
        activityGrid.Children.Add(activityHeader);
        activityGrid.Children.Add(logHost);
        activity.Child = activityGrid;

        Grid.SetRow(header, 0);
        Grid.SetRow(actions, 1);
        Grid.SetRow(activity, 2);
        root.Children.Add(header);
        root.Children.Add(actions);
        root.Children.Add(activity);
        return root;
    }

    private static Border CreateCard()
    {
        return new Border
        {
            Background = Brushes.White,
            BorderBrush = new SolidColorBrush(Color.FromRgb(228, 232, 236)),
            BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(10),
            Padding = new Thickness(16, 12, 16, 12)
        };
    }

    private static Button CreatePrimaryButton(string text)
    {
        return CreateButton(text, Color.FromRgb(255, 122, 0), Colors.White);
    }

    private static Button CreateButton(string text, Color background, Color foreground)
    {
        return new Button
        {
            Content = text,
            HorizontalContentAlignment = HorizontalAlignment.Center,
            VerticalContentAlignment = VerticalAlignment.Center,
            Background = new SolidColorBrush(background),
            Foreground = new SolidColorBrush(foreground),
            FontWeight = FontWeight.SemiBold,
            Height = 45,
            MinWidth = 140
        };
    }

    private async Task PullTransactionsAsync()
    {
        if (!await EnsureApiTokenConfiguredAsync())
        {
            return;
        }

        SetBusy(true, "Pulling...", "Contacting BILL and preparing the export.");

        try
        {
            AppendLog("Starting pull...");
            var exportsFolder = _exportsService.EnsureExportsFolder();
            var service = new TransactionsService(_settings.ApiToken);
            var progress = new Progress<string>(message =>
            {
                AppendLog(message);
                _statusLabel.Text = message;
            });

            var result = await service.GetFilteredTransactionsAsync(progress, CancellationToken.None);
            AppendLog($"Received {result.Rows.Count} transaction row(s).");
            _statusLabel.Text = $"Prepared {result.Rows.Count} row(s).";

            var timestamp = DateTime.Now.ToString("yyyyMMdd-HHmmss");
            if (result.HitPageLimit)
            {
                var rawFilePath = Path.Combine(exportsFolder, $"BSE-raw-api-{timestamp}.csv");
                RawCsvWriter.Write(rawFilePath, result.Rows);
                AppendLog($"Saved raw API CSV to: {rawFilePath}");
            }

            var exportRows = AccountingCsvFormatter.BuildRows(result.Rows, TransactionsCreditCardLabel);
            if (exportRows.Count == 0)
            {
                AppendLog("No exportable transactions were returned. Clipboard was not changed.");
                _statusLabel.Text = "No transactions exported.";
                await ShowMessageAsync("No transactions to export", "No exportable transactions were returned, so nothing was copied to the clipboard.");
                return;
            }

            _exportsService.TrimPreviousExportFiles(exportsFolder, "BSE-export-*.csv", "export");

            var filePath = Path.Combine(exportsFolder, $"BSE-export-{timestamp}.csv");
            RawCsvWriter.Write(filePath, AccountingCsvFormatter.Headers, exportRows);
            AppendLog($"Saved CSV to: {filePath}");

            var clipboardText = BuildClipboardRowsText(exportRows);
            var copiedToClipboard = await TryCopyTextToClipboardAsync(clipboardText);
            AppendLog(copiedToClipboard
                ? "Copied exported rows to the clipboard."
                : "Warning: could not copy exported rows to the clipboard.");
            _statusLabel.Text = copiedToClipboard ? "Rows copied to clipboard." : "Could not copy rows to clipboard.";

            var exportSummary = BuildExportSummary(exportRows);
            var summaryLine = BuildSummaryLine(exportSummary.TransactionCount, exportSummary.TotalAmount, "transaction(s)");
            await ShowClipboardAndCompletionDialogAsync(
                clipboardText,
                BuildCompletionMessage(exportSummary.TransactionCount, exportSummary.TotalAmount, "transaction(s)"),
                copiedToClipboard,
                TransactionsIssuerAccount,
                summaryLine);

            AppendLog($"Export summary: {exportSummary.TransactionCount} transaction(s), total charge amount {exportSummary.TotalAmount.ToString("C2", CultureInfo.GetCultureInfo("en-US"))}.");
            AppendLog("Reminder shown to mark the exported transactions as synced manually in BILL Spend and Expense.");
            _statusLabel.Text = "Export complete.";
        }
        catch (Exception ex)
        {
            AppendLog("Error: " + ex.Message);
            _statusLabel.Text = "Error";
            await ShowMessageAsync("BSE Puller error", ex.ToString());
        }
        finally
        {
            SetBusy(false, "PULL TRANSACTIONS", _statusLabel.Text ?? string.Empty);
        }
    }

    private async Task RunStartupUpdateCheckIfNeededAsync()
    {
        if (_startupUpdateCheckStarted)
        {
            return;
        }

        _startupUpdateCheckStarted = true;

        if (!_paths.IsRunningInstalledCopy())
        {
            AppendLog("Skipping automatic update check because this is not the installed copy.");
            return;
        }

        var lastCheckedUtc = _settings.GetLastUpdateCheckUtc();
        if (lastCheckedUtc is not null &&
            DateTimeOffset.UtcNow - lastCheckedUtc.Value < TimeSpan.FromHours(24))
        {
            AppendLog($"Skipping automatic update check. Last checked at {lastCheckedUtc.Value.ToLocalTime():g}.");
            return;
        }

        await CheckForUpdatesAsync(isManual: false);
    }

    private async Task CheckForUpdatesAsync(bool isManual)
    {
        if (_isUpdateCheckRunning)
        {
            if (isManual)
            {
                await ShowMessageAsync("Update check in progress", "An update check is already in progress.");
            }

            return;
        }

        _isUpdateCheckRunning = true;
        SetBusy(true, "PULL TRANSACTIONS", "Checking for updates...");

        try
        {
            AppendLog(isManual ? "Checking for updates..." : "Running automatic update check...");
            var result = await UpdateService.CheckForUpdatesAsync(AppPlatform.Mac, CancellationToken.None);
            if (!result.CheckedSuccessfully)
            {
                var error = result.ErrorMessage ?? "Unknown error.";
                AppendLog($"Update check failed. {error}");
                _statusLabel.Text = "Update check failed.";
                if (isManual)
                {
                    await ShowMessageAsync("Update check failed", $"Update check failed.{Environment.NewLine}{Environment.NewLine}{error}");
                }

                return;
            }

            if (!result.IsUpdateAvailable)
            {
                AppendLog($"No updates available. Current version: {result.CurrentTag}.");
                _statusLabel.Text = "No updates available.";
                if (isManual)
                {
                    await ShowMessageAsync("Up to date", $"No updates available. Current version: {result.CurrentTag}.");
                }

                return;
            }

            var latestTag = result.LatestTag ?? "(unknown)";
            AppendLog($"Update available. Current: {result.CurrentTag}. Latest: {latestTag}.");
            var shouldInstall = await ShowConfirmAsync(
                "Update Available",
                $"A newer version of BSE Puller is available.{Environment.NewLine}{Environment.NewLine}Current: {result.CurrentTag}{Environment.NewLine}Latest: {latestTag}{Environment.NewLine}{Environment.NewLine}Click Install Update to download the latest Mac DMG now.",
                "Install Update",
                "Not now");
            if (!shouldInstall)
            {
                AppendLog("Update postponed.");
                _statusLabel.Text = "Update postponed.";
                return;
            }

            if (string.IsNullOrWhiteSpace(result.DownloadUrl))
            {
                const string missingAssetMessage = "A newer release was found, but it does not include BsePuller-mac.dmg.";
                AppendLog(missingAssetMessage);
                _statusLabel.Text = "Installer missing.";
                await ShowMessageAsync("Update unavailable", missingAssetMessage);
                return;
            }

            _statusLabel.Text = "Downloading update...";
            var downloadResult = await UpdateService.DownloadInstallerAsync(result.DownloadUrl, ".dmg", CancellationToken.None);
            if (!downloadResult.Success || string.IsNullOrWhiteSpace(downloadResult.FilePath))
            {
                var error = downloadResult.ErrorMessage ?? "Unknown error.";
                AppendLog($"Update download failed. {error}");
                _statusLabel.Text = "Update download failed.";
                await ShowMessageAsync("Update download failed", $"Update download failed.{Environment.NewLine}{Environment.NewLine}{error}");
                return;
            }

            OpenPath(downloadResult.FilePath);
            _statusLabel.Text = "Update DMG opened.";
            AppendLog("Update DMG opened. Drag the new app into Applications to finish updating.");
        }
        finally
        {
            if (_paths.IsRunningInstalledCopy())
            {
                try
                {
                    _settings.SaveLastUpdateCheckUtc(DateTimeOffset.UtcNow);
                }
                catch (Exception ex)
                {
                    AppendLog($"Warning: could not save update-check timestamp. {ex.Message}");
                }
            }

            _isUpdateCheckRunning = false;
            SetBusy(false, "PULL TRANSACTIONS", _statusLabel.Text ?? string.Empty);
        }
    }

    private async Task<bool> EnsureApiTokenConfiguredAsync()
    {
        if (_settings.IsConfigured)
        {
            return true;
        }

        var token = await ShowTokenDialogAsync();
        if (string.IsNullOrWhiteSpace(token))
        {
            AppendLog("Pull canceled because the BILL API token was not provided.");
            _statusLabel.Text = "API token required.";
            return false;
        }

        _settings.SaveApiToken(token);
        AppendLog($"Saved the BILL API token for this user to: {_paths.GetUserSettingsPath()}");
        _statusLabel.Text = "API token saved.";
        return true;
    }

    private async Task ResetApiKeyAsync()
    {
        var confirmed = await ShowConfirmAsync("Reset API Key", "Remove the saved BILL API token for this user?", "Reset", "Cancel");
        if (!confirmed)
        {
            return;
        }

        _settings.ClearApiToken();
        AppendLog("Removed the saved BILL API token for this user.");
        _statusLabel.Text = "API token cleared.";
        await ShowMessageAsync("API token cleared", "The BILL API token has been cleared for this user.");
    }

    private void DownloadLog()
    {
        var folder = _paths.GetLogFolder();
        Directory.CreateDirectory(folder);

        var filePath = Path.Combine(folder, $"BSE-log-{DateTime.Now:yyyyMMdd-HHmmss}.txt");
        File.WriteAllText(filePath, _logBox.Text ?? string.Empty, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        TrimOldLogs(folder, keepCount: 20);

        AppendLog($"Saved log to: {filePath}");
        _statusLabel.Text = "Log saved.";
        OpenPath(folder);
    }

    private async Task ShowUninstallInstructionsAsync()
    {
        await ShowMessageAsync(
            "Uninstall BSE Puller",
            $"To uninstall BSE Puller on Mac, quit the app, delete BSE Puller from Applications, then delete this support folder if you also want to remove settings, logs, and exports:{Environment.NewLine}{Environment.NewLine}{_paths.GetUserSettingsFolder()}");
    }

    private void OpenExportsFolder()
    {
        var exportsFolder = _exportsService.EnsureExportsFolder();
        OpenPath(exportsFolder);
        AppendLog($"Opened exports folder: {exportsFolder}");
    }

    private void OpenPath(string path)
    {
        Process.Start(new ProcessStartInfo
        {
            FileName = "open",
            ArgumentList = { path },
            UseShellExecute = false
        });
    }

    private async Task<bool> TryCopyTextToClipboardAsync(string text)
    {
        try
        {
            var clipboard = GetClipboard();
            if (clipboard is null)
            {
                return false;
            }

            await clipboard.SetTextAsync(text);
            return true;
        }
        catch
        {
            return false;
        }
    }

    private IClipboard? GetClipboard()
    {
        return TopLevel.GetTopLevel(this)?.Clipboard;
    }

    private static (int TransactionCount, decimal TotalAmount) BuildExportSummary(IReadOnlyList<Dictionary<string, string?>> exportRows)
    {
        decimal totalAmount = 0;

        foreach (var row in exportRows)
        {
            if (row.TryGetValue("Charge Amount", out var amountText) &&
                decimal.TryParse(amountText, NumberStyles.Any, CultureInfo.InvariantCulture, out var amount))
            {
                totalAmount += amount;
            }
        }

        return (exportRows.Count, totalAmount);
    }

    private static string BuildCompletionMessage(int itemCount, decimal totalAmount, string itemLabel)
    {
        var summaryLine = BuildSummaryLine(itemCount, totalAmount, itemLabel);
        return $"The CSV export is ready.{Environment.NewLine}{Environment.NewLine}{summaryLine}{Environment.NewLine}{Environment.NewLine}Then mark these {itemLabel} as synced manually in BILL Spend and Expense.";
    }

    private static string BuildSummaryLine(int itemCount, decimal totalAmount, string itemLabel)
    {
        var amountText = totalAmount.ToString("C2", CultureInfo.GetCultureInfo("en-US"));
        return $"Verify {itemCount} {itemLabel} with a total charge amount of {amountText}.";
    }

    private static string BuildClipboardRowsText(IReadOnlyList<Dictionary<string, string?>> exportRows)
    {
        var builder = new StringBuilder();

        for (var rowIndex = 0; rowIndex < exportRows.Count; rowIndex++)
        {
            var row = exportRows[rowIndex];

            for (var columnIndex = 0; columnIndex < AccountingCsvFormatter.Headers.Count; columnIndex++)
            {
                if (columnIndex > 0)
                {
                    builder.Append('\t');
                }

                var header = AccountingCsvFormatter.Headers[columnIndex];
                row.TryGetValue(header, out var value);
                builder.Append(SanitizeClipboardCell(value));
            }

            if (rowIndex < exportRows.Count - 1)
            {
                builder.AppendLine();
            }
        }

        return builder.ToString();
    }

    private static string SanitizeClipboardCell(string? value)
    {
        if (string.IsNullOrEmpty(value))
        {
            return string.Empty;
        }

        return value
            .Replace("\r\n", " ", StringComparison.Ordinal)
            .Replace('\r', ' ')
            .Replace('\n', ' ')
            .Replace('\t', ' ');
    }

    private async Task ShowClipboardAndCompletionDialogAsync(
        string clipboardText,
        string completionMessage,
        bool copiedToClipboard,
        string issuerAccountLabel,
        string summaryLine)
    {
        var instruction = copiedToClipboard
            ? BuildClipboardInstructionMessage(issuerAccountLabel, summaryLine)
            : BuildClipboardUnavailableMessage(issuerAccountLabel, summaryLine);

        var copyAgain = await ShowConfirmAsync("Sage Import Instructions", instruction, "Copy Again", "Done");
        if (copyAgain)
        {
            copiedToClipboard = await TryCopyTextToClipboardAsync(clipboardText);
            AppendLog(copiedToClipboard
                ? "Copied exported rows to the clipboard again."
                : "Warning: could not copy exported rows to the clipboard.");
        }

        await ShowMessageAsync("Manual Sync Reminder", completionMessage);
    }

    private static string BuildClipboardInstructionMessage(string issuerAccountLabel, string summaryLine)
    {
        return "The information has been copied to the clipboard." +
               Environment.NewLine +
               Environment.NewLine +
               summaryLine +
               Environment.NewLine +
               Environment.NewLine +
               "1. Open Sage 100 Contractor screen 4-7-7 (Import Credit Card Transactions)" +
               Environment.NewLine +
               $"2. Select card issuer account {issuerAccountLabel}" +
               Environment.NewLine +
               "3. Paste into the first cell";
    }

    private static string BuildClipboardUnavailableMessage(string issuerAccountLabel, string summaryLine)
    {
        return "The CSV export was saved, but the information could not be copied to the clipboard automatically." +
               Environment.NewLine +
               Environment.NewLine +
               summaryLine +
               Environment.NewLine +
               Environment.NewLine +
               "1. Open Sage 100 Contractor screen 4-7-7 (Import Credit Card Transactions)" +
               Environment.NewLine +
               $"2. Select card issuer account {issuerAccountLabel}" +
               Environment.NewLine +
               "3. Paste into the first cell";
    }

    private async Task<string?> ShowTokenDialogAsync()
    {
        var tokenBox = new TextBox
        {
            Width = 460,
            Text = _settings.ApiToken
        };
        var dialog = BuildDialogWindow(
            "Enter BILL API Token",
            new StackPanel
            {
                Spacing = 12,
                Children =
                {
                    new TextBlock
                    {
                        Text = "This copy of BSE Puller needs your BILL Spend and Expense API token before it can pull transactions.",
                        TextWrapping = TextWrapping.Wrap,
                        Width = 460
                    },
                    new TextBlock { Text = "API token", FontWeight = FontWeight.SemiBold },
                    tokenBox,
                    new TextBlock
                    {
                        Text = "The token will be saved for this Mac user and reused on future launches.",
                        TextWrapping = TextWrapping.Wrap,
                        Foreground = new SolidColorBrush(Color.FromRgb(96, 100, 108)),
                        Width = 460
                    }
                }
            },
            "Save",
            "Cancel");

        var result = await dialog.ShowDialog<bool>(this);
        return result ? tokenBox.Text?.Trim() : null;
    }

    private async Task ShowMessageAsync(string title, string message)
    {
        var dialog = BuildDialogWindow(
            title,
            new TextBlock
            {
                Text = message,
                TextWrapping = TextWrapping.Wrap,
                Width = 500
            },
            "OK",
            null);
        await dialog.ShowDialog<bool>(this);
    }

    private async Task<bool> ShowConfirmAsync(string title, string message, string yesText, string noText)
    {
        var dialog = BuildDialogWindow(
            title,
            new TextBlock
            {
                Text = message,
                TextWrapping = TextWrapping.Wrap,
                Width = 500
            },
            yesText,
            noText);
        return await dialog.ShowDialog<bool>(this);
    }

    private static Window BuildDialogWindow(string title, Control body, string acceptText, string? cancelText)
    {
        var dialog = new Window
        {
            Title = title,
            Width = 560,
            SizeToContent = SizeToContent.Height,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            CanResize = false
        };

        var acceptButton = new Button
        {
            Content = acceptText,
            MinWidth = 90,
            HorizontalContentAlignment = HorizontalAlignment.Center
        };
        acceptButton.Click += (_, _) => dialog.Close(true);

        var buttonRow = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            HorizontalAlignment = HorizontalAlignment.Right,
            Spacing = 8
        };
        buttonRow.Children.Add(acceptButton);

        if (!string.IsNullOrWhiteSpace(cancelText))
        {
            var cancelButton = new Button
            {
                Content = cancelText,
                MinWidth = 90,
                HorizontalContentAlignment = HorizontalAlignment.Center
            };
            cancelButton.Click += (_, _) => dialog.Close(false);
            buttonRow.Children.Add(cancelButton);
        }

        dialog.Content = new StackPanel
        {
            Margin = new Thickness(18),
            Spacing = 18,
            Children =
            {
                body,
                buttonRow
            }
        };
        return dialog;
    }

    private void SetBusy(bool busy, string pullText, string statusText)
    {
        _pullButton.IsEnabled = !busy;
        _pullButton.Content = pullText;
        _pullReimbursementsButton.IsEnabled = false;
        _openExportsButton.IsEnabled = !busy;
        _checkUpdatesMenuItem.IsEnabled = !busy && !_isUpdateCheckRunning;
        _resetApiKeyMenuItem.IsEnabled = !busy;
        _downloadLogMenuItem.IsEnabled = !busy;
        _uninstallMenuItem.IsEnabled = !busy;
        if (!string.IsNullOrWhiteSpace(statusText))
        {
            _statusLabel.Text = statusText;
        }
    }

    private void AppendLog(string message)
    {
        if (!string.IsNullOrEmpty(_logBox.Text))
        {
            _logBox.Text += Environment.NewLine;
        }

        _logBox.Text += $"[{DateTime.Now:HH:mm:ss}] {message}";
        _logBox.CaretIndex = _logBox.Text?.Length ?? 0;
    }

    private void TrimOldLogs(string folder, int keepCount)
    {
        try
        {
            var files = Directory.GetFiles(folder, "*.txt")
                .Select(path => new FileInfo(path))
                .OrderByDescending(info => info.LastWriteTimeUtc)
                .ToList();

            foreach (var file in files.Skip(keepCount))
            {
                try
                {
                    file.Delete();
                }
                catch (Exception ex)
                {
                    AppendLog($"Warning: could not delete old log file {file.FullName}. {ex.Message}");
                }
            }
        }
        catch (Exception ex)
        {
            AppendLog($"Warning: could not prune old log files. {ex.Message}");
        }
    }
}
