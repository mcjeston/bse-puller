using BsePuller.Core.Settings;
using Xunit;

namespace BsePuller.Tests;

public class PlatformSettingsTests
{
    [Fact]
    public void GetInstallerAssetName_KeepsWindowsSetupExe()
    {
        Assert.Equal("BsePullerSetup.exe", UpdateService.GetInstallerAssetName(AppPlatform.Windows));
    }

    [Fact]
    public void GetInstallerAssetName_UsesMacDmg()
    {
        Assert.Equal("BsePuller-mac.dmg", UpdateService.GetInstallerAssetName(AppPlatform.Mac));
    }

    [Fact]
    public void MacSettingsPath_UsesApplicationSupport()
    {
        var paths = new BseAppPaths(AppPlatform.Mac, baseDirectory: "/Applications/BSE Puller.app/Contents/MacOS", homeDirectory: "/Users/example");

        Assert.Equal("/Users/example/Library/Application Support/BsePuller", paths.GetUserSettingsFolder().Replace('\\', '/'));
        Assert.Equal("/Users/example/Library/Application Support/BsePuller/settings.json", paths.GetUserSettingsPath().Replace('\\', '/'));
    }
}
