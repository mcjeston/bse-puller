# Mac Packaging

The Mac build is intentionally separate from the current Windows app and installer.

## Build

Run this on macOS with the .NET 8 SDK installed:

```bash
./BsePuller.Mac/Packaging/build-mac-dmg.sh
```

The script creates:

```text
dist/BsePuller-mac.dmg
```

The DMG contains:

```text
BSE Puller.app
```

## Install

Open `BsePuller-mac.dmg`, then drag `BSE Puller.app` into Applications.

This first Mac package is unsigned for internal use. On first launch, macOS may block the app as coming from an unidentified developer. If that happens, open System Settings, go to Privacy & Security, and approve opening BSE Puller.

## Notes

- The Mac app stores settings, logs, temporary files, and fallback exports under `~/Library/Application Support/BsePuller`.
- The Mac updater looks for the release asset named `BsePuller-mac.dmg`.
- The existing Windows installer continues to use `BsePullerSetup.exe`.
