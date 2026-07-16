#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/../.." && pwd)"
MAC_PROJECT="$PROJECT_ROOT/BsePuller.Mac/BsePuller.Mac.csproj"
DIST_DIR="$PROJECT_ROOT/dist"
PUBLISH_DIR="$PROJECT_ROOT/bin/Release/osx-arm64/publish"
APP_STAGE="$DIST_DIR/mac-stage"
APP_NAME="BSE Puller.app"
APP_DIR="$APP_STAGE/$APP_NAME"
CONTENTS_DIR="$APP_DIR/Contents"
MACOS_DIR="$CONTENTS_DIR/MacOS"
RESOURCES_DIR="$CONTENTS_DIR/Resources"
DMG_PATH="$DIST_DIR/BsePuller-mac.dmg"

rm -rf "$PUBLISH_DIR" "$APP_STAGE" "$DMG_PATH"
mkdir -p "$MACOS_DIR" "$RESOURCES_DIR" "$DIST_DIR"

dotnet publish "$MAC_PROJECT" \
  -c Release \
  -r osx-arm64 \
  --self-contained true \
  -p:PublishSingleFile=false \
  -o "$PUBLISH_DIR"

cp -R "$PUBLISH_DIR"/. "$MACOS_DIR/"

cat > "$CONTENTS_DIR/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleName</key>
  <string>BSE Puller</string>
  <key>CFBundleDisplayName</key>
  <string>BSE Puller</string>
  <key>CFBundleIdentifier</key>
  <string>com.cornerstone.bsepuller</string>
  <key>CFBundleVersion</key>
  <string>2026.07.09.1</string>
  <key>CFBundleShortVersionString</key>
  <string>2026.07.09.1</string>
  <key>CFBundlePackageType</key>
  <string>APPL</string>
  <key>CFBundleExecutable</key>
  <string>BsePuller.Mac</string>
  <key>LSMinimumSystemVersion</key>
  <string>12.0</string>
  <key>NSHighResolutionCapable</key>
  <true/>
</dict>
</plist>
PLIST

chmod +x "$MACOS_DIR/BsePuller.Mac"

hdiutil create \
  -volname "BSE Puller" \
  -srcfolder "$APP_STAGE" \
  -ov \
  -format UDZO \
  "$DMG_PATH"

echo "Mac DMG created: $DMG_PATH"
