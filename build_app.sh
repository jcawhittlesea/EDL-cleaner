#!/bin/bash
# Builds "EDL Cleaner.app" in ~/Applications. Run once on the Mac:  bash build_app.sh
# Needs nothing installed: osacompile and codesign come with macOS.
set -e
cd "$(dirname "$0")"

BIN="edl-cleaner-$(uname -m)"   # arm64 (Apple silicon) or x86_64 (Intel)
if [ ! -f "$BIN" ]; then
  echo "Can't find $BIN next to this script."
  exit 1
fi

APP="$HOME/Applications/EDL Cleaner.app"
mkdir -p "$HOME/Applications"
rm -rf "$APP"
osacompile -o "$APP" EDL_Cleaner.applescript
cp "$BIN" "$APP/Contents/Resources/edl-cleaner"
chmod +x "$APP/Contents/Resources/edl-cleaner"
xattr -cr "$APP" 2>/dev/null || true
codesign --force --deep --sign - "$APP" 2>/dev/null || true

echo "Built: $APP"
open -R "$APP"
