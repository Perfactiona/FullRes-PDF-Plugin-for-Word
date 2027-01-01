#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")/.."
export MACOSX_DEPLOYMENT_TARGET=13.0
arch="$(uname -m)"
out="$PWD/dist-macos"
app="$out/FullRes PDF.app"
res="$app/Contents/Resources"
work="$(mktemp -d)"
mkdir -p "$out"
if [[ -e "$app" ]]; then
  echo "Use an empty dist-macos folder to build the app."
  exit 1
fi
mkdir -p "$app/Contents/MacOS" "$res"
cp macos/Info.plist "$app/Contents/"
cp macos/Word.js "$res/"
plutil -lint "$app/Contents/Info.plist"
osacompile -l JavaScript -o "$work/word.scpt" macos/Word.js
swiftc -swift-version 5 -target "$arch-apple-macos13.0" -parse-as-library -O \
  macos/ExportJob.swift macos/FullResApp.swift -o "$app/Contents/MacOS/FullResPDF"
swift macos/Icon.swift "$work"
iconutil -c icns -o "$res/FullRes.icns" "$work/FullRes.iconset"
python tests/test_engine.py
python -m PyInstaller --noconfirm --clean --onedir --name FullResEngine \
  --workpath "$work/build" --specpath "$work" --distpath "$work/package" \
  --exclude-module tkinter --exclude-module unittest --exclude-module numpy \
  --exclude-module IPython --exclude-module pytest "$PWD/engine.py"
ditto "$work/package/FullResEngine" "$res/worker"
python macos/licenses.py "$res"
codesign --force --sign - --timestamp=none "$app"
codesign --verify --deep --strict --verbose=2 "$app"
swiftc -swift-version 5 -parse-as-library macos/ExportJob.swift macos/Smoke.swift -o "$work/smoke"
python macos/check.py "$work/smoke" "$res"
package="$out/FullResPDF-Plugin-for-Word-macOS-$arch.zip"
ditto -c -k --keepParent --norsrc "$app" "$package"
ditto -x -k "$package" "$work/expanded"
codesign --verify --deep --strict "$work/expanded/FullRes PDF.app"
shasum -a 256 "$package"
