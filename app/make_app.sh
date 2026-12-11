#!/bin/bash
# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
# Creates "C9800 Guide Builder.app" in ~/Applications – a small launcher that runs app/main.py with uv.
# Re-run after moving the template folder. Nothing is downloaded except the Python libraries on first launch.
set -euo pipefail

APP_DIR="$(cd "$(dirname "$0")" && pwd)"
BUNDLE="$HOME/Applications/C9800 Guide Builder.app"
UV="$HOME/.local/bin/uv"
[ -x "$UV" ] || { echo "uv not found at $UV – install it first: curl -LsSf https://astral.sh/uv/install.sh | sh"; exit 1; }

mkdir -p "$BUNDLE/Contents/MacOS" "$BUNDLE/Contents/Resources"

cat > "$BUNDLE/Contents/Info.plist" <<PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict>
  <key>CFBundleName</key><string>C9800 Guide Builder</string>
  <key>CFBundleDisplayName</key><string>C9800 Guide Builder</string>
  <key>CFBundleIdentifier</key><string>io.github.leoloren.c9800-guide-builder</string>
  <key>NSHumanReadableCopyright</key><string>Created by Leo Lorenzo. © 2026 Leo Lorenzo. MIT License.</string>
  <key>CFBundleVersion</key><string>1.0</string>
  <key>CFBundleShortVersionString</key><string>1.0</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleExecutable</key><string>launcher</string>
  <key>CFBundleIconFile</key><string>AppIcon</string>
  <key>LSMinimumSystemVersion</key><string>12.0</string>
  <key>NSHighResolutionCapable</key><true/>
  <key>NSAppleEventsUsageDescription</key><string>C9800 Guide Builder uses Microsoft Word to fill in the guide's page numbers and export the PDF.</string>
</dict></plist>
PLIST

cat > "$BUNDLE/Contents/MacOS/launcher" <<LAUNCH
#!/bin/bash
export PATH="\$HOME/.local/bin:/usr/bin:/bin:/usr/sbin:/sbin"
LOG="\$HOME/Library/Logs/C9800 Guide Builder.log"
echo "--- \$(date) launch" >> "\$LOG"
exec "$UV" run --quiet --script "$APP_DIR/main.py" >> "\$LOG" 2>&1
LAUNCH
chmod +x "$BUNDLE/Contents/MacOS/launcher"

# Icon: blue rounded square with "C9" (generated locally with Pillow, converted with iconutil)
ICONSET="$(mktemp -d)/AppIcon.iconset"
mkdir -p "$ICONSET"
"$UV" run --quiet --with pillow python - "$ICONSET" <<'PY'
import sys
from PIL import Image, ImageDraw, ImageFont
out = sys.argv[1]
for size in (16, 32, 64, 128, 256, 512, 1024):
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    pad = size * 0.06
    d.rounded_rectangle([pad, pad, size - pad, size - pad], radius=size * 0.2, fill=(31, 78, 121, 255))
    d.rounded_rectangle([pad, size * 0.62, size - pad, size - pad], radius=size * 0.2, fill=(47, 111, 181, 255))
    try:
        font = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial Bold.ttf", int(size * 0.42))
    except OSError:
        font = ImageFont.load_default()
    d.text((size / 2, size * 0.42), "C9", font=font, fill="white", anchor="mm")
    for scale, name in ((1, f"icon_{size}x{size}.png"), (2, f"icon_{size // 2}x{size // 2}@2x.png")):
        if scale == 2 and size >= 32:
            img.save(f"{out}/{name}")
        elif scale == 1 and size <= 512:
            img.save(f"{out}/{name}")
PY
iconutil -c icns "$ICONSET" -o "$BUNDLE/Contents/Resources/AppIcon.icns"
touch "$BUNDLE"
echo "Created: $BUNDLE"
