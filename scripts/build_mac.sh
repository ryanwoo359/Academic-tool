#!/usr/bin/env bash
# Build "UCSF Tool.app" (and a .zip to share) on macOS.
# Needs: Node.js and Rust (https://rustup.rs).
# Usage:  scripts/build_mac.sh
set -euo pipefail
cd "$(dirname "$0")/.."

npm ci --no-audit --no-fund 2>/dev/null || npm install --no-audit --no-fund

echo "Testing..."
npm run --silent test:ui
(cd src-tauri && cargo test --quiet)

echo "Building the desktop app..."
npx tauri build --bundles app   # builds the screens first (npm run build:ui)

APP="src-tauri/target/release/bundle/macos/UCSF Tool.app"
echo "Checking the built app..."
"$APP/Contents/MacOS/ucsf-tool" --self-test

mkdir -p dist
rm -rf "dist/UCSF Tool.app" "dist/UCSF-Tool-mac.zip"
cp -R "$APP" dist/
(cd dist && ditto -c -k --keepParent "UCSF Tool.app" "UCSF-Tool-mac.zip")
echo
echo "Built: dist/UCSF Tool.app"
echo "Share: dist/UCSF-Tool-mac.zip"
