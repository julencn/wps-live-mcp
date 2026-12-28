#!/bin/sh
# Builds dist/wps-live-mcp-<version>.zip from an explicit file list, so tokens, logs and backups never get in.
set -eu
cd "$(dirname "$0")"
v=$(node -p 'JSON.parse(require("fs").readFileSync("package.json")).version'); name="wps-live-mcp-$v"; tmp=$(mktemp -d); trap 'rm -rf "$tmp"' EXIT
if grep -rn "DEV$" addin; then echo "remove development code first" >&2; exit 1; fi
node --test test.mjs regression.test.mjs >/dev/null || { echo "Regression checks failed. Run npm test" >&2; exit 1; }
mkdir -p "$tmp/$name/addin" "$tmp/$name/live" dist
cp review.mjs guard.mjs regression.test.mjs README.md package.json .gitignore save-state.mjs setup.mjs server.mjs mcp.mjs tools.mjs tex.mjs render.js quiet-open.js call.mjs test.mjs fixture.py pack.sh "$tmp/$name/"
cp live/revision.mjs live/revision_fixture.py live/boundaries.mjs live/comments.mjs live/comments_fixture.py live/integrity.mjs live/integrity_fixture.py live/large-sheet.mjs live/xe.mjs live/xe_fixture.py live/chart-guard.mjs live/chart_fixture.py live/harness.mjs live/crash-regression.mjs live/writer.mjs live/sheets.mjs live/slides.mjs "$tmp/$name/live/"
cp addin/index.html addin/core.js addin/writer.js addin/et.js addin/wpp.js addin/manifest.xml addin/ribbon.xml "$tmp/$name/addin/"
rm -f "dist/$name.zip"; (cd "$tmp" && zip -qrX "$OLDPWD/dist/$name.zip" "$name"); echo "dist/$name.zip"
