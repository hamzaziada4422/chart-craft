#!/bin/bash
# Open each DMG and run the packaged app's hidden self-test.
set -euo pipefail
dist="$1"
out="$2"
mkdir -p "$out"
for arch in arm64 x64; do
  dmg=$(ls "$dist"/*-mac-"$arch".dmg)
  mount=$(mktemp -d)
  hdiutil attach -quiet -nobrowse -readonly -mountpoint "$mount" "$dmg"
  ditto "$mount/Chart Craft.app" "$out/$arch/Chart Craft.app"
  hdiutil detach -quiet "$mount"
  app="$out/$arch/Chart Craft.app"
  codesign --verify --deep --strict "$app"
  if [ "$arch" = x64 ] && ! arch -x86_64 /usr/bin/true 2>/dev/null; then
    echo "skipped: Intel self-test (this machine cannot run Intel apps)"
    continue
  fi
  if [ "$arch" = arm64 ] && [ "$(uname -m)" != arm64 ]; then
    echo "skipped: Apple silicon self-test (this is an Intel machine); signature checked only"
    continue
  fi
  "$app/Contents/MacOS/Chart Craft" --smoke "$out/smoke-$arch"
  echo "ok: $arch self-test"
done
