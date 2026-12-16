#!/usr/bin/env bash
# Package one binary into a release archive (with LICENSE and README).
# Usage: package.sh <label> <binary> <version> <repo-root> <out-dir>
#   label: e.g. linux-x86_64 | macos-arm64 | macos-x86_64 | windows-x86_64
set -euo pipefail

LABEL="$1"; BIN="$2"; VER="$3"; ROOT="$4"; OUT="$5"
NAME="UFCT-${VER}-${LABEL}"
STAGE="$(mktemp -d)"
trap 'rm -rf "$STAGE"' EXIT

mkdir -p "$STAGE/$NAME" "$OUT"
cp "$BIN" "$STAGE/$NAME/"
cp "$ROOT/LICENSE" "$ROOT/README.md" "$STAGE/$NAME/"
OUT_ABS="$(cd "$OUT" && pwd)"

case "$LABEL" in
  windows-*)
    # Compress-Archive ships with every Windows runner; 7-Zip is the fallback.
    WIN_OUT="$(cygpath -w "$OUT_ABS")"
    if ! ( cd "$STAGE" && powershell -NoProfile -Command \
          "Compress-Archive -Path '$NAME' -DestinationPath '$WIN_OUT\\$NAME.zip' -Force" ); then
      ( cd "$STAGE" && 7z a -tzip "$OUT_ABS/$NAME.zip" "$NAME" >/dev/null )
    fi
    [ -s "$OUT_ABS/$NAME.zip" ] || { echo "zip was not created" >&2; exit 1; }
    echo "$OUT_ABS/$NAME.zip"
    ;;
  *)
    ( cd "$STAGE" && tar -czf "$OUT_ABS/$NAME.tar.gz" "$NAME" )
    echo "$OUT_ABS/$NAME.tar.gz"
    ;;
esac
