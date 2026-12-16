#!/usr/bin/env bash
# Build SHA256SUMS.txt and the release body (changelog + checksums).
# Usage: make_release.sh <version> <assets-dir> <out-dir> <changelog-file>
set -euo pipefail

VER="$1"; DIR="$2"; OUT="$3"; CHANGELOG="$4"
mkdir -p "$OUT"

shopt -s nullglob
FILES=("$DIR"/UFCT-"$VER"-*.tar.gz "$DIR"/UFCT-"$VER"-*.zip)
[ "${#FILES[@]}" -gt 0 ] || { echo "no assets found in $DIR" >&2; exit 1; }

# Plain checksum file (verify with: sha256sum -c SHA256SUMS.txt)
( cd "$DIR" && sha256sum $(for f in "${FILES[@]}"; do basename "$f"; done | sort) ) > "$OUT/SHA256SUMS.txt"

# Changelog section for this version: lines after "## [VER]" up to the next "## [".
NOTES="$(awk -v ver="$VER" '
  $0 ~ "^## \\[" ver "\\]" { grab=1; next }
  grab && /^## \[/        { exit }
  grab                    { print }
' "$CHANGELOG" | sed 's/^### \(.*\)$/**\1**/')"
[ -n "$NOTES" ] || { echo "no changelog section for $VER in $CHANGELOG" >&2; exit 1; }

{
  printf '%s\n\n' "$NOTES"
  printf -- '---\n\n'
  printf '**Checksums**\n\n'
  printf 'Verify a download with `sha256sum -c SHA256SUMS.txt` (Linux/macOS: `shasum -a 256 -c`) '
  printf 'or `Get-FileHash <file> -Algorithm SHA256` (Windows PowerShell).\n\n'
  for f in $(for f in "${FILES[@]}"; do basename "$f"; done | sort); do
    p="$DIR/$f"
    printf '**NAME:  %s**\n\n' "$f"
    printf -- '- SHA256 for data:   %s\n' "$(sha256sum "$p" | cut -d' ' -f1)"
    printf -- '- SHA512 for data:   %s\n' "$(sha512sum "$p" | cut -d' ' -f1)"
    printf -- '- SHA1   for data:   %s\n' "$(sha1sum   "$p" | cut -d' ' -f1)"
    printf -- '- MD5    for data:   %s\n\n' "$(md5sum  "$p" | cut -d' ' -f1)"
  done
} > "$OUT/RELEASE_BODY.md"

echo "wrote $OUT/SHA256SUMS.txt and $OUT/RELEASE_BODY.md"
