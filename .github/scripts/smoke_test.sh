#!/usr/bin/env bash
# Smoke test for a built UFCT binary. Runs on Linux, macOS and Windows (Git Bash).
# Usage: smoke_test.sh <path-to-ufct-binary>
set -euo pipefail

BIN="$1"
WORK="smoke_$$"
trap 'rm -rf "$WORK"' EXIT
rm -rf "$WORK"
mkdir -p "$WORK/a/sub" "$WORK/b/sub"

# Known data set:
#   in both, identical : ortak.txt, sub/ic.txt   (2)
#   in both, different : farkli.txt              (1)
#   only in A          : sadece_a.txt            (1)
#   only in B          : sadece_b.txt            (1)
echo "same" > "$WORK/a/ortak.txt";  echo "same" > "$WORK/b/ortak.txt"
echo "A"    > "$WORK/a/farkli.txt"; echo "B"    > "$WORK/b/farkli.txt"
echo "a"    > "$WORK/a/sadece_a.txt"
echo "b"    > "$WORK/b/sadece_b.txt"
echo "x"    > "$WORK/a/sub/ic.txt"; echo "x" > "$WORK/b/sub/ic.txt"

fail() { echo "SMOKE TEST FAILED: $*" >&2; exit 1; }

expect() { # expect <output> <regex> <description>
  printf '%s\n' "$1" | grep -Eq "$2" || { printf '%s\n' "$1" >&2; fail "$3 (pattern: $2)"; }
}

check_report() { # check_report <file>
  [ -s "$1" ] || fail "report $1 missing or empty"
  [ "$(head -c 2 "$1")" = "PK" ] || fail "report $1 is not a zip container"
}

"$BIN" --version | grep -Eq '^ufct [0-9]+\.[0-9]+' || fail "--version output unexpected"

# 1) Quick / EN / xlsx
out=$("$BIN" "$WORK/a" "$WORK/b" "$WORK/q_en.xlsx" --lang en --mode quick)
expect "$out" 'Present in both +: 3$' "quick/en present-in-both"
expect "$out" 'Only in A +: 1$'       "quick/en only-in-A"
expect "$out" 'Only in B +: 1$'       "quick/en only-in-B"
check_report "$WORK/q_en.xlsx"

# 2) Quick / TR / ods
out=$("$BIN" "$WORK/a" "$WORK/b" "$WORK/q_tr.ods" --lang tr --mode quick)
expect "$out" 'İki kaynakta da var: 3$' "quick/tr present-in-both"
check_report "$WORK/q_tr.ods"
head -c 120 "$WORK/q_tr.ods" | grep -aq 'mimetypeapplication/vnd.oasis.opendocument.spreadsheet' \
  || fail "ods: mimetype must be the first stored entry"

# 3) Full / EN / xlsx / sha256
out=$("$BIN" "$WORK/a" "$WORK/b" "$WORK/f_en.xlsx" --lang en --mode full --algo sha256)
expect "$out" 'Present in both +: 2$' "full/en equal"
expect "$out" 'Hash different +: 1$'  "full/en different"
check_report "$WORK/f_en.xlsx"

# 4) Full / TR / ods / blake2b
out=$("$BIN" "$WORK/a" "$WORK/b" "$WORK/f_tr.ods" --lang tr --mode full --algo blake2b)
expect "$out" 'İki kaynakta da var: 2$' "full/tr equal"
expect "$out" 'Hash farklı +: 1$'       "full/tr different"
check_report "$WORK/f_tr.ods"

# 5) Bad extension must be rejected
if "$BIN" "$WORK/a" "$WORK/b" "$WORK/x.csv" --lang en --mode quick >/dev/null 2>&1; then
  fail "unsupported extension was accepted"
fi

echo "smoke test passed: $BIN"
