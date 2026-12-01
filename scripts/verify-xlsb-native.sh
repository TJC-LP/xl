#!/usr/bin/env bash
# Exercise the shipped binary, including ZIP FS edits and Standard/Agile Office Crypto providers.
set -euo pipefail
bin=${1:?pass the path to the native xl executable}
root="$(cd "$(dirname "$0")/.." && pwd)"
source_book="$root/xl-ooxml/test/resources/fixtures/poi-sample.xlsb"
scratch="$(mktemp -d)"
trap 'rm -rf -- "$scratch"' EXIT

"$bin" -f "$source_book" lint
"$bin" -f "$source_book" -s Sheet1 -o "$scratch/edited.xlsb" put B1 900
actual="$("$bin" -f "$scratch/edited.xlsb" -s Sheet1 --stream view B10 --format csv | tr -d '\r')"
test "$actual" = 5784

# These fixed strings are disposable test credentials for synthetic files.
XL_OUTPUT_PASSWORD=xl-fixture-key "$bin" -f "$source_book" -s Sheet1 -o "$scratch/protected.xlsb" put B1 900
python - "$scratch/protected.xlsb" <<'PY'
from pathlib import Path
import sys
with Path(sys.argv[1]).open("rb") as src:
    assert src.read(8) == bytes.fromhex("D0CF11E0A1B11AE1"), "expected an encrypted Office container"
PY
actual="$(XL_INPUT_PASSWORD=xl-fixture-key "$bin" -f "$scratch/protected.xlsb" -s Sheet1 --stream view B10 --format csv | tr -d '\r')"
test "$actual" = 5784
if XL_INPUT_PASSWORD=incorrect "$bin" -f "$scratch/protected.xlsb" sheets >"$scratch/refusal" 2>&1; then
  echo "A protected workbook opened with an incorrect password" >&2
  exit 1
fi
echo "XLSB native edit, recalc, streaming read, encryption and wrong-password checks passed"
