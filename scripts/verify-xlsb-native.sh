#!/usr/bin/env bash
# Exercise the shipped binary, including ZIP FS edits and Standard/Agile Office Crypto providers.
set -euo pipefail
bin=${1:?pass the path to the native xl executable}
python_bin="$(command -v python3 || command -v python)"
root="$(cd "$(dirname "$0")/.." && pwd)"
source_book="$root/xl-ooxml/test/resources/fixtures/poi-sample.xlsb"
scratch="$(mktemp -d)"
trap 'rm -rf -- "$scratch"' EXIT

"$bin" -f "$source_book" lint
"$bin" -f "$source_book" -s Sheet1 -o "$scratch/edited.xlsb" put B1 900
actual="$("$bin" -f "$scratch/edited.xlsb" -s Sheet1 --stream view B10 --format csv | tr -d '\r')"
test "$actual" = 5784

# Compare the entire edited ZIP, including timestamps synthesized by ZipFS.
"$bin" new "$scratch/base.xlsb"
TZ=UTC "$bin" -f "$scratch/base.xlsb" -o "$scratch/utc.xlsb" add-sheet Added
TZ=America/New_York "$bin" -f "$scratch/base.xlsb" -o "$scratch/eastern.xlsb" add-sheet Added
cmp "$scratch/utc.xlsb" "$scratch/eastern.xlsb"

# These fixed strings are disposable test credentials for synthetic files.
XL_OUTPUT_PASSWORD=xl-fixture-key "$bin" -f "$source_book" -s Sheet1 -o "$scratch/protected.xlsb" put B1 900
"$python_bin" - "$scratch/protected.xlsb" <<'PY'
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
# Excel-authored shared formulas and named references must survive the shipped converter twice.
for book in shared_formula tdf94627; do
  fixture="$root/xl-ooxml/test/resources/fixtures/xlsb-interoperability/$book.xlsb"
  "$bin" -f "$fixture" -o "$scratch/$book.xlsx" --json convert >"$scratch/$book.forward.json"
  "$bin" -f "$scratch/$book.xlsx" -o "$scratch/$book.xlsb" --json convert >"$scratch/$book.reverse.json"
done

"$python_bin" - "$scratch" <<'PYVERIFY'
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import json
import sys

directory = Path(sys.argv[1])
main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
calc = "{http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures}"

for name in ("shared_formula", "tdf94627"):
    for direction in ("forward", "reverse"):
        result = json.loads((directory / f"{name}.{direction}.json").read_text(encoding="utf-8"))
        assert result["ok"] and result["data"]["losses"] == [], (name, direction, result)
    with ZipFile(directory / f"{name}.xlsb") as book:
        assert "xl/workbook.bin" in book.namelist(), name

with ZipFile(directory / "shared_formula.xlsx") as book:
    sheet = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
    cells = sheet.findall(f"{main}sheetData/{main}row/{main}c")
    assert [c.get("r") for c in cells] == [f"A{n}" for n in range(1, 31)]
    assert all(c.findtext(main + "f") == "1+2" and float(c.findtext(main + "v")) == 3 for c in cells)

with ZipFile(directory / "tdf94627.xlsx") as book:
    workbook = ET.fromstring(book.read("xl/workbook.xml"))
    names = workbook.findall(f"{main}definedNames/{main}definedName")
    assert [n.get("name") for n in names] == ["name1"]
    features = workbook.findall(f"{main}extLst/{main}ext/{calc}calcFeatures/{calc}feature")
    assert [n.get("name") for n in features] == [
        "microsoft.com:" + feature
        for feature in ("RD", "Single", "FV", "CNMTM", "LET_WF", "LAMBDA_WF", "ARRAYTEXT_WF")
    ]
PYVERIFY

actual="$("$bin" -f "$scratch/shared_formula.xlsb" -s Sheet1 --stream view A30 --format csv | tr -d '\r')"
test "$actual" = 3
actual="$("$bin" -f "$scratch/tdf94627.xlsb" -s Sheet1 --stream view A4 --format csv | tr -d '\r')"
test "$actual" = 2
echo "XLSB native edit, recalc, streaming read, encryption, strict conversion and wrong-password checks passed"
