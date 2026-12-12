# Public XLSB conformance corpus

Run this check with a built XL native executable, Python 3.11 or later, uv and the .NET 8 SDK. It exercises ordinary CLI conversion with externally produced workbooks from Calamine, ExcelDataReader and pandas. The manifest pins the upstream revision and SHA-256 digest of each file.

```sh
./mill xl-cli.nativeImage
uv run --script scripts/xlsb-corpus/verify.py \
  out/xl-cli/nativeImage.dest/native-executable \
  --cache /tmp/xl-public-workbooks --report /tmp/xlsb-conformance.jsonl
```

The Linux native CI job and the Linux AMD64 release job run this check and upload the JSONL report. The first local run downloads the fixtures and restores the pinned ExcelDataReader package. Use `--offline` to require the fixtures already in the cache. Use `--match short_cell_records` to select one fixture. Reports contain one JSON object per input. A nonzero exit identifies a new conversion loss, a changed sheet or cell, an unexpected refusal, or a reader failure.

For valid inputs, the check writes XLSX or XLSM, converts that result back to XLSB, and reopens it with XL. ExcelDataReader compares ordered sheet names, visibility, occupied cell coordinates and typed values, including stored formula results and Excel errors. For encrypted outputs, msoffcrypto independently verifies the password and integrity and the checker verifies ZIP entry CRCs. The published passwords in this corpus belong to synthetic test files.

The picture and blank-values fixtures also exercise `copy-sheet`. The check reopens the new worksheet and compares the image bytes referenced by its drawing with the originals.

The short-cell fixture has a separate published 3-by-3 result because ExcelDataReader skips the compact cells in that original. The checker verifies every cell of its converted outputs against the upstream expectation. Formula expressions, formatting, drawings and pivot relationships have separate integration and native tests. [Calamine’s upstream regression](https://github.com/tafia/calamine/blob/b256767cf7528313f386b1f468fdc9090941529f/tests/test.rs#L864)

`expectations.json` lists diagnostic substrings for known malformed inputs and the allowed losses per fixture and direction. A formerly lossy conversion can become strict without changing the runner. A new loss needs investigation and an explicit change to the relevant fixture expectation.
