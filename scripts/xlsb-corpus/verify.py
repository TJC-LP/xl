# /// script
# requires-python = ">=3.11"
# dependencies = ["msoffcrypto-tool==6.1.0"]
# ///
"""Exercise a built xl CLI and independently compare the workbook contents after conversion."""
import argparse
import hashlib
import io
import json
import os
import posixpath
import xml.etree.ElementTree as ET
import subprocess
import tempfile
from pathlib import Path
from urllib.parse import quote
from urllib.request import urlopen
from zipfile import ZipFile

import msoffcrypto

HERE = Path(__file__).resolve().parent
OLE = bytes.fromhex("d0cf11e0a1b11ae1")
TEST_PASSWORD = "password"  # Published credential for ExcelDataReader's synthetic fixtures.


def fixture(cache, repo, rev, name, digest, offline):
    dest = cache / repo.rsplit("/", 1)[1] / Path(name).name
    if dest.is_file():
        with dest.open("rb") as cached:
            if hashlib.file_digest(cached, "sha256").hexdigest() == digest:
                return dest
    if offline:
        raise ValueError(f"missing or changed cached fixture {dest}")
    url = f"https://raw.githubusercontent.com/{repo}/{rev}/{quote(name)}"
    with urlopen(url, timeout=45) as response:
        contents = response.read()
    if hashlib.sha256(contents).hexdigest() != digest:
        raise ValueError(f"fixture hash mismatch for {url}")
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=dest.parent, delete=False) as tmp:
        tmp.write(contents)
    Path(tmp.name).replace(dest)
    return dest


def run(cli, source, password, verb, dest=None, options=()):
    env = dict(os.environ)
    for key in ("XL_INPUT_PASSWORD", "XL_OUTPUT_PASSWORD"):
        env.pop(key, None)
    if password:
        env["XL_INPUT_PASSWORD"] = password
    args = [str(cli), "--json", "-f", str(source)]
    if dest is not None:
        args.extend(["-o", str(dest)])
    p = subprocess.run(args + [verb, *options], env=env, capture_output=True, text=True, timeout=120)
    result = json.loads(p.stdout)
    if result["ok"] != (p.returncode == 0):
        raise RuntimeError(f"CLI status disagrees with its JSON response for {source.name}")
    return result


def convert(cli, source, dest, password):
    result = run(cli, source, password, "convert", dest)
    if result["ok"]:
        return []
    if dest.exists():
        raise ValueError("strict conversion published a destination on failure")
    lossy = run(cli, source, password, "convert", dest, ["--allow-loss"])
    if not lossy["ok"]:
        raise ValueError(lossy["error"]["message"])
    losses = lossy["data"]["losses"]
    if not losses:
        raise ValueError(f"strict conversion failed without a reported loss: {result['error']}")
    return [f"{x['part']} {x['feature']}" for x in losses]


def decrypted_output(path, password):
    raw = path.read_bytes()
    if not raw.startswith(OLE):
        raise ValueError("encrypted input produced a plaintext output")
    decoder = msoffcrypto.OfficeFile(io.BytesIO(raw))
    decoder.load_key(password=password, verify_password=True)
    result = io.BytesIO()
    decoder.decrypt(result, verify_integrity=True)
    return result.getvalue()


def observed(oracle, path, password):
    env = dict(os.environ)
    env.pop("XL_CORPUS_FIXTURE_PASSWORD", None)
    if password:
        env["XL_CORPUS_FIXTURE_PASSWORD"] = password
    process = subprocess.run(["dotnet", str(oracle), str(path)], env=env, capture_output=True,
                             text=True, timeout=120)
    if process.returncode:
        raise ValueError(f"independent reader failed on {path.name}: {process.stderr[:450]}")
    return {sheet["name"]: (sheet["visibility"], {
        (row, col): (kind, value) for row, col, kind, value in sheet["cells"]
    }) for sheet in json.loads(process.stdout)}


def compare(left, right):
    if list(left) != list(right):
        return [f"sheet order differs: {list(left)} / {list(right)}"]
    differences = []
    for name, (visible, cells) in left.items():
        other_visible, others = right[name]
        if visible != other_visible:
            differences.append(f"{name} visibility differs")
        for row, col in sorted(cells.keys() | others.keys()):
            a, b = cells.get((row, col)), others.get((row, col))
            if a != b:
                differences.append(f"{name} R{row + 1}C{col + 1}: {a!r} / {b!r}")
                if len(differences) == 5:
                    return differences
    return differences


def verify_copied_picture(cli, source, target):
    # These producers use a preserved DrawingML anchor. Its r:embed belongs to the
    # source drawing's relationship table even when the new worksheet reuses an rId.
    first = run(cli, source, None, "sheets")["data"]["sheets"][0]["name"]
    result = run(cli, source, None, "copy-sheet", target, [first, "Copy"])
    if not result["ok"]:
        raise ValueError(f"copy-sheet failed: {result['error']}")
    reopened = run(cli, target, None, "sheets")
    if not reopened["ok"] or reopened["data"]["sheets"][-1]["name"] != "Copy":
        raise ValueError("copied sheet did not reopen")
    def images(zipfile, drawing):
        folder, leaf = posixpath.split(drawing)
        rels = ET.fromstring(zipfile.read(f"{folder}/_rels/{leaf}.rels"))
        targets = {r.attrib["Id"]: r.attrib["Target"] for r in rels
                   if r.attrib["Type"].endswith("/image")}
        embed = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
        return [hashlib.sha256(zipfile.read(posixpath.normpath(
                    posixpath.join(folder, targets[n.attrib[embed]])).lstrip("/"))).digest()
                for n in ET.fromstring(zipfile.read(drawing)).iter() if embed in n.attrib]
    with ZipFile(source) as original, ZipFile(target) as copied:
        drawings = [p for p in set(copied.namelist()) - set(original.namelist())
                    if p.startswith("xl/drawings/") and p.endswith(".xml")]
        if len(drawings) != 1:
            raise ValueError("expected one new drawing in copied worksheet")
        expected = images(original, "xl/drawings/drawing1.xml")
        if not expected or images(copied, drawings[0]) != expected:
            raise ValueError("copied drawing has a missing or changed image")


def inspect(cli, oracle, path, case):
    with tempfile.TemporaryDirectory(prefix="xl-public-corpus-") as tmp:
        tmp = Path(tmp)
        if "refusal" in case:
            target = tmp / "refused.xlsx"
            result = run(cli, path, None, "convert", target)
            message = (result.get("error") or {}).get("message", "")
            if result["ok"] or target.exists() or case["refusal"].lower() not in message.lower():
                raise ValueError(f"unexpected response to refusal fixture: {result}")
            return {"refusal": message}
        if path.name in {"OldIssue11573_BlankValues.xlsb", "picture.xlsb"}:
            verify_copied_picture(cli, path, tmp / "copy.xlsb")
        password = TEST_PASSWORD if case.get("encrypted") else None
        # XLSM can retain VBA when encrypted inputs conceal their OPC part names.
        if password:
            macro = True
        else:
            with ZipFile(path) as archive:
                macro = any("/vbaproject" in n.lower() or "/macrosheet" in n.lower()
                            for n in archive.namelist())
        xml = tmp / ("result.xlsm" if macro else "result.xlsx")
        binary = tmp / "back.xlsb"
        forward = convert(cli, path, xml, password)
        reverse = convert(cli, xml, binary, password)
        if not run(cli, binary, password, "sheets")["ok"]:
            raise ValueError("native CLI could not reopen the final workbook")
        if password:
            for target in (xml, binary):
                with ZipFile(io.BytesIO(decrypted_output(target, password))) as archive:
                    if archive.testzip() is not None:
                        raise ValueError("encrypted output has a damaged ZIP entry")
        source = observed(oracle, path, password)
        # Calamine publishes complete expected cells for its short-record regression.
        # ExcelDataReader 3.9.0 reads only the first cell in each row of this original.
        for sheet, rows in case.get("expectedCells", {}).items():
            expected = {(r, c): (kind, val) for r, row in enumerate(rows)
                        for c, (kind, val) in enumerate(row)}
            source[sheet] = (source[sheet][0], expected)
        a = observed(oracle, xml, password)
        b = observed(oracle, binary, password)
        return {"forward": sorted(forward), "reverse": sorted(reverse),
                "sheets": len(source), "cells": sum(len(cells) for _, cells in source.values()),
                "forwardDifferences": compare(source, a), "roundTripDifferences": compare(source, b)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("cli", type=Path)
    parser.add_argument("--cache", type=Path, required=True)
    parser.add_argument("--offline", action="store_true")
    parser.add_argument("--match", default="", help="substring of repo/path")
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()
    cli = args.cli.resolve(strict=True)
    project = HERE / "oracle" / "Oracle.csproj"
    artifacts = args.cache.resolve() / ".oracle"
    subprocess.run(["dotnet", "build", str(project), "--artifacts-path", str(artifacts),
                    "-c", "Release", "--nologo"], check=True)
    oracle = artifacts / "bin" / "Oracle" / "release" / "Oracle.dll"
    manifest = json.loads((HERE / "fixtures.json").read_text())
    limits = json.loads((HERE / "expectations.json").read_text())
    failed = 0
    total = 0
    with args.report.open("w", encoding="utf8") as output:
        for repo, group in manifest.items():
            for path, digest in group["files"].items():
                key = repo + "/" + path
                if args.match not in key:
                    continue
                total += 1
                case = limits.get(key, {})
                try:
                    inp = fixture(args.cache, repo, group["revision"], path, digest, args.offline)
                    result = inspect(cli, oracle, inp, case)
                    failures = [f"{k}: {v}" for k in ("forward", "reverse") for v in result.get(k, [])
                                if v not in case.get(k, [])]
                    failures.extend(result.get("forwardDifferences", []))
                    failures.extend(result.get("roundTripDifferences", []))
                except Exception as err:
                    result, failures = {}, [f"{type(err).__name__}: {err}"]
                if failures:
                    print(f"FAIL {key}: {failures[0]}", flush=True)
                    failed += 1
                print(json.dumps({"fixture": key, **result, "failures": failures}, sort_keys=True),
                      file=output, flush=True)
    if not total:
        parser.error("no fixtures matched")
    print(f"{total} fixtures, {failed} failed. See {args.report}")
    return bool(failed)


if __name__ == "__main__":
    raise SystemExit(main())
