#!/usr/bin/env python3
"""Check installer pins during development and the complete version set before a release."""
import argparse
import json
import re
import sys
from pathlib import Path


def violations(root, release=None):
    plugin = json.loads((root / "plugin/.claude-plugin/plugin.json").read_text())["version"]
    skill = (root / "plugin/skills/xl-cli/SKILL.md").read_text()
    install = (root / "plugin/skills/xl-cli/reference/INSTALL.md").read_text()
    version = r"([0-9]+\.[0-9]+\.[0-9]+(?:-[0-9A-Za-z.]+)?)"
    versions = re.findall(r"^VERSION=" + version + "$", install, re.MULTILINE)
    floors = re.findall(r"Requires xl >= " + version, skill)
    errors = []
    if versions != [plugin]:
        errors.append("INSTALL.md VERSION must equal plugin.json; update it during release preparation")
    if "<!-- unreleased-contract -->" not in skill and floors != [plugin]:
        errors.append("Released skill Requires floor must match the documented installer version")
    if release is None:
        return errors

    # CI allows a skill to target an upcoming contract. An actual release cannot.
    if "<!-- unreleased-contract -->" in skill:
        errors.append("Remove the unreleased-contract marker before releasing the CLI skill")
    if plugin != release:
        errors.append(f"plugin.json version {plugin} differs from the release version {release}")

    pins = {
        "build.mill": r'getOrElse\("PUBLISH_VERSION",\s*"([^"]+)"\)',
        "xl-core/src/com/tjclp/xl/workbooks/WorkbookMetadata.scala":
            r'appVersion:\s*Option\[String\]\s*=\s*Some\("([^"]+)"\)',
        "examples/project.scala": r'com\.tjclp::xl:([0-9A-Za-z.+-]+)',
    }
    for name, pattern in pins.items():
        if re.findall(pattern, (root / name).read_text()) != [release]:
            errors.append(f"{name} must pin the release version {release}")

    scripts = root / "plugin/skills/xl-scripting"
    versions = {
        pin
        for doc in scripts.rglob("*.md")
        for pin in re.findall(r"com\.tjclp::xl:([0-9A-Za-z.+-]+)", doc.read_text())
    }
    if versions != {release}:
        errors.append(f"xl-scripting must pin only com.tjclp::xl:{release}, found {sorted(versions)}")
    return errors


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--release", metavar="X.Y.Z", help="also check the intended tag version")
    errors = violations(Path(__file__).resolve().parents[1], parser.parse_args().release)
    for error in errors: print(error, file=sys.stderr)
    sys.exit(bool(errors))
