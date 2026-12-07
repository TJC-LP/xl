# Installing scala-cli

Read this page only when `scala-cli --version` fails. A deployment that pre-installs scala-cli
(and pre-caches the xl dependency tree) documents that in `reference/LOCAL.md` next to the
skill; when that file exists, nothing here applies.

Check: `which scala-cli || echo "not installed"`

| Platform | Command |
|----------|---------|
| macOS | Use the verified macOS / Linux installation below (no Coursier prerequisite) |
| Linux | Use the verified macOS / Linux installation below (no Coursier prerequisite) |
| Windows | In Git Bash, use the verified macOS / Linux installation below; in PowerShell, use the verified Windows installation |

Every platform installs the scala-cli v1.9.1 release asset and checks it against a SHA-256
written on this page before anything from it runs. A checksum mismatch is a stop: report it,
and do not install from another source.

No JDK prerequisite: scala-cli provisions a JVM through coursier on first use. The first run of
a script downloads the Scala compiler and the `com.tjclp::xl` dependency tree (30-60 s); later
runs are cached.

## Verified macOS / Linux installation

Also runs in Git Bash on x86_64 Windows, where it installs `scala-cli.exe`.

The version and SHA-256 values are pinned from the official v1.9.1 release asset
metadata (checked December 7, 2026). No JDK or Coursier is needed to install.

```bash
(
set -euo pipefail
BIN=scala-cli
case "$(uname -s)-$(uname -m)" in
  Linux-x86_64|Linux-amd64) ASSET=scala-cli-x86_64-pc-linux.gz; EXPECTED=dd69825dd712e365bfed624e75f2de79479c3980f302fe93f32790d526a8a50d ;;
  Linux-aarch64|Linux-arm64) ASSET=scala-cli-aarch64-pc-linux.gz; EXPECTED=bf78b11d82d1eb31883c8bbe9af4539f7ad1f1503aa65569b25bad51c4f4f8d3 ;;
  Darwin-x86_64) ASSET=scala-cli-x86_64-apple-darwin.gz; EXPECTED=354b1337b97b466aa36b87e9f1d88daba3031688c05c28001923ba06adc96bee ;;
  Darwin-arm64) ASSET=scala-cli-aarch64-apple-darwin.gz; EXPECTED=d3a6c82f42545845f48bc4cb7bf5ea4fd641a84613309666b0d24966878790c2 ;;
  MINGW*-x86_64|MSYS*-x86_64|CYGWIN*-x86_64) ASSET=scala-cli-x86_64-pc-win32.zip; EXPECTED=de26717a20a4103efa8c3ba15591fb3e0beaeef4a4dd84b0e95e594322d860ab; BIN=scala-cli.exe ;;
  *) echo "Unsupported platform" >&2; exit 1 ;;
esac
INSTALL_DIR="${SCALA_CLI_INSTALL_DIR:-$HOME/.local/bin}"
mkdir -p "$INSTALL_DIR"
WORK=$(mktemp -d "$INSTALL_DIR/.scala-cli-download.XXXXXX")
trap 'rm -rf "$WORK"' EXIT
curl -fLsS "https://github.com/VirtusLab/scala-cli/releases/download/v1.9.1/$ASSET" -o "$WORK/$ASSET"
if command -v sha256sum >/dev/null 2>&1; then
  ACTUAL=$(sha256sum "$WORK/$ASSET")
else
  ACTUAL=$(shasum -a 256 "$WORK/$ASSET")
fi
[[ ${ACTUAL%% *} == "$EXPECTED" ]] || { echo "Scala CLI checksum mismatch" >&2; exit 1; }
case "$ASSET" in
  *.zip) unzip -p "$WORK/$ASSET" scala-cli.exe > "$WORK/$BIN" ;;
  *) gzip -dc "$WORK/$ASSET" > "$WORK/$BIN" ;;
esac
chmod +x "$WORK/$BIN"
mv "$WORK/$BIN" "$INSTALL_DIR/$BIN"
echo "Installed verified Scala CLI 1.9.1 to $INSTALL_DIR/$BIN"
)
```

Ensure `~/.local/bin` is on PATH.

## Verified Windows installation

Run in PowerShell (Windows PowerShell 5.1 or PowerShell 7). The release has one Windows asset,
for x86_64; its archive holds one file, `scala-cli.exe`, which is extracted only after the
digest matches. The digest comes from the same v1.9.1 release asset metadata.

```powershell
& {
  $ErrorActionPreference = 'Stop'
  $ProgressPreference = 'SilentlyContinue'
  $expected = 'de26717a20a4103efa8c3ba15591fb3e0beaeef4a4dd84b0e95e594322d860ab'
  $dir = Join-Path $env:LOCALAPPDATA 'Programs\scala-cli'
  $zip = Join-Path $env:TEMP 'scala-cli-x86_64-pc-win32.zip'
  $tls = [Net.ServicePointManager]::SecurityProtocol
  try {
    [Net.ServicePointManager]::SecurityProtocol = $tls -bor [Net.SecurityProtocolType]::Tls12
    Invoke-WebRequest -UseBasicParsing 'https://github.com/VirtusLab/scala-cli/releases/download/v1.9.1/scala-cli-x86_64-pc-win32.zip' -OutFile $zip
  } finally {
    [Net.ServicePointManager]::SecurityProtocol = $tls
  }
  $actual = (Get-FileHash -Algorithm SHA256 $zip).Hash.ToLower()
  if ($actual -ne $expected) { Remove-Item $zip; throw 'Scala CLI checksum mismatch: not installed' }
  New-Item -ItemType Directory -Force $dir | Out-Null
  Expand-Archive -Force $zip $dir
  Remove-Item $zip
  "Installed verified Scala CLI 1.9.1 to $dir\scala-cli.exe"
}
```

Paste the block whole, from `& {` to the closing `}`: the braces make it one command, so a
failed download or a checksum mismatch stops every later line, and the two preference
variables change only inside it. `$ProgressPreference` turns off the progress bar, which slows
a download of this size in Windows PowerShell 5.1. If the prompt shows `>>` after the paste, press Enter once more. The
TLS line is for Windows PowerShell 5.1, which can default to a protocol GitHub refuses; the
session's setting is restored after the download.

Add the directory that holds `scala-cli.exe`, `%LOCALAPPDATA%\Programs\scala-cli`, to PATH. A
session opened before the change does not see it.

Update the version and all five digests together; the Windows digest is in both blocks.

## Offline or egress-restricted hosts

Warm the cache once while the network is available, then run offline:

```bash
printf '//> using scala 3.9.0\n//> using dep com.tjclp::xl:0.28.1\nimport com.tjclp.xl.scripting.{*, given}\nval _ = Sheet("warm").put(ref"A1", 1)\n' > /tmp/warm.sc
scala-cli compile --server=false /tmp/warm.sc          # downloads everything the pins need
scala-cli --power run --server=false --offline script.sc   # no network from here on
```

The pins in the warm script must equal the pins in every script you run; any other pair misses
the cache. `--server=false` skips the Bloop build server, which is the right choice for one-shot
scripts on an ephemeral host.

## Which Scala version

The published xl artifacts are compiled with the Scala version the skeleton in
[SKILL.md](../SKILL.md) pins. An older compiler cannot read newer TASTy, so keep
`//> using scala` at that version or later.
