# Releasing XL to Maven Central

An annotated tag on the squash-merged release commit triggers the [Release workflow](../.github/workflows/release.yml).
It publishes six Scala artifacts to Maven Central and attaches the CLI and skills to a GitHub release.

## Prerequisites

Before your first release, set up these accounts and keys.

1. Sonatype Central account with verified `com.tjclp` namespace
2. GPG key uploaded to keyservers
3. GitHub Secrets configured (see below)

## Required GitHub Secrets

Configure the following in `Settings > Secrets and variables > Actions`.

| Secret | Description |
|--------|-------------|
| `SONATYPE_USERNAME` | Sonatype Central username or user token |
| `SONATYPE_PASSWORD` | Sonatype Central password or user token |
| `PGP_SECRET` | Base64-encoded GPG private key |
| `PGP_PASSPHRASE` | GPG key passphrase |

The publish step passes these secrets to Mill as `MILL_*` environment variables.

## Published Modules

| Module | Artifact ID | Description |
|--------|-------------|-------------|
| xl | `xl_3` | Aggregate artifact for the full XL library |
| xl-core | `xl-core_3` | Core domain model, macros, DSL |
| xl-ooxml | `xl-ooxml_3` | OOXML readers and writers |
| xl-cats-effect | `xl-cats-effect_3` | IO interpreters, streaming |
| xl-evaluator | `xl-evaluator_3` | Formula parser and evaluator |
| xl-office-crypto | `xl-office-crypto_3` | Password-protected Office packages |

The aggregate `xl` dependency includes `xl-office-crypto`, which uses Apache POI for Office
encryption and OLE containers. Applications that need only row I/O can depend on
`xl-cats-effect` and its transitive dependencies. GitHub Releases distributes the CLI binaries
and JAR archive. Benchmark and test modules remain internal.

## Release Steps

### 1. Prepare the release branch

Follow the [release checklist](../.claude/commands/release-prep.md) for the exact pins, API
documentation, changelog and branch workflow. Replace `X.Y.Z` with the version being prepared.
While XL is pre-1.0, choose a minor increment for new features or breaking changes, and a
patch increment for compatible fixes. Spell out migration steps for each breaking change.

```bash
git switch main
git pull --ff-only origin main
VERSION=X.Y.Z
git switch -c "release-$VERSION"
```

Update all version pins, move the unreleased notes under a dated version heading and run the
checks below on the release branch.

```bash
python3 -B scripts/check-install-version.py --release "$VERSION"
./mill __.compile
./mill __.test
./mill mill.scalalib.scalafmt.ScalafmtModule/checkFormatAll __.sources
./scripts/test-examples.sh
./scripts/verify-skill-snippets.sh --local
PUBLISH_VERSION="$VERSION" ./mill show __.pom
PUBLISH_VERSION="$VERSION" ./mill xl-cli.assembly
scripts/smoke-cli-contract.sh "$VERSION" java -jar out/xl-cli/assembly.dest/out.jar
```

Check that all six POMs and their internal dependencies use the target version. Commit the
release preparation, open a PR against `main`, wait for the checks to pass and squash-merge it.

### 2. Tag the merge commit

Fetch the merged commit and confirm its SHA against the release PR. Set `MERGE_SHA` to that
exact SHA before running these commands. The annotation supplies the GitHub release notes.

```bash
(
  set -eu
  git fetch origin main --tags
  git merge-base --is-ancestor "${MERGE_SHA:?set MERGE_SHA to the release PR merge commit}" origin/main
  git switch main
  git merge --ff-only origin/main
  test "$(git rev-parse HEAD)" = "$MERGE_SHA"
  python3 -B scripts/check-install-version.py --release "$VERSION"

  notes=$(awk -v title="## [$VERSION] " '
    index($0, title) == 1 {copy=1; next}
    /^## / {copy=0}
    copy {print}
  ' CHANGELOG.md)
  test -n "$notes"
  git tag --cleanup=verbatim -a "v$VERSION" "$MERGE_SHA" -m "xl $VERSION" -m "$notes"
  git cat-file -t "v$VERSION"   # expected output is tag
  git show --no-patch "v$VERSION"
)
```

Review the annotation before pushing. **Pushing this tag starts publication.** Maven Central
versions are immutable.

```bash
git push origin "refs/tags/v$VERSION"
```

### 3. Verify publication

Monitor [GitHub Actions](https://github.com/TJC-LP/xl/actions/workflows/release.yml).
The five native builds check XLSB and CLI behavior. The release job validates pins,
runs tests, builds and smoke-tests the CLI JAR, and assembles the archives and checksums
before publishing to Maven Central and creating the GitHub release.

1. Verify all six POMs and JARs under [com/tjclp on Maven Central](https://repo1.maven.org/maven2/com/tjclp/).
2. Check the release's five binaries, JAR archive, two skills and `SHA256SUMS` with
   `gh release view "v$VERSION" --json isDraft,assets`.
3. If a later step fails, inspect publication status before retrying. An already published
   Maven version cannot be redeployed.

### Recover from a failed native build

If a runner or workflow fails **before publication**, first check the run log. The Maven
publication step must have been skipped. For transient errors, rerun the failed jobs.
If automation needs a fix, merge it on `main` through a reviewed PR. Keep the original tag.
Use the annotated tag object ID recorded at the original push, which also identifies the
original commit and notes.

```bash
gh workflow run release.yml --ref main -f tag="v$VERSION" -f tag_object="$ORIGINAL_TAG_OBJECT"
```

This starts a real release. The workflow verifies the original annotated tag on main and
requires that only workflows and this guide differ. It checks for an existing GitHub release
and published Maven POMs. All five native jobs and the publication job check out the original
tagged commit. The workflow verifies the remote tag again before publishing.

## One-Time Setup

### Sonatype Central Account

1. Register at https://central.sonatype.com/
2. Verify namespace ownership (`com.tjclp`)
3. Generate user token for CI

### GPG Key Setup

```bash
# Generate key (RSA 4096-bit)
gpg --full-generate-key

# Get key ID
gpg --list-secret-keys --keyid-format LONG
# Look for: sec rsa4096/ABCD1234EFGH5678

# Upload to keyservers
gpg --keyserver keyserver.ubuntu.com --send-keys ABCD1234EFGH5678
gpg --keyserver keys.openpgp.org --send-keys ABCD1234EFGH5678

# Export for GitHub Secret (base64 encoded)
gpg --export-secret-key -a ABCD1234EFGH5678 | base64 | pbcopy
```

## Usage in Downstream Projects

### Mill

```scala
// Replace X.Y.Z with the latest version
def ivyDeps = Seq(
  mvn"com.tjclp::xl-core:X.Y.Z",
  mvn"com.tjclp::xl-cats-effect:X.Y.Z"
)
```

### SBT

```scala
// Replace X.Y.Z with the latest version
libraryDependencies ++= Seq(
  "com.tjclp" %% "xl-core" % "X.Y.Z",
  "com.tjclp" %% "xl-cats-effect" % "X.Y.Z"
)
```

### Maven

```xml
<!-- Replace X.Y.Z with the latest version -->
<dependency>
  <groupId>com.tjclp</groupId>
  <artifactId>xl-core_3</artifactId>
  <version>X.Y.Z</version>
</dependency>
```

## Troubleshooting

### Release workflow fails with GPG error

- Verify `PGP_SECRET` is correctly base64-encoded
- Verify `PGP_PASSPHRASE` matches the key passphrase
- Ensure key is uploaded to keyservers

### Artifacts not appearing on Maven Central

- Check Sonatype Central portal for deployment status
- Releases can take 10-30 minutes to sync
- Verify namespace is verified and active

### Version already exists

- Cannot overwrite released versions
- Bump version and create new tag

## Local Testing

```bash
# Build artifacts locally
./mill __.publishLocal

# Verify in local Ivy cache
ls ~/.ivy2/local/com/tjclp/

# Check the version in the generated POM
cat ~/.ivy2/local/com/tjclp/xl-core_3/*/poms/xl-core_3.pom
```
