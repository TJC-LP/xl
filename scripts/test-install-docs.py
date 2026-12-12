#!/usr/bin/env python3
"""Execute documented installers only against synthetic downloads and tool stubs."""
import importlib.util
import io
import json
import gzip
import hashlib
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
ROOT = Path(__file__).resolve().parents[1]
SCALA_CLI_ASSETS = {('Linux','x86_64'):'scala-cli-x86_64-pc-linux.gz', ('Linux','aarch64'):'scala-cli-aarch64-pc-linux.gz',
                    ('Darwin','x86_64'):'scala-cli-x86_64-apple-darwin.gz', ('Darwin','arm64'):'scala-cli-aarch64-apple-darwin.gz',
                    ('MINGW64_NT-10.0-19045','x86_64'):'scala-cli-x86_64-pc-win32.zip'}
# Runs the documented PowerShell block against a synthetic archive. The function
# shadows the cmdlet, so nothing is downloaded; it records the URL, whether
# TLS 1.2 (3072) was enabled and the progress preference when the download was
# asked for.
POWERSHELL_HARNESS = '''\
$before = [Net.ServicePointManager]::SecurityProtocol
function Invoke-WebRequest {
  param([switch]$UseBasicParsing, [Parameter(Position = 0)][string]$Uri, [string]$OutFile)
  $tls12 = ([int][Net.ServicePointManager]::SecurityProtocol -band 3072) -eq 3072
  Add-Content -Path (Join-Path $env:FIXTURE 'urls') -Value "$Uri tls12=$tls12 progress=$ProgressPreference"
  if ($env:FAIL_DOWNLOAD) { throw 'synthetic download failure' }
  Copy-Item (Join-Path $env:FIXTURE 'payload.zip') $OutFile
}
try {
BLOCK
} catch { "blocked: $_" }
"after: eap=$ErrorActionPreference progress=$ProgressPreference tls-restored=$([Net.ServicePointManager]::SecurityProtocol -eq $before)"
'''

def zipped(name, content):
    archive=io.BytesIO()
    with zipfile.ZipFile(archive,'w') as z:z.writestr(name,content)
    return archive.getvalue()


def next_release(version):
    major, minor, patch = map(int, version.split('.'))
    return f"{major}.{minor + 1}.0"


def set_installer_version(text, version):
    return re.sub(r'^VERSION=[0-9]+\.[0-9]+\.[0-9]+$',
                  lambda _: 'VERSION=' + version, text, flags=re.MULTILINE)


class InstallDocsTest(unittest.TestCase):
    def check(self, skill, system, arch, bad=False, future=False, manifest="valid"):
        doc=(ROOT/f'plugin/skills/{skill}/reference/INSTALL.md').read_text()
        # The first executable block is the documented native installation.
        script=doc.split('```bash\n',1)[1].split('```',1)[0]
        self.assertTrue(script.startswith('(\n'));self.assertTrue(script.rstrip().endswith(')'))
        with tempfile.TemporaryDirectory() as td:
            t=Path(td);tools=t/'tools';tools.mkdir();target=t/'target';target.mkdir()
            name='xl' if skill=='xl-cli' else 'scala-cli.exe' if system.startswith('MINGW') else 'scala-cli'
            (target/name).write_text('old')
            content=b'synthetic binary'
            payload=content if name=='xl' else zipped(name,content) if name.endswith('.exe') else gzip.compress(content)
            (t/'payload').write_bytes(payload)
            version = None
            if name == 'xl':
                version = re.search(r'^VERSION=([0-9]+\.[0-9]+\.[0-9]+)$', script, re.MULTILINE).group(1)
                if future:
                    version = next_release(version)
                    script = set_installer_version(script, version)
            digest=hashlib.sha256(payload).hexdigest()
            platforms = {('MINGW64_NT-10.0-19045','x86_64'):'windows-amd64.exe', ('Linux','x86_64'):'linux-amd64', ('Linux','aarch64'):'linux-arm64',
                         ('Darwin','x86_64'):'darwin-amd64', ('Darwin','arm64'):'darwin-arm64',
                         ('MINGW64_NT','x86_64'):'windows-amd64.exe'}
            asset=f'xl-{version}-{platforms[(system,arch)]}'
            entry=('0'*64 if bad else digest)+'  '+asset+'\n'
            (t/'manifest').write_text(entry if manifest=='valid' else entry*2 if manifest=='duplicate' else '')
            # Substitute expected digests only for the synthetic fixtures.
            script=re.sub(r'EXPECTED=[0-9a-f]{64}', 'EXPECTED='+('0'*64 if bad else digest),script)
            for command,body in {'uname':f'case "$1" in -s) echo {system};; -m) echo {arch};; esac',
                                 'curl':'echo "$2" >> "$FIXTURE/urls"; case "$2" in */SHA256SUMS) cp "$FIXTURE/manifest" "$4";; *) cp "$FIXTURE/payload" "$4";; esac'}.items():
                p=tools/command;p.write_text('#!/bin/sh\n'+body+'\n');p.chmod(0o755)
            env={'PATH':str(tools)+':/usr/bin:/bin','HOME':str(t),'FIXTURE':str(t),
                 'XL_INSTALL_DIR':str(target),'SCALA_CLI_INSTALL_DIR':str(target)}
            bad = bad or (name == 'xl' and version != '0.25.0' and manifest != 'valid')
            # A failed install must not exit the caller or replace its EXIT trap.
            shell='trap "echo caller-trap" EXIT\n'+script+'\nresult=$?\nfalse\necho caller-survives:$result\n'
            p=subprocess.run(['/bin/bash','-c',shell],env=env,capture_output=True,text=True,timeout=10)
            self.assertEqual(0,p.returncode,p.stderr)
            self.assertIn('caller-survives:'+('1' if bad else '0'),p.stdout)
            self.assertIn('caller-trap',p.stdout)
            self.assertEqual(b'old' if bad else content,(target/name).read_bytes())
            self.assertEqual([name],[x.name for x in target.iterdir()])
            if skill == 'xl-scripting':
                # Each platform asks for its own release asset and nothing else.
                urls=(t/'urls').read_text().split()
                self.assertEqual(1,len(urls));self.assertTrue(urls[0].endswith('/'+SCALA_CLI_ASSETS[(system,arch)]),urls)

    def test_cli_platforms_and_mismatch(self):
        for system,arch in [('Linux','x86_64'),('Linux','aarch64'),('Darwin','x86_64'),('Darwin','arm64'),('MINGW64_NT','x86_64')]:
            for bad in [False,True]:
                with self.subTest(system=system,arch=arch,bad=bad):self.check('xl-cli',system,arch,bad)

    def test_scala_cli_platforms_without_coursier(self):
        for system,arch in SCALA_CLI_ASSETS:
            for bad in [False,True]:
                with self.subTest(system=system,arch=arch,bad=bad):self.check('xl-scripting',system,arch,bad)

    def test_scala_cli_page_names_no_package_manager_install(self):
        doc=(ROOT/'plugin/skills/xl-scripting/reference/INSTALL.md').read_text()
        # A tap, winget, Chocolatey or Scoop install runs whatever that source serves,
        # with no digest on the page.
        self.assertEqual([],re.findall(r'\b(?:brew|winget|choco|scoop)\s+(?:install|tap|add)\b',doc))

    def powershell_block(self):
        doc=(ROOT/'plugin/skills/xl-scripting/reference/INSTALL.md').read_text()
        return doc.split('```powershell\n',1)[1].split('```',1)[0]

    def test_windows_scala_cli_block_is_one_command(self):
        lines=self.powershell_block().rstrip().splitlines()
        # A console that runs pasted lines one at a time runs nothing until the
        # closing brace, so no line can run after an earlier one failed.
        self.assertEqual('& {',lines[0]);self.assertEqual('}',lines[-1])
        self.assertTrue(all(line.startswith('  ') for line in lines[1:-1]))
        steps=["$ErrorActionPreference = 'Stop'","$ProgressPreference = 'SilentlyContinue'",'Tls12','Invoke-WebRequest','Get-FileHash','throw','Expand-Archive','Installed verified']
        order=[next(i for i,line in enumerate(lines) if step in line) for step in steps]
        self.assertEqual(sorted(order),order)

    def test_windows_digest_is_the_same_in_both_blocks(self):
        doc=(ROOT/'plugin/skills/xl-scripting/reference/INSTALL.md').read_text()
        bash=re.findall(r'ASSET=scala-cli-x86_64-pc-win32\.zip; EXPECTED=([0-9a-f]{64})',doc)
        powershell=re.findall(r"\$expected = '([0-9a-f]{64})'",doc)
        self.assertEqual(1,len(bash));self.assertEqual(bash,powershell)

    def run_windows_block(self, bad=False, fail_download=False):
        pwsh=shutil.which('pwsh')
        if pwsh is None:
            # GitHub's Ubuntu runners ship PowerShell; a laptop may not.
            if os.environ.get('CI'): self.fail('pwsh is required in CI')
            self.skipTest('pwsh is not installed')
        with tempfile.TemporaryDirectory() as td:
            t=Path(td);local=t/'local';temp=t/'temp';local.mkdir();temp.mkdir()
            payload=zipped('scala-cli.exe',b'synthetic binary')
            (t/'payload.zip').write_bytes(payload)
            digest='0'*64 if bad else hashlib.sha256(payload).hexdigest()
            block,count=re.subn(r"\$expected = '[0-9a-f]{64}'",lambda _: "$expected = '"+digest+"'",self.powershell_block())
            self.assertEqual(1,count)
            (t/'run.ps1').write_text(POWERSHELL_HARNESS.replace('BLOCK',block))
            env={'PATH':os.environ['PATH'],'HOME':str(t),'FIXTURE':str(t),'LOCALAPPDATA':str(local),'TEMP':str(temp),
                 'POWERSHELL_TELEMETRY_OPTOUT':'1'}
            if fail_download: env['FAIL_DOWNLOAD']='1'
            p=subprocess.run([pwsh,'-NoProfile','-NonInteractive','-File',str(t/'run.ps1')],env=env,capture_output=True,text=True,timeout=120)
            installed=[x.read_bytes() for x in local.rglob('scala-cli.exe')]
            return p,installed,list(temp.iterdir()),(t/'urls').read_text().split('\n')

    def test_windows_scala_cli_installs_only_matching_bytes(self):
        url='https://github.com/VirtusLab/scala-cli/releases/download/v1.9.1/scala-cli-x86_64-pc-win32.zip tls12=True progress=SilentlyContinue'
        for bad,fail_download in [(False,False),(True,False),(False,True)]:
            with self.subTest(bad=bad,fail_download=fail_download):
                p,installed,left,urls=self.run_windows_block(bad,fail_download)
                self.assertEqual(0,p.returncode,p.stdout+p.stderr)
                self.assertEqual([url,''],urls)
                # The session keeps its own preferences and TLS setting either way.
                self.assertIn('after: eap=Continue progress=Continue tls-restored=True',p.stdout)
                self.assertEqual([],left)
                if bad or fail_download:
                    self.assertIn('blocked: '+('synthetic download failure' if fail_download else 'Scala CLI checksum mismatch'),p.stdout)
                    self.assertNotIn('Installed verified',p.stdout);self.assertEqual([],installed)
                else:
                    self.assertNotIn('blocked:',p.stdout)
                    self.assertIn('Installed verified Scala CLI',p.stdout);self.assertEqual([b'synthetic binary'],installed)

    def test_next_release_requires_unique_manifest_and_matching_bytes(self):
        for bad,manifest in [(False,'valid'),(True,'valid'),(False,'missing'),(False,'duplicate')]:
            with self.subTest(bad=bad,manifest=manifest):
                self.check('xl-cli','Linux','x86_64',bad=bad,future=True,manifest=manifest)

    def test_installer_version_cannot_lag_a_release(self):
        spec=importlib.util.spec_from_file_location('install_version',ROOT/'scripts/check-install-version.py')
        checker=importlib.util.module_from_spec(spec);spec.loader.exec_module(checker)
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            for name in ('plugin/.claude-plugin/plugin.json','plugin/skills/xl-cli/SKILL.md',
                         'plugin/skills/xl-cli/reference/INSTALL.md'):
                dest=root/name;dest.parent.mkdir(parents=True,exist_ok=True);dest.write_bytes((ROOT/name).read_bytes())
            self.assertEqual([],checker.violations(root))
            plugin=root/'plugin/.claude-plugin/plugin.json';data=json.loads(plugin.read_text());version=next_release(data['version']);data['version']=version;plugin.write_text(json.dumps(data))
            skill=root/'plugin/skills/xl-cli/SKILL.md';skill.write_text(re.sub(r'Requires xl >= [0-9]+\.[0-9]+\.[0-9]+', lambda _: 'Requires xl >= '+version, skill.read_text()))
            self.assertTrue(checker.violations(root))
            install=root/'plugin/skills/xl-cli/reference/INSTALL.md';install.write_text(set_installer_version(install.read_text(),version))
            self.assertEqual([],checker.violations(root))

    def test_release_preflight_rejects_stale_missing_and_mixed_pins(self):
        spec = importlib.util.spec_from_file_location("install_version", ROOT / "scripts/check-install-version.py")
        checker = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(checker)
        pins = {
            "build.mill": 'sys.env.getOrElse("PUBLISH_VERSION", "1.2.3")',
            "plugin/.claude-plugin/plugin.json": '{"version": "1.2.3"}',
            "plugin/skills/xl-cli/SKILL.md": "**Requires xl >= 1.2.3.**",
            "plugin/skills/xl-cli/reference/INSTALL.md": "VERSION=1.2.3",
            "plugin/skills/xl-scripting/SKILL.md": "//> using dep com.tjclp::xl:1.2.3",
            "examples/project.scala": "//> using dep com.tjclp::xl:1.2.3",
            "xl-core/src/com/tjclp/xl/workbooks/WorkbookMetadata.scala":
                'appVersion: Option[String] = Some("1.2.3"),',
        }
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            for name, text in pins.items():
                file = root / name
                file.parent.mkdir(parents=True, exist_ok=True)
                file.write_text(text)
            self.assertEqual([], checker.violations(root, "1.2.3"))
            self.assertTrue(checker.violations(root, "1.2.4"))
            for name, text in pins.items():
                with self.subTest(pin=name):
                    (root / name).write_text(text.replace("1.2.3", "1.0.0"))
                    self.assertTrue(checker.violations(root, "1.2.3"))
                    (root / name).write_text(text)
            skill = root / "plugin/skills/xl-cli/SKILL.md"
            skill.write_text(skill.read_text() + "\n<!-- unreleased-contract -->")
            self.assertEqual([], checker.violations(root))
            self.assertTrue(checker.violations(root, "1.2.3"))
            skill.write_text(pins["plugin/skills/xl-cli/SKILL.md"])
            scripting = root / "plugin/skills/xl-scripting/SKILL.md"
            scripting.write_text("")
            self.assertTrue(checker.violations(root, "1.2.3"))
            scripting.write_text(pins["plugin/skills/xl-scripting/SKILL.md"])
            (scripting.parent / "other.md").write_text("com.tjclp::xl:1.2.30")
            self.assertTrue(checker.violations(root, "1.2.3"))

    def test_release_checks_and_packages_assets_before_maven(self):
        workflow = (ROOT / ".github/workflows/release.yml").read_text()
        publish = workflow.index("run: ./mill -i mill.javalib.SonatypeCentralPublishModule/")
        for command in ('scripts/check-install-version.py --release "$VERSION"',
                        'scripts/smoke-cli-contract.sh "$PUBLISH_VERSION" java -jar',
                        'sha256sum xl-* > SHA256SUMS'):
            self.assertLess(workflow.index(command), publish)

    def test_entire_fixture_matrix_survives_release_bumps(self):
        version=json.loads((ROOT/'plugin/.claude-plugin/plugin.json').read_text())['version']
        # Exercise two releases, rather than only the first transition away from
        # the legacy inline-digest release. Run named tests to avoid recursion.
        tests=['test_cli_platforms_and_mismatch', 'test_scala_cli_platforms_without_coursier',
               'test_next_release_requires_unique_manifest_and_matching_bytes',
               'test_installer_version_cannot_lag_a_release']
        for _ in range(2):
            version=next_release(version)
            with self.subTest(version=version), tempfile.TemporaryDirectory() as td:
                root=Path(td)
                for name in ('scripts/test-install-docs.py','scripts/check-install-version.py',
                             'plugin/.claude-plugin/plugin.json','plugin/skills/xl-cli/SKILL.md',
                             'plugin/skills/xl-cli/reference/INSTALL.md',
                             'plugin/skills/xl-scripting/reference/INSTALL.md'):
                    dest=root/name;dest.parent.mkdir(parents=True,exist_ok=True);dest.write_bytes((ROOT/name).read_bytes())
                plugin=root/'plugin/.claude-plugin/plugin.json';data=json.loads(plugin.read_text());data['version']=version;plugin.write_text(json.dumps(data))
                skill=root/'plugin/skills/xl-cli/SKILL.md';skill.write_text(re.sub(r'Requires xl >= [0-9]+\.[0-9]+\.[0-9]+',lambda _: 'Requires xl >= '+version,skill.read_text()))
                install=root/'plugin/skills/xl-cli/reference/INSTALL.md';install.write_text(set_installer_version(install.read_text(),version))
                result=subprocess.run([sys.executable,'-B',str(root/'scripts/test-install-docs.py'),
                                       *['InstallDocsTest.'+test for test in tests]],
                                      capture_output=True,text=True,timeout=60)
                self.assertEqual(0,result.returncode,result.stdout+result.stderr)

if __name__=='__main__':unittest.main()
