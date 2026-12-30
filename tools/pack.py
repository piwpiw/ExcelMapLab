"""개발자 배포용. 깨끗한 Git 작업 폴더에서 Build.cmd, Test.cmd 실행 후 사용한다."""
import csv
import hashlib
import os
from pathlib import Path
import subprocess
import tempfile
from zipfile import ZipFile, ZIP_DEFLATED, ZipInfo

root = Path(__file__).resolve().parents[1]
os.chdir(root)
out = root / 'artifacts' / 'release'
out.mkdir(parents=True, exist_ok=True)
console = Path('src/MapLab.Console/bin/Release')
host = Path('examples/ExistingHost/bin/Release')


def digest(data):
    return hashlib.sha256(data).hexdigest()


def archive(name, entries):
    target = out / ('ExcelMapLab-' + name + '.zip')
    with ZipFile(target, 'w') as z:
        for dest, src in sorted(entries.items()):
            z.writestr(ZipInfo(dest), src.read_bytes(), compress_type=ZIP_DEFLATED)
    return digest(target.read_bytes()) + '  ' + target.name


def smoke(mode, package):
    # 임시 폴더에는 해당 방식의 실행 파일, 설정, 최소 DLL만 둔다.
    with tempfile.TemporaryDirectory(prefix='MapLab test ') as folder:
        with ZipFile(package) as z:
            z.extractall(folder)
        base = Path(folder)
        target = base / 'map.xlsx'
        subprocess.run([base / 'ExistingHost.exe', str(mode), base, target],
                       cwd=base, check=True, timeout=90)
        with ZipFile(target) as z:
            if z.testzip() or 'xl/workbook.xml' not in z.namelist():
                raise ValueError('xlsx validation')
        print('PASS', mode, len(list(base.glob('*.dll'))), 'DLLs')


if subprocess.check_output(['git', 'status', '--porcelain']).strip():
    raise SystemExit('Commit reviewed changes before packaging.')
files = [Path(s.decode('utf-8')) for s in subprocess.check_output(
    ['git', 'ls-files', '-z']).split(b'\0') if s]
with open('tools/libraries.csv', encoding='utf-8-sig') as f:
    libs = {Path(row['Entry']).name: row['DLLSHA256'] for row in csv.DictReader(f)}
if len(libs) != 12:
    raise ValueError('library count')
for directory in (Path('lib'), console, host):
    for lib, expected in libs.items():
        if digest((directory / lib).read_bytes()).upper() != expected:
            raise ValueError(directory / lib)
if (console / 'MapLab.Core.dll').read_bytes() != (host / 'MapLab.Core.dll').read_bytes():
    raise ValueError('Rebuild both projects.')
common = {p.as_posix(): p for p in files if p.parts[0] in ('Notices', 'LICENSE')}
kit = {'Source/' + p.as_posix(): p for p in files}
kit['README.md'] = Path('docs/KIT.md')
kit.update({'Run/' + k: p for k, p in common.items()})
for filename in ['Run.cmd', 'MapLab.exe', 'MapLab.exe.config', 'MapLab.Core.dll', *libs]:
    kit['Run/' + filename] = console / filename
source = {p.as_posix(): p for p in files if p.parts[0] not in ('lib', 'samples')}
if any(p.suffix.lower() in {'.exe','.dll','.xlsx','.zip','.nupkg','.pdb'} for p in source.values()):
    raise ValueError('unexpected binary in source-only distribution')
checks = [archive('SourceOnly', source)]
guide = Path('docs/OFFLINE.txt')
(out / 'OFFLINE.txt').write_bytes(guide.read_bytes())
checks.append(digest(guide.read_bytes()) + '  OFFLINE.txt')
for mode, label in [(1, 'COM'), (2, 'ClosedXML'), (3, 'OpenXML')]:
    selected = [n for n in libs if mode == 2 or (mode == 3 and n.startswith('DocumentFormat.'))]
    parts = dict(common)
    parts['INTEGRATION.md'] = Path('docs/INTEGRATION.md')
    parts['Dependencies.csv'] = Path('docs/Dependencies.csv')
    parts['ExistingHost.cs'] = Path('examples/ExistingHost/ExistingHost.cs')
    config = ['ExistingHost.exe.config'] if mode == 2 else []
    for filename in ['ExistingHost.exe', 'MapLab.Core.dll', *config, *selected]:
        parts[filename] = host / filename
    name = str(mode) + '-' + label
    checks.append(archive(name, parts))
    if mode != 1:  # COM은 설치 및 활성화가 확인된 대화형 PC에서만 별도로 시험한다.
        smoke(mode, out / ('ExcelMapLab-' + name + '.zip'))
    kit.update({'Integration/' + name + '/' + k: p for k, p in parts.items()})
checks.append(archive('Full', kit))
(out / 'SHA256SUMS.txt').write_text('\n'.join(checks) + '\n', encoding='ascii')
print('\n'.join(checks))
