"""Build a single C# source from the verified Open XML implementation. No network."""
import csv
import hashlib
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import sys

root = Path(__file__).resolve().parents[1]
demo = root / 'examples/InlineOpenXml'
core = root / 'src/MapLab.Core'
out = root / 'artifacts/inline'
out.mkdir(parents=True, exist_ok=True)
libs = {}
with (root / 'tools/libraries.csv').open(encoding='utf-8-sig') as f:
    for row in csv.DictReader(f):
        name = Path(row['Entry']).name
        if name in ('DocumentFormat.OpenXml.dll', 'DocumentFormat.OpenXml.Framework.dll'):
            libs[name] = row['DLLSHA256']
if len(libs) != 2:
    raise ValueError('Open XML library list')

# 공통 해시 검사와 3번 전용 모듈을 한 파일로 묶는다. 운영 PC에는 생성기가 필요 없다.
source = """// ExcelMapLab | MIT | Copyright (c) 2026 ExcelMapLab contributors
// 기존 .NET Framework 4.8 프로젝트에 이 파일 하나를 추가한다. MapLab.Core.dll은 사용하지 않는다.
// 원본은 src/Inline3에 있다. tools/pack_inline.py로 생성한다.
"""
common = (core / 'CheckedFile.cs').read_text('utf-8-sig')
imports, body = common.split('namespace MapLab\n{\n')
source += 'namespace ExcelMapInline\n{\n' + '\n'.join('    ' + line for line in imports.strip().splitlines())
source += '\n' + body[:body.index('        // 생성과 재검증')].replace('class CheckedFile', 'class Dependencies')
source += """        internal static void Check(Action<string> log)
        {
            RequireRuntime(log);
"""
for name, sha in libs.items():
    source += '            Load("' + name + '", "' + sha + '", log);\n'
source += '        }\n    }\n}\n'
for module in ['Book','Cells','Formatting','Styles','Layout','SheetOptions','Extras','Output']:
    part = root / 'src/Inline3' / (module + '.cs')
    source += '\n' + part.read_text('utf-8-sig').rstrip() + '\n'
data = source.replace('\n','\r\n').encode('utf-8-sig')
target = demo / 'After/ExcelMapWriter.cs'
if '--check' in sys.argv:
    if data != target.read_bytes():
        raise ValueError('ExcelMapWriter.cs is stale')
else:
    target.write_bytes(data)
if '--zip' in sys.argv:
    files = ['README.md', 'GUIDE.md', 'VERIFICATION.md', 'Inline.sln', 'Test.cmd', 'Test-All.ps1', 'Before/MassExcel.cs',
             'After/MassExcel.cs', 'After/ExcelMapWriter.cs', 'After/MassExcel.csproj',
             'Caller/DrawMap.cs', 'Caller/MapHost.csproj']
    archive = out / 'ExcelMapLab-Inline3.zip'
    with ZipFile(archive, 'w', compression=ZIP_DEFLATED) as z:
        for file in files:
            z.write(demo / file, file)
        for test in ['InlineSuite.cs','InlineOptions.cs','InlineFormat.cs','InlineExtras.cs','InlineCheck.py','InlineExcel.cs']:
            z.write(root / 'tests' / test, 'Tests/' + test)
        for file in ['LICENSE','Notices/OpenXML-LICENSE.txt','Notices/OpenXML-NOTICE.txt']:
            z.write(root / file, file)
        for name, sha in libs.items():
            b = (root / 'lib' / name).read_bytes()
            if hashlib.sha256(b).hexdigest().upper() != sha:
                raise ValueError(name)
            z.writestr('lib/' + name, b)
    digest = hashlib.sha256(archive.read_bytes()).hexdigest()
    (out / 'Inline3-SHA256.txt').write_text(digest + '  ' + archive.name + '\n', encoding='ascii')
    print(archive, digest)
