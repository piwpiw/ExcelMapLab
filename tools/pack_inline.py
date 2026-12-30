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

# 각 파일의 using을 해당 네임스페이스 안에 유지해 Sheet 등 이름의 충돌을 피한다.
def section(name):
    text = (core / name).read_text('utf-8-sig')
    imports, body = text.split('namespace MapLab\n{\n')
    imports = '\n'.join('    ' + s for s in imports.strip().splitlines())
    body = body.replace('    public sealed class ', '    internal sealed class ')
    body = body.replace('    public enum ', '    internal enum ')
    return '\nnamespace ExcelMapInline\n{\n' + imports + '\n\n' + body.rstrip() + '\n'

source = '''// ExcelMapLab | MIT | Copyright (c) 2026 ExcelMapLab contributors
// 기존 .NET Framework 4.8 프로젝트에 이 파일 하나를 추가한다. MapLab.Core.dll은 사용하지 않는다.
// 원본 변경 시 tools/pack_inline.py로 생성한다. 상세 조건은 LICENSE와 Notices를 참고한다.
namespace ExcelMapInline
{
    using System;
    using System.IO;

    // 저장 작업마다 새 객체를 만든다. 좌표는 1부터 시작한다.
    internal sealed class ExcelMapWriter
    {
        readonly MapBook book = new MapBook();
        readonly Action<string> log;
        internal Sheet Sheet { get; private set; }

        internal ExcelMapWriter(Action<string> log, string sheetName = "Map")
        {
            this.log = log ?? throw new ArgumentNullException("log");
            CheckedFile.RequireRuntime(log);
'''
for name, sha in libs.items():
    source += '            CheckedFile.Load("' + name + '", "' + sha + '", log);\n'
source += '''            Sheet = book.AddSheet(sheetName);
        }

        internal void AddSheet(string name)
        {
            Sheet = book.AddSheet(name);
        }

        // 검증에 실패하면 예외를 그대로 전달한다. 사용자에게는 성공한 경로만 보여 준다.
        internal string SaveAs(string path)
        {
            if (String.IsNullOrWhiteSpace(path))
                throw new ArgumentException("저장할 .xlsx 경로가 필요합니다.");
            string full = Path.GetFullPath(path);
            CheckedFile.Write(book, full, log, "OpenXml", temp => OpenXmlEngine.Write(book, temp, log));
            return full;
        }
    }
}
'''
for file in ['MapBook.cs','CheckedFile.cs','OpenXmlEngine.cs','Readback.cs']:
    source += section(file)
data = source.replace('\n','\r\n').encode('utf-8-sig')
target = demo / 'After/ExcelMapWriter.cs'
if '--check' in sys.argv:
    if data != target.read_bytes():
        raise ValueError('ExcelMapWriter.cs is stale')
else:
    target.write_bytes(data)
if '--zip' in sys.argv:
    files = ['README.md', 'Inline.sln', 'Test.cmd', 'Before/MassExcel.cs',
             'After/MassExcel.cs', 'After/ExcelMapWriter.cs', 'After/MassExcel.csproj',
             'Caller/DrawMap.cs', 'Caller/MapHost.csproj']
    archive = out / 'ExcelMapLab-Inline3.zip'
    with ZipFile(archive, 'w', compression=ZIP_DEFLATED) as z:
        for file in files:
            z.write(demo / file, file)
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
