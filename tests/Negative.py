"""Developer-only tests. Run after generating 2-ClosedXml-3.xlsx and 3-OpenXml-3.xlsx."""
import subprocess, tempfile, shutil, zipfile, sys, re
from pathlib import Path
src=Path(__file__).resolve().parents[1]/'src'/'MapLab.Console'/'bin'/'Release'
fixtures=Path(sys.argv[1])
count=0
def run(ok,tag,*args):
    global count
    p=subprocess.run([str(app/'MapLab.exe'),*map(str,args)],cwd=app,capture_output=True,timeout=30)
    output=p.stdout.decode('utf-8')
    if (p.returncode==0)!=ok or ('PASS' if ok else 'FAIL') not in output:raise RuntimeError(tag+output)
    count+=1
    print('PASS',tag)
    return output
with tempfile.TemporaryDirectory() as d:
    app=Path(d)
    for name in ['MapLab.exe','MapLab.exe.config','MapLab.Core.dll']:
        shutil.copy2(src/name,app)
    run(False,'missing DLL',3,3,app/'out')
    for f in src.glob('DocumentFormat*.dll'):shutil.copy2(f,app)
    run(True,'OpenXML only',3,3,app/'out')
    run(False,'missing ClosedXML',2,3,app/'out')
    path=app/'out'/'3-OpenXml-3.xlsx'
    original=path.read_bytes()
    run(False,'collision',3,3,app/'out')
    assert original==path.read_bytes()
    run(False,'invalid count',3,0)
    run(False,'invalid engine',9,3)
    assert len(list(fixtures.glob('*-3.xlsx')))==2, 'Supply both 3-map fixtures'
    for base in fixtures.glob('*-3.xlsx'):
        run(True,'verify '+base.name,'verify',3,base.resolve())
        bad=app/'modified.xlsx'
        bad.write_bytes(base.read_bytes()[:1500])
        run(False,'truncated','verify',3,bad)
        for label,part,search,repl in [
            ('value','worksheets/sheet1',b'<x:v>-2.8</x:v>',b'<x:v>9.9</x:v>'),
            ('coordinate','worksheets/sheet1',b'r="P2"',b'r="O2"'),
            ('fill','styles',b'FFB8DAFC',b'FF000000'),
            ('border','styles',b'style="double"',b'style="dashed"'),
            ('formula','worksheets/sheet2',b'SUM(B4:B6)',b'MAX(B4:B6)'),
            ('merge','worksheets/sheet2',b'C14:D16',b'C14:C16'),
            ('wrap','styles',b'wrapText="1"',b'wrapText="0"'),
            ('format','styles',b'0.000',b'0.00'),
        ]:
            with zipfile.ZipFile(base) as a,zipfile.ZipFile(bad,'w') as z:
                for name in a.namelist():
                    data=a.read(name)
                    if name=='xl/'+part+'.xml':
                        if search not in data:raise RuntimeError(label+str(search))
                        data=data.replace(search,repl)
                    z.writestr(name,data)
            run(False,label,'verify',3,bad)
    # 별도 호스트에 설정 파일을 옮기지 않은 상황과 복구를 모두 검사한다.
    for dll in src.glob('*.dll'):
        shutil.copy2(dll, app)
    config=app/'MapLab.exe.config'
    config.rename(app/'config.backup')
    run(True,'OpenXML without config',3,3,app/'noconfig')
    report=run(False,'ClosedXML without redirects',2,3,app/'noconfig')
    if 'BINDING_FAIL' not in report or (app/'noconfig'/'2-ClosedXml-3.xlsx').exists():
        raise RuntimeError(report)
    (app/'config.backup').rename(config)
    run(True,'ClosedXML restored redirects',2,3,app/'noconfig')
    with (app/'DocumentFormat.OpenXml.dll').open('ab') as f:f.write(b'tamper')
    run(False,'tampered DLL',3,3,app/'fail')
print(count,'checks passed')
