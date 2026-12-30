"""Regenerate README diagrams and the Inline3 function index with Python 3.11.
Run python tools/readme_assets.py path/to/Inline3-Examples.zip from the repo.
The sample archive must be the published v1.1.0-inline.1 asset.
"""
import hashlib
import io
from pathlib import Path
import re
import sys
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
DOC = ROOT / "docs"
IMG = DOC / "images"
IMG.mkdir(exist_ok=True)
digest = "a8a47c90b0525b5a1e716e590102b2211a6a5a474b41ad970d96bb0a93c89407"
sample = Path(sys.argv[1]).read_bytes()
if hashlib.sha256(sample).hexdigest() != digest:
    raise ValueError("Use Inline3-Examples.zip from v1.1.0-inline.1")
with ZipFile(io.BytesIO(sample)) as z:
    workbook = z.read("Diamond.xlsx")

# 실제 셀과 등급 요약을 함께 읽어 그림의 좌표와 색을 검산한다.
ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
with ZipFile(io.BytesIO(workbook)) as z:
    style = ET.fromstring(z.read("xl/styles.xml"))
    fills = style.find(ns + "fills")
    styles = style.find(ns + "cellXfs")

    def read_sheet(index):
        values = {}
        for cell in ET.fromstring(z.read(f"xl/worksheets/sheet{index}.xml")).iter(ns + "c"):
            addr = cell.get("r")
            letters, row = re.fullmatch(r"([A-Z]+)([0-9]+)", addr).groups()
            col = 0
            for ch in letters:
                col = col * 26 + ord(ch) - 64
            tag = "t" if cell.get("t") == "inlineStr" else "v"
            val = cell.find(".//" + ns + tag)
            if val is None:
                continue
            fill = fills[int(styles[int(cell.get("s"))].get("fillId"))]
            rgb = fill.find(".//" + ns + "fgColor").get("rgb")[-6:]
            values[int(row), col] = val.text, "#" + rgb
        return values

    cells, legend = read_sheet(1), read_sheet(2)

navy, teal, ink, muted = "#102C42", "#006E68", "#112F44", "#435F71"
svg = []


def start(height, title):
    svg.clear()
    svg.append(f'<svg xmlns="http://www.w3.org/2000/svg" width="1080" height="{height}" viewBox="0 0 1080 {height}" font-family="Segoe UI, Malgun Gothic, Apple SD Gothic Neo, sans-serif"><title>{title}</title>')
    rect(1, 1, 1078, height - 2, "#F5F8FA", 18, "#D2E0E7")


def rect(x, y, w, h, color, rad=0, stroke="none"):
    svg.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{rad}" fill="{color}" stroke="{stroke}"/>')


def text(x, y, val, size=18, color=ink, weight=500, align="start"):
    svg.append(f'<text x="{x}" y="{y}" fill="{color}" font-size="{size}" font-weight="{weight}" text-anchor="{align}">{escape(str(val))}</text>')


def save(name):
    svg.append("</svg>")
    body = "\n".join(svg) + "\n"
    ET.fromstring(body)
    (IMG / name).write_text(body, encoding="utf-8")


start(444, "Diamond.xlsx · 맵 6개와 첫 맵의 중심부 및 등급별 측정값 개수")
rect(20, 20, 601, 404, navy, 12)
colors = {legend[i, 1][1]: [] for i in (1, 2, 3)}
for m in range(6):
    top, left = 1 + m // 3 * 35, 1 + m % 3 * 34
    x0, y0 = 62 + m % 3 * 181, 61 + m // 3 * 198
    text(x0 + 77.5, y0 - 10, cells[top, left][0], 16, "#E2EFF7", 600, "middle")
    n = 0
    for y in range(31):
        for x in range(31):
            value = cells.get((top + 1 + y, left + x))
            if value is not None:
                colors[value[1]].append(f"M{x0+x*5} {y0+y*5}h4.6v4.6h-4.6Z")
                n += 1
    assert n == 481
for color, commands in colors.items():
    svg.append(f'<path fill="{color}" d="{"".join(commands)}"/>')
text(655, 52, "검사 맵 01  ·  N15:R19", 24, navy, 700)
for i in range(5):
    for j in range(5):
        s, color = cells[15+i, 14+j]
        x, y = 655+j*78, 72+i*40
        rect(x, y, 76, 38, color, 3)
        text(x+38, y+26, f"{float(s):.1f}", 20, ink, 600, "middle")
text(655, 310, "등급별 측정값", 21, navy, 700)
text(1043, 310, "합계  2,886개", 18, muted, 600, "end")
for i in (1, 2, 3):
    label, color = legend[i, 1]
    count = int(legend[i, 2][0])
    assert len(colors[color]) == count
    y = 311 + i * 32
    rect(655, y-16, 19, 19, color, 4, "#BECFD5")
    text(686, y, label, 17, ink, 600)
    rect(838, y-12, round(126*count/1154), 11, color, 3, "#BCCED7")
    text(1042, y, f"{count:,}", 18, navy, 700, "end")
save("diamond.svg")

start(218, "3번 직접 통합 · 기존 호출 흐름과 파일 확정 순서")
for i, (title, line1, line2) in enumerate([
    ("기존 업무 EXE", "맵 좌표와 측정값", "CellText · CellBackColor"),
    ("기존 중간 DLL", "ExcelMapWriter.cs 추가", "Open XML DLL 2개 참조"),
    ("임시 XLSX 저장", "값 · 좌표 · 서식 대조", "실패 시 입력 유지"),
    ("최종 파일 확정", "기존 파일 보존", "필요할 때만 Excel 열기"),
]):
    x = 19 + i * 267
    rect(x, 19, 240, 180, navy if i == 1 else "#FFFFFF", 12, "#D2E0E7")
    text(x+17, 55, f"0{i+1}", 20, "#86E5D2" if i == 1 else teal, 700)
    text(x+17, 95, title, 23, "white" if i == 1 else navy, 700)
    text(x+17, 136, line1, 17, "#D5EBF7" if i == 1 else muted)
    text(x+17, 168, line2, 17, "#D5EBF7" if i == 1 else muted)
    if i < 3:
        svg.append(f'<path d="M{x+245} 109h16m-7-7 7 7-7 7" stroke="{teal}" stroke-width="3" fill="none"/>')
save("inline3.svg")

# 공개 메서드 시그니처는 소스에서 생성한다. 속성과 이벤트는 별도 안내로 연결한다.
api = ["# Inline3 함수 목록", "",
       "VS2017 · C# 7.3 · [한글 사용 예제](../examples/InlineOpenXml/GUIDE.md) · [메인으로](../README.md)", "",
       "MassExcel은 ExcelMapWriter를 상속합니다. 기존 클래스에서 필드로 연결하는 경우 필요한 메서드를 직접 연결하세요. 행·열·시트 번호는 1부터 시작합니다. CellRichText의 문자열 시작 위치는 0부터 셉니다.", "",
       "## 상태와 이벤트", "",
       "- 작업 상태는 State, IsInitialized, IsWorkbookCreated, IsModified, IsSaving, IsSaved로 확인합니다.",
       "- Progress와 ProgressChanged는 저장 진행률을 제공합니다. 저장 위치는 SavedPath 또는 FilePath입니다.",
       "- 최근 처리 위치는 CurrentRow, CurrentColumn입니다. 저장 실패 시 LastErrorStage, LastErrorCode, LastErrorMessage, LastErrorCell을 확인합니다.",
       "- 작업 시트는 CurrentSheetName과 CurrentSheetIndex, 처음 열릴 탭은 ActiveSheetName입니다. 보호 여부는 IsSheetProtected, IsWorkbookProtected로 확인합니다.", ""]
methods = set()
for module, heading in [
    ("Book", "작업 시작, 시트 관리, 템플릿과 첨부 요소"),
    ("Cells", "데이터 입력, 조회, 수식과 병합"),
    ("Formatting", "글꼴, 정렬, 테두리와 범위 서식"),
    ("Layout", "행·열 편집, 맵 검증과 등급"),
    ("SheetOptions", "보기, 필터, 보호와 인쇄"),
    ("Output", "저장"),
    ("MassExcel", "기존 인터페이스의 저장 및 열기"),
]:
    path = ROOT / (f"src/Inline3/{module}.cs" if module != "MassExcel" else "examples/InlineOpenXml/After/MassExcel.cs")
    src = path.read_text("utf-8-sig")
    block = []
    for match in re.finditer(r"^\s*public +((?:static |new )?[\w<>, \[\]]+? (\w+)\([^()]*?\))", src, flags=re.M):
        signature, name = match.groups()
        if module == "MassExcel" and name not in ("SaveAs", "ShowExcel"):
            continue
        methods.add(name)
        block.append(" ".join(signature.split()) + ";")
    assert block
    url = "../" + path.relative_to(ROOT).as_posix()
    api.extend([f"## {heading}", "", f"[{module}.cs]({url})", ""])
    if module == "Output":
        api.extend(["ExcelMapWriter.SaveAs는 성공한 절대 경로를 반환합니다. MassExcel.SaveAs는 기존 void 반환형을 유지하므로 SavedPath를 읽으세요.", ""])
    api.extend(["```csharp", *block, "```", ""])
(DOC / "INLINE3-API.md").write_text("\n".join(api), encoding="utf-8")
print(len(methods), "unique method names")
