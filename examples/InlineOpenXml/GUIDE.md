# MassExcel 사용 예제

각 예제는 `using LegacyReport; using ExcelMapInline; using System; using System.IO; using System.Drawing; using System.Collections.Generic;`을 사용한다. 행·열·시트 번호는 1부터 시작한다. `dir`은 쓰기가 허용된 폴더의 절대 경로다. 아래 코드는 메서드 본문에 넣는 예시다. 통합 시험 소스는 전용 ZIP의 Tests 또는 저장소의 tests에 있다.

## 1. 데이터 입력, 빈자리, 저장 실패 후 재시도

```csharp
var excel = new MassExcel();
excel.Begin(2);
excel.CellText(1, 1, "000123");
excel.CellBackColor(1, 1, Color.LightBlue);
excel.CellNumber(2, 1, 0m);
excel.SetFormat(2, 1, "0.000");
excel.CellBackColor(2, 1, Color.LightGreen);
excel.CellBlank(2, 2);
excel.CellBackColor(2, 2, "E5E7EB");
excel.SetValue(2, 1, -0.125m);
excel.CellBackColor(2, 1, Color.MistyRose);

try
{
    excel.SaveAs(Path.Combine(dir, "검사.xlsx"));
}
catch (IOException) when (File.Exists(Path.Combine(dir, "검사.xlsx")))
{
    // 새 파일명이 허용되는 업무에서만 사용한다. Begin을 다시 호출하면 작업이 초기화된다.
    excel.SaveAs(Path.Combine(dir, "검사-" + Guid.NewGuid().ToString("N") + ".xlsx"));
}
```

- CellBlank는 서식을 유지하고 값만 지운다. CellClear는 서식과 값 모두 제거한다. 0은 값이다. GetValue는 수식의 경우 등호가 붙은 수식 원문을 반환한다.
- CellText는 일반 문자열을 수식으로 바꾸지 않는다. 15자리 초과 식별자는 문자열로 입력한다. CellBoolean, CellDate는 논리값과 1900-03-01 이후 날짜·시각을 받는다.
- 실제 원본과 대조하려면 `excel.VerifyMeasurements(2, 1, 2, 2, new Dictionary<string, decimal> { ["A2"] = -0.125m });`을 저장 전에 실행한다. 지정 구역에서 누락, 좌표 이동, 잘못된 값과 불필요한 값이 발견되면 예외가 발생한다. 비교 자료는 원본 검사 결과로 만든다.

## 2. 선, 폰트, 크기와 범위

```csharp
var x = new MassExcel();
x.Begin();
x.CellText(1, 1, "검사 등급");
x.CellMerge(1, 1, 1, 4);
x.RangeFill(1, 1, 1, 4, "16435A");
x.MergedBorder(1, 1, Line.Thick, "082739");
x.CellFont(1, 1, "맑은 고딕", 13.5, "FFFFFF", true);
x.CellRichText(2, 1, "검사 불량", 3, 2, "C40000");
x.CellAlign(2, 1, Align.Center, Vertical.Center);
x.SetRangeSize(2, 1, 5, 4, 60, 28);
x.RangeBorder(2, 1, 5, 4, Line.Thick, "184860");
x.RangeInsideBorder(2, 1, 5, 4, Line.Thin, "D1D5DB");
x.CellEdge(2, 1, "bottom", Line.Double, "AC213B");
x.SaveAs(Path.Combine(dir, "서식.xlsx"));
```

- CellEdge는 left, right, top, bottom, diagonalUp, diagonalDown, all을 받는다. Line.None은 지정한 선을 없앤다. 양쪽 대각선은 색과 선 종류를 공유한다.
- FontName, FontSize, FontColor, FontBold, FontItalic, FontUnderline, FontStrike, FontScript, WrapText, RotateText, ShrinkToFit, Indent, CellLocked를 개별 조정할 수 있다. CellRichText의 시작 위치는 C# 문자열처럼 0부터 센다. 한 구간을 굵은 컬러로 강조한다.
- RangeFont, RangeFormat, RangeFill은 직사각형 영역에 적용한다. CellUnmerge와 MergedRanges로 병합을 관리한다. GetStyle은 font, size, color, fill, format, bold, italic, underline, strike, wrap, locked, horizontal, vertical, rotation과 변 이름을 조회한다.
- RowHeight는 포인트, ColumnWidth는 Excel의 문자 폭 단위다. SetMapCellSize와 SetRangeSize는 96dpi 및 숫자 폭 7px 가정으로 근사한다. FitTextColumn과 AutoRowHeight도 추정치다. 인쇄 전 현장의 글꼴과 배율로 확인한다.
- UsedRange, LastRow, LastColumn은 서식 셀과 병합도 포함한다. RowHide, ColumnHide로 숨김을 해제하려면 두 번째 인수에 false를 준다.
- InsertRows, DeleteRows, InsertColumns, DeleteColumns, SortRows는 병합·위치 설정·그림·수식 추가 전에 적용한다. 참조를 잘못 이동할 위험이 있으면 거부한다. SortRows는 행 전체를 정렬하며 입력 맵보다 요약 표에 적합하다. CopyRange는 값과 서식만 복사하며 병합과 수식 복사는 거부한다.

## 3. 시트 목록과 시작 탭

```csharp
var x = new MassExcel();
x.Begin();
x.CellText(1, 1, "원본");
x.SheetCopy("Map", "백업");
x.SheetHide("백업", true);
x.SheetAdd("결과");                // 작업 시트가 결과로 변경됨
x.SheetMove("결과", 1);
x.SheetSelect("Map");             // 다음 셀을 쓸 대상
x.SheetActivate("결과");          // 파일을 열 때 표시할 탭
string[] tabs = x.SheetList();
Console.WriteLine(x.CurrentSheetName);
x.WorkbookProtect(true);
x.SaveAs(Path.Combine(dir, "시트.xlsx"));
```

SheetCount(), SheetExists, SheetRename, SheetDelete, SheetShow, SheetVisibility와 CurrentSheetIndex, ActiveSheetName을 제공한다. 마지막 표시 시트는 숨기거나 삭제할 수 없다. 시트 간 수식이 있으면 이름 변경과 삭제를 막는다. 보호는 Excel의 편집 제어이며 암호화 기능을 제공하지 않는다.

## 4. 상태, 취소, 열기 실패

```csharp
excel.ProgressChanged += percent => Console.WriteLine(percent);
excel.SaveAs(Path.Combine(dir, "최종.xlsx"));
Console.WriteLine(excel.SavedPath);
```

- State는 Idle, Drawing, Saving, Verifying, Saved, Failed, Cancelled다. IsInitialized, IsWorkbookCreated, IsSaving, IsModified, IsSaved, CurrentRow, CurrentColumn으로 상태를 확인한다.
- 진행률은 저장 중에만 발생한다. ProgressChanged는 저장 스레드에서 호출되므로 UI는 적절히 전달한다. Cancel은 협력적 취소이며 진행 지점에서 반영된다. 동시에 두 스레드에서 셀을 변경하지 않는다.
- 저장 실패 시 LastErrorStage, LastErrorMessage, LastErrorCode 및 가능한 경우 LastErrorCell을 기록한다. 유효성 검사 예외가 모두 상태 속성을 갱신하는 것은 아니므로 호출부에서도 최초 예외를 기록한다.
- ShowExcel()은 미저장 상태에서만 경로를 물어보고 저장한 뒤 기본 앱으로 연다. STA 화면 스레드에서 사용한다. 백그라운드에서는 SaveAs만 호출한다. ShowExcel(경로선택함수, 열기함수)로 기존 UI를 연결할 수도 있다. 실제 Excel의 인증·편집 가능 여부는 별도다.

## 5. 다이아몬드 외곽선과 등급

```csharp
// 첫 유효 좌표는 2행 16열이다. 2행 1열은 맵을 감싸는 사각형의 좌상단이다.
// 기존 루프에서 31×31 중 측정값 481개를 입력한 뒤 호출한다.
var colors = new[] { "F59C92", "FFF0BB", "ABDEC8" };
int[] counts = excel.GradeMap(2, 1, 32, 31, new[] { -2m, 2m }, colors);
excel.DiamondBorder(2, 1, 15, Line.Thick, "16435A");
excel.SheetAdd("등급 요약");
excel.Legend(1, 1, new[] { "-2 미만", "-2 이상 2 미만", "2 이상" }, colors, counts);
```

CheckMap은 완전한 다이아몬드의 좌표와 건수를 확인한다. DiamondBorder는 확인 후 외곽선을 그린다. 불규칙한 맵은 MapOutline을 사용한다. 마지막 인수가 false면 바깥과 연결되지 않은 구멍에는 선을 그리지 않는다. GradeMap은 숫자만 집계하고 경계값과 같은 값은 높은 구간으로 분류한다.

## 6. 수식, 화면, 인쇄

```csharp
var x = new MassExcel();
x.Begin();
x.CellText(1, 1, "측정");
x.CellNumber(2, 1, -1m);
x.CellNumber(3, 1, 2m);
x.CellAggregate(2, 2, "AVERAGE", 2, 1, 3, 1);
x.CountIf(3, 2, 2, 1, 3, 1, ">0");
x.SumIf(4, 2, 2, 1, 3, 1, ">0", 2, 1);
x.GridLines(false);
x.Freeze(1, 0);
x.Zoom(110);
x.SetPrintArea("A1:B4");
x.RepeatRows(1, 1);
x.PageSetup(true, true, 1, 0);
x.PageMargins(0.4, 0.4, 0.6, 0.6, 0.2, 0.2);
x.HeaderFooter("&C검사 결과", "&R&P / &N");
x.SaveAs(Path.Combine(dir, "요약.xlsx"));
```

CellAggregate는 SUM, AVERAGE, MIN, MAX, COUNT를 지원한다. SheetReference는 시트 간 셀 참조다. CellFormula에는 신뢰한 수식만 입력한다. 수식은 Excel에서 열 때 재계산한다. 계산 캐시만 읽는 프로그램에서는 결과가 비어 보일 수 있다.

ActiveCell, FirstVisible, ShowHeaders, SheetProtect, TabColor, AutoFilter, ColorScale, ValidateList, PrintGridLines, PageBreak, ColumnPageBreak도 지원한다. 수동 쪽 나누기와 페이지 맞춤의 실제 우선순위는 인쇄 미리보기에서 확인한다.

## 7. 기존 파일과 부가 요소

```csharp
string template = Path.Combine(dir, "Template.xlsx");
string[] names = MassExcel.TemplateSheets(template);
var old = MassExcel.ReadTemplate(template, "Map", "A1", "B1", "E1");
MassExcel.UpdateTemplate(template, Path.Combine(dir, "새로운결과.xlsx"), "Map",
    new Dictionary<string, object> { ["A1"] = "새 검사", ["B1"] = 0.125m });
```

원본은 보존한다. 신뢰한 일반 XLSX에서 한 시트의 지정 셀에 문자열·숫자·논리값을 쓰거나 null로 비운다. 수식 셀, 병합 내부, 보호된 시트, 매크로, 지원하지 않는 외부 연결은 거부한다. 템플릿은 XML 부분당 32MiB, 압축 해제 합계 256MiB, ZIP 항목 10,000개 이하를 대상으로 한다. 조회 시 수식은 원문, 날짜 일련번호는 숫자로 반환한다.

```csharp
// 현재 시트에 A1:A3 등급명과 B1:B3 수치가 이미 있는 경우
excel.AddNote(1, 1, "검사 메모");
excel.AddLink(2, 1, "https://example.com/");
excel.AddImage(Path.Combine(dir, "mark.png"), 1, 4, 96, 64);
excel.AddChart("등급별 개수", "A1:A3", "B1:B3", 5, 1);
```

이미지는 PNG/JPEG, 차트는 같은 시트에 있는 단일 계열의 세로 막대형, 메모는 기존 메모 형식, 링크는 HTTP(S)를 지원한다. 기존 파일의 차트나 도형을 직접 재설계하는 편집기는 포함하지 않는다.
