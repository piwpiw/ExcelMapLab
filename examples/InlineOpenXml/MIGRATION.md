# MassExcel 함수별 교체 가이드 · 3번 Inline3

기존 EXE에서 `excel.CellText(...)`, `excel.CellBackColor(...)`를 호출하는 흐름을 유지하고 **MassExcel 클래스 안에서 Excel COM 호출을 바꿉니다.** 기존 상속 관계를 유지하기 위해 문서 하나를 `map` 필드에 보관합니다.

[변경 전 전체](Before/MassExcel.cs) · [변경 후 전체](Field/MassExcel.cs) · [작성 엔진](After/ExcelMapWriter.cs) · [호출 루프](Caller/DrawMap.cs) · [오프라인 ZIP](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/MassExcel-Field-1.1.zip)

> 비교 기준은 공개 COM 예제의 메서드 9개입니다. 운영 원본은 제공되지 않았습니다. 운영 코드와 인수 순서·자료형이 다르면 **기존 선언부를 유지하고 중괄호 안의 구현만** 옮기세요. 예제 DLL을 운영 폴더에 그대로 덮어쓰면 안 됩니다.

[1·2·3번 파일 크기와 저장 호환성](COMPATIBILITY.md) · [기능별 제약과 예제](GUIDE.md)

## 어디를 수정하나

| 위치 | 작업 |
|---|---|
| 원본 EXE와 그리기 루프 | 중간 함수만 쓰는 곳은 유지합니다. 직접 `app`, `work`, `sheet`, `Range`, `Cells`를 조작하는 곳을 별도로 찾습니다. |
| MassExcel 프로젝트 | [After/ExcelMapWriter.cs](After/ExcelMapWriter.cs) **한 파일**을 ‘기존 항목 추가’로 포함합니다. |
| 참조 추가 | ZIP의 `lib`에서 `DocumentFormat.OpenXml.dll`, `DocumentFormat.OpenXml.Framework.dll` 두 파일을 선택하고 ‘로컬 복사’를 True로 설정합니다. |
| 기존 MassExcel.cs | 아래 공통 선언을 추가한 뒤 1~9의 **변경 후** 블록을 사용합니다. 통째로 비교하려면 [Field/MassExcel.cs](Field/MassExcel.cs)를 엽니다. |
| 실행 폴더 | 기존 EXE 옆에 새로 빌드한 중간 DLL과 SDK 3.3.0 두 파일을 배치합니다. 시작 시 경로와 파일 해시를 확인하므로 같은 이름의 다른 버전을 섞지 마세요. |

VS2017 15.9 · C# 7.3 · .NET Framework 4.8 기준입니다. [프로젝트 참조 예시](After/MassExcel.csproj)에서 System, System.Core, System.Drawing, System.Xml, System.Xml.Linq, System.IO.Compression, System.IO.Compression.FileSystem, WindowsBase, System.Windows.Forms를 확인합니다. 추가로 배포하는 외부 DLL은 위 두 개입니다.

**중복 추가 주의** · 기존 프로젝트의 네임스페이스, 접근자, 클래스명, 생성자, 버전, 서명 및 공개 계약을 유지합니다. 예제의 `AssemblyVersion`은 복사하지 않습니다. `Before/MassExcel.cs`, `After/MassExcel.cs`(상속형), `Field/MassExcel.cs`(필드형)는 모두 같은 클래스 이름을 씁니다. 세 파일을 함께 넣지 마세요. 여기서는 필드형을 사용합니다.

### 공통 선언

파일 상단에 누락된 using만 추가합니다.

```csharp
using System;
using System.Drawing;
using ExcelMapInline;
using Forms = System.Windows.Forms;
```

기존 클래스 안의 COM 필드입니다.

```csharp
dynamic app, work, sheet;
```

위 필드의 사용처를 모두 이관한 뒤 제거하고 아래 필드를 클래스 안에 한 번만 선언합니다.

```csharp
private readonly ExcelMapWriter map = new ExcelMapWriter();
```

한 작업이 끝날 때까지 같은 인스턴스를 씁니다. 셀마다 새로 만들면 앞에서 그린 내용이 사라집니다. 동시에 여러 보고서를 만드는 경우 작업별로 인스턴스를 분리합니다. 기존 함수가 `static`이면 인스턴스 필드를 바로 참조할 수 없으므로 작업별 객체를 전달하도록 호출 경계를 먼저 확인하세요.

## 교체 순서

| 찾을 코드 | 바꿀 위치 | 확인할 내용 |
|---|---|---|
| `Workbooks.Add` | [1. Begin](#1-begin) | 새 작업 시작, 제목 포함 건수 |
| `Value2 = text` | [2. CellText 문자열](#2-celltext-string) | 00017 보존 |
| `Value2 = (double)value` | [3. CellText 숫자](#3-celltext-decimal) | 숫자 자료형 |
| `Interior.Color` | [4. CellBackColor](#4-cellbackcolor) | RGB, 배경색 |
| `NumberFormat` | [5. SetFormat](#5-setformat) | 소수 자릿수 |
| `Range[…].Merge()` | [6. CellMerge](#6-cellmerge) | 좌상단 값과 끝 좌표 |
| `Borders` | [7. CellBorder](#7-cellborder) | 안쪽 선과 외곽선 구분 |
| `work.SaveAs` | [8. SaveAs](#8-saveas) | 검증 후 새 경로에 저장 |
| `app.Visible = true` | [9. ShowExcel](#9-showexcel) | 저장과 열기 분리 |

행·열은 모두 **1부터** 시작합니다. 운영 코드가 0부터 세거나 열을 먼저 받으면 중간 함수에서 한 번만 변환합니다.

### 1. Begin

새 보고서를 시작할 때 한 번만 호출합니다. `Begin(건수)`는 값이 있는 셀의 개수와 해당 셀의 배경색을 검사합니다. 예제는 맵마다 측정값 481개와 병합 제목 1개이므로 `checked(맵수 * 482)`입니다. 추가 시트는 선택 후 `map.ExpectCells(건수, true)`를 따로 호출합니다. 배경색이 선택 사항인 양식은 `map.Begin()` 후 `map.ExpectCells(expectedCells, false)`를 씁니다. 경로 오류로 저장을 재시도할 때 다시 초기화하면 작성 내용이 사라집니다.

**변경 전**

```csharp
public void Begin(int expectedCells)
{
    app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application", true));
    app.Visible = false;
    work = app.Workbooks.Add();
    sheet = work.Worksheets[1];
    sheet.Name = "Map";
}
```

**변경 후**

```csharp
public void Begin(int expectedCells)
{
    map.Begin(expectedCells);
}
```

### 2. CellText string

`"00017"`과 `"=A1"`은 문자열로 기록합니다. `null`로 지우던 곳은 `map.CellBlank(r, c)`로 분기합니다. 같은 좌표에 다른 값을 다시 쓰면 오류가 납니다. 의도적인 수정만 `map.SetValue(r, c, text)`로 처리합니다.

**변경 전**

```csharp
public void CellText(int r, int c, string text)
{
    sheet.Cells[r, c].NumberFormat = "@";
    sheet.Cells[r, c].Value2 = text;
}
```

**변경 후**

```csharp
public void CellText(int r, int c, string text)
{
    map.CellText(r, c, text);
}
```

### 3. CellText decimal

측정값은 `-0.125m`처럼 숫자로 넘깁니다. 표시 자릿수는 5번에서 지정합니다. 정밀도 손실이 예상되는 수는 거부합니다. 긴 일련번호는 처음부터 문자열로 받습니다. 운영 함수가 `double`이면 시그니처를 유지하고 반올림 기준과 허용 오차를 정한 뒤 변환하세요.

**변경 전**

```csharp
public void CellText(int r, int c, decimal value)
{
    sheet.Cells[r, c].Value2 = (double)value;
}
```

**변경 후**

```csharp
public void CellText(int r, int c, decimal value)
{
    map.CellNumber(r, c, value);
}
```

### 4. CellBackColor

`System.Drawing.Color`를 그대로 넘깁니다. 반투명 색은 흰 바탕과 합성합니다. 기존 인수가 OLE 색상 정수일 때는 `ColorTranslator.FromOle(oleColor)`로 변환합니다. `0xRRGGBB`와 OLE 색상은 구분하세요.

**변경 전**

```csharp
public void CellBackColor(int r, int c, Color color)
{
    sheet.Cells[r, c].Interior.Color = ColorTranslator.ToOle(color);
}
```

**변경 후**

```csharp
public void CellBackColor(int r, int c, Color color)
{
    map.CellBackColor(r, c, color);
}
```

### 5. SetFormat

`"0.000"`은 소수 셋째 자리까지 표시합니다. 저장된 값은 유지됩니다. 기존 `NumberFormatLocal`을 사용한 경우 대상 Excel 언어에서 표시를 대조하세요.

**변경 전**

```csharp
public void SetFormat(int r, int c, string format)
{
    sheet.Cells[r, c].NumberFormat = format;
}
```

**변경 후**

```csharp
public void SetFormat(int r, int c, string format)
{
    map.SetFormat(r, c, format);
}
```

### 6. CellMerge

행·열의 끝 좌표를 포함합니다. 먼저 좌상단에 값을 쓰고 병합합니다. 내부의 기존 값이나 겹치는 병합은 충돌로 처리합니다. `map.MergedBorder(r1, c1, Line.Thick, "16435A")`는 병합한 영역의 외곽선입니다.

**변경 전**

```csharp
public void CellMerge(int r1, int c1, int r2, int c2)
{
    sheet.Range[sheet.Cells[r1, c1], sheet.Cells[r2, c2]].Merge();
}
```

**변경 후**

```csharp
public void CellMerge(int r1, int c1, int r2, int c2)
{
    map.CellMerge(r1, c1, r2, c2);
}
```

### 7. CellBorder

이 예제의 기본값은 네 변 모두 흰색 가는 선입니다. 굵은 외곽선은 직사각형에 `map.RangeBorder(2, 1, 32, 31, Line.Thick, "16435A")`, 완성된 반경 15 맵에 `map.DiamondBorder(2, 1, 15, Line.Thick, "16435A")`를 사용합니다. 두 예시의 모양은 서로 다릅니다.

**변경 전**

```csharp
public void CellBorder(int r, int c)
{
    sheet.Cells[r, c].Borders.LineStyle = 1;
    sheet.Cells[r, c].Borders.Weight = 2;
    sheet.Cells[r, c].Borders.Color = ColorTranslator.ToOle(Color.White);
}
```

**변경 후**

```csharp
public void CellBorder(int r, int c)
{
    map.CellBorder(r, c);
}
```

### 8. SaveAs

기존 반환형 `void`를 유지합니다. 검증 후 임시 파일을 최종 경로로 옮깁니다. 새 `.xlsx` 경로를 지정하세요. 실패하면 예외를 호출부까지 전달합니다. 파일명 충돌이면 `Begin` 없이 새 경로로 재시도하고, 건수·배경색 오류이면 데이터를 먼저 수정합니다. `Trace` 기록은 TRACE 빌드 설정과 수신기에 의존하므로 운영 로그가 있으면 그 호출로 교체하세요.

**변경 전**

```csharp
public void SaveAs(string path)
{
    work.SaveAs(path, 51);
}
```

**변경 후**

```csharp
public void SaveAs(string path)
{
    try
    {
        map.SaveAs(path);
    }
    catch (Exception error)
    {
        System.Diagnostics.Trace.WriteLine(
            $"저장 실패 {map.LastErrorStage} {map.LastErrorCell} 0x{error.HResult:X8} {error.Message}");
        throw;
    }
}
```

### 9. ShowExcel

**아래 세 메서드를 함께 복사하세요.** 저장 전이면 경로를 선택해 저장한 뒤 기본 연결 앱으로 엽니다. 이미 저장했다면 다시 저장하지 않습니다. 취소는 `OperationCanceledException`, 저장 후 열기 실패는 저장 경로를 포함한 `InvalidOperationException`으로 전달합니다. Excel이 연결 앱이면 열 때 Office 인증이 영향을 줄 수 있습니다.

**변경 전**

```csharp
public void ShowExcel()
{
    app.Visible = true;
}
```

**변경 후**

```csharp
public void ShowExcel()
{
    if (System.Threading.Thread.CurrentThread.GetApartmentState() != System.Threading.ApartmentState.STA)
        throw new InvalidOperationException("ShowExcel은 STA UI 스레드에서 호출하세요.");

    SaveAndOpen(ChoosePath, path => System.Diagnostics.Process.Start(
        new System.Diagnostics.ProcessStartInfo(path) { UseShellExecute = true }));
}

private static string ChoosePath()
{
    using (var dialog = new Forms.SaveFileDialog
    {
        Title = "새 파일 이름을 선택하세요 (기존 파일 보존)",
        Filter = "Excel 통합 문서 (*.xlsx)|*.xlsx",
        DefaultExt = "xlsx",
        FileName = "Map-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".xlsx",
        OverwritePrompt = false
    })
        return dialog.ShowDialog() == Forms.DialogResult.OK ? dialog.FileName : null;
}

// 저장 실패, 경로 선택 취소, 저장 후 열기 실패를 구별한다.
internal void SaveAndOpen(Func<string> choosePath, Action<string> open)
{
    if (!map.IsSaved)
    {
        string path = choosePath();
        if (string.IsNullOrWhiteSpace(path))
            throw new OperationCanceledException("저장을 취소했습니다.");
        SaveAs(path);
    }

    try
    {
        open(map.SavedPath);
    }
    catch (Exception error)
    {
        throw new InvalidOperationException("저장 완료, 열기 실패 " + map.SavedPath, error);
    }
}
```

## 실제 호출부에서 달라지는 점

기존에 `excel.ShowExcel();`만 호출했다면 STA 화면에서는 한 줄을 유지할 수 있습니다. 사용자가 먼저 저장 위치를 고르게 됩니다. 백그라운드에서 큰 맵을 생성한다면 다음 순서가 좋습니다.

1. UI에서 새 경로를 한 번 받습니다. 취소하면 작업을 시작하지 않습니다.
2. 작업 스레드에서 `Begin` → 기존 맵 루프 → `SaveAs`까지 순서대로 호출합니다. 모든 작업이 끝날 때까지 같은 객체에 다른 스레드로 접근하지 않습니다.
3. 저장이 성공한 경우에만 UI로 돌아와 같은 객체의 `ShowExcel()`을 호출합니다. 무인 운전이면 이 단계는 생략합니다. 저장 후 열기만 실패했다면 이미 생성된 파일을 안내합니다.

**첫 저장 시험** · 예제 네임스페이스를 사용하는 호출부의 메서드 안에 붙입니다. 두 셀의 값, 배경색, 자리수, 병합, 흰 테두리를 확인합니다.

```csharp
var excel = new LegacyReport.MassExcel();
excel.Begin(2);
excel.CellText(1, 1, "00017");
excel.CellMerge(1, 1, 1, 3);
excel.CellBackColor(1, 1, System.Drawing.Color.LightBlue);
excel.CellText(2, 1, -0.125m);
excel.SetFormat(2, 1, "0.000");
excel.CellBackColor(2, 1, System.Drawing.Color.LightGreen);
excel.CellBorder(2, 1);

string path = System.IO.Path.Combine(System.IO.Path.GetTempPath(),
    "Map-" + System.Guid.NewGuid().ToString("N") + ".xlsx");
excel.SaveAs(path);
System.Console.WriteLine(path);
```

## 그 밖의 COM 사용처 찾기

아래는 업무 코드에 있을 수 있는 **추가 패턴**입니다. 오른쪽 코드는 `MassExcel` 내부에서 사용합니다. 필드형의 외부 공개 함수는 앞의 9개뿐입니다. 기존 함수가 더 있으면 해당 함수 안에서 `map`을 호출합니다. 기존 호출자에게 자동으로 118개 함수가 공개되지는 않습니다.

| 기존 COM 코드 또는 검색어 | 필드형으로 바꾸는 예 | 주의점 |
|---|---|---|
| `Cells[r,c].Value2` 읽기 | `map.GetValue(r, c)` | 작성 중 값입니다. 수식은 식 자체를 반환합니다. |
| `ClearContents()` 한 셀 | `map.CellBlank(r, c)` | 서식을 유지합니다. |
| `Clear()` 한 셀 | `map.CellClear(r, c)` | 병합은 먼저 해제합니다. |
| `Font.Name`, `Size`, `Bold` | `map.CellFont(r, c, "맑은 고딕", 10, "17324D", true)` | 글자색은 RGB 6자리입니다. |
| `HorizontalAlignment` | `map.CellAlign(r, c, ExcelMapInline.Align.Center)` | 수직 정렬 기본값은 가운데입니다. |
| `WrapText = true` | `map.WrapText(r, c)` | 행 높이는 따로 확인합니다. |
| `Borders[xlEdgeBottom]` | `map.CellEdge(r, c, "bottom", ExcelMapInline.Line.Double, "17324D")` | 한쪽 변만 설정합니다. |
| `UnMerge()` | `map.CellUnmerge(r, c)` | 병합에 속한 셀을 지정합니다. |
| `Rows[r].RowHeight` | `map.RowHeight(r, 18)` | 포인트 단위입니다. |
| `Columns[c].ColumnWidth` | `map.ColumnWidth(c, 12)` | 문자 폭 단위이며 AutoFit은 근사치입니다. |
| `Worksheets.Count`, 이름 열거 | `map.SheetCount()`, `map.SheetList()` | 이름 배열의 첫 원소는 인덱스 0입니다. |
| `Worksheets.Add()` | `map.SheetAdd("요약")` | 작업 대상이 새 시트로 이동합니다. |
| `sheet = work.Worksheets[1]` | `map.SheetSelect(1)` | 시트 번호는 1부터 시작합니다. |
| `sheet.Activate()` | `map.SheetActivate("Map")` | 파일을 열 때 표시할 탭입니다. 작업 대상은 별도로 선택합니다. |
| `sheet.Name = "결과"` | `map.SheetRename("Map", "결과")` | 시트 간 수식이 있으면 제한됩니다. |
| `ActiveWindow.DisplayGridlines` | `map.GridLines(false)` | 현재 시트의 눈금선입니다. |
| `FreezePanes` | `map.Freeze(1, 0)` | 첫 행을 고정합니다. |
| `sheet.PageSetup.PrintArea` | `map.SetPrintArea("A1:AE32")` | 현장 프린터에서 미리보기를 확인합니다. |
| `Cells[r,c].Formula` | `map.CellFormula(r, c, "SUM(A2:A8)")` | 신뢰하는 수식만 입력합니다. 실시간 계산은 지원하지 않습니다. |
| `app.Ready`, `work.Saved` | `map.State`, `map.IsSaved`, `map.SavedPath` | 작성기 상태입니다. Excel 인증·프로세스 상태와는 다릅니다. |
| `Workbooks.Open` 후 수정 | `ExcelMapWriter.UpdateTemplate(...)` | 일반 XLSX의 일부 셀만 새 파일로 수정합니다. [예제](GUIDE.md)를 확인하세요. |
| `app.Quit()`, `ReleaseComObject`, `ScreenUpdating` | 새 저장 경로의 해당 COM 처리 제거 | 다른 기능에서 여전히 사용하는 COM 정리 코드는 유지합니다. |

## 교체 시험과 원복

전용 필드형 ZIP을 전부 풀고 PowerShell에서 아래 명령을 실행합니다. 저장소에서는 `examples\InlineOpenXml` 폴더에서 실행합니다. 기존 `Inline.sln`과 `Test.cmd`는 상속형을 빌드하므로 **필드형은 Test-Field.ps1**로 확인합니다.

```powershell
.\Test-Field.ps1
.\Test-Field.ps1 -Maps 900
```

- 기존 COM 예제에 맞춰 EXE를 컴파일한 후 새 DLL만 연결합니다. EXE 해시, 저장 및 실패 복구를 확인합니다. `Verified output` 경로의 `maps.xlsx`, `inspection.xlsx`, `retry.xlsx`를 확인하세요. `Field/Check.cs`는 테스트 전용입니다.
- 900개 시험은 가로 3개씩 300줄입니다. 433,800개 값 셀과 제목 병합 900개를 독립 대조했고 Excel에서 측정값 432,900개를 읽었습니다. 파일 선택과 열기 실패는 대체 함수로 시험했습니다. 실제 저장창·기본 앱·RDP 사용 환경은 현장에서 확인하세요.
- 교체 전 EXE·DLL·config를 한 세트로 보관합니다. 별도 시험 폴더에서 기존 정상 결과와 맵 방향, 첫·마지막 좌표, 수치, 색상, 합계, 병합, 인쇄 결과를 대조합니다. 차이가 있으면 보관한 세트로 복원합니다.
