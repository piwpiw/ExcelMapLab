# Inline3 함수 목록

VS2017 · C# 7.3 · [한글 사용 예제](../examples/InlineOpenXml/GUIDE.md) · [메인으로](../README.md)

MassExcel은 ExcelMapWriter를 상속합니다. 기존 클래스에서 필드로 연결하는 경우 필요한 메서드를 직접 연결하세요. 행·열·시트 번호는 1부터 시작합니다. CellRichText의 문자열 시작 위치는 0부터 셉니다.

## 상태와 이벤트

- 작업 상태는 State, IsInitialized, IsWorkbookCreated, IsModified, IsSaving, IsSaved로 확인합니다.
- Progress와 ProgressChanged는 저장 진행률을 제공합니다. 저장 위치는 SavedPath 또는 FilePath입니다.
- 최근 처리 위치는 CurrentRow, CurrentColumn입니다. 저장 실패 시 LastErrorStage, LastErrorCode, LastErrorMessage, LastErrorCell을 확인합니다.
- 작업 시트는 CurrentSheetName과 CurrentSheetIndex, 처음 열릴 탭은 ActiveSheetName입니다. 보호 여부는 IsSheetProtected, IsWorkbookProtected로 확인합니다.

## 작업 시작, 시트 관리, 템플릿과 첨부 요소

[Book.cs](../src/Inline3/Book.cs)

```csharp
void Cancel();
void Begin();
void Begin(int expectedCells);
void BeginSheet(string name);
void ExpectCells(int count, bool requireBackground = false);
void WorkbookProtect(bool enabled);
int SheetCount();
string[] SheetList();
bool SheetExists(string name);
void SheetAdd(string name);
void AddSheet(string name);
void SheetSelect(string name);
void SheetSelect(int number);
void SelectSheet(string name);
void SelectSheet(int number);
void SheetActivate(string name);
void SheetRename(string name, string next);
void SheetCopy(string source, string dest);
void SheetMove(string name, int number);
void SheetDelete(string name);
string SheetVisibility(string name);
void SheetHide(string name, bool veryHidden = false);
void SheetShow(string name);
void AddImage(string file, int row, int col, int width, int height);
void AddChart(string title, string categories, string values, int row, int col);
void AddLink(int row, int col, string url);
void AddNote(int row, int col, string text);
static string[] TemplateSheets(string path);
static IDictionary<string, object> ReadTemplate(string path, string sheetName, params string[] addresses);
static void UpdateTemplate(string source, string output, string sheetName, IDictionary<string, object> updates);
```

## 데이터 입력, 조회, 수식과 병합

[Cells.cs](../src/Inline3/Cells.cs)

```csharp
object GetValue(int r, int c);
string GetStyle(int r, int c, string property);
int LastRow();
int LastColumn();
string UsedRange();
void CellText(int r, int c, string text);
void CellText(int r, int c, int value);
void CellText(int r, int c, decimal value);
void CellNumber(int r, int c, decimal value);
void CellBoolean(int r, int c, bool value);
void CellDate(int r, int c, DateTime value);
void SetValue(int r, int c, object value);
void CellBlank(int r, int c);
void CellClear(int r, int c);
void CellFormula(int r, int c, string expression);
void CellAggregate(int r, int c, string fn, int r1, int c1, int r2, int c2);
void CountIf(int r, int c, int r1, int c1, int r2, int c2, string criterion);
void SumIf(int r, int c, int r1, int c1, int r2, int c2, string criterion, int sumRow, int sumCol);
void SheetReference(int r, int c, string name, int row, int col);
void CellMerge(int r, int c, int endR, int endC);
string[] MergedRanges();
void CellUnmerge(int row, int col);
```

## 글꼴, 정렬, 테두리와 범위 서식

[Formatting.cs](../src/Inline3/Formatting.cs)

```csharp
void CellBackColor(int r, int c, Color color);
void CellBackColor(int r, int c, Color fg, Color background);
void CellBackColor(int r, int c, string rgb);
void ClearFill(int r, int c);
void SetFormat(int r, int c, string format);
void NumberFormat(int r, int c, string code);
void CellFont(int r, int c, string name, double size, string rgb, bool bold = false, bool italic = false, bool underline = false);
void FontName(int r, int c, string name);
void FontSize(int r, int c, double size);
void FontColor(int r, int c, string rgb);
void FontBold(int r, int c, bool enabled = true);
void FontItalic(int r, int c, bool enabled = true);
void FontUnderline(int r, int c, bool enabled = true);
void FontStrike(int r, int c, bool enabled = true);
void FontScript(int r, int c, string script);
void CellRichText(int r, int c, string text, int start, int length, string rgb);
void CellAlign(int r, int c, Align horizontal, Vertical vertical = Vertical.Center);
void WrapText(int r, int c, bool wrap = true);
void ShrinkToFit(int r, int c, bool enabled = true);
void Indent(int r, int c, int level);
void RotateText(int r, int c, int angle);
void CellLocked(int r, int c, bool locked = true);
void CellBorder(int r, int c);
void CellBorder(int r, int c, Line line, string rgb);
void CellEdge(int r, int c, string side, Line line, string rgb);
void RangeBorder(int r, int c, int endR, int endC, Line line, string rgb, bool inside = false);
void RangeInsideBorder(int r, int c, int endR, int endC, Line line, string rgb);
void MergedBorder(int r, int c, Line line, string rgb);
void RangeFill(int r, int c, int endR, int endC, string rgb);
void RangeFont(int r, int c, int endR, int endC, string name, double size, string rgb, bool bold = false, bool italic = false, bool underline = false);
void RangeFormat(int r, int c, int endR, int endC, string code);
```

## 행·열 편집, 맵 검증과 등급

[Layout.cs](../src/Inline3/Layout.cs)

```csharp
void RowHeight(int r, double value);
void ColumnWidth(int c, double value);
void SetRowHeight(int r, double value);
void SetColumnWidth(int c, double value);
void RowHide(int r, bool hide = true);
void ColumnHide(int c, bool hide = true);
void SetRangeSize(int r, int c, int endR, int endC, int widthPixels, int heightPixels);
void SetMapCellSize(int widthPixels, int heightPixels);
void FitTextColumn(int c, int minimum = 1, int maximum = 255);
void AutoRowHeight(int r);
void InsertRows(int first, int count = 1);
void DeleteRows(int first, int count = 1);
void InsertColumns(int first, int count = 1);
void DeleteColumns(int first, int count = 1);
void CopyRange(int r, int c, int endR, int endC, int toRow, int toCol);
void SortRows(int first, int last, int keyColumn, bool ascending = true);
void CheckMap(int top, int left, int radius, int expectedCount);
void DiamondBorder(int top, int left, int radius, Line line, string rgb);
void MapOutline(int r, int c, int endR, int endC, Line line, string rgb, bool includeHoles = true);
int[] GradeMap(int r, int c, int endR, int endC, decimal[] thresholds, string[] colors);
void VerifyMeasurements(int r, int c, int endR, int endC, IDictionary<string, decimal> source);
void Legend(int row, int col, string[] labels, string[] colors, int[] counts);
```

## 보기, 필터, 보호와 인쇄

[SheetOptions.cs](../src/Inline3/SheetOptions.cs)

```csharp
void GridLines(bool visible);
void ShowHeaders(bool visible);
void Zoom(int percent);
void TabColor(string rgb);
void SheetProtect(bool enabled);
void Freeze(int rows, int columns);
void FirstVisible(int row, int column);
void ActiveCell(int row, int column);
void AutoFilter(string range);
void SetPrintArea(string range);
void RepeatRows(int first, int last);
void ColorScale(string range, string lowRgb, string highRgb);
void ValidateList(string range, params string[] choices);
void PageSetup(bool landscape, bool a4, int fitWidth, int fitHeight);
void PageMargins(double left, double right, double top, double bottom, double header, double footer);
void HeaderFooter(string header, string footer);
void PrintGridLines(bool visible);
void PageBreak(int afterRow);
void ColumnPageBreak(int afterColumn);
```

## 저장

[Output.cs](../src/Inline3/Output.cs)

ExcelMapWriter.SaveAs는 성공한 절대 경로를 반환합니다. MassExcel.SaveAs는 기존 void 반환형을 유지하므로 SavedPath를 읽으세요.

```csharp
string SaveAs(string path);
```

## 기존 인터페이스의 저장 및 열기

[MassExcel.cs](../examples/InlineOpenXml/After/MassExcel.cs)

```csharp
new void SaveAs(string path);
void ShowExcel();
void ShowExcel(Func<string> choosePath, Action<string> open);
```
