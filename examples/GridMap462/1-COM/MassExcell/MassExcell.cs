using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using MapLab;

// 호출자는 (열 X, 행 Y), 내부 작성기는 (행 Y, 열 X) 순서다.
// 한 인스턴스로 한 문서를 만들고, 다음 작업은 excelopen()으로 시작한다.
public sealed class MassExcell : IDisposable
{
    private ComEngine session;
    private MapBook book;
    private Sheet sheet;
    private readonly Dictionary<int, int> widths = new Dictionary<int, int>();
    private int endX, endY, width = 2, height = 14;
    private bool fit, requested;
    private readonly Action<string> launch;
    public string SavedPath { get; private set; }
    public string DefaultFilePath { get; private set; }
    public Func<string, string> GetTempatefolder { get; set; } =
        name => Path.Combine(Path.GetTempPath(), "ExcelMapLab", name);
    public string FontName { get; set; } = "맑은 고딕";
    public int FontSize { get; set; } = 10;
    public int Written { get; private set; }

    public MassExcell() : this(path => Process.Start(new ProcessStartInfo(path) { UseShellExecute = true })) { }
    public MassExcell(Action<string> open) { launch = open ?? throw new ArgumentNullException(nameof(open)); }

    public void excelopen() => ExcelOpen();
    public void ExcelOpen()
    {
        Dispose();
        string folder = GetTempatefolder("temp");
        if (String.IsNullOrWhiteSpace(folder)) throw new InvalidOperationException("임시 폴더가 비어 있습니다.");
        DefaultFilePath = Path.GetFullPath(folder);
        Directory.CreateDirectory(DefaultFilePath);
        session = ComEngine.OpenGrid();
        CheckedFile.RequireRuntime(Console.WriteLine);
        book = new MapBook();
        sheet = book.AddSheet("Map");
        endX = endY = Written = 0;
        widths.Clear();
        fit = requested = false;
        SavedPath = null;
    }
    public void Dispose()
    {
        session?.Dispose();
        session = null;
        book = null;
        sheet = null;
        SavedPath = null;
        Written = 0;
        requested = false;
        widths.Clear();
    }

    private void Editing()
    {
        if (sheet == null) throw new InvalidOperationException("먼저 excelopen()을 호출하세요.");
        if (SavedPath != null) throw new InvalidOperationException("이미 저장한 문서입니다.");
    }

    // 0을 기본 글꼴로 해석했다. 실제 코드의 글꼴표에 맞춰 이 부분만 변경한다.
    public void setfontall(int index)
    {
        Editing();
        if (index != 0 || Written != 0) throw new ArgumentException("그리기 전에 기본 글꼴 0을 지정하세요.");
    }
    public void setallwidthheight(int columnWidth, int rowHeight)
    {
        Editing();
        if (columnWidth < 1 || columnWidth > 255 || rowHeight < 1 || rowHeight > 409)
            throw new ArgumentOutOfRangeException("셀 폭과 높이");
        width = columnWidth;
        height = rowHeight;
    }
    public void IncludeArea(int lastX, int lastY)
    {
        Editing();
        if (lastX < 1 || lastX > 16384 || lastY < 1 || lastY > 1048576)
            throw new ArgumentOutOfRangeException("Excel 범위 초과");
        endX = Math.Max(endX, lastX);
        endY = Math.Max(endY, lastY);
    }
    public void setcellText(int x, int y, string text)
    {
        Editing();
        if (String.IsNullOrEmpty(text)) return;
        IncludeArea(x, y);
        sheet.CellText(y, x, text);
        sheet.CellFont(y, x, FontName, FontSize, "000000");
        Written++;
        // 열마다 모든 셀을 다시 훑지 않고 입력 도중 최대 너비를 구한다.
        int line = 0, longest = 0;
        foreach (char c in text)
        {
            if (c == '\n' || c == '\r') line = 0;
            else line += c > 255 ? 2 : 1;
            longest = Math.Max(longest, line);
        }
        int estimate = Math.Min(255, 2 + (int)Math.Ceiling(longest * FontSize / 10.0));
        if (!widths.TryGetValue(x, out int old) || old < estimate) widths[x] = estimate;
    }
    public void SetCellText(int x, int y, string text) => setcellText(x, y, text);
    public void SetFontAll(int index) => setfontall(index);
    public void SetAllWidthHeight(int columnWidth, int rowHeight) => setallwidthheight(columnWidth, rowHeight);
    public void SetCellBackColor(int x, int y, int argb)
    {
        Editing();
        Color color = Color.FromArgb(argb); // ToArgb() 결과는 OLE 색상이 아니다.
        if (color.A != 0) sheet.CellBackColor(y, x, color, Color.White);
    }
    public void SetCellBorder(int x, int y, Color color, int weight)
    {
        Editing();
        if (weight != 4) throw new ArgumentOutOfRangeException(nameof(weight), "예제는 굵기 4를 지원합니다.");
        sheet.CellBorder(y, x, Line.Thick, (color.ToArgb() & 0xffffff).ToString("X6"));
    }
    public void SetAutoFitColumn() { Editing(); fit = true; }
    public void SetCellSeclt(int x, int y) => SetCellSelect(x, y);
    public void SetCellSelect(int x, int y)
    {
        Editing();
        if (x != 1 || y != 1) throw new NotSupportedException("1·2번 예제의 시작 셀은 A1입니다.");
    }
    public void SaveAs(string path)
    {
        Editing();
        if (Written < 1) throw new InvalidDataException("저장할 값이 없습니다.");
        string full = Path.GetFullPath(path);
        for (int x = 1; x <= endX; x++)
            sheet.ColumnWidth(x, fit && widths.TryGetValue(x, out int w) ? Math.Max(width, w) : width);
        for (int y = 1; y <= endY; y++) sheet.RowHeight(y, height);
        // 첫 열에 색이 없을 수 있으므로 배경색 전체 필수 검사는 사용하지 않는다.
        sheet.ExpectCells(Written, false);
        if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
            throw new InvalidOperationException("Excel COM은 STA 스레드에서 실행하세요.");
        CheckedFile.Write(book, full, Console.WriteLine, "COM", tmp => session.SaveGrid(book, tmp));
        session.Dispose();
        session = null;
        SavedPath = full;
    }

    // 실제 Excel 프로세스의 현재 창 상태가 아니라 이번 작업의 열기 요청 성공 여부다.
    public bool getexcelvisible() => requested;
    public bool GetExcelVisible() => getexcelvisible();
    public void SetExcelVisible(bool visible) => setexcelvisible(visible);
    public void setexcelvisible() => setexcelvisible(true);
    public void setexcelvisible(bool visible)
    {
        if (!visible)
        {
            if (requested) throw new InvalidOperationException("이미 열린 외부 앱은 이 작성기로 숨길 수 없습니다.");
            return;
        }
        if (requested) return;
        if (SavedPath == null)
        {
            Editing();
            string file = "Map-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + "-" + Guid.NewGuid().ToString("N") + ".xlsx";
            SaveAs(Path.Combine(DefaultFilePath, file));
        }
        try { launch(SavedPath); requested = true; }
        catch (Exception e) { throw new InvalidOperationException("저장 완료, 열기 실패 " + SavedPath, e); }
    }
}
