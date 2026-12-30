using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using LegacyReport;
using ExcelMapInline;

internal static class InlineSuite
{
    static void Check(bool ok, string message)
    {
        if (!ok)
            throw new InvalidDataException(message);
    }
    static void Reject<T>(Action action) where T : Exception
    {
        try
        {
            action();
        }
        catch (T) { return; }
        throw new Exception("예상 예외 없음 " + typeof(T).Name);
    }

    // 기존 버퍼 직접 사용 방식과 3번 전용 API의 호환성도 함께 검사한다.
    static void Direct(string dir)
    {
        var writer = new ExcelMapWriter(message => { });
        writer.BeginSheet("원본");
        writer.Sheet.ExpectCells(1, true);
        writer.Sheet.CellText(1, 1, 42);
        writer.SetFormat(1, 1, "0");
        writer.CellBackColor(1, 1, "EFFAFF");
        writer.SetRangeSize(1, 1, 1, 1, 30, 30);
        writer.AddSheet("복사");
        writer.SelectSheet(1);
        Check(writer.CurrentSheetName == "원본", "시트 번호");
        writer.SelectSheet("복사");
        writer.CellText(1, 1, "00017");
        Reject<ArgumentException>(() => writer.CellNumber(2, 1, 1234567890123456m));
        Reject<ArgumentOutOfRangeException>(() => writer.CellText(0, 1, "위치"));
        Reject<ArgumentException>(() => writer.SheetAdd("a/b"));
        Check(writer.SaveAs(Path.Combine(dir, "direct.xlsx")) == writer.FilePath, "저장 결과");
        var libs = typeof(MassExcel).Assembly.GetReferencedAssemblies().Select(a => a.Name).ToList();
        Check(!libs.Contains("MapLab.Core") && !libs.Contains("ClosedXML") &&
            libs.Count(n => n.StartsWith("DocumentFormat.OpenXml", StringComparison.Ordinal)) == 2,
            "통합 DLL 참조");
        Console.WriteLine("PASS direct source, aliases, bounds, DLLs");
    }

    static void Recovery(string dir)
    {
        var e = new MassExcel();
        Check(!e.IsInitialized && e.State == JobState.Idle, "초기 상태");
        e.Begin(2);
        e.CellText(1, 1, "0001");
        e.CellBackColor(1, 1, Color.Red);
        e.CellBackColor(1, 1, Color.Blue);
        e.CellText(2, 1, 0m);
        e.CellBackColor(1, 2, "123456");
        e.CellBlank(2, 2);
        e.CellBorder(2, 2);
        var path = Path.Combine(dir, "retry.xlsx");
        Reject<InvalidDataException>(() => e.SaveAs(path));
        Check(!File.Exists(path) && e.LastErrorCell == "Map!A2" && e.IsModified, "누락 위치");
        e.CellBackColor(2, 1, Color.Red);
        Reject<InvalidOperationException>(() => e.CellText(1, 1, "conflict"));
        e.SetValue(1, 1, "0002");
        e.SetValue(3, 1, 20m);
        e.CellClear(3, 1);
        string taken = Path.Combine(dir, "six.xlsx");
        byte[] original = File.ReadAllBytes(taken);
        Reject<IOException>(() => e.SaveAs(taken));
        Check(e.State == JobState.Failed && e.LastErrorCode != 0 && original.SequenceEqual(File.ReadAllBytes(taken)), "충돌 보호");
        Check(e.GetStyle(1, 1, "fill") == "0000FF" && (string)e.GetValue(1, 1) == "0002", "버퍼 유지");
        bool reentryBlocked = false;
        Action<int> cancel = n =>
        {
            if (n >= 65)
            {
                try
                {
                    e.CellClear(2, 1);
                }
                catch (InvalidOperationException) { reentryBlocked = true; }
                e.Cancel();
            }
        };
        e.ProgressChanged += cancel;
        Reject<OperationCanceledException>(() => e.SaveAs(path));
        Check(!File.Exists(path) && e.State == JobState.Cancelled && reentryBlocked, "취소와 재진입");
        e.ProgressChanged -= cancel;
        e.SaveAs(path);
        Check(e.IsSaved && e.Progress == 100 && e.SavedPath == path && !e.IsModified && e.LastErrorCode == 0, "재저장");
        Check(!Directory.GetFiles(dir, ".*.xlsx").Any(), "미완성 파일");
        Reject<InvalidOperationException>(() => e.ShowExcel(() => null, _ => throw new IOException("viewer unavailable")));
        Check(e.IsSaved && e.LastErrorStage == "Open" && File.Exists(e.SavedPath), "표시 오류와 저장 성공 분리");
        e.Begin();
        e.CellText(1, 1, 1m);
        Reject<OperationCanceledException>(() => e.ShowExcel(() => null, _ => { }));
        string opened = null;
        e.ShowExcel(() => Path.Combine(dir, "shown.xlsx"), name => opened = name);
        Check(File.Exists(opened) && e.IsSaved, "경로 선택 재시도");
        Console.WriteLine("PASS 1,4 / retry, conflict, validation, cancellation, state");
    }

    static void Tabs(string dir)
    {
        var x = new MassExcel();
        x.Begin();
        x.CellText(1, 1, "원본");
        x.CellMerge(1, 1, 1, 3);
        x.SheetCopy("Map", "Temp");
        x.SheetSelect(2);
        x.CellUnmerge(1, 2);
        x.SetValue(1, 1, "복사");
        x.SheetRename("Temp", "검사");
        x.SheetMove("검사", 1);
        x.SheetAdd("삭제");
        x.SheetDelete("삭제");
        Check(x.SheetCount() == 2 && x.SheetList().SequenceEqual(new[] { "검사", "Map" }) && x.SheetExists("map"), "시트 목록");
        x.SheetSelect("Map");
        Check((string)x.GetValue(1, 1) == "원본" && x.MergedRanges().Single() == "A1:C1", "복사 독립성");
        x.SheetHide("검사");
        Reject<InvalidOperationException>(() => x.SheetHide("Map"));
        Reject<ArgumentException>(() => x.SheetAdd("map"));
        x.SheetShow("검사");
        x.SheetActivate("검사");
        x.SheetHide("Map", true);
        Check(x.CurrentSheetName == "Map" && x.CurrentSheetIndex == 2 && x.ActiveSheetName == "검사" &&
            x.SheetVisibility("Map") == "veryHidden", "작업 대상과 열기 탭");
        x.SheetSelect(1);
        x.SheetReference(2, 1, "Map", 1, 1);
        Reject<InvalidOperationException>(() => x.SheetDelete("Map"));
        x.WorkbookProtect(true);
        x.SaveAs(Path.Combine(dir, "tabs.xlsx"));
        Console.WriteLine("PASS 3 / worksheets, selection, visibility, protection");
    }

    static void Layout(string dir)
    {
        var x = new MassExcel();
        x.Begin();
        x.CellText(1, 1, "B");
        x.CellNumber(1, 2, 2);
        x.CellText(2, 1, "A");
        x.CellNumber(2, 2, 1);
        x.SortRows(1, 2, 2);
        Check((string)x.GetValue(1, 1) == "A", "행 단위 정렬");
        x.CopyRange(1, 1, 2, 2, 3, 1);
        x.InsertRows(2);
        x.InsertColumns(2);
        Check(x.UsedRange() == "A1:C5" && (decimal)x.GetValue(5, 3) == 2, "삽입");
        x.DeleteRows(2);
        x.DeleteColumns(2);
        Check(x.UsedRange() == "A1:B4" && x.LastRow() == 4 && x.LastColumn() == 2, "삭제");
        x.CellDate(5, 1, new DateTime(2025, 3, 4, 16, 30, 0));
        x.CellBoolean(5, 2, true);
        x.CellText(6, 1, "두 줄\n테스트");
        x.WrapText(6, 1);
        x.FitTextColumn(1, 10, 25);
        x.AutoRowHeight(6);
        x.SetRowHeight(1, 21);
        x.SetColumnWidth(2, 14);
        x.RowHide(4);
        x.ColumnHide(5);
        x.CellText(7, 1, "=2+3");
        x.CellText(8, 1, "  ");
        x.CellText(9, 1, "");
        x.CountIf(1, 3, 1, 2, 4, 2, ">1");
        x.SumIf(2, 3, 1, 2, 4, 2, ">1", 1, 2);
        x.CellFormula(3, 3, "B1+B2");
        int i = 4;
        foreach (var fn in new[] { "SUM", "AVERAGE", "MIN", "MAX", "COUNT" })
            x.CellAggregate(i++, 3, fn, 1, 2, 4, 2);
        Reject<InvalidOperationException>(() => x.InsertRows(1));
        Reject<ArgumentException>(() => x.CellFormula(1, 4, "[Other.xlsx]Sheet!A1"));
        x.SaveAs(Path.Combine(dir, "layout.xlsx"));
        Console.WriteLine("PASS 2,6 / sizes, sorting, editing ranges and formulas");
    }

    // 한 줄에 3개씩 그리는 실제 사용 예제. 안쪽은 가는 선, 외곽만 굵은 선이다.
    static void Maps(string dir)
    {
        var x = new MassExcel();
        x.Begin(6 * 482);
        var colors = new[] { "F59C92", "FFF0BB", "ABDEC8" };
        int[] totals = new int[3];
        x.GridLines(false);
        x.Zoom(80);
        for (int m = 0; m < 6; m++)
        {
            int r = m / 3 * 35 + 1, c = m % 3 * 34 + 1;
            x.CellText(r, c, "검사 맵 " + (m + 1).ToString("00"));
            x.CellMerge(r, c, r, c + 30);
            x.RangeFill(r, c, r, c + 30, "16435A");
            x.CellFont(r, c, "맑은 고딕", 12, "FFFFFF", true);
            for (int y = 0; y < 31; y++)
                for (int z = 0; z < 31; z++)
                {
                    if (Math.Abs(y - 15) + Math.Abs(z - 15) > 15)
                        continue;
                    int row = r + y + 1, col = c + z;
                    x.CellNumber(row, col, ((17 * (m + 1) + 7 * z + 13 * y) % 100 - 50) / 10m);
                    x.NumberFormat(row, col, "0.0");
                    x.FontSize(row, col, 9);
                    x.CellBorder(row, col);
                }
            int[] counts = x.GradeMap(r + 1, c, r + 31, c + 30, new[] { -2m, 2m }, colors);
            for (int k = 0; k < 3; k++)
                totals[k] += counts[k];
            x.DiamondBorder(r + 1, c, 15, Line.Thick, "16435A");
            Check(x.GetStyle(r + 1, c + 15, "top") == "thick:16435A" && x.GetStyle(r + 1, c + 15, "bottom") == "thin:FFFFFF", "꼭짓점 외곽");
        }
        x.SetMapCellSize(36, 36);
        x.RowHeight(1, 26);
        x.RowHeight(36, 26);
        x.PageSetup(true, true, 1, 2);
        x.SetPrintArea("A1:CU67");
        x.PageBreak(34);
        x.SheetAdd("등급 요약");
        x.Legend(1, 1, new[] { "-2 미만", "-2 이상 2 미만", "2 이상" }, colors, totals);
        x.ColumnWidth(1, 24);
        x.ColumnWidth(2, 12);
        x.GridLines(false);
        x.AddChart("등급별 셀 수", "A1:A3", "B1:B3", 5, 1);
        x.SheetActivate("Map");
        Check(totals.Sum() == 2886, "등급 합계");
        x.SaveAs(Path.Combine(dir, "Diamond.xlsx"));
        x.Begin();
        x.CellNumber(1, 1, 1);
        var source = new Dictionary<string, decimal> { { "A1", 1m } };
        x.VerifyMeasurements(1, 1, 2, 2, source);
        source["A1"] = 2m;
        Reject<InvalidOperationException>(() => x.VerifyMeasurements(1, 1, 2, 2, source));
        Reject<InvalidOperationException>(() => x.CheckMap(1, 1, 1, 5));
        for (int r = 1; r <= 3; r++)
            for (int c = 1; c <= 3; c++)
                if (r != 2 || c != 2)
                    x.SetValue(r, c, 1);
        x.MapOutline(1, 1, 3, 3, Line.Thick, "123456", false);
        Check(x.GetStyle(1, 2, "bottom") == "none", "내부 구멍 제외");
        x.MapOutline(1, 1, 3, 3, Line.Thick, "123456", true);
        Check(x.GetStyle(1, 2, "bottom") == "thick:123456", "내부 구멍 포함");
        Console.WriteLine("PASS 5 / diamond outline, holes and grade counts");
    }
    static int Main(string[] args)
    {
        try
        {
            string dir = Path.GetFullPath(args[0]);
            Direct(dir);
            Recovery(dir);
            Tabs(dir);
            Layout(dir);
            Maps(dir);
            InlineFormat.Run(dir);
            InlineOptions.Run(dir);
            InlineExtras.Run(dir);
            foreach (var file in Directory.GetFiles(dir, "*.xlsx"))
            {
                using (var doc = SpreadsheetDocument.Open(file, false))
                {
                    var errors = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2016).Validate(doc).Take(3).ToList();
                    if (errors.Count != 0)
                        throw new InvalidDataException(file + " / " + String.Join(" | ", errors.Select(e => e.Description + " " + e.Path?.XPath)));
                }
            }
            Console.WriteLine("PASS all stages / schema on " + Directory.GetFiles(dir, "*.xlsx").Length + " workbooks");
            return 0;
        }
        catch (Exception e) { Console.Error.WriteLine(e); return 1; }
    }
}
