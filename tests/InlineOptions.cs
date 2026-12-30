using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using LegacyReport;

// 시트 설정은 Excel 설치 여부와 무관하게 저장된 XML과 Office 2016 스키마로 확인한다.
internal static class InlineOptions
{
    static void Assert(bool ok, string name)
    {
        if (!ok)
            throw new InvalidDataException("시트 옵션 시험 실패 " + name);
    }

    static void Reject(Action run)
    {
        try
        {
            run();
        }
        catch (ArgumentException) { return; }
        throw new InvalidOperationException("잘못된 시트 설정을 허용했습니다.");
    }

    internal static void Run(string dir)
    {
        var app = new MassExcel();
        app.Begin();
        app.CellText(1, 1, "구분");
        app.CellText(1, 2, "측정");
        app.CellText(2, 1, "합격");
        app.CellText(2, 2, 12.3m);
        app.CellText(3, 1, "재검");
        app.CellText(3, 2, -7.25m);

        Reject(() => app.Zoom(401));
        Reject(() => app.SetPrintArea("XFE1"));
        Reject(() => app.AutoFilter("C5:A1"));
        Reject(() => app.ValidateList("A2:A3", "A,B"));
        Reject(() => app.ValidateList("A2:A3", new string('A', 256)));
        Reject(() => app.HeaderFooter(new string('x', 256), ""));
        Reject(() => app.PageMargins(double.NaN, 1, 1, 1, 1, 1));
        Reject(() => app.TabColor("abcdef00"));
        Reject(() => app.PageBreak(1048576));
        Reject(() => app.ColumnPageBreak(16384));
        Reject(() => app.ActiveCell(0, 1));
        Reject(() => app.Freeze(1048576, 0));

        app.TabColor("112233");
        app.GridLines(false);
        app.ShowHeaders(false);
        app.ActiveCell(3, 2);
        app.FirstVisible(2, 2);
        app.Zoom(125);
        app.Freeze(1, 1);
        app.SheetProtect(true);
        app.AutoFilter("a1:b3");
        app.ValidateList("$A$2:$A$3", "합격", "재검");
        app.ColorScale("B2:B3", "aa0000", "00bb00");
        app.SetPrintArea("a1:b3");
        app.RepeatRows(1, 1);
        app.PageSetup(true, true, 1, 0);
        app.PageMargins(0.4, 0.5, 0.6, 0.7, 0.2, 0.3);
        app.HeaderFooter("&C검사 결과", "&R&P/&N");
        app.PrintGridLines(true);
        app.SheetAdd("수동 쪽 나누기");
        app.CellText(1, 1, "A");
        app.CellText(10, 8, "B");
        app.SheetActivate("수동 쪽 나누기");
        app.FirstVisible(2, 3);
        app.PageSetup(false, false, 0, 0);
        app.PageBreak(8);
        app.PageBreak(5);
        app.PageBreak(5); // 중복 제거와 오름차순 확인
        app.ColumnPageBreak(3);
        string path = Path.Combine(dir, "Options.xlsx");
        app.SaveAs(path);

        using (var doc = SpreadsheetDocument.Open(path, false))
        {
            var failures = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2016)
                .Validate(doc).Take(3).ToArray();
            Assert(failures.Length == 0, string.Join(" / ", failures.Select(e => e.Description + " " + e.Path?.XPath)));
            XNamespace n = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            var wb = doc.WorkbookPart;
            XElement data;
            using (var input = wb.GetStream())
                data = XElement.Load(input);
            Assert((int)data.Descendants(n + "workbookView").Single().Attribute("activeTab") == 1, "둘째 시트 활성화");
            var defined = data.Descendants(n + "definedName");
            Assert(defined.Any(e => (string)e.Attribute("name") == "_xlnm.Print_Area" &&
                (int)e.Attribute("localSheetId") == 0 && e.Value.EndsWith("!$A$1:$B$3")), "인쇄 범위");
            Assert(defined.Any(e => (string)e.Attribute("name") == "_xlnm.Print_Titles" &&
                (int)e.Attribute("localSheetId") == 0 && e.Value.EndsWith("!$1:$1")), "인쇄 반복 행");
            var pages = data.Descendants(n + "sheet").Select(s =>
            {
                using (var source = wb.GetPartById((string)s.Attribute(r + "id")).GetStream())
                    return XElement.Load(source);
            }).ToArray();
            var sheet = pages[0];
            var view = sheet.Descendants(n + "sheetView").Single();
            Assert(!(bool)view.Attribute("tabSelected") &&
                (bool)pages[1].Descendants(n + "sheetView").Single().Attribute("tabSelected"), "선택 탭");
            Assert((int)view.Attribute("zoomScale") == 125 && !(bool)view.Attribute("showGridLines") &&
                !(bool)view.Attribute("showRowColHeaders"), "화면 배율과 눈금선");
            Assert((string)view.Element(n + "pane").Attribute("topLeftCell") == "B2" &&
                (string)view.Element(n + "selection").Attribute("activeCell") == "B3", "틀 고정과 선택 위치");
            Assert((string)sheet.Descendants(n + "tabColor").Single().Attribute("rgb") == "FF112233", "탭 색");
            Assert((bool)sheet.Element(n + "sheetProtection").Attribute("sheet"), "보호");
            Assert((string)sheet.Element(n + "autoFilter").Attribute("ref") == "A1:B3", "필터");
            Assert(sheet.Descendants(n + "formula1").Single().Value == "\"합격,재검\"", "목록");
            Assert(sheet.Descendants(n + "color").Select(e => (string)e.Attribute("rgb"))
                .SequenceEqual(new[] { "FFAA0000", "FF00BB00" }), "조건부 색상");
            var page = sheet.Element(n + "pageSetup");
            Assert((int)page.Attribute("paperSize") == 9 && (string)page.Attribute("orientation") == "landscape" &&
                (int)page.Attribute("fitToWidth") == 1 && (int)page.Attribute("fitToHeight") == 0, "가로 A4");
            Assert((double)sheet.Element(n + "pageMargins").Attribute("left") == 0.4 &&
                (bool)sheet.Element(n + "printOptions").Attribute("gridLines") &&
                sheet.Descendants(n + "oddFooter").Single().Value == "&R&P/&N", "여백과 바닥글");
            Assert((string)pages[1].Descendants(n + "sheetView").Single().Attribute("topLeftCell") == "C2" &&
                pages[1].Element(n + "sheetProtection") == null, "시트별 설정");
            Assert(pages[1].Element(n + "rowBreaks").Elements(n + "brk").Select(e => (int)e.Attribute("id"))
                .SequenceEqual(new[] { 5, 8 }) && (int)pages[1].Element(n + "colBreaks")
                .Element(n + "brk").Attribute("id") == 3, "수동 쪽 나누기");
        }
        Console.WriteLine("PASS sheet options / Office 2016 schema, view, protection, validation, print");
    }
}
