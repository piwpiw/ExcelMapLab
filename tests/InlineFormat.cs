using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using ExcelMapInline;
using LegacyReport;

internal static class InlineFormat
{
    static void Check(bool ok, string message)
    {
        if (!ok)
            throw new InvalidDataException("서식 불일치 " + message);
    }

    static void Reject(Action write)
    {
        try
        {
            write();
        }
        catch (ArgumentException) { return; }
        throw new InvalidDataException("잘못된 서식을 거부해야 합니다.");
    }

    internal static void Run(string dir)
    {
        var x = new MassExcel();
        x.Begin();
        x.CellText(1, 1, "검사 결과");
        x.CellMerge(1, 1, 1, 4);
        x.MergedBorder(1, 2, Line.Thick, "034152");
        x.RangeFill(1, 1, 1, 4, "236765");
        x.CellFont(1, 1, "맑은 고딕", 11, "ffffff", true, true, true);
        x.FontSize(1, 1, 13.5);
        Check(x.GetStyle(1, 1, "font") == "맑은 고딕" && x.GetStyle(1, 1, "bold") == "True"
            && x.GetStyle(1, 1, "color") == "FFFFFF" && x.GetStyle(1, 1, "size") == "13.5", "글꼴 유지");
        Check(x.GetStyle(1, 2, "left") == "none" && x.GetStyle(1, 4, "right") == "thick:034152", "병합 테두리");

        x.CellRichText(2, 1, "A불량B", 1, 2, "DE1528");
        x.CellText(2, 2, "단위");
        x.FontName(2, 2, "Arial");
        x.FontColor(2, 2, "082739");
        x.FontBold(2, 2);
        x.FontItalic(2, 2);
        x.FontUnderline(2, 2);
        x.FontStrike(2, 2);
        x.FontScript(2, 2, "superscript");
        x.CellAlign(2, 2, Align.Left, Vertical.Top);
        x.Indent(2, 2, 1);
        x.WrapText(2, 2);
        x.RotateText(2, 2, -45);
        x.CellText(2, 3, "축소");
        x.FontScript(2, 3, "subscript");
        x.ShrinkToFit(2, 3);
        x.CellLocked(2, 3, false);
        x.CellText(2, 4, "교차");
        x.CellEdge(2, 4, "diagonalUp", Line.Double, "DE1528");
        x.CellEdge(2, 4, "diagonalDown", Line.Double, "DE1528");
        Reject(() => x.CellEdge(2, 4, "diagonalDown", Line.Dotted, "123456"));

        // 내부 격자를 덮어써도 네 바깥쪽 선은 굵은 선으로 유지한다.
        x.RangeBorder(3, 1, 5, 4, Line.Thick, "115544");
        x.RangeInsideBorder(3, 1, 5, 4, Line.Dashed, "AA8822");
        x.RangeFont(3, 1, 5, 4, "Arial", 10.5, "090909");
        x.RangeFormat(3, 1, 5, 4, "0.000");
        x.RangeFill(3, 1, 5, 4, "#dff1e8");
        x.ClearFill(4, 1);
        x.CellBackColor(4, 2, Color.FromArgb(128, 0, 0, 0), Color.White);
        x.CellBackColor(4, 3, Color.Blue);
        x.CellBackColor(4, 3, "FF00FF");
        x.CellNumber(5, 4, 0.125m);
        Check(x.GetStyle(3, 1, "left") == "thick:115544" && x.GetStyle(3, 1, "bottom") == "dashed:AA8822"
            && x.GetStyle(5, 4, "bottom") == "thick:115544", "내부선과 외곽선");
        Check(x.GetStyle(4, 1, "fill") == null && x.GetStyle(4, 2, "fill") == "7F7F7F"
            && x.GetStyle(4, 3, "fill") == "FF00FF", "배경색");
        Check(x.GetStyle(5, 4, "format") == "0.000", "숫자 서식");

        x.RangeBorder(6, 1, 6, 4, Line.Dotted, "000000", true);
        x.CellEdge(6, 2, "left", Line.None, null);
        x.CellBorder(6, 3, Line.Hair, "030303");
        x.CellBorder(6, 4);
        Check(x.GetStyle(6, 2, "left") == "none" && x.GetStyle(6, 2, "top") == "dotted:000000"
            && x.GetStyle(6, 4, "right") == "thin:FFFFFF", "개별 테두리");
        x.CellMerge(7, 1, 7, 2);
        x.CellUnmerge(7, 2);
        x.CellText(7, 2, "병합 해제");
        Reject(() => x.RotateText(1, 1, -91));
        Reject(() => x.RangeFill(1, 1, 1, 3, "ZZZZZZ"));
        Reject(() => x.FontSize(1, 1, double.NaN));
        Reject(() => x.CellRichText(8, 1, "AB", 1, 2, "000000"));
        Reject(() => x.RangeFont(2, 1, 1, 2, "Arial", 10, "000000"));

        string file = Path.Combine(dir, "format.xlsx");
        x.SaveAs(file);
        using (var doc = SpreadsheetDocument.Open(file, false))
        {
            var error = new OpenXmlValidator(FileFormatVersions.Office2016).Validate(doc).FirstOrDefault();
            if (error != null)
                throw new InvalidDataException(error.Path.XPath + " " + error.Description);
            var wb = doc.WorkbookPart;
            XElement ws, styles;
            using (var s = wb.WorksheetParts.Single().GetStream())
                ws = XElement.Load(s);
            using (var s = wb.WorkbookStylesPart.GetStream())
                styles = XElement.Load(s);
            XNamespace n = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var cells = ws.Descendants(n + "c").ToDictionary(e => (string)e.Attribute("r"));
            var formats = styles.Element(n + "cellXfs").Elements(n + "xf").ToArray();
            Func<string, XElement> style = addr => formats[(int)cells[addr].Attribute("s")];
            Func<string, XElement> font = addr => styles.Element(n + "fonts").Elements().ElementAt((int)style(addr).Attribute("fontId"));
            Func<string, XElement> border = addr => styles.Element(n + "borders").Elements().ElementAt((int)style(addr).Attribute("borderId"));
            Check((double)font("A1").Element(n + "sz").Attribute("val") == 13.5, "소수 크기");
            Check((string)font("B2").Element(n + "vertAlign").Attribute("val") == "superscript"
                && font("B2").Element(n + "strike") != null && font("B2").Element(n + "u") != null, "글자 속성");
            Check((int)style("B2").Element(n + "alignment").Attribute("textRotation") == 135, "글자 회전");
            Check((int)style("C2").Element(n + "alignment").Attribute("shrinkToFit") == 1
                && (int)style("C2").Element(n + "protection").Attribute("locked") == 0, "축소 및 잠금 해제");
            var runs = cells["A2"].Descendants(n + "r").ToArray();
            Check(runs.Length == 3 && runs[1].Value == "불량"
                && (string)runs[1].Descendants(n + "color").Single().Attribute("rgb") == "FFDE1528", "부분 강조");
            Check((int)border("D2").Attribute("diagonalUp") == 1 && (int)border("D2").Attribute("diagonalDown") == 1
                && (string)border("D2").Element(n + "diagonal").Attribute("style") == "double", "교차선");
            Check((string)border("A3").Element(n + "left").Attribute("style") == "thick"
                && (string)border("A3").Element(n + "bottom").Attribute("style") == "dashed", "외곽선");
            Check(cells["C4"].Element(n + "v") == null && (int)style("C4").Attribute("fillId") > 1, "빈 셀 서식");
        }
        Console.WriteLine("PASS InlineFormat");
    }
}
