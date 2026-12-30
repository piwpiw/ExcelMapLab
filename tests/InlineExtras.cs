using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using LegacyReport;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using X = DocumentFormat.OpenXml.Spreadsheet;

// 공개 예시에는 합성 데이터만 사용한다. 링크는 관계 정보만 검사하고 접속하지 않는다.
internal static class InlineExtras
{
    static void Require(bool success, string what)
    {
        if (!success)
            throw new InvalidDataException("부가 기능 확인 실패 " + what);
    }

    static void Rejected(Action action, string what)
    {
        try
        {
            action();
        }
        catch (Exception ex) when (ex is ArgumentException || ex is InvalidOperationException ||
                                   ex is InvalidDataException || ex is IOException)
        {
            return;
        }
        throw new Exception("거부되지 않은 입력 " + what);
    }

    static void Inspect(string file, bool edited)
    {
        using (var doc = SpreadsheetDocument.Open(file, false))
        {
            var validator = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2016);
            var first = validator.Validate(doc).FirstOrDefault();
            if (first != null)
                throw new InvalidDataException(first.Description + " " + first.Path?.XPath);
            var sheet = doc.WorkbookPart.WorksheetParts.Single();
            var cells = sheet.Worksheet.Descendants<X.Cell>().ToDictionary(c => c.CellReference.Value);
            Require(cells["A1"].InnerText == (edited ? "=문자열" : "가"), "문자열");
            Require(cells["A1"].CellFormula == null, "수식으로 해석하지 않음");
            Require(cells["B1"].InnerText == (edited ? "0.125" : "10"), "수치");
            Require(cells["B2"].InnerText == "20", "기존 셀 보존");
            if (edited)
                Require(cells["F9"].InnerText == "1" && cells["B3"].CellValue == null, "추가와 비우기");
            Require(cells["E1"].CellFormula.Text == "SUM(B1:B3)", "수식 보존");
            Require(sheet.HyperlinkRelationships.Single().Uri.Host == "example.com", "주소");
            Require(sheet.WorksheetCommentsPart.Comments.InnerText.Contains("검사 메모"), "메모");
            Require(sheet.VmlDrawingParts.Count() == 1 && sheet.DrawingsPart.ImageParts.Count() == 2, "도형");
            var chart = sheet.DrawingsPart.ChartParts.Single();
            using (var stream = chart.GetStream(FileMode.Open, FileAccess.Read))
            {
                var refs = XElement.Load(stream).Descendants().Where(x => x.Name.LocalName == "f").Select(x => x.Value).ToArray();
                Require(refs.SequenceEqual(new[] { "'Map'!$A$1:$A$3", "'Map'!$B$1:$B$3" }), "차트 참조");
            }
        }
    }

    internal static void Run(string dir)
    {
        string png = Path.Combine(dir, "mark.png"), jpg = Path.Combine(dir, "mark.jpg");
        string original = Path.Combine(dir, "Template.xlsx"), result = Path.Combine(dir, "Updated.xlsx");
        string invalid = Path.Combine(dir, "Rejected.xlsx");
        using (var bmp = new System.Drawing.Bitmap(8, 8))
        {
            bmp.SetPixel(4, 4, System.Drawing.Color.Blue);
            bmp.Save(png, System.Drawing.Imaging.ImageFormat.Png);
            bmp.Save(jpg, System.Drawing.Imaging.ImageFormat.Jpeg);
        }
        var x = new MassExcel();
        x.Begin();
        x.CellText(1, 1, "가");
        x.CellText(2, 1, "나");
        x.CellText(3, 1, "다");
        x.CellText(1, 2, 10m);
        x.CellText(2, 2, 20m);
        x.CellText(3, 2, 30m);
        x.CellText(1, 5, 60m);
        x.CellText(5, 1, "병합");
        x.CellMerge(5, 1, 5, 3);
        x.AddImage(png, 6, 1, 48, 48);
        x.AddImage(jpg, 6, 3, 48, 48);
        x.AddChart("측정값", "A1:A3", "$B$1:$B$3", 1, 7);
        x.AddNote(1, 1, "검사 메모");
        x.AddLink(2, 1, "https://example.com/");
        x.SaveAs(original);
        using (var doc = SpreadsheetDocument.Open(original, true))
        {
            var cell = doc.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants<X.Cell>()
                .Single(c => c.CellReference.Value == "E1");
            cell.CellFormula = new X.CellFormula("SUM(B1:B3)");
        }
        Inspect(original, false);
        byte[] before = File.ReadAllBytes(original);
        var edits = new Dictionary<string, object> { ["A1"] = "=문자열", ["B1"] = 0.125m, ["B3"] = null, ["F9"] = true };
        MassExcel.UpdateTemplate(original, result, "Map", edits);
        Inspect(result, true);
        Require(MassExcel.TemplateSheets(result).SequenceEqual(new[] { "Map" }), "원본 시트 목록");
        var read = MassExcel.ReadTemplate(result, "Map", "A1", "B1", "B3", "E1", "F9", "G10");
        Require((string)read["A1"] == "=문자열" && (decimal)read["B1"] == 0.125m && read["B3"] == null &&
            (string)read["E1"] == "=SUM(B1:B3)" && (bool)read["F9"] && read["G10"] == null, "원본 조회");
        Rejected(() => MassExcel.ReadTemplate(result, "Map", "A0"), "조회 주소");
        Rejected(() => MassExcel.UpdateTemplate(original, original, "Map", edits), "원본 덮어쓰기");
        foreach (string address in new[] { "B5", "E1", "XFE1", "A0" })
        {
            var change = new Dictionary<string, object> { [address] = "금지" };
            Rejected(() => MassExcel.UpdateTemplate(original, invalid, "Map", change), address);
            Require(!File.Exists(invalid), "실패 시 파일 생성 금지");
        }
        Require(before.SequenceEqual(File.ReadAllBytes(original)), "원본 유지");
        x.Begin();
        Rejected(() => x.AddLink(1, 1, "file:///example"), "로컬 파일 링크");
        x.Begin();
        Rejected(() => x.AddChart("오류", "A1:A2", "B1:B3", 1, 3), "다른 범위 길이");
        Console.WriteLine("PASS extras: template, chart, PNG/JPEG, note, link, schema and rejection checks");
    }
}
