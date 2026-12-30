// 공통 입력 오류와 OOXML 구조 검증을 실제 파일로 검사한다.
using System;
using System.IO;
using System.Linq;
using System.Drawing;
using MapLab;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
class Checks
{
    static int total;
    static void Assert(bool yes, string message)
    {
        if (!yes)
            throw new Exception(message);
        Console.WriteLine("PASS " + message);
        total++;
    }
    static void Reject<T>(string name, Action f) where T : Exception
    {
        bool error = false;
        try
        {
            f();
        }
        catch (T) { error = true; }
        Assert(error, name);
    }
    static int Main(string[] paths)
    {
        try
        {
            var b = new MapBook();
            var sheet = b.AddSheet("Test");
            Reject<ArgumentException>("sheet duplicate", () => b.AddSheet("test"));
            Reject<ArgumentException>("sheet forbidden", () => b.AddSheet("a:b"));
            Reject<ArgumentOutOfRangeException>("row zero", () => sheet.CellText(0, 2, 4));
            Reject<ArgumentOutOfRangeException>("max col", () => sheet.CellText(1, 16385, 1));
            Reject<ArgumentException>("precision", () => sheet.CellNumber(1, 1, 1234567890123456m));
            Reject<ArgumentException>("long text", () => sheet.CellText(1, 1, new string('x', 32768)));
            Reject<ArgumentException>("bad RGB", () => sheet.CellBackColor(1, 1, "ZZZZZZ"));
            sheet.CellText(1, 1, "000");
            sheet.CellMerge(1, 1, 1, 3);
            Reject<InvalidOperationException>("merge overlap", () => sheet.CellMerge(1, 2, 1, 4));
            Reject<InvalidOperationException>("interior write", () => sheet.CellText(1, 2, "bad"));
            Reject<InvalidOperationException>("duplicate value", () => sheet.CellText(1, 1, "new"));
            sheet.CellBackColor(1, 1, Color.FromArgb(128, 50, 120, 180), Color.White);
            Assert(sheet.Rows[1][1].Style.Fill == "98BBD9", "RGB blend");
            Reject<InvalidOperationException>("duplicate color", () => sheet.CellBackColor(1, 1, "AABBCC"));
            Reject<ArgumentException>("formula whitelist", () => sheet.CellAggregate(2, 1, "TEST", 1, 1, 1, 1));
            Reject<InvalidOperationException>("formula on text", () => sheet.CellAggregate(2, 1, "MAX", 1, 1, 1, 1));
            Assert(ComDiagnosis.Explain(unchecked((int)0x800A03EC), "").StartsWith("EXCEL_1004"), "generic HRESULT not licence");
            Assert(ComDiagnosis.Explain(unchecked((int)0x800A03EC), "라이선스가 만료").StartsWith("LICENSE_MESSAGE"), "explicit message");
            sheet.ExpectCells(2);
            Reject<InvalidOperationException>("incomplete counts", () => b.Prepare());
            foreach (string path in paths)
            {
                using (var x = SpreadsheetDocument.Open(path, false))
                {
                    var err = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2016).Validate(x).Take(5).ToList();
                    foreach (var e in err)
                        Console.WriteLine(e.Path.XPath + " " + e.Description);
                    Assert(err.Count == 0, "OpenXML validation " + Path.GetFileName(path));
                }
            }
            Console.WriteLine(total + " checks passed");
            return 0;
        }
        catch (Exception e) { Console.WriteLine(e); return 1; }
    }
}
