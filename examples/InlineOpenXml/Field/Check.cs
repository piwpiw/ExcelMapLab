using System;
using System.IO;
using System.Drawing;
using LegacyReport;

internal static class Check
{
    static void Require(bool ok)
    {
        if (!ok) throw new Exception("검사 결과 불일치");
    }

    static T Expect<T>(Action action) where T : Exception
    {
        try { action(); }
        catch (T error) { return error; }
        throw new Exception("예상한 오류가 발생하지 않음 " + typeof(T).Name);
    }

    // 실제 저장창과 Excel을 열지 않고 취소와 파일 열기 경로를 확인한다.
    static void Main(string[] args)
    {
        string file = Path.Combine(args[0], "inspection.xlsx");
        string retry = Path.Combine(args[0], "retry.xlsx");
        var excel = new MassExcel();
        excel.Begin(2);
        excel.CellText(1, 1, "00017");
        excel.CellBackColor(1, 1, Color.LightBlue);
        Expect<InvalidDataException>(() => excel.SaveAs(file));
        excel.CellText(2, 1, -0.125m);
        excel.SetFormat(2, 1, "0.000");
        Expect<InvalidDataException>(() => excel.SaveAs(file));
        Require(!File.Exists(file));
        excel.CellBackColor(2, 1, Color.LightGreen);
        Expect<InvalidOperationException>(() => excel.CellText(2, 1, 7m));
        int opened = 0;
        Expect<OperationCanceledException>(() => excel.SaveAndOpen(() => null, p => opened++));
        Require(opened == 0 && !File.Exists(file));
        var error = Expect<InvalidOperationException>(() =>
            excel.SaveAndOpen(() => file, p => { throw new IOException("열기 실패 시험"); }));
        Require(error.InnerException is IOException && error.Message.Contains(file) && File.Exists(file));
        excel.SaveAndOpen(() => { throw new Exception("이미 저장됨"); }, p => { Require(p == file); opened++; });
        Require(opened == 1);

        byte[] original = File.ReadAllBytes(file);
        excel.Begin(1);
        excel.CellText(1, 1, "retry");
        excel.CellBackColor(1, 1, Color.LightBlue);
        Expect<IOException>(() => excel.SaveAndOpen(() => file, p => opened++));
        Require(opened == 1 && System.Linq.Enumerable.SequenceEqual(original, File.ReadAllBytes(file)));
        excel.SaveAs(retry);
        Require(File.Exists(retry));
        Console.WriteLine("PASS validation, cancel, open failure, reopen, no overwrite and retry");
    }
}
