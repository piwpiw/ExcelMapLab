// 직접 생성한 샘플을 읽기 전용으로 열어 수치와 수식 결과를 대조한다.
using System;
using System.IO;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Globalization;
using System.Linq;

class InlineExcel
{
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);
    static void Check(bool ok, string msg)
    {
        if (!ok)
            throw new InvalidDataException(msg);
    }
    static void Inspect(dynamic app, string path)
    {
        string file = Path.GetFileNameWithoutExtension(path);
        Console.WriteLine("Inspect " + file);
        dynamic book = app.Workbooks.Open(Path.GetFullPath(path), UpdateLinks: 0, ReadOnly: true, AddToMru: false, IgnoreReadOnlyRecommended: true);
        try
        {
            Check(book.ReadOnly, "read only");
            dynamic sheet = book.Worksheets[1];
            if (file == "900" || file == "six" || file == "Diamond")
            {
                int n = file == "900" ? 900 : 6;
                object[,] data = sheet.Range["A1", "CU" + ((n - 1) / 3 * 35 + 32)].Value2;
                int count = 0;
                for (int m = 0; m < n; m++)
                    for (int y = 0; y < 31; y++)
                        for (int x = 0; x < 31; x++)
                            if (Math.Abs(x - 15) + Math.Abs(y - 15) <= 15)
                            {
                                double expected = ((17 * (m + 1) + 7 * x + 13 * y) % 100 - 50) / 10.0;
                                object v = data[m / 3 * 35 + 2 + y, m % 3 * 34 + 1 + x];
                                Check(v is double && Math.Abs((double)v - expected) < 1e-10, "numeric value");
                                count++;
                            }
                Check(count == 481 * n, "count");
                Console.WriteLine("Values " + count);
                if (file == "Diamond")
                {
                    Check((int)book.Worksheets[2].ChartObjects().Count == 1, "legend chart");
                    Check((int)sheet.Range["P2"].Borders[8].Weight == 4, "outline");
                }
            }
            if (file == "direct") Check((double)sheet.Range["A1"].Value2 == 42, "direct");
            if (file == "format")
                Check((double)sheet.Range["A1"].Font.Size == 13.5, "font");
            if (file == "layout")
            {
                double[] expected = { 2, 4, 3, 6, 1.5, 1, 2, 4 };
                for (int i = 0; i < expected.Length; i++)
                    Check(Math.Abs(Convert.ToDouble(sheet.Cells[i + 1, 3].Value2) - expected[i]) < 1e-9, "formula C" + (i + 1));
                Check((bool)sheet.Rows[4].Hidden && (bool)sheet.Columns[5].Hidden, "hidden");
            }
            if (file == "tabs")
                Check((string)sheet.Range["A2"].Value2 == "원본" && (int)book.Worksheets[2].Visible == 2, "sheet reference");
            if (file == "Options")
                Check((bool)sheet.ProtectContents && (bool)sheet.AutoFilterMode, "protection or filter");
            if (file == "shown")
                Check((double)sheet.Range["A1"].Value2 == 1, "shown");
            if (file == "retry")
                Check((string)sheet.Range["A1"].Value2 == "0002", "retry");
            if (file == "Template" || file == "Updated")
            {
                Check(sheet.ChartObjects().Count == 1 && sheet.Shapes.Count >= 3 && sheet.Comments.Count == 1 && sheet.Hyperlinks.Count == 1, "objects");
                if (file == "Updated")
                    Check((string)sheet.Range["A1"].Value2 == "=문자열" && !(bool)sheet.Range["A1"].HasFormula, "literal");
            }
            Console.WriteLine("PASS Excel " + file);
        }
        finally { book.Close(false); }
    }
    [STAThread]
    static int Main(string[] paths)
    {
        var old = Process.GetProcessesByName("EXCEL").Select(p => p.Id).ToArray();
        dynamic app = null;
        bool own = false;
        int fail = 0;
        try
        {
            app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
            int pid;
            GetWindowThreadProcessId((IntPtr)(int)app.Hwnd, out pid);
            Check(pid > 0 && !old.Contains(pid), "existing Excel");
            own = true;
            app.Visible = false;
            app.EnableEvents = false;
            app.AutomationSecurity = 3;
            foreach (string name in new[] { "six", "direct", "retry", "shown", "format", "layout", "tabs", "Options", "Diamond", "Template", "Updated", "900" })
                try
                {
                    Inspect(app, Path.Combine(paths[0], name + ".xlsx"));
                }
                catch (Exception ex) { fail++; Console.WriteLine("FAIL 0x" + ex.HResult.ToString("X8") + " " + ex.Message); }
        }
        catch (Exception e) { Console.WriteLine(e.Message); return 2; }
        finally { if (own) app.Quit(); }
        return fail;
    }
}
