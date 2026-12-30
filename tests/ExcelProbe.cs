// 직접 생성한 샘플을 읽기 전용으로 열어 수치와 수식 결과를 대조한다.
using System;
using System.IO;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Globalization;
using System.Linq;

class ExcelProbe
{
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);
    static void Check(bool ok, string msg)
    {
        if (!ok)
            throw new InvalidDataException(msg);
    }
    static void Inspect(dynamic app, string path, int n)
    {
        Console.WriteLine(Path.GetFileName(path));
        dynamic wb = app.Workbooks.Open(Path.GetFullPath(path), UpdateLinks: 0, ReadOnly: true, AddToMru: false, IgnoreReadOnlyRecommended: true);
        try
        {
            Check(wb.ReadOnly && wb.Worksheets.Count == 2, "sheet count");
            dynamic map = wb.Worksheets[1], info = wb.Worksheets[2];
            Check(map.Name == "Map" && info.Name == "검사 요약", "sheet names");
            int height = (n - 1) / 3 * 35 + 32;
            object[,] cells = map.Range["A1", "CU" + height].Value2;
            int count = 0;
            for (int m = 1; m <= n; m++)
            {
                int r0 = (m - 1) / 3 * 35 + 2, c0 = (m - 1) % 3 * 34 + 1;
                for (int y = 0; y < 31; y++)
                    for (int x = 0; x < 31; x++)
                    {
                        if (Math.Abs(y - 15) + Math.Abs(x - 15) > 15)
                            continue;
                        double want = ((17 * m + 7 * x + 13 * y) % 100 - 50) / 10.0;
                        object got = cells[r0 + y, c0 + x];
                        Check(got is double && Math.Abs((double)got - want) < 0.00000001, "map value #" + m);
                        count++;
                    }
            }
            Console.WriteLine("Excel numeric cells PASS " + count);
            object[,] v = info.Range["A1", "D16"].Value2;
            Check((string)v[9, 2] == "000017" && (string)v[10, 2] == "9876543210123456789" && (string)v[11, 2] == "=1+1" &&
              (string)v[15, 2] == "  LOT-07  " && (bool)v[14, 2] && !(bool)v[10, 4], "text/boolean");
            Check((string)v[13, 2] == "측정 위치\nX 15  /  Y 15" && (double)v[12, 2] == new DateTime(2024, 2, 29).ToOADate(), "date/multiline");
            Check((bool)info.Range["B11"].HasFormula == false, "text treated as formula");
            Console.WriteLine("Excel text, date and boolean PASS");
            double[] wantResults = { 10.75, 10.75 / 3, -12.375, 23.125, 3 };
            for (int i = 0; i < 5; i++)
            {
                Console.WriteLine("formula D" + (i + 4) + " = " + v[i + 4, 4]);
                Check((bool)info.Cells[i + 4, 4].HasFormula && v[i + 4, 4] is double && Math.Abs((double)v[i + 4, 4] - wantResults[i]) < 1e-8, "formula D" + (i + 4));
            }
            Check((bool)info.Range["B13"].WrapText && (bool)info.Range["A1"].MergeCells && (bool)map.Range["A1"].MergeCells, "wrap/merge");
            Check((bool)info.Range["C9"].Font.Bold && (bool)info.Range["C9"].Font.Italic && (int)info.Range["C9"].Font.Underline == 2, "font");
            Console.WriteLine("Orientation C13=" + info.Range["C13"].Orientation + " C10=" + info.Range["C10"].Orientation + " C10..C12=" + info.Range["C10:C12"].Orientation + " / B8=" + info.Range["B8"].Borders[7].LineStyle + " / P2=" + map.Range["P2"].Interior.Color);
            int up = Convert.ToInt32(info.Range["C10"].Orientation);
            Check(Convert.ToInt32(info.Range["C13"].Orientation) == -30 && (up == 90 || up == -4171), "rotation");
            Check((int)info.Range["B8"].Borders[7].LineStyle == -4119, "double edge");
            Check((string)info.Range["B7"].NumberFormat == "0.00%", "percent");
            Check((int)map.Range["P2"].Interior.Color == 0xFCDAB8, "fill");
            Console.WriteLine("PASS Excel read-only / 5 calculations and sample styles");
        }
        finally { wb.Close(false); }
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
            foreach (string path in paths)
                try
                {
                    if (Path.GetExtension(path) != ".xlsx")
                        throw new Exception("test workbook only");
                    int n = int.Parse(Path.GetFileNameWithoutExtension(path).Split('-').Last());
                    Inspect(app, path, n);
                }
                catch (Exception ex) { fail++; Console.WriteLine("FAIL 0x" + ex.HResult.ToString("X8") + " " + ex.Message); }
        }
        catch (Exception e) { Console.WriteLine(e.Message); return 2; }
        finally { if (own) app.Quit(); }
        return fail;
    }
}
