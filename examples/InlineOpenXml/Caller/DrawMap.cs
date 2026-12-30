using System;
using System.Drawing;
using System.IO;
using LegacyReport;

internal static class DrawMap
{
    // 이 파일은 변경 전 MassExcel.dll에 대해서도 같은 코드로 컴파일된다.
    static void Draw(MassExcel excel, int count)
    {
        excel.Begin(checked(count * 482)); // 맵마다 측정 481개와 제목 1개
        for (int m = 0; m < count; m++)
        {
            int top = m / 3 * 35 + 1, left = m % 3 * 34 + 1;
            excel.CellText(top, left, "MAP " + (m + 1).ToString("0000"));
            excel.CellMerge(top, left, top, left + 30);
            excel.CellBackColor(top, left, Color.LightBlue);
            for (int y = 0; y < 31; y++)
                for (int x = 0; x < 31; x++)
                {
                    if (Math.Abs(x - 15) + Math.Abs(y - 15) > 15)
                        continue;
                    int row = top + y + 1, col = left + x;
                    decimal value = ((17 * (m + 1) + 7 * x + 13 * y) % 100 - 50) / 10m;
                    excel.CellText(row, col, value);
                    excel.SetFormat(row, col, "0.0");
                    excel.CellBackColor(row, col, value < 0 ? Color.MistyRose : Color.LightGreen);
                    excel.CellBorder(row, col);
                }
        }
    }

    [STAThread]
    static int Main(string[] args)
    {
        try
        {
            int count = args.Length > 0 ? int.Parse(args[0]) : 6;
            if (count < 1 || count > 900)
                throw new ArgumentOutOfRangeException(nameof(count));
            string file = Path.GetFullPath(args.Length > 1 ? args[1] : "Map-" + Guid.NewGuid().ToString("N") + ".xlsx");
            var excel = new MassExcel();
            Draw(excel, count);
            excel.SaveAs(file);  // 무인 시험에서는 사용자 화면을 열지 않는다.
            Console.WriteLine("SAVED " + file);
            if (args.Length > 2 && args[2] == "--open")
                excel.ShowExcel();
            return 0;
        }
        catch (Exception e)
        {
            Console.Error.WriteLine("0x" + e.HResult.ToString("X8") + " " + e.Message);
            return 1;
        }
    }
}
