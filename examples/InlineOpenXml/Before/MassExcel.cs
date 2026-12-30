using System;
using System.Drawing;
using System.Reflection;

[assembly: AssemblyVersion("1.0.0.0")]

namespace LegacyReport
{
    public sealed class MassExcel
    {
        // 변경 전의 가상 COM 예제. 호출 규격 확인을 위해 컴파일만 하며 실행하지 않는다.
        dynamic app, work, sheet;
        public void Begin(int expectedCells)
        {
            app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application", true));
            app.Visible = false;
            work = app.Workbooks.Add();
            sheet = work.Worksheets[1];
            sheet.Name = "Map";
        }

        public void CellText(int r, int c, string text)
        {
            sheet.Cells[r, c].NumberFormat = "@";
            sheet.Cells[r, c].Value2 = text;
        }
        public void CellText(int r, int c, decimal value)
        {
            sheet.Cells[r, c].Value2 = (double)value;
        }
        public void CellBackColor(int r, int c, Color color)
        {
            sheet.Cells[r, c].Interior.Color = ColorTranslator.ToOle(color);
        }
        public void SetFormat(int r, int c, string format)
        {
            sheet.Cells[r, c].NumberFormat = format;
        }
        public void CellMerge(int r1, int c1, int r2, int c2)
        {
            sheet.Range[sheet.Cells[r1, c1], sheet.Cells[r2, c2]].Merge();
        }
        public void CellBorder(int r, int c)
        {
            sheet.Cells[r, c].Borders.LineStyle = 1;
            sheet.Cells[r, c].Borders.Weight = 2;
            sheet.Cells[r, c].Borders.Color = ColorTranslator.ToOle(Color.White);
        }
        public void SaveAs(string path)
        {
            work.SaveAs(path, 51);
        }
        public void ShowExcel()
        {
            app.Visible = true;
        }
    }
}
