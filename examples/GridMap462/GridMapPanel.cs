using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

public partial class GridMapPanel : UserControl
{
    // 기존 화면의 저장 버튼에서 호출한다. 셀 반복문 안에서는 저장하거나 창을 열지 않는다.
    public static string Export<TKey>(DataGridView dv, IEnumerable<KeyValuePair<TKey, List<int>>> groupMaps,
        Func<int, Rectangle> getRect, Func<Point, bool> isSpecOut, Func<string, string> getTempFolder,
        int iStartY = 1, bool skipFirstColor = true, Action<string> open = null)
    {
        using (var mass = open == null ? new MassExcell() : new MassExcell(open))
        {
            mass.GetTempatefolder = getTempFolder;
            Draw(mass, dv, groupMaps, getRect, isSpecOut, iStartY, skipFirstColor);
            mass.setexcelvisible(true);
            return mass.SavedPath;
        }
    }

    // dv와 같은 UI 스레드에서 읽는다. groupMaps 열거 순서대로 한 그룹을 한 줄에 배치한다.
    public static void Draw<TKey>(MassExcell mass, DataGridView dv, IEnumerable<KeyValuePair<TKey, List<int>>> groupMaps,
        Func<int, Rectangle> getRect, Func<Point, bool> isSpecOut, int iStartY = 1, bool skipFirstColor = true)
    {
        if (dv.InvokeRequired) throw new InvalidOperationException("그리드 소유 스레드에서 실행하세요.");
        mass.excelopen();
        mass.setexcelvisible(false);
        mass.setfontall(0);
        mass.setallwidthheight(2, 14);
        foreach (var item in groupMaps)
        {
            int iStartX = 2, maxHeight = 0;
            foreach (int subitem in item.Value)
            {
                Rectangle rect = getRect(subitem);
                if (rect.Width <= 0 || rect.Height <= 0 || rect.X < 0 || rect.Y < 0 ||
                    rect.X > dv.ColumnCount - rect.Width || rect.Y > dv.RowCount - rect.Height)
                    throw new ArgumentOutOfRangeException(nameof(subitem), "그리드 범위 오류 " + subitem);
                mass.IncludeArea(iStartX + rect.Width, iStartY + rect.Height - 1);
                for (int y = rect.Y; y < rect.Bottom; y++)
                {
                    var row = dv.Rows[y];
                    for (int x = rect.X; x < rect.Right; x++)
                    {
                        var cell = row.Cells[x];
                        object value = cell.Value;
                        if (value == null || value == DBNull.Value) continue;
                        string text = value.ToString();
                        if (String.IsNullOrEmpty(text)) continue;
                        int iX = iStartX + (x - rect.X + 1);
                        int iY = iStartY + (y - rect.Y);
                        mass.setcellText(iX, iY, text);
                        // 원문의 불명확한 조건은 첫 열 색 제외로 해석했다.
                        if (!skipFirstColor || x != rect.X)
                        {
                            Color back = cell.HasStyle ? cell.Style.BackColor : Color.Empty;
                            if (back.IsEmpty) back = cell.InheritedStyle.BackColor;
                            if (!back.IsEmpty) mass.SetCellBackColor(iX, iY, back.ToArgb());
                        }
                        if (isSpecOut != null && isSpecOut(new Point(x, y)))
                            mass.SetCellBorder(iX, iY, Color.DarkRed, 4);
                    }
                }
                iStartX += rect.Width + 2;
                maxHeight = Math.Max(maxHeight, rect.Height);
            }
            if (maxHeight > 0) iStartY += maxHeight + 1;
        }
        mass.SetAutoFitColumn();
        mass.SetCellSeclt(1, 1);
    }
}
