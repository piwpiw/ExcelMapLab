using System;
namespace MapLab
{
    internal static class Fixture
    {
        internal static readonly string[] Palette = { "CAEFDD", "FFE696", "FFA29A", "B8DAFC" };
        // 합성 데이터만 사용한다. 한 줄 3개, 한 맵 31×31, 유효 좌표 481개다.
        internal static MapBook Make(int count)
        {
            if (count < 1 || count > 900)
                throw new ArgumentException("맵은 1~900개");
            var book = new MapBook();
            var s = book.AddSheet("Map");
            s.GridLines(false);
            s.Freeze(1, 0);
            for (int c = 1; c <= 99; c++)
                s.ColumnWidth(c, (c - 1) % 34 >= 31 ? 2 : 7);
            s.ExpectCells(count * 482, true);
            for (int m = 1; m <= count; m++)
            {
                int top = (m - 1) / 3 * 35 + 1, left = (m - 1) % 3 * 34 + 1;
                s.RowHeight(top, 25);
                s.CellText(top, left, "WAFER   /   " + m.ToString("000") + "     ·     LOT 0017");
                s.CellMerge(top, left, top, left + 30);
                s.CellBackColor(top, left, "183049");
                s.CellFont(top, left, "맑은 고딕", 12, "FFFFFF", true);
                for (int y = 0; y < 31; y++)
                {
                    int r = top + y + 1;
                    s.RowHeight(r, 20);
                    for (int x = 0; x < 31; x++)
                    {
                        if (Math.Abs(x - 15) + Math.Abs(y - 15) > 15)
                            continue;
                        int c = left + x;
                        int raw = (17 * m + 7 * x + 13 * y) % 100;
                        s.CellNumber(r, c, (raw - 50) / 10m);
                        s.NumberFormat(r, c, "0.0");
                    }
                }
                // 값을 쓴 뒤 이전 행으로 돌아가 색과 테두리를 지정하는 패턴을 시험한다.
                for (int y = 30; y >= 0; y--)
                    for (int x = 30; x >= 0; x--)
                    {
                        if (Math.Abs(x - 15) + Math.Abs(y - 15) > 15)
                            continue;
                        int r = top + y + 1, c = left + x, v = (17 * m + 7 * x + 13 * y) % 100;
                        s.CellBackColor(r, c, Palette[v < 5 ? 2 : v < 15 ? 1 : v < 25 ? 3 : 0]);
                        s.CellBorder(r, c, Line.Thin, "FFFFFF");
                    }
            }
            var t = book.AddSheet("검사 요약");
            t.GridLines(false);
            t.Freeze(3, 1);
            t.ColumnWidth(1, 24);
            t.ColumnWidth(2, 26);
            t.ColumnWidth(3, 24);
            t.ColumnWidth(4, 32);
            for (int r = 1; r <= 16; r++)
                t.RowHeight(r, r == 1 ? 34 : r == 13 ? 48 : 25);
            t.CellText(1, 1, "검사 데이터   /   표시 형식 대조");
            t.CellMerge(1, 1, 1, 4);
            t.CellFont(1, 1, "맑은 고딕", 15, "FFFFFF", true);
            t.CellBackColor(1, 1, "183049");
            t.CellText(2, 1, "맵 개수");
            t.CellText(2, 2, count);
            t.CellText(2, 3, "측정 셀 수");
            t.CellNumber(2, 4, count * 481);
            t.NumberFormat(2, 4, "#,##0");
            string[] headers = { "항목", "셀 값", "집계 함수", "계산 결과" };
            for (int i = 1; i <= 4; i++)
            {
                t.CellText(3, i, headers[i - 1]);
                t.CellBackColor(3, i, "1A685C");
                t.CellFont(3, i, "맑은 고딕", 11, "FFFFFF", true);
            }
            string[] names = { "음수", "영점", "양수", "백분율", "천 단위", "선행 0", "긴 식별자", "수식처럼 보이는 문자", "날짜", "줄 바꿈", "논리값", "공백 보존", "특수 문자" };
            for (int i = 0; i < names.Length; i++)
            {
                int r = i + 4;
                t.CellText(r, 1, names[i]);
                t.CellAlign(r, 1, Align.Left);
                t.CellBackColor(r, 1, i % 2 == 0 ? "E4EEF3" : "F2F6F8");
            }
            decimal[] nums = { -12.375m, 0m, 23.125m, 0.075m, 12345.67m };
            string[] fn = { "SUM", "AVERAGE", "MIN", "MAX", "COUNT" };
            for (int i = 0; i < 5; i++)
            {
                int r = i + 4;
                t.CellNumber(r, 2, nums[i]);
                t.NumberFormat(r, 2, i == 3 ? "0.00%" : i == 4 ? "#,##0.00" : "0.000");
                t.CellAlign(r, 2, Align.Right);
                t.CellBorder(r, 2, (Line)(i + 1), "2D6680");
                t.CellText(r, 3, fn[i]);
                t.NumberFormat(r, 4, i == 4 ? "0" : "0.000");
                t.CellBackColor(r, 4, "E2F3EB");
            }
            for (int i = 0; i < 5; i++)
                t.CellAggregate(i + 4, 4, fn[i], 4, 2, 6, 2);
            t.CellText(9, 2, "000017");
            t.CellText(10, 2, "9876543210123456789");
            t.CellText(11, 2, "=1+1");
            t.CellDate(12, 2, new DateTime(2024, 2, 29));
            t.CellText(13, 2, "측정 위치\nX 15  /  Y 15");
            t.WrapText(13, 2);
            t.CellAlign(13, 2, Align.Left, Vertical.Top);
            t.CellBoolean(14, 2, true);
            t.CellText(15, 2, "  LOT-07  ");
            t.CellText(16, 2, "± 0.5 µm  <A&B>");
            t.CellText(9, 3, "PASS");
            t.CellFont(9, 3, "Arial", 12, "00664E", true, true, true);
            t.CellText(9, 4, "FAIL");
            t.CellBackColor(9, 4, "FFA29A");
            t.CellAlign(9, 4, Align.Center, Vertical.Bottom);
            t.CellText(10, 3, "BIN");
            t.CellMerge(10, 3, 12, 3);
            t.RotateText(10, 3, 90);
            t.CellBoolean(10, 4, false);
            t.CellText(11, 4, "+008");
            t.CellText(12, 4, "@LOT");
            t.CellText(13, 3, "좌표");
            t.RotateText(13, 3, -30);
            t.CellText(13, 4, "-001");
            t.CellText(14, 3, "표본");
            t.CellMerge(14, 3, 16, 4);
            t.CellBackColor(12, 4, System.Drawing.Color.FromArgb(128, 50, 120, 180), System.Drawing.Color.White);
            t.FitTextColumn(1, 20, 32);
            t.ExpectCells(54);
            return book;
        }
    }
}
