namespace ExcelMapInline
{
    using System;
    using System.Xml;
    using System.Drawing;
    using System.Linq;
    using System.Globalization;
    using System.Collections.Generic;

    // 기존 예제에서 Sheet 변수를 사용하던 코드를 위한 기본 계약이다.
    public interface Sheet
    {
        void ExpectCells(int count, bool requireBackground = false);
        void CellText(int r, int c, string text);
        void CellText(int r, int c, int value);
        void CellText(int r, int c, decimal value);
        void CellNumber(int r, int c, decimal value);
        void CellBackColor(int r, int c, Color fg, Color background);
        void CellBackColor(int r, int c, string rgb);
        void NumberFormat(int r, int c, string code);
        void CellMerge(int r, int c, int endR, int endC);
        void CellBorder(int r, int c, Line line, string rgb);
        void CellFont(int r, int c, string name, double size, string rgb, bool bold = false, bool italic = false, bool underline = false);
        void CellAlign(int r, int c, Align horizontal, Vertical vertical = Vertical.Center);
        void RowHeight(int r, double value);
        void ColumnWidth(int c, double value);
        void GridLines(bool visible);
        void Freeze(int rows, int columns);
        void CellBoolean(int r, int c, bool value);
        void CellDate(int r, int c, DateTime value);
        void WrapText(int r, int c, bool wrap = true);
        void RotateText(int r, int c, int angle);
        void FitTextColumn(int c, int minimum, int maximum);
        void CellAggregate(int r, int c, string fn, int r1, int c1, int r2, int c2);
    }

    public partial class ExcelMapWriter
    {
        const int MaxRow = 1048576, MaxCol = 16384;
        static long Key(int r, int c) => ((long)r << 16) | (uint)c;
        static int R(long key) => (int)(key >> 16);
        static int C(long key) => (int)(key & 65535);
        static void Bounds(int r, int c)
        {
            if (r < 1 || r > MaxRow || c < 1 || c > MaxCol)
                throw new ArgumentOutOfRangeException("R" + r + "C" + c);
        }
        static string Ref(int r, int c)
        {
            string col = "";
            while (c > 0)
            {
                c--;
                col = (char)('A' + c % 26) + col;
                c /= 26;
            }
            return col + r.ToString(Inv);
        }
        static string Area(int[] a) => Ref(a[0], a[1]) + ":" + Ref(a[2], a[3]);
        static bool Contains(int[] a, int r, int c) => a[0] <= r && a[2] >= r && a[1] <= c && a[3] >= c;
        static bool Overlaps(int[] a, int r, int c, int y, int x) => a[0] <= y && a[2] >= r && a[1] <= x && a[3] >= c;
        static void Box(int r, int c, int y, int x)
        {
            Bounds(r, c);
            Bounds(y, x);
            if (r > y || c > x || (long)(y - r + 1) * (x - c + 1) > 1000000)
                throw new ArgumentException("범위 방향 또는 크기 오류. 한 번에 최대 100만 칸");
        }
        Entry At(int r, int c, bool styleOnly = false)
        {
            Change();
            CurrentRow = r;
            CurrentColumn = c;
            try
            {
                Bounds(r, c);
                long k = Key(r, c);
                if (!styleOnly && current.Covered.Contains(k))
                    throw new InvalidOperationException("병합된 셀 내부 " + Ref(r, c));
                if (!current.Cells.TryGetValue(k, out var e))
                    current.Cells.Add(k, e = new Entry());
                return e;
            }
            catch (Exception e) { RecordError(e, "Cell", current.Name + "!R" + r + "C" + c); throw; }
        }
        Entry FindCell(int r, int c) => current.Cells.TryGetValue(Key(r, c), out var e) ? e : null;
        public object GetValue(int r, int c)
        {
            Bounds(r, c);
            var e = FindCell(r, c);
            return e?.Formula == null ? e?.Value : "=" + e.Formula;
        }
        public string GetStyle(int r, int c, string property)
        {
            Bounds(r, c);
            var s = FindCell(r, c)?.Style ?? CellStyle.Normal;
            switch (property.ToLowerInvariant())
            {
                case "fill":
                    return s.Fill;
                case "font":
                    return s.Font;
                case "color":
                    return s.Ink;
                case "size":
                    return s.Size.ToString(Inv);
                case "format":
                    return s.Format;
                case "bold":
                    return s.Bold.ToString();
                case "italic":
                    return s.Italic.ToString();
                case "underline":
                    return s.Underline.ToString();
                case "strike":
                    return s.Strike.ToString();
                case "wrap":
                    return s.Wrap.ToString();
                case "horizontal":
                    return s.Horizontal;
                case "vertical":
                    return s.Vertical;
                case "rotation":
                    return s.Rotation.ToString(Inv);
                case "locked":
                    return (!s.Unlocked).ToString();
                default:
                    return s.EdgeDescription(property);
            }
        }
        public int LastRow() => current.Cells.Keys.Select(R).Concat(current.Merges.Select(a => a[2])).DefaultIfEmpty().Max();
        public int LastColumn() => current.Cells.Keys.Select(C).Concat(current.Merges.Select(a => a[3])).DefaultIfEmpty().Max();
        public string UsedRange() => current.Cells.Count == 0 ? "" :
            Ref(current.Cells.Keys.Min(R), current.Cells.Keys.Min(C)) + ":" + Ref(LastRow(), LastColumn());
        static string Text(string s)
        {
            if (s == null || s.Length > 32767)
                throw new ArgumentException("텍스트는 최대 32767자");
            return XmlConvert.VerifyXmlChars(s.Replace("\r\n", "\n").Replace('\r', '\n'));
        }
        static decimal Number(decimal v)
        {
            if (v.ToString("0.############################", Inv).TrimStart('-').Replace(".", "").Trim('0').Length > 15 ||
                (decimal)(double)v != v)
                throw new ArgumentException("정밀도 손실 가능. 식별자는 문자열로 기록하세요.");
            return v;
        }
        // 일반 입력의 중복 충돌은 검출하고, 의도한 수정은 SetValue로 명시한다.
        void Put(int r, int c, object value, string formula = null, bool replace = false)
        {
            var e = At(r, c);
            if (e.HasValue && !replace && (!Equals(e.Value, value) || e.Formula != formula))
            {
                var ex = new InvalidOperationException("값 중복 " + Ref(r, c) + " / SetValue 사용");
                RecordError(ex, "CellText", current.Name + "!" + Ref(r, c));
                throw ex;
            }
            if (e.Style.Format == "@" && !(value is string))
                e.Style.Format = "General";
            e.Value = value;
            e.Formula = formula;
            e.Runs = null;
            if (value is string)
                e.Style.Format = "@";
        }
        public void CellText(int r, int c, string text) => Put(r, c, Text(text));
        public void CellText(int r, int c, int value) => CellNumber(r, c, value);
        public void CellText(int r, int c, decimal value) => CellNumber(r, c, value);
        public void CellNumber(int r, int c, decimal value) => Put(r, c, Number(value));
        public void CellBoolean(int r, int c, bool value) => Put(r, c, value);
        public void CellDate(int r, int c, DateTime value)
        {
            if (value < new DateTime(1900, 3, 1))
                throw new ArgumentOutOfRangeException(nameof(value));
            Put(r, c, value);
            NumberFormat(r, c, value.TimeOfDay == TimeSpan.Zero ? "yyyy-mm-dd" : "yyyy-mm-dd hh:mm:ss");
        }
        public void SetValue(int r, int c, object value)
        {
            if (value is string s)
                value = Text(s);
            else if (value is DateTime d)
            {
                if (d < new DateTime(1900, 3, 1))
                    throw new ArgumentOutOfRangeException(nameof(value));
            }
            else if (value is double || value is float || value is int || value is long || value is decimal || value is short)
            {
                decimal converted = Number(Convert.ToDecimal(value, Inv));
                if ((value is double dbl && (double)converted != dbl) || (value is float flt && (float)converted != flt))
                    throw new ArgumentException("수치 변환 중 정밀도 손실");
                value = converted;
            }
            else if (value != null && !(value is bool))
                throw new ArgumentException("입력 자료형을 확인하세요.");
            Put(r, c, value, null, true);
            if (value is DateTime)
                NumberFormat(r, c, "yyyy-mm-dd hh:mm:ss");
        }
        public void CellBlank(int r, int c) => SetValue(r, c, null);
        public void CellClear(int r, int c)
        {
            Change();
            Bounds(r, c);
            if (current.Merges.Any(a => Contains(a, r, c)))
                throw new InvalidOperationException("먼저 병합을 해제하세요.");
            current.Cells.Remove(Key(r, c));
        }
        // 수식은 신뢰한 코드에서만 지정한다. 일반 문자열의 '='는 텍스트다.
        public void CellFormula(int r, int c, string expression)
        {
            if (string.IsNullOrWhiteSpace(expression))
                throw new ArgumentException("빈 수식");
            string f = Text(expression.Trim().TrimStart('='));
            if (f.Length == 0 || f.Length > 8192 || f.IndexOfAny("[]|\r\n".ToCharArray()) >= 0)
                throw new ArgumentException("수식 길이 또는 외부 참조 오류");
            Put(r, c, null, f);
        }
        public void CellAggregate(int r, int c, string fn, int r1, int c1, int r2, int c2)
        {
            if (!new[] { "SUM", "AVERAGE", "MIN", "MAX", "COUNT" }.Contains(fn))
                throw new ArgumentException("집계 함수 오류");
            Box(r1, c1, r2, c2);
            CellFormula(r, c, fn + "(" + Ref(r1, c1) + ":" + Ref(r2, c2) + ")");
        }
        static string Quoted(string s) => "\"" + Text(s).Replace("\"", "\"\"") + "\"";
        public void CountIf(int r, int c, int r1, int c1, int r2, int c2, string criterion)
        {
            Box(r1, c1, r2, c2);
            CellFormula(r, c, "COUNTIF(" + Ref(r1, c1) + ":" + Ref(r2, c2) + "," + Quoted(criterion) + ")");
        }
        public void SumIf(int r, int c, int r1, int c1, int r2, int c2, string criterion, int sumRow, int sumCol)
        {
            Box(r1, c1, r2, c2);
            Bounds(sumRow, sumCol);
            Bounds(sumRow + r2 - r1, sumCol + c2 - c1);
            CellFormula(r, c, "SUMIF(" + Ref(r1, c1) + ":" + Ref(r2, c2) + "," + Quoted(criterion) + "," + Ref(sumRow, sumCol) + ":" + Ref(sumRow + r2 - r1, sumCol + c2 - c1) + ")");
        }
        static string Prefix(string name) => "'" + name.Replace("'", "''") + "'!";
        public void SheetReference(int r, int c, string name, int row, int col)
        {
            Bounds(row, col);
            CellFormula(r, c, Prefix(Find(name).Name) + Ref(row, col));
        }
        public void CellMerge(int r, int c, int endR, int endC)
        {
            Box(r, c, endR, endC);
            Change();
            if ((r == endR && c == endC) || current.Merges.Any(a => Overlaps(a, r, c, endR, endC)))
                throw new InvalidOperationException("병합 충돌");
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                    if ((i != r || j != c) && FindCell(i, j)?.HasValue == true)
                        throw new InvalidOperationException("병합 시 값 손실 " + Ref(i, j));
            At(r, c);
            current.Merges.Add(new[] { r, c, endR, endC });
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                    if (i != r || j != c)
                        current.Covered.Add(Key(i, j));
        }
        public string[] MergedRanges() => current.Merges.Select(Area).ToArray();
        public void CellUnmerge(int row, int col)
        {
            var a = current.Merges.FirstOrDefault(m => Contains(m, row, col)) ?? throw new InvalidOperationException("병합 영역이 아닙니다.");
            Change();
            current.Merges.Remove(a);
            for (int i = a[0]; i <= a[2]; i++)
                for (int j = a[1]; j <= a[3]; j++)
                    current.Covered.Remove(Key(i, j));
        }
    }
}
