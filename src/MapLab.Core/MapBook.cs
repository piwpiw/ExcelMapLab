using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml;

namespace MapLab
{
    public enum Engine
    {
        ExcelCom = 1, ClosedXml = 2, OpenXml = 3
    }
    public enum Line
    {
        None, Thin, Medium, Thick, Dashed, Double
    }
    public enum Align
    {
        Left, Center, Right
    }
    public enum Vertical
    {
        Top, Center, Bottom
    }
    public enum Kind
    {
        Empty, Number, Text, Boolean, Formula
    }
    internal struct Style
    {
        internal string Fill, Ink, Font, Format, Edge;
        internal bool Bold, Italic, Underline, Wrap;
        internal int Size, Rotation;
        internal Align H;
        internal Vertical V;
        internal Line Border;
        internal static Style Normal => new Style { Font = "맑은 고딕", Ink = "183049", Size = 10, H = Align.Center, V = Vertical.Center, Format = "General" };
        public override int GetHashCode()
        {
            return (Fill ?? "").GetHashCode() ^ Ink.GetHashCode() ^ Format.GetHashCode() ^ Size * 31 ^ (int)Border;
        }
    }
    internal sealed class Item
    {
        public Kind Type;
        public string Value;
        public Style Style = Style.Normal;
        public int Id;
    }
    internal sealed class Area
    {
        public int R, C, EndR, EndC;
        public string Address => Sheet.Ref(R, C) + ":" + Sheet.Ref(EndR, EndC);
        public bool Contains(int r, int c) => r >= R && r <= EndR && c >= C && c <= EndC;
    }
    /// <summary>저장 작업마다 새로 생성한다. 여러 스레드에서 동시에 수정하지 않는다.</summary>
    public sealed class MapBook
    {
        internal readonly List<Sheet> Sheets = new List<Sheet>();
        internal readonly List<Style> Styles = new List<Style>();
        public Sheet AddSheet(string name)
        {
            if (String.IsNullOrWhiteSpace(name) || name.Length > 31 || name.IndexOfAny("[]:*?/\\".ToCharArray()) >= 0 ||
               name.Trim('\'') != name || Sheets.Any(s => String.Equals(name, s.Name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("시트 이름 중복 또는 오류");
            var sheet = new Sheet(XmlConvert.VerifyXmlChars(name));
            Sheets.Add(sheet);
            return sheet;
        }
        // 비어 있는 셀과 색상 누락을 확인하고 같은 서식은 한 번만 등록한다.
        internal int Prepare()
        {
            if (Sheets.Count == 0)
                throw new InvalidOperationException("빈 통합 문서");
            Styles.Clear();
            var ids = new Dictionary<Style, int>();
            int count = 0;
            foreach (var s in Sheets)
            {
                int n = 0;
                foreach (var row in s.Rows)
                    foreach (var cell in row.Value)
                    {
                        var i = cell.Value;
                        if (i.Type == Kind.Empty)
                            throw new InvalidOperationException("값 누락 " + s.Name + "!" + Sheet.Ref(row.Key, cell.Key));
                        if (s.RequireFill && i.Style.Fill == null)
                            throw new InvalidOperationException("배경색 누락 " + s.Name + "!" + Sheet.Ref(row.Key, cell.Key));
                        if (!ids.TryGetValue(i.Style, out int id))
                        {
                            id = Styles.Count;
                            Styles.Add(i.Style);
                            ids.Add(i.Style, id);
                        }
                        i.Id = id;
                        n++;
                    }
                if (n == 0 || (s.Expected.HasValue && n != s.Expected.Value))
                    throw new InvalidOperationException(s.Name + " 셀 개수 오류 " + n + " / " + s.Expected);
                count += n;
            }
            if (Styles.Count > 4000 || Styles.Select(x => x.Fill).Where(x => x != null).Distinct().Count() > 250)
                throw new InvalidOperationException("예제 서식 한도 초과");
            return count;
        }
    }

    public sealed class Sheet
    {
        internal static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        internal readonly SortedDictionary<int, SortedDictionary<int, Item>> Rows = new SortedDictionary<int, SortedDictionary<int, Item>>();
        internal readonly SortedDictionary<int, double> Width = new SortedDictionary<int, double>(), Height = new SortedDictionary<int, double>();
        internal readonly List<Area> Merges = new List<Area>();
        readonly HashSet<long> covered = new HashSet<long>();
        internal int MaxR, MaxC, FreezeR, FreezeC;
        internal bool Grid = true, RequireFill;
        internal int? Expected;
        public string Name
        {
            get;
        }
        internal Sheet(string name)
        {
            Name = name;
        }
        public static string Ref(int r, int c)
        {
            string col = "";
            while (c > 0)
            {
                c--;
                col = (char)(65 + c % 26) + col;
                c /= 26;
            }
            return col + r.ToString(Inv);
        }
        static void Bounds(int r, int c)
        {
            if (r < 1 || r > 1048576 || c < 1 || c > 16384)
                throw new ArgumentOutOfRangeException("좌표 R" + r + "C" + c);
        }
        static string Color(string rgb)
        {
            if (rgb == null || rgb.Length != 6 || !rgb.All(Uri.IsHexDigit))
                throw new ArgumentException("RRGGBB 색상 필요");
            return rgb.ToUpperInvariant();
        }
        Item At(int r, int c)
        {
            Bounds(r, c);
            if (covered.Contains(((long)r << 16) + c))
                throw new InvalidOperationException("병합 내부에 쓰기 " + Ref(r, c));
            if (!Rows.TryGetValue(r, out var row))
                Rows[r] = row = new SortedDictionary<int, Item>();
            if (!row.TryGetValue(c, out var cell))
                row[c] = cell = new Item();
            MaxR = Math.Max(MaxR, r);
            MaxC = Math.Max(MaxC, c);
            return cell;
        }
        void Put(int r, int c, Kind type, string value)
        {
            var e = At(r, c);
            if (e.Type != Kind.Empty && (e.Type != type || e.Value != value))
                throw new InvalidOperationException("값 중복 " + Ref(r, c));
            e.Type = type;
            e.Value = value;
        }
        /// <summary>제목과 병합 기준 셀을 포함한 예상 개수다. 행과 열은 1부터 시작한다.</summary>
        public void ExpectCells(int count, bool requireBackground = false)
        {
            if (count < 1)
                throw new ArgumentOutOfRangeException("count");
            Expected = count;
            RequireFill = requireBackground;
        }
        /// <summary>선행 0과 긴 식별자, 등호로 시작하는 텍스트를 그대로 보존한다.</summary>
        public void CellText(int r, int c, string text)
        {
            if (string.IsNullOrEmpty(text) || text.Length > 32767)
                throw new ArgumentException("문자열 길이 오류");
            Put(r, c, Kind.Text, XmlConvert.VerifyXmlChars(text.Replace("\r\n", "\n").Replace('\r', '\n')));
            NumberFormat(r, c, "@");
        }
        public void CellText(int r, int c, int value) => CellNumber(r, c, value);
        public void CellText(int r, int c, decimal value) => CellNumber(r, c, value);
        /// <summary>표시 형식과 별도로 수치를 기록한다. Excel에서 정밀도를 잃는 값은 거부한다.</summary>
        public void CellNumber(int r, int c, decimal value)
        {
            string num = value.ToString("0.############################", Inv);
            if (num.TrimStart('-').Replace(".", "").TrimStart('0').TrimEnd('0').Length > 15 ||
               (decimal)(double)value != value)
                throw new ArgumentException("15자리 초과 또는 정밀도 손실 " + Ref(r, c) + " / 문자열 사용");
            Put(r, c, Kind.Number, num);
        }
        public void CellBoolean(int r, int c, bool value) => Put(r, c, Kind.Boolean, value ? "1" : "0");
        public void CellDate(int r, int c, DateTime value)
        {
            if (value < new DateTime(1900, 3, 1) || value.TimeOfDay != TimeSpan.Zero)
                throw new ArgumentException("1900-03-01 이후 날짜 전용");
            CellNumber(r, c, (decimal)value.ToOADate());
            NumberFormat(r, c, "yyyy-mm-dd");
        }
        // 외부 입력을 수식으로 실행하지 않고 지정된 집계 함수와 숫자 셀 범위만 허용한다.
        public void CellAggregate(int r, int c, string fn, int r1, int c1, int r2, int c2)
        {
            if (!new[] { "SUM", "AVERAGE", "MIN", "MAX", "COUNT" }.Contains(fn))
                throw new ArgumentException("지원하지 않는 집계식");
            Bounds(r1, c1);
            Bounds(r2, c2);
            if (r1 > r2 || c1 > c2 || (long)(r2 - r1 + 1) * (c2 - c1 + 1) > 1000000)
                throw new ArgumentException("집계 범위 오류");
            for (int y = r1; y <= r2; y++)
                for (int x = c1; x <= c2; x++)
                    if (!Rows.TryGetValue(y, out var row) || !row.TryGetValue(x, out var v) || v.Type != Kind.Number)
                        throw new InvalidOperationException("기록한 숫자만 집계 가능 " + Ref(y, x));
            Put(r, c, Kind.Formula, fn + "(" + Ref(r1, c1) + ":" + Ref(r2, c2) + ")");
        }
        public void CellBackColor(int r, int c, string rgb)
        {
            var i = At(r, c);
            string color = Color(rgb);
            if (i.Style.Fill != null && i.Style.Fill != color)
                throw new InvalidOperationException("색 중복 " + Ref(r, c));
            i.Style.Fill = color;
        }
        // 셀 배경은 알파를 보관하지 않으므로 지정한 배경 위에 합성한 RGB를 저장한다.
        public void CellBackColor(int r, int c, System.Drawing.Color fg, System.Drawing.Color background)
        {
            if (background.A != 255)
                throw new ArgumentException("배경은 불투명해야 합니다.");
            Func<int, int, string> mix = (x, y) => ((x * fg.A + y * (255 - fg.A) + 127) / 255).ToString("X2", Inv);
            CellBackColor(r, c, mix(fg.R, background.R) + mix(fg.G, background.G) + mix(fg.B, background.B));
        }
        // 문자열 길이로 열 너비를 추정한다. Excel의 AutoFit과 표시 폭이 다를 수 있다.
        public void FitTextColumn(int c, int minimum, int maximum)
        {
            Bounds(1, c);
            if (minimum < 1 || maximum > 255 || minimum > maximum)
                throw new ArgumentException("열 너비 범위");
            int width = minimum;
            foreach (var row in Rows)
            {
                if (!row.Value.TryGetValue(c, out var cell) || cell.Type != Kind.Text ||
                   Merges.Any(m => m.Contains(row.Key, c)))
                    continue;
                foreach (var line in cell.Value.Split('\n'))
                    width = Math.Max(width, line.Sum(ch => ch < 128 ? 1 : 2) + 3);
            }
            ColumnWidth(c, Math.Min(width, maximum));
        }
        public void CellFont(int r, int c, string name, int size, string rgb, bool bold = false, bool italic = false, bool underline = false)
        {
            if (string.IsNullOrWhiteSpace(name) || name.Length > 31 || size < 1 || size > 409)
                throw new ArgumentException("글꼴 설정");
            var i = At(r, c);
            i.Style.Font = name;
            i.Style.Size = size;
            i.Style.Ink = Color(rgb);
            i.Style.Bold = bold;
            i.Style.Italic = italic;
            i.Style.Underline = underline;
        }
        public void CellBorder(int r, int c, Line line, string rgb)
        {
            if (!Enum.IsDefined(typeof(Line), line))
                throw new ArgumentOutOfRangeException("border");
            var i = At(r, c);
            i.Style.Border = line;
            i.Style.Edge = Color(rgb);
        }
        public void CellAlign(int r, int c, Align horizontal, Vertical vertical = Vertical.Center)
        {
            if (!Enum.IsDefined(typeof(Align), horizontal) || !Enum.IsDefined(typeof(Vertical), vertical))
                throw new ArgumentException("정렬 설정");
            var i = At(r, c);
            i.Style.H = horizontal;
            i.Style.V = vertical;
        }
        public void WrapText(int r, int c, bool wrap = true)
        {
            At(r, c).Style.Wrap = wrap;
        }
        public void RotateText(int r, int c, int angle)
        {
            if (angle < -90 || angle > 90)
                throw new ArgumentOutOfRangeException("angle");
            At(r, c).Style.Rotation = angle;
        }
        public void NumberFormat(int r, int c, string code)
        {
            if (String.IsNullOrEmpty(code) || code.Length > 100)
                throw new ArgumentException("표시 형식");
            At(r, c).Style.Format = XmlConvert.VerifyXmlChars(code);
        }
        public void RowHeight(int r, double value)
        {
            Bounds(r, 1);
            if (!(value > 0 && value <= 409))
                throw new ArgumentException("행 높이");
            Height[r] = value;
        }
        public void ColumnWidth(int c, double value)
        {
            Bounds(1, c);
            if (!(value > 0 && value <= 255))
                throw new ArgumentException("열 너비");
            Width[c] = value;
        }
        public void GridLines(bool visible)
        {
            Grid = visible;
        }
        public void Freeze(int rows, int columns)
        {
            Bounds(rows + 1, columns + 1);
            FreezeR = rows;
            FreezeC = columns;
        }
        /// <summary>병합 영역의 좌상단에만 값을 둔다. 덮어쓰거나 겹치는 병합은 거부한다.</summary>
        public void CellMerge(int r, int c, int endR, int endC)
        {
            Bounds(r, c);
            Bounds(endR, endC);
            if (r > endR || c > endC || (r == endR && c == endC) || (long)(endR - r + 1) * (endC - c + 1) > 100000)
                throw new ArgumentException("병합 범위 오류");
            if (Merges.Any(x => x.R <= endR && x.EndR >= r && x.C <= endC && x.EndC >= c))
                throw new InvalidOperationException("병합 겹침");
            for (int y = r; y <= endR; y++)
                for (int x = c; x <= endC; x++)
                    if ((y != r || x != c) && Rows.TryGetValue(y, out var row) && row.ContainsKey(x))
                        throw new InvalidOperationException("병합 시 값 손실");
            At(r, c);
            for (int y = r; y <= endR; y++)
                for (int x = c; x <= endC; x++)
                    if (y != r || x != c)
                        covered.Add(((long)y << 16) + x);
            MaxR = Math.Max(MaxR, endR);
            MaxC = Math.Max(MaxC, endC);
            Merges.Add(new Area { R = r, C = c, EndR = endR, EndC = endC });
        }
    }
}
