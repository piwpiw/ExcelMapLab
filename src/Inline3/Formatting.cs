namespace ExcelMapInline
{
    using System;
    using System.Collections.Generic;
    using System.Drawing;
    using System.Xml;

    public partial class ExcelMapWriter
    {
        // RGB 색상은 재사용한다. 반투명 배경은 명시한 불투명 바탕색과 합성한다.
        readonly Dictionary<int, string> palette = new Dictionary<int, string>();
        string Blend(Color fg, Color background)
        {
            if (background.A != 255)
                throw new ArgumentException("바탕색은 불투명해야 합니다.", nameof(background));
            int alpha = fg.A;
            int red = (fg.R * alpha + background.R * (255 - alpha) + 127) / 255;
            int green = (fg.G * alpha + background.G * (255 - alpha) + 127) / 255;
            int blue = (fg.B * alpha + background.B * (255 - alpha) + 127) / 255;
            int key = (red << 16) | (green << 8) | blue;
            if (palette.TryGetValue(key, out string rgb))
                return rgb;
            rgb = key.ToString("X6", Inv);
            if (palette.Count < 1024)
                palette.Add(key, rgb);
            return rgb;
        }

        // 값이 없는 셀에도 색이나 선을 지정할 수 있다. 재지정하면 마지막 색을 반영한다.
        public void CellBackColor(int r, int c, Color color) => CellBackColor(r, c, color, Color.White);
        public void CellBackColor(int r, int c, Color fg, Color background)
        {
            string color = Blend(fg, background);
            At(r, c, true).Style.Fill = color;
        }
        public void CellBackColor(int r, int c, string rgb)
        {
            string color = Styles.Color(rgb);
            At(r, c, true).Style.Fill = color;
        }
        public void ClearFill(int r, int c) => At(r, c, true).Style.Fill = null;

        static string CheckedFormat(string code)
        {
            if (String.IsNullOrEmpty(code) || code.Length > 255)
                throw new ArgumentException("숫자 표시 형식은 1~255자여야 합니다.", nameof(code));
            return XmlConvert.VerifyXmlChars(code);
        }
        public void SetFormat(int r, int c, string format) => NumberFormat(r, c, format);
        public void NumberFormat(int r, int c, string code)
        {
            string format = CheckedFormat(code);
            At(r, c, true).Style.Format = format;
        }

        static string CheckedFont(string name)
        {
            if (String.IsNullOrWhiteSpace(name) || name.Length > 31)
                throw new ArgumentException("글꼴 이름을 확인하세요.", nameof(name));
            return XmlConvert.VerifyXmlChars(name);
        }
        static void CheckPointSize(double size)
        {
            if (!(size >= 1 && size <= 409))
                throw new ArgumentOutOfRangeException(nameof(size), "글꼴 크기는 1~409pt 범위입니다.");
        }
        static void ApplyFont(Entry e, string name, double size, string color, bool bold, bool italic, bool underline)
        {
            e.Style.Font = name;
            e.Style.Size = size;
            e.Style.Ink = color;
            e.Style.Bold = bold;
            e.Style.Italic = italic;
            e.Style.Underline = underline;
        }

        public void CellFont(int r, int c, string name, double size, string rgb,
                             bool bold = false, bool italic = false, bool underline = false)
        {
            CheckedFont(name);
            CheckPointSize(size);
            string color = Styles.Color(rgb);
            ApplyFont(At(r, c, true), name, size, color, bold, italic, underline);
        }

        // 개별 속성은 앞서 지정한 나머지 글꼴 정보를 유지한다.
        public void FontName(int r, int c, string name)
        {
            CheckedFont(name);
            At(r, c, true).Style.Font = name;
        }
        public void FontSize(int r, int c, double size)
        {
            CheckPointSize(size);
            At(r, c, true).Style.Size = size;
        }
        public void FontColor(int r, int c, string rgb)
        {
            string color = Styles.Color(rgb);
            At(r, c, true).Style.Ink = color;
        }
        public void FontBold(int r, int c, bool enabled = true) => At(r, c, true).Style.Bold = enabled;
        public void FontItalic(int r, int c, bool enabled = true) => At(r, c, true).Style.Italic = enabled;
        public void FontUnderline(int r, int c, bool enabled = true) => At(r, c, true).Style.Underline = enabled;
        public void FontStrike(int r, int c, bool enabled = true) => At(r, c, true).Style.Strike = enabled;
        public void FontScript(int r, int c, string script)
        {
            string kind = script?.ToLowerInvariant();
            if (kind != null && kind != "baseline" && kind != "superscript" && kind != "subscript")
                throw new ArgumentException("baseline, superscript, subscript 중 하나를 사용하세요.", nameof(script));
            At(r, c, true).Style.Script = kind;
        }

        // 강조 범위는 줄바꿈을 LF로 통일한 C# 문자열에서 0부터 센다. 서로게이트 쌍을 쪼개지 않는다.
        public void CellRichText(int r, int c, string text, int start, int length, string rgb)
        {
            string value = Text(text);
            string color = Styles.Color(rgb);
            if (start < 0 || length < 1 || start > value.Length - length)
                throw new ArgumentOutOfRangeException(nameof(start), "강조 범위가 문자열을 벗어났습니다.");
            var runs = new[] {
                XmlConvert.VerifyXmlChars(value.Substring(0, start)),
                XmlConvert.VerifyXmlChars(value.Substring(start, length)),
                XmlConvert.VerifyXmlChars(value.Substring(start + length))
            };
            CellText(r, c, value);
            var e = FindCell(r, c);
            e.Runs = runs;
            e.RichColor = color;
        }

        public void CellAlign(int r, int c, Align horizontal, Vertical vertical = Vertical.Center)
        {
            if (!Enum.IsDefined(typeof(Align), horizontal) || !Enum.IsDefined(typeof(Vertical), vertical))
                throw new ArgumentOutOfRangeException(nameof(horizontal), "정렬 설정을 확인하세요.");
            var e = At(r, c, true);
            e.Style.Horizontal = horizontal.ToString().ToLowerInvariant();
            e.Style.Vertical = vertical.ToString().ToLowerInvariant();
        }
        public void WrapText(int r, int c, bool wrap = true)
        {
            var e = At(r, c, true);
            e.Style.Wrap = wrap;
            if (wrap)
                e.Style.Shrink = false;
        }
        public void ShrinkToFit(int r, int c, bool enabled = true)
        {
            var e = At(r, c, true);
            e.Style.Shrink = enabled;
            if (enabled)
                e.Style.Wrap = false;
        }
        public void Indent(int r, int c, int level)
        {
            if (level < 0 || level > 250)
                throw new ArgumentOutOfRangeException(nameof(level));
            var e = At(r, c, true);
            if (level > 0 && e.Style.Horizontal != "right" && e.Style.Horizontal != "distributed")
                e.Style.Horizontal = "left";
            e.Style.Indent = level;
        }
        public void RotateText(int r, int c, int angle)
        {
            if (angle < -90 || angle > 90)
                throw new ArgumentOutOfRangeException(nameof(angle));
            At(r, c, true).Style.Rotation = angle;
        }
        // 셀 잠금은 시트 보호가 켜져 있을 때 적용된다.
        public void CellLocked(int r, int c, bool locked = true) => At(r, c, true).Style.Unlocked = !locked;

        static readonly string[] LineNames = Enum.GetNames(typeof(Line));
        static string EdgeName(Line line)
        {
            if ((uint)line >= (uint)LineNames.Length)
                throw new ArgumentOutOfRangeException(nameof(line));
            return LineNames[(int)line];
        }
        public void CellBorder(int r, int c) => CellBorder(r, c, Line.Thin, "FFFFFF");
        public void CellBorder(int r, int c, Line line, string rgb) => CellEdge(r, c, "all", line, rgb);
        public void CellEdge(int r, int c, string side, Line line, string rgb)
        {
            string name = EdgeName(line);
            At(r, c, true).Style.Edge(side, name, rgb);
        }

        // 사각형 가장자리만 그릴 때는 내부 빈 칸을 만들지 않는다. 한 행·한 열 범위도 양쪽을 처리한다.
        public void RangeBorder(int r, int c, int endR, int endC, Line line, string rgb, bool inside = false)
        {
            Box(r, c, endR, endC);
            string name = EdgeName(line);
            string color = line == Line.None ? null : Styles.Color(rgb);
            if (inside)
            {
                for (int i = r; i <= endR; i++)
                    for (int j = c; j <= endC; j++)
                        At(i, j, true).Style.Edge("all", name, color);
                return;
            }
            for (int i = r; i <= endR; i++)
            {
                At(i, c, true).Style.Edge("left", name, color);
                At(i, endC, true).Style.Edge("right", name, color);
            }
            for (int j = c; j <= endC; j++)
            {
                At(r, j, true).Style.Edge("top", name, color);
                At(endR, j, true).Style.Edge("bottom", name, color);
            }
        }

        public void RangeInsideBorder(int r, int c, int endR, int endC, Line line, string rgb)
        {
            Box(r, c, endR, endC);
            string name = EdgeName(line);
            string color = line == Line.None ? null : Styles.Color(rgb);
            if (r == endR && c == endC)
                return;
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                {
                    var e = At(i, j, true);
                    if (i != r)
                        e.Style.Edge("top", name, color);
                    if (i != endR)
                        e.Style.Edge("bottom", name, color);
                    if (j != c)
                        e.Style.Edge("left", name, color);
                    if (j != endC)
                        e.Style.Edge("right", name, color);
                }
        }
        public void MergedBorder(int r, int c, Line line, string rgb)
        {
            Bounds(r, c);
            var a = current.Merges.Find(item => Contains(item, r, c));
            if (a == null)
                throw new InvalidOperationException("지정한 셀이 병합 영역이 아닙니다.");
            RangeBorder(a[0], a[1], a[2], a[3], line, rgb);
        }
        public void RangeFill(int r, int c, int endR, int endC, string rgb)
        {
            Box(r, c, endR, endC);
            string color = Styles.Color(rgb);
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                    At(i, j, true).Style.Fill = color;
        }
        public void RangeFont(int r, int c, int endR, int endC, string name, double size, string rgb,
                              bool bold = false, bool italic = false, bool underline = false)
        {
            Box(r, c, endR, endC);
            CheckedFont(name);
            CheckPointSize(size);
            string color = Styles.Color(rgb);
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                    ApplyFont(At(i, j, true), name, size, color, bold, italic, underline);
        }
        public void RangeFormat(int r, int c, int endR, int endC, string code)
        {
            Box(r, c, endR, endC);
            string format = CheckedFormat(code);
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                    At(i, j, true).Style.Format = format;
        }
    }
}
