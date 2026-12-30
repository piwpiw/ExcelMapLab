namespace ExcelMapInline
{
    using System;
    using System.Collections.Generic;
    using System.Globalization;
    using System.IO;
    using System.Xml;
    using System.Xml.Linq;
    using DocumentFormat.OpenXml.Packaging;

    // 셀을 복사해도 다른 셀의 선이나 글꼴이 바뀌지 않도록 값과 불변 문자열만 보관한다.
    internal struct CellStyle : IEquatable<CellStyle>
    {
        internal string Fill, Ink, Font, Format;
        internal bool Bold, Italic, Underline, Wrap, Shrink, Strike, Unlocked;
        internal double Size;
        internal int Rotation, Indent;
        internal string Horizontal, Vertical, Script;

        internal static CellStyle Normal => new CellStyle
        {
            Ink = "183049",
            Font = "맑은 고딕",
            Size = 10,
            Format = "General",
            Horizontal = "center",
            Vertical = "center"
        };

        // 대량 맵에서 각 변에 객체를 만들지 않는다. 상위 8비트는 선 종류, 나머지는 RGB다.
        internal uint Left, Right, Top, Bottom, Diagonal;
        internal bool DiagonalUp, DiagonalDown;
        static readonly string[] Lines =
        {
            "none", "thin", "medium", "thick", "dashed", "dotted", "double", "hair",
            "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"
        };

        internal static string LineName(uint code) => Lines[code >> 24];
        internal static string LineColor(uint code) => (code & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);

        internal void Edge(string side, string line, string rgb)
        {
            int id = 0;
            while (id < Lines.Length && !String.Equals(line, Lines[id], StringComparison.OrdinalIgnoreCase))
                id++;
            if (id == Lines.Length)
                throw new ArgumentException("지원하지 않는 테두리 종류 " + line, nameof(line));
            uint code = id == 0 ? 0 : ((uint)id << 24) |
                uint.Parse(Styles.Color(rgb), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture);
            switch (side?.ToLowerInvariant())
            {
                case "all":
                    Left = Right = Top = Bottom = code;
                    break;
                case "left":
                    Left = code;
                    break;
                case "right":
                    Right = code;
                    break;
                case "top":
                    Top = code;
                    break;
                case "bottom":
                    Bottom = code;
                    break;
                case "diagonalup":
                case "diagonaldown":
                    // XLSX의 양쪽 대각선은 선 종류와 색 하나를 공유한다.
                    bool up = String.Equals(side, "diagonalUp", StringComparison.OrdinalIgnoreCase);
                    if (code != 0 && (up ? DiagonalDown : DiagonalUp) && Diagonal != code)
                        throw new ArgumentException("교차하는 대각선은 종류와 색을 일치시켜야 합니다.");
                    if (up)
                        DiagonalUp = code != 0;
                    else
                        DiagonalDown = code != 0;
                    if (code != 0 || !(DiagonalUp || DiagonalDown))
                        Diagonal = code;
                    break;
                default:
                    throw new ArgumentException("테두리 방향 오류 " + side, nameof(side));
            }
        }

        internal string EdgeDescription(string side)
        {
            uint code;
            switch (side?.ToLowerInvariant())
            {
                case "left":
                    code = Left;
                    break;
                case "right":
                    code = Right;
                    break;
                case "top":
                    code = Top;
                    break;
                case "bottom":
                    code = Bottom;
                    break;
                case "diagonalup":
                    code = DiagonalUp ? Diagonal : 0;
                    break;
                case "diagonaldown":
                    code = DiagonalDown ? Diagonal : 0;
                    break;
                default:
                    throw new ArgumentException("개별 테두리의 방향을 지정하세요.", nameof(side));
            }
            return code == 0 ? "none" : LineName(code) + ":" + LineColor(code);
        }

        public bool Equals(CellStyle other)
        {
            return Fill == other.Fill && Ink == other.Ink && Font == other.Font && Format == other.Format
                && Bold == other.Bold && Italic == other.Italic && Underline == other.Underline && Wrap == other.Wrap
                && Shrink == other.Shrink && Strike == other.Strike && Unlocked == other.Unlocked
                && Size.Equals(other.Size) && Rotation == other.Rotation && Indent == other.Indent
                && Horizontal == other.Horizontal && Vertical == other.Vertical && Script == other.Script
                && Left == other.Left && Right == other.Right && Top == other.Top && Bottom == other.Bottom
                && Diagonal == other.Diagonal && DiagonalUp == other.DiagonalUp && DiagonalDown == other.DiagonalDown;
        }

        public override bool Equals(object obj) => obj is CellStyle other && Equals(other);

        public override int GetHashCode()
        {
            unchecked
            {
                int h = Fill?.GetHashCode() ?? 0;
                h = h * 31 + (Ink?.GetHashCode() ?? 0);
                h = h * 31 + (Font?.GetHashCode() ?? 0);
                h = h * 31 + (Format?.GetHashCode() ?? 0);
                h = h * 31 + Size.GetHashCode();
                h = h * 31 + Rotation;
                h = h * 31 + Indent;
                h = h * 31 + (Horizontal?.GetHashCode() ?? 0);
                h = h * 31 + (Vertical?.GetHashCode() ?? 0);
                h = h * 31 + (Script?.GetHashCode() ?? 0);
                h = h * 31 + (int)Left;
                h = h * 31 + (int)Right;
                h = h * 31 + (int)Top;
                h = h * 31 + (int)Bottom;
                h = h * 31 + (int)Diagonal;
                return h * 31 + (Bold ? 1 : 0) + (Italic ? 2 : 0) + (Underline ? 4 : 0) + (Wrap ? 8 : 0)
                    + (Shrink ? 16 : 0) + (Strike ? 32 : 0) + (Unlocked ? 64 : 0)
                    + (DiagonalUp ? 128 : 0) + (DiagonalDown ? 256 : 0);
            }
        }
    }

    // 셀 서식은 통합문서 단위로 중복을 제거한다. 첫 번째 항목은 기본 서식이다.
    internal sealed class Styles
    {
        readonly Dictionary<CellStyle, int> ids = new Dictionary<CellStyle, int>();
        readonly List<CellStyle> catalog = new List<CellStyle>();
        static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static XElement E(string name, params object[] children) => new XElement(Ns + name, children);
        static XAttribute A(string name, object value) => new XAttribute(name, value);

        internal Styles()
        {
            Register(CellStyle.Normal);
        }

        internal static string Color(string rgb)
        {
            if (rgb != null && rgb.Length == 7 && rgb[0] == '#')
                rgb = rgb.Substring(1);
            if (rgb == null || rgb.Length != 6)
                throw new ArgumentException("RRGGBB 형식의 색상을 지정하세요.", nameof(rgb));
            bool lower = false;
            foreach (char c in rgb)
            {
                if (!Uri.IsHexDigit(c))
                    throw new ArgumentException("색상에는 16진수만 사용할 수 있습니다.", nameof(rgb));
                lower |= c >= 'a' && c <= 'f';
            }
            return lower ? rgb.ToUpperInvariant() : rgb;
        }

        internal int Register(CellStyle style)
        {
            if (ids.TryGetValue(style, out int id))
                return id;
            if (String.IsNullOrWhiteSpace(style.Font) || style.Font.Length > 31 || !(style.Size >= 1 && style.Size <= 409))
                throw new ArgumentException("글꼴 이름 또는 크기 오류");
            if (style.Rotation < -90 || style.Rotation > 90 || style.Indent < 0 || style.Indent > 250)
                throw new ArgumentException("글자 회전 또는 들여쓰기 범위 오류");
            if (String.IsNullOrEmpty(style.Format) || style.Format.Length > 255)
                throw new ArgumentException("숫자 표시 형식 오류");
            XmlConvert.VerifyXmlChars(style.Font);
            XmlConvert.VerifyXmlChars(style.Format);
            switch (style.Horizontal)
            {
                case "general":
                case "left":
                case "center":
                case "right":
                case "fill":
                case "justify":
                case "centerContinuous":
                case "distributed":
                    break;
                default:
                    throw new ArgumentException("가로 정렬 오류 " + style.Horizontal);
            }
            switch (style.Vertical)
            {
                case "top":
                case "center":
                case "bottom":
                case "justify":
                case "distributed":
                    break;
                default:
                    throw new ArgumentException("세로 정렬 오류 " + style.Vertical);
            }
            if (style.Script != null && style.Script != "baseline" && style.Script != "superscript" && style.Script != "subscript")
                throw new ArgumentException("위첨자 또는 아래첨자 설정 오류");
            style.Ink = Color(style.Ink);
            if (style.Fill != null)
                style.Fill = Color(style.Fill);
            if (ids.TryGetValue(style, out id))
                return id;
            if (catalog.Count >= 64000)
                throw new InvalidOperationException("셀 서식이 너무 많습니다. 반복 서식을 통합하세요.");
            id = catalog.Count;
            ids.Add(style, id);
            catalog.Add(style);
            return id;
        }

        // 동일한 구성 요소를 다른 조합의 셀 서식에서도 재사용한다.
        sealed class Components
        {
            readonly Dictionary<XElement, int> indexes = new Dictionary<XElement, int>(XNode.EqualityComparer);
            internal readonly XElement Xml;
            internal Components(string name)
            {
                Xml = E(name);
            }

            internal int Add(XElement node)
            {
                if (indexes.TryGetValue(node, out int id))
                    return id;
                id = indexes.Count;
                indexes.Add(node, id);
                Xml.Add(node);
                return id;
            }
        }

        static XElement Font(CellStyle s)
        {
            return E("font",
                s.Bold ? E("b") : null, s.Italic ? E("i") : null, s.Strike ? E("strike") : null,
                s.Underline ? E("u") : null,
                s.Script == null ? null : E("vertAlign", A("val", s.Script)),
                E("sz", A("val", s.Size)), E("color", A("rgb", "FF" + s.Ink)), E("name", A("val", s.Font)));
        }

        static XElement Edge(string name, uint code)
        {
            return code == 0 ? null : E(name, A("style", CellStyle.LineName(code)),
                E("color", A("rgb", "FF" + CellStyle.LineColor(code))));
        }

        static XElement Border(CellStyle s)
        {
            return E("border", s.DiagonalUp ? A("diagonalUp", 1) : null, s.DiagonalDown ? A("diagonalDown", 1) : null,
                Edge("left", s.Left), Edge("right", s.Right), Edge("top", s.Top), Edge("bottom", s.Bottom),
                Edge("diagonal", s.Diagonal));
        }

        XElement Build()
        {
            var fonts = new Components("fonts");
            var fills = new Components("fills");
            var borders = new Components("borders");
            fills.Add(E("fill", E("patternFill", A("patternType", "none"))));
            fills.Add(E("fill", E("patternFill", A("patternType", "gray125"))));
            var formats = E("numFmts");
            var numbers = new Dictionary<string, int>(StringComparer.Ordinal) { { "General", 0 }, { "@", 49 } };
            var cells = E("cellXfs");
            foreach (CellStyle s in catalog)
            {
                int font = fonts.Add(Font(s));
                int fill = s.Fill == null ? 0 : fills.Add(E("fill", E("patternFill", A("patternType", "solid"),
                    E("fgColor", A("rgb", "FF" + s.Fill)))));
                int border = borders.Add(Border(s));
                if (!numbers.TryGetValue(s.Format, out int number))
                {
                    number = 164 + numbers.Count - 2;
                    numbers.Add(s.Format, number);
                    formats.Add(E("numFmt", A("numFmtId", number), A("formatCode", s.Format)));
                }
                var align = E("alignment", A("horizontal", s.Horizontal), A("vertical", s.Vertical),
                    A("textRotation", s.Rotation < 0 ? 90 - s.Rotation : s.Rotation), A("wrapText", s.Wrap ? 1 : 0),
                    s.Shrink ? A("shrinkToFit", 1) : null, s.Indent == 0 ? null : A("indent", s.Indent));
                cells.Add(E("xf", A("numFmtId", number), A("fontId", font), A("fillId", fill), A("borderId", border),
                    A("xfId", 0), A("applyFont", 1), A("applyFill", 1), A("applyBorder", 1), A("applyAlignment", 1),
                    A("applyNumberFormat", 1), s.Unlocked ? A("applyProtection", 1) : null,
                    align, s.Unlocked ? E("protection", A("locked", 0)) : null));
            }
            // 명시적인 기본 네임스페이스를 두어 저장 후에도 XML 비교가 일관되게 동작하게 한다.
            return E("styleSheet", A("xmlns", Ns.NamespaceName), formats.HasElements ? formats : null,
                fonts.Xml, fills.Xml, borders.Xml,
                E("cellStyleXfs", E("xf", A("numFmtId", 0), A("fontId", 0), A("fillId", 0), A("borderId", 0))),
                cells, E("cellStyles", E("cellStyle", A("name", "Normal"), A("xfId", 0), A("builtinId", 0))));
        }

        internal void Write(WorkbookStylesPart part)
        {
            using (var output = part.GetStream(FileMode.Create, FileAccess.Write))
                Build().Save(output, SaveOptions.DisableFormatting);
        }

        // 스타일 ID와 색, 선, 정렬 등의 실제 기록값을 다시 읽는다. 이 검사는 자체 생성 파일 전용이다.
        internal void Verify(WorkbookStylesPart part)
        {
            if (part == null)
                throw new InvalidDataException("서식 정보가 없습니다.");
            var options = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = 134217728
            };
            using (var input = part.GetStream(FileMode.Open, FileAccess.Read))
            using (var reader = XmlReader.Create(input, options))
            {
                if (!XNode.DeepEquals(Build(), XElement.Load(reader)))
                    throw new InvalidDataException("저장된 글꼴, 색상, 테두리 또는 표시 형식이 입력과 다릅니다.");
            }
        }
    }
}
