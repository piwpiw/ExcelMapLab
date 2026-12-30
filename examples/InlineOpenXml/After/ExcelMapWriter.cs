// ExcelMapLab | MIT | Copyright (c) 2026 ExcelMapLab contributors
// 기존 .NET Framework 4.8 프로젝트에 이 파일 하나를 추가한다. MapLab.Core.dll은 사용하지 않는다.
// 원본 변경 시 tools/pack_inline.py로 생성한다. 상세 조건은 LICENSE와 Notices를 참고한다.
namespace ExcelMapInline
{
    using System;
    using System.IO;

    // 저장 작업마다 새 객체를 만든다. 좌표는 1부터 시작한다.
    internal sealed class ExcelMapWriter
    {
        readonly MapBook book = new MapBook();
        readonly Action<string> log;
        internal Sheet Sheet { get; private set; }

        internal ExcelMapWriter(Action<string> log, string sheetName = "Map")
        {
            this.log = log ?? throw new ArgumentNullException("log");
            CheckedFile.RequireRuntime(log);
            CheckedFile.Load("DocumentFormat.OpenXml.dll", "29816A4FCA1EE01DEEFBCFC777FB57B7161BECA1A6CF21EE9AD0F3395EBCEA30", log);
            CheckedFile.Load("DocumentFormat.OpenXml.Framework.dll", "17245C964EEC15C0F218DB0EC30689B0145C0BDF72BB6ED045D3392A16A7AC32", log);
            Sheet = book.AddSheet(sheetName);
        }

        internal void AddSheet(string name)
        {
            Sheet = book.AddSheet(name);
        }

        // 검증에 실패하면 예외를 그대로 전달한다. 사용자에게는 성공한 경로만 보여 준다.
        internal string SaveAs(string path)
        {
            if (String.IsNullOrWhiteSpace(path))
                throw new ArgumentException("저장할 .xlsx 경로가 필요합니다.");
            string full = Path.GetFullPath(path);
            CheckedFile.Write(book, full, log, "OpenXml", temp => OpenXmlEngine.Write(book, temp, log));
            return full;
        }
    }
}

namespace ExcelMapInline
{
    using System;
    using System.Collections.Generic;
    using System.Globalization;
    using System.Linq;
    using System.Xml;

    internal enum Line
    {
        None, Thin, Medium, Thick, Dashed, Double
    }
    internal enum Align
    {
        Left, Center, Right
    }
    internal enum Vertical
    {
        Top, Center, Bottom
    }
    internal enum Kind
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
    internal sealed class MapBook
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

    internal sealed class Sheet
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

namespace ExcelMapInline
{
    using System;
    using System.Diagnostics;
    using System.IO;
    using System.Reflection;
    using System.Security.Cryptography;
    using Microsoft.Win32;

    // 공통 DLL 방식과 소스 직접 통합 방식이 같은 파일 검사와 저장 순서를 사용한다.
    internal static class CheckedFile
    {
        internal static void RequireRuntime(Action<string> log)
        {
            int release = Convert.ToInt32(Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full", "Release", 0));
            log("Framework " + release + " / " + IntPtr.Size * 8 + "bit");
            if (release < 528040)
                throw new NotSupportedException(".NET Framework 4.8 이상 필요");
        }

        internal static Assembly Load(string name, string sha256, Action<string> log)
        {
            var file = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, name);
            if (!File.Exists(file))
                throw new FileNotFoundException("DLL 누락 " + name);
            using (var h = SHA256.Create())
            using (var stream = File.OpenRead(file))
                if (BitConverter.ToString(h.ComputeHash(stream)).Replace("-", "") != sha256)
                    throw new FileLoadException("DLL 해시 불일치 " + name);
            var actual = Assembly.Load(AssemblyName.GetAssemblyName(file));
            if (!String.Equals(actual.Location, file, StringComparison.OrdinalIgnoreCase))
            {
                using (var h = SHA256.Create())
                using (var stream = File.OpenRead(actual.Location))
                    if (BitConverter.ToString(h.ComputeHash(stream)).Replace("-", "") != sha256)
                        throw new FileLoadException("다른 DLL 로드 " + actual.Location);
                log("동일 파일 로드 " + actual.Location);
            }
            log("DLL OK " + name + " " + actual.GetName().Version);
            return actual;
        }

        // 생성과 재검증이 성공한 뒤에만 같은 폴더 안에서 최종 파일명으로 이동한다.
        internal static void Write(MapBook book, string path, Action<string> log, string label, Action<string> generate)
        {
            path = Path.GetFullPath(path);
            if (!String.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("xlsx 전용");
            log("입력 검사 / " + label);
            int total = book.Prepare();
            log("입력 " + total + "셀 / 서식 " + book.Styles.Count + "개");
            string dir = Path.GetDirectoryName(path);
            Directory.CreateDirectory(dir);
            if (File.Exists(path) || Directory.Exists(path))
                throw new IOException("같은 이름의 파일을 보존합니다.");
            string stage = Path.Combine(dir, "." + Guid.NewGuid().ToString("N") + ".xlsx");
            var watch = Stopwatch.StartNew();
            try
            {
                generate(stage);
                log("생성 " + watch.ElapsedMilliseconds + " ms / 다시 열어 검증 시작");
                Readback.Check(stage, book, log);
                log("검증 완료 / 최종 파일 확정");
                File.Move(stage, path);
            }
            finally
            {
                if (File.Exists(stage))
                    try
                    {
                        File.Delete(stage);
                    }
                    catch (Exception e) { log("임시 파일 정리 실패 " + stage + " " + e.Message); }
            }
        }
    }
}

namespace ExcelMapInline
{
    using System;
    using System.IO;
    using System.Linq;
    using System.Xml.Linq;
    using System.Xml;
    using System.Text;
    using DocumentFormat.OpenXml;
    using DocumentFormat.OpenXml.Packaging;
    using DocumentFormat.OpenXml.Spreadsheet;

    // 공통 버퍼를 좌표 순서로 읽어 XML에 행 단위로 기록한다. Excel 프로세스는 시작하지 않는다.
    internal static class OpenXmlEngine
    {
        internal static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static XElement E(string tag, params object[] items) => new XElement(Ns + tag, items);
        static XAttribute A(string tag, object value) => new XAttribute(tag, value);
        static string Lower(object v) => v.ToString().ToLowerInvariant();
        // 숫자 형식과 팔레트를 먼저 확정해야 셀이 올바른 서식 번호를 참조한다.
        static void Styles(WorkbookStylesPart part, MapBook book)
        {
            var formats = E("numFmts");
            var fonts = E("fonts", E("font", E("sz", A("val", 11)), E("name", A("val", "Calibri"))));
            var fills = E("fills", E("fill", E("patternFill", A("patternType", "none"))), E("fill", E("patternFill", A("patternType", "gray125"))));
            var borders = E("borders", E("border"));
            var xfs = E("cellXfs", E("xf", A("numFmtId", 0), A("fontId", 0), A("fillId", 0), A("borderId", 0), A("xfId", 0)));
            var custom = book.Styles.Select(s => s.Format).Distinct().Where(f => f != "General" && f != "@").ToList();
            for (int i = 0; i < custom.Count; i++)
                formats.Add(E("numFmt", A("numFmtId", 164 + i), A("formatCode", custom[i])));
            var colors = book.Styles.Select(s => s.Fill).Where(c => c != null).Distinct().ToList();
            foreach (string color in colors)
                fills.Add(E("fill", E("patternFill", A("patternType", "solid"), E("fgColor", A("rgb", "FF" + color)))));
            for (int i = 0; i < book.Styles.Count; i++)
            {
                var s = book.Styles[i];
                fonts.Add(E("font", s.Bold ? E("b") : null, s.Italic ? E("i") : null, s.Underline ? E("u") : null,
                    E("sz", A("val", s.Size)), E("color", A("rgb", "FF" + s.Ink)), E("name", A("val", s.Font))));
                var border = E("border");
                if (s.Border != Line.None)
                    foreach (string edge in new[] { "left", "right", "top", "bottom" })
                        border.Add(E(edge, A("style", Lower(s.Border)), E("color", A("rgb", "FF" + s.Edge))));
                borders.Add(border);
                int n = s.Format == "General" ? 0 : s.Format == "@" ? 49 : 164 + custom.IndexOf(s.Format);
                xfs.Add(E("xf", A("numFmtId", n), A("fontId", i + 1), A("fillId", s.Fill == null ? 0 : 2 + colors.IndexOf(s.Fill)),
                    A("borderId", i + 1), A("xfId", 0), A("applyFont", 1), A("applyFill", 1), A("applyBorder", 1), A("applyAlignment", 1), A("applyNumberFormat", 1),
                    E("alignment", A("horizontal", Lower(s.H)), A("vertical", Lower(s.V)), A("wrapText", s.Wrap ? 1 : 0), A("textRotation", s.Rotation < 0 ? 90 - s.Rotation : s.Rotation))));
            }
            var root = E("styleSheet", custom.Count > 0 ? formats : null, fonts, fills, borders,
                E("cellStyleXfs", E("xf", A("numFmtId", 0), A("fontId", 0), A("fillId", 0), A("borderId", 0))), xfs,
                E("cellStyles", E("cellStyle", A("name", "Normal"), A("xfId", 0), A("builtinId", 0))));
            using (var stream = part.GetStream(FileMode.Create, FileAccess.Write))
                root.Save(stream, SaveOptions.DisableFormatting);
        }
        internal static void Write(MapBook book, string path, Action<string> log)
        {
            using (var output = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
            {
                var wb = output.AddWorkbookPart();
                var sheets = new Sheets();
                wb.Workbook = new Workbook(sheets, new CalculationProperties { FullCalculationOnLoad = true });
                Styles(wb.AddNewPart<WorkbookStylesPart>(), book);
                uint index = 0;
                foreach (var s in book.Sheets)
                {
                    log("Open XML / " + s.Name);
                    var part = wb.AddNewPart<WorksheetPart>();
                    sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet { Name = s.Name, Id = wb.GetIdOfPart(part), SheetId = ++index });
                    using (var w = OpenXmlWriter.Create(part))
                    {
                        w.WriteStartElement(new Worksheet());
                        var view = new SheetView { WorkbookViewId = 0, ShowGridLines = s.Grid };
                        if (s.FreezeR + s.FreezeC > 0)
                            view.Append(new Pane
                            {
                                HorizontalSplit = s.FreezeC,
                                VerticalSplit = s.FreezeR,
                                TopLeftCell = Sheet.Ref(s.FreezeR + 1, s.FreezeC + 1),
                                State = PaneStateValues.Frozen,
                                ActivePane = s.FreezeC == 0 ? PaneValues.BottomLeft : s.FreezeR == 0 ? PaneValues.TopRight : PaneValues.BottomRight
                            });
                        w.WriteElement(new SheetViews(view));
                        if (s.Width.Count > 0)
                        {
                            var cols = new Columns();
                            foreach (var kv in s.Width)
                                cols.Append(new Column { Min = (uint)kv.Key, Max = (uint)kv.Key, Width = kv.Value + 0.71, CustomWidth = true });
                            w.WriteElement(cols);
                        }
                        w.WriteStartElement(new SheetData());
                        foreach (int r in s.Rows.Keys.Union(s.Height.Keys).OrderBy(y => y))
                        {
                            var row = new Row { RowIndex = (uint)r };
                            if (s.Height.TryGetValue(r, out double height))
                            {
                                row.Height = height;
                                row.CustomHeight = true;
                            }
                            w.WriteStartElement(row);
                            if (s.Rows.TryGetValue(r, out var values))
                                foreach (var kv in values)
                                {
                                    var a = kv.Value;
                                    var cell = new Cell { CellReference = Sheet.Ref(r, kv.Key), StyleIndex = (uint)a.Id + 1 };
                                    switch (a.Type)
                                    {
                                        case Kind.Text:
                                            cell.DataType = CellValues.InlineString;
                                            cell.InlineString = new InlineString(new Text(a.Value) { Space = SpaceProcessingModeValues.Preserve });
                                            break;
                                        case Kind.Boolean:
                                            cell.DataType = CellValues.Boolean;
                                            cell.CellValue = new CellValue(a.Value);
                                            break;
                                        case Kind.Formula:
                                            cell.CellFormula = new CellFormula(a.Value);
                                            break;
                                        default:
                                            cell.CellValue = new CellValue(a.Value);
                                            break;
                                    }
                                    w.WriteElement(cell);
                                }
                            w.WriteEndElement();
                        }
                        w.WriteEndElement();
                        if (s.Merges.Count > 0)
                            w.WriteElement(new MergeCells(s.Merges.Select(a => new MergeCell { Reference = a.Address })));
                        w.WriteEndElement();
                    }
                }
            }
        }
    }
}

namespace ExcelMapInline
{
    using System;
    using System.IO;
    using System.IO.Compression;
    using System.Linq;
    using System.Xml;
    using System.Xml.Linq;
    using System.Collections.Generic;
    using System.Globalization;

    // 엔진과 독립된 ZIP·XML 판독기로 공통 출력 규격을 검사한다. 임의의 Excel 문서용이 아니다.
    internal sealed class Readback
    {
        static readonly XNamespace N = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        readonly XmlReaderSettings safe = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreWhitespace = false, MaxCharactersInDocument = 268435456 };
        readonly ZipArchive zip;
        XElement[] fills, fonts, borders, formats;
        readonly Dictionary<int, string> numbers = new Dictionary<int, string> { { 0, "General" }, { 1, "0" }, { 2, "0.00" }, { 3, "#,##0" }, { 4, "#,##0.00" }, { 9, "0%" }, { 10, "0.00%" }, { 49, "@" } };
        string[] strings;
        readonly HashSet<long> checkedStyles = new HashSet<long>();
        Readback(ZipArchive z)
        {
            zip = z;
        }
        static void Need(bool ok, string reason)
        {
            if (!ok)
                throw new InvalidDataException(reason);
        }
        Stream Part(string name)
        {
            var e = zip.GetEntry(name);
            if (e == null || e.Length > 268435456)
                throw new InvalidDataException("파트 누락 또는 검사 크기 초과 " + name);
            return e.Open();
        }
        XElement Load(string name)
        {
            using (var s = Part(name))
            using (var x = XmlReader.Create(s, safe))
                return XElement.Load(x, LoadOptions.PreserveWhitespace);
        }
        static bool Yes(string text) => text == "1" || text == "true";
        static string Text(XElement cell) => string.Concat(cell.Descendants(N + "t").Select(a => a.Value));
        static string Rgb(XElement e)
        {
            string hex = (string)e?.Attribute("rgb");
            return hex != null && hex.Length == 8 ? hex.Substring(2).ToUpperInvariant() : hex;
        }
        static string RelPath(string s) => s.StartsWith("/") ? s.Substring(1) : "xl/" + s;
        internal static void Check(string file, MapBook expected, Action<string> log)
        {
            using (var zip = ZipFile.OpenRead(file))
                new Readback(zip).Run(expected, log);
        }
        void Run(MapBook expected, Action<string> log)
        {
            Need(zip.Entries.Select(e => e.FullName).Distinct().Count() == zip.Entries.Count, "중복 ZIP 항목");
            Load("[Content_Types].xml");
            var rels = Load("xl/_rels/workbook.xml.rels").Elements().ToDictionary(e => (string)e.Attribute("Id"), e => RelPath((string)e.Attribute("Target")));
            var workbook = Load("xl/workbook.xml");
            Need(!Yes((string)workbook.Element(N + "workbookPr")?.Attribute("date1904")), "날짜 기준 불일치");
            var tabs = workbook.Element(N + "sheets").Elements(N + "sheet").ToArray();
            Need(tabs.Length == expected.Sheets.Count, "시트 수");
            var styles = Load("xl/styles.xml");
            fills = styles.Element(N + "fills").Elements(N + "fill").ToArray();
            fonts = styles.Element(N + "fonts").Elements(N + "font").ToArray();
            borders = styles.Element(N + "borders").Elements(N + "border").ToArray();
            formats = styles.Element(N + "cellXfs").Elements(N + "xf").ToArray();
            if (styles.Element(N + "numFmts") != null)
                foreach (var e in styles.Element(N + "numFmts").Elements(N + "numFmt"))
                    numbers[(int)e.Attribute("numFmtId")] = (string)e.Attribute("formatCode");
            strings = zip.GetEntry("xl/sharedStrings.xml") == null ? new string[0] :
                Load("xl/sharedStrings.xml").Elements(N + "si").Select(Text).ToArray();
            for (int k = 0; k < tabs.Length; k++)
            {
                var s = expected.Sheets[k];
                Need((string)tabs[k].Attribute("name") == s.Name && ((string)tabs[k].Attribute("state") ?? "visible") == "visible", "시트 이름 또는 숨김 " + s.Name);
                using (var stream = Part(rels[(string)tabs[k].Attribute(Rel + "id")]))
                using (var reader = XmlReader.Create(stream, safe))
                    ReadSheet(reader, s, log);
            }
        }
        void ReadSheet(XmlReader x, Sheet s, Action<string> log)
        {
            var merges = new HashSet<string>(s.Merges.Select(a => a.Address));
            var widths = new HashSet<int>(s.Width.Keys);
            var heights = new HashSet<int>(s.Height.Keys);
            bool viewSeen = false, frozen = false;
            int count = 0, lastRow = 0;
            x.MoveToContent();
            Need(x.LocalName == "worksheet" && x.NamespaceURI == N.NamespaceName, "워크시트 누락");
            while (!x.EOF)
            {
                if (x.NodeType != XmlNodeType.Element || x.NamespaceURI != N.NamespaceName)
                {
                    x.Read();
                    continue;
                }
                switch (x.LocalName)
                {
                    case "sheetView":
                        viewSeen = true;
                        Need((x.GetAttribute("showGridLines") == null || Yes(x.GetAttribute("showGridLines"))) == s.Grid, "눈금선 " + s.Name);
                        break;
                    case "pane":
                        frozen = x.GetAttribute("state") == "frozen" || x.GetAttribute("state") == "frozenSplit";
                        Need(double.Parse(x.GetAttribute("xSplit") ?? "0", Sheet.Inv) == s.FreezeC && double.Parse(x.GetAttribute("ySplit") ?? "0", Sheet.Inv) == s.FreezeR, "틀 고정 " + s.Name);
                        break;
                    case "col":
                        int a = int.Parse(x.GetAttribute("min")), b = int.Parse(x.GetAttribute("max"));
                        Need(a > 0 && b <= 16384 && a <= b, "열 범위");
                        for (int col = a; col <= b; col++)
                            if (s.Width.TryGetValue(col, out double width))
                            {
                                Need(!Yes(x.GetAttribute("hidden")) && Math.Abs(double.Parse(x.GetAttribute("width"), Sheet.Inv) - width - 0.71) < 0.35, "열 너비 " + s.Name + " C" + col + " actual=" + x.GetAttribute("width"));
                                widths.Remove(col);
                            }
                        break;
                    case "mergeCell":
                        Need(merges.Remove(x.GetAttribute("ref")), "병합 오류 " + s.Name + " " + x.GetAttribute("ref"));
                        break;
                    case "row":
                        int r = int.Parse(x.GetAttribute("r"));
                        Need(r > lastRow && !Yes(x.GetAttribute("hidden")), "행 순서 또는 숨김 " + r);
                        lastRow = r;
                        if (s.Height.TryGetValue(r, out double height))
                        {
                            Need(Math.Abs(double.Parse(x.GetAttribute("ht") ?? "0", Sheet.Inv) - height) < 0.6, "행 높이 " + s.Name + " R" + r);
                            heights.Remove(r);
                        }
                        var row = (XElement)XNode.ReadFrom(x);
                        s.Rows.TryGetValue(r, out var expected);
                        var actual = row.Elements(N + "c").Where(c => c.Element(N + "v") != null || c.Element(N + "is") != null || c.Element(N + "f") != null).ToArray();
                        Need((expected?.Count ?? 0) == actual.Length, s.Name + " R" + r + " 값 누락 또는 추가");
                        int at = 0;
                        if (expected != null)
                            foreach (var p in expected)
                            {
                                string pos = Sheet.Ref(r, p.Key);
                                var c = actual[at++];
                                Need((string)c.Attribute("r") == pos, s.Name + "!" + pos + " 좌표");
                                var entry = p.Value;
                                string type = (string)c.Attribute("t") ?? "n";
                                string value = (string)c.Element(N + "v");
                                string formula = (string)c.Element(N + "f");
                                bool ok = false;
                                if (entry.Type == Kind.Formula)
                                    ok = formula == entry.Value && type != "e";
                                else if (formula == null)
                                {
                                    switch (entry.Type)
                                    {
                                        case Kind.Text:
                                            ok = (type == "s" ? strings[int.Parse(value)] : type == "inlineStr" ? Text(c) : null) == entry.Value;
                                            break;
                                        case Kind.Boolean:
                                            ok = type == "b" && value == entry.Value;
                                            break;
                                        case Kind.Number:
                                            ok = type == "n" && decimal.TryParse(value, NumberStyles.Float, Sheet.Inv, out decimal number) && number == decimal.Parse(entry.Value, Sheet.Inv);
                                            break;
                                    }
                                }
                                Need(ok, s.Name + "!" + pos + " 값 또는 자료형 " + entry.Type + " / " + type);
                                int style = (int?)c.Attribute("s") ?? 0;
                                if (checkedStyles.Add(((long)entry.Id << 32) + (uint)style))
                                    CheckStyle(entry.Style, style, s.Name + "!" + pos);
                                count++;
                            }
                        continue;
                }
                x.Read();
            }
            Need(count == s.Rows.Values.Sum(v => v.Count), s.Name + " 전체 셀 개수");
            Need(merges.Count == 0 && widths.Count == 0 && heights.Count == 0, s.Name + " 병합 또는 크기 누락");
            Need((viewSeen || s.Grid) && frozen == (s.FreezeR + s.FreezeC > 0), s.Name + " 화면 설정");
            log(s.Name + " / " + count + "셀 / 병합 " + s.Merges.Count + " / 값·서식 대조 통과");
        }
        static bool On(XElement e) => e != null && (e.Attribute("val") == null || Yes((string)e.Attribute("val")));
        // 실제 서식 번호는 작성기마다 달라서 글꼴, 채우기, 표시 형식, 테두리를 직접 비교한다.
        void CheckStyle(Style f, int id, string pos)
        {
            var xf = formats[id];
            var font = fonts[(int?)xf.Attribute("fontId") ?? 0];
            var fill = fills[(int?)xf.Attribute("fillId") ?? 0].Element(N + "patternFill");
            var border = borders[(int?)xf.Attribute("borderId") ?? 0];
            var align = xf.Element(N + "alignment");
            string code = numbers.TryGetValue((int?)xf.Attribute("numFmtId") ?? 0, out string fmt) ? fmt : "?";
            Need(code.Replace("\\", "") == f.Format, pos + " 표시 형식 " + code);
            Need((string)font.Element(N + "name")?.Attribute("val") == f.Font && (double?)font.Element(N + "sz")?.Attribute("val") == f.Size &&
                Rgb(font.Element(N + "color")) == f.Ink, pos + " 폰트");
            Need(On(font.Element(N + "b")) == f.Bold && On(font.Element(N + "i")) == f.Italic &&
                (font.Element(N + "u") != null && (string)font.Element(N + "u").Attribute("val") != "none") == f.Underline, pos + " 글자 속성");
            string pattern = (string)fill?.Attribute("patternType") ?? "none";
            Need(f.Fill == null ? pattern == "none" : pattern == "solid" && Rgb(fill.Element(N + "fgColor")) == f.Fill, pos + " 배경색");
            foreach (var side in new[] { "left", "right", "top", "bottom" })
            {
                var e = border.Element(N + side);
                Need(((string)e?.Attribute("style") ?? "none") == f.Border.ToString().ToLowerInvariant() &&
                    (f.Border == Line.None || Rgb(e.Element(N + "color")) == f.Edge), pos + " 테두리 " + side);
            }
            Need((string)align?.Attribute("horizontal") == f.H.ToString().ToLowerInvariant() &&
                ((string)align?.Attribute("vertical") ?? "bottom") == f.V.ToString().ToLowerInvariant(), pos + " 정렬");
            Need(Yes((string)align?.Attribute("wrapText")) == f.Wrap && ((int?)align?.Attribute("textRotation") ?? 0) == (f.Rotation < 0 ? 90 - f.Rotation : f.Rotation), pos + " 줄바꿈 또는 회전");
        }
    }
}
