// ExcelMapLab | MIT | Copyright (c) 2026 ExcelMapLab contributors
// 기존 .NET Framework 4.6.2 프로젝트에 이 파일 하나를 추가한다. MapLab.Core.dll은 사용하지 않는다.
// 원본은 src/Inline3에 있다. tools/pack_inline.py로 생성한다.
namespace ExcelMapInline
{
    using System;
    using System.Diagnostics;
    using System.IO;
    using System.Reflection;
    using System.Security.Cryptography;
    using Microsoft.Win32;
    // 공통 DLL 방식과 소스 직접 통합 방식이 같은 파일 검사와 저장 순서를 사용한다.
    internal static class Dependencies
    {
        internal static void RequireRuntime(Action<string> log)
        {
            int release = Convert.ToInt32(Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full", "Release", 0));
            log("Framework " + release + " / " + IntPtr.Size * 8 + "bit");
            if (release < 394802)
                throw new NotSupportedException(".NET Framework 4.6.2 이상 필요");
        }

        internal static string CheckHash(string name, string sha256)
        {
            var file = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, name);
            if (!File.Exists(file))
                throw new FileNotFoundException("DLL 누락 " + name);
            using (var h = SHA256.Create())
            using (var stream = File.OpenRead(file))
                if (BitConverter.ToString(h.ComputeHash(stream)).Replace("-", "") != sha256)
                    throw new FileLoadException("DLL 해시 불일치 " + name);
            return file;
        }

        internal static void Check(Action<string> log)
        {
            RequireRuntime(log);
            CheckHash("DocumentFormat.OpenXml.dll", "29816A4FCA1EE01DEEFBCFC777FB57B7161BECA1A6CF21EE9AD0F3395EBCEA30");
            CheckHash("DocumentFormat.OpenXml.Framework.dll", "17245C964EEC15C0F218DB0EC30689B0145C0BDF72BB6ED045D3392A16A7AC32");
            CheckReferences(log);
        }

        // 프로젝트 참조로 결합된 어셈블리만 확인한다. SDK가 없을 때 위 파일 검사가 먼저 실행되도록 분리한다.
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        static void CheckReferences(Action<string> log)
        {
            CheckReference(typeof(DocumentFormat.OpenXml.Packaging.SpreadsheetDocument).Assembly, log);
            CheckReference(typeof(DocumentFormat.OpenXml.OpenXmlElement).Assembly, log);
        }
        static void CheckReference(Assembly reference, Action<string> log)
        {
            var name = reference.GetName();
            if (name.Version != new Version(3, 3, 0, 0))
                throw new FileLoadException("프로젝트 참조 버전 불일치 " + name.FullName);
            log("DLL OK " + name.Name + " " + name.Version);
        }
    }
}

namespace ExcelMapInline
{
    using System;
    using System.IO;
    using System.Xml;
    using System.Linq;
    using System.Drawing;
    using System.Globalization;
    using System.Collections.Generic;
    using System.Threading;

    public enum Line
    {
        None, Thin, Medium, Thick, Dashed, Double, Dotted, Hair, DashDot, MediumDashed
    }
    public enum Align
    {
        Left, Center, Right, Justify, General, Distributed
    }
    public enum Vertical
    {
        Top, Center, Bottom, Justify, Distributed
    }
    public enum JobState
    {
        Idle, Drawing, Saving, Verifying, Saved, Failed, Cancelled
    }
    internal sealed class Entry
    {
        internal object Value;
        internal string Formula;
        internal CellStyle Style = CellStyle.Normal;
        internal string[] Runs;
        internal string RichColor;
        internal int Id;
        internal bool HasValue => Value != null || Formula != null;
        internal Entry Copy() => (Entry)MemberwiseClone();
    }

    internal sealed class Page
    {
        internal string Name;
        internal string Visibility = "visible";
        internal int? Expected;
        internal bool RequireFill;
        internal SheetOptions Options = new SheetOptions();
        internal Extras Extra = new Extras();
        internal SortedDictionary<long, Entry> Cells = new SortedDictionary<long, Entry>();
        internal Dictionary<int, double> Heights = new Dictionary<int, double>(), Widths = new Dictionary<int, double>();
        internal HashSet<int> HiddenRows = new HashSet<int>(), HiddenCols = new HashSet<int>();
        internal List<int[]> Merges = new List<int[]>();
        internal HashSet<long> Covered = new HashSet<long>();
        internal bool Attached;
        internal Page Clone(string name)
        {
            var q = new Page
            {
                Name = name,
                Expected = Expected,
                RequireFill = RequireFill,
                Options = Options.Clone(),
                Extra = Extra.Clone(),
                Attached = Attached,
                Heights = new Dictionary<int, double>(Heights),
                Widths = new Dictionary<int, double>(Widths),
                HiddenRows = new HashSet<int>(HiddenRows),
                HiddenCols = new HashSet<int>(HiddenCols),
                Merges = Merges.Select(x => (int[])x.Clone()).ToList(),
                Covered = new HashSet<long>(Covered)
            };
            foreach (var kv in Cells)
                q.Cells.Add(kv.Key, kv.Value.Copy());
            return q;
        }
    }

    // 작업 단위는 통합 문서 하나다. 작성은 단일 스레드에서, 취소 요청은 다른 스레드에서도 가능하다.
    public partial class ExcelMapWriter : Sheet
    {
        internal static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        readonly List<Page> pages = new List<Page>();
        readonly Action<string> log;
        Page current, active;
        bool protect;
        volatile bool cancel;
        int busy;
        public JobState State
        {
            get; private set;
        }
        public int Progress
        {
            get; private set;
        }
        public event Action<int> ProgressChanged;
        public bool IsSaving => Volatile.Read(ref busy) != 0;
        public bool IsInitialized => current != null;
        public bool IsWorkbookCreated => IsInitialized;
        public bool IsModified
        {
            get; private set;
        }
        public bool IsSaved => SavedPath != null && !IsModified;
        public string SavedPath
        {
            get; private set;
        }
        public string FilePath => SavedPath;
        public string LastErrorMessage
        {
            get; private set;
        }
        public int LastErrorCode
        {
            get; private set;
        }
        public string LastErrorCell
        {
            get; private set;
        }
        public string LastErrorStage
        {
            get; private set;
        }
        public string LastOperation
        {
            get; private set;
        }
        public int CurrentRow
        {
            get; private set;
        }
        public int CurrentColumn
        {
            get; private set;
        }
        public ExcelMapWriter Sheet => this;
        public ExcelMapWriter()
        {
            log = msg => System.Diagnostics.Trace.WriteLine(msg);
        }
        public ExcelMapWriter(Action<string> log, string sheetName = "Map")
        {
            this.log = log ?? throw new ArgumentNullException(nameof(log));
            BeginSheet(sheetName);
        }
        void Guard()
        {
            if (IsSaving)
                throw new InvalidOperationException("저장 중에는 변경할 수 없습니다.");
        }
        void Change()
        {
            Guard();
            if (current == null)
                throw new InvalidOperationException("먼저 Begin을 호출하세요.");
            State = JobState.Drawing;
            IsModified = true;
        }
        void ClearError()
        {
            LastErrorMessage = LastErrorCell = LastErrorStage = null;
            LastErrorCode = 0;
        }
        protected void RecordError(Exception ex, string op, string cell = null)
        {
            LastErrorCode = ex.HResult;
            LastErrorMessage = ex.Message;
            LastOperation = LastErrorStage = op;
            LastErrorCell = cell;
        }
        void Report(int n)
        {
            if (n != Progress)
            {
                Progress = n;
                try
                {
                    ProgressChanged?.Invoke(n);
                }
                catch (Exception) { /* 관찰자의 예외로 저장 성공을 뒤집지 않는다. */ }
            }
            if (n < 100 && cancel)
                throw new OperationCanceledException("저장을 취소했습니다. 데이터는 유지됩니다.");
        }
        public void Cancel()
        {
            if (IsSaving)
                cancel = true;
        }
        public void Begin() => BeginSheet("Map");
        public void Begin(int expectedCells)
        {
            if (expectedCells < 1)
                throw new ArgumentOutOfRangeException(nameof(expectedCells));
            Begin();
            ExpectCells(expectedCells, true);
        }
        public void BeginSheet(string name)
        {
            Guard();
            ValidateName(name);
            try
            {
                Dependencies.Check(log);
            }
            catch (Exception e) { RecordError(e, "Begin"); State = JobState.Failed; throw; }
            pages.Clear();
            protect = false;
            current = active = new Page { Name = name };
            pages.Add(current);
            SavedPath = null;
            ClearError();
            LastOperation = "Begin";
            Progress = CurrentRow = CurrentColumn = 0;
            Change();
        }
        public void ExpectCells(int count, bool requireBackground = false)
        {
            if (count < 0)
                throw new ArgumentOutOfRangeException(nameof(count));
            Change();
            current.Expected = count;
            current.RequireFill = requireBackground;
        }
        public void WorkbookProtect(bool enabled)
        {
            Change();
            protect = enabled;
        }
        public bool IsWorkbookProtected => protect;
        public bool IsSheetProtected => current?.Options.IsProtected ?? false;
        public string CurrentSheetName => current?.Name;
        public int CurrentSheetIndex => pages.IndexOf(current) + 1;
        public string ActiveSheetName => active?.Name;
        public int SheetCount() => pages.Count;
        public string[] SheetList() => pages.Select(x => x.Name).ToArray();
        public bool SheetExists(string name) => pages.Any(x => Same(x.Name, name));
        static bool Same(string a, string b) => String.Equals(a, b, StringComparison.OrdinalIgnoreCase);
        Page Find(string name) => pages.FirstOrDefault(x => Same(x.Name, name)) ?? throw new ArgumentException("시트 없음 " + name);
        static void ValidateName(string name)
        {
            if (String.IsNullOrWhiteSpace(name) || name.Length > 31 || name.Trim('\'') != name ||
                name.IndexOfAny("[]:*?/\\".ToCharArray()) >= 0 || name.Any(char.IsControl))
                throw new ArgumentException("잘못된 시트 이름");
            XmlConvert.VerifyXmlChars(name);
        }
        void NewName(string name)
        {
            ValidateName(name);
            if (SheetExists(name))
                throw new ArgumentException("시트 이름 중복 " + name);
        }
        public void SheetAdd(string name)
        {
            NewName(name);
            Change();
            pages.Add(current = new Page { Name = name });
        }
        public void AddSheet(string name) => SheetAdd(name);
        public void SheetSelect(string name)
        {
            Guard();
            current = Find(name);
        }
        public void SheetSelect(int number)
        {
            Guard();
            current = pages[number - 1];
        }
        public void SelectSheet(string name) => SheetSelect(name);
        public void SelectSheet(int number) => SheetSelect(number);
        public void SheetActivate(string name)
        {
            var sheet = Find(name);
            if (sheet.Visibility != "visible")
                throw new InvalidOperationException("숨김 시트는 시작 탭이 될 수 없습니다.");
            Change();
            active = sheet;
        }
        // 수식 문자열을 임의로 바꿔 참조가 끊기는 일을 막는다.
        void CheckReferences()
        {
            if (pages.Any(q => q.Cells.Values.Any(v => v.Formula != null && v.Formula.Contains("!"))))
                throw new InvalidOperationException("시트 간 수식을 설정하기 전에 이름 변경 및 삭제를 완료하세요.");
        }
        public void SheetRename(string name, string next)
        {
            var p = Find(name);
            ValidateName(next);
            if (!Same(name, next))
                NewName(next);
            CheckReferences();
            Change();
            p.Name = next;
        }
        public void SheetCopy(string source, string dest)
        {
            NewName(dest);
            var p = Find(source).Clone(dest);
            Change();
            pages.Add(p);
        }
        public void SheetMove(string name, int number)
        {
            var p = Find(name);
            if (number < 1 || number > pages.Count)
                throw new ArgumentOutOfRangeException(nameof(number));
            Change();
            pages.Remove(p);
            pages.Insert(number - 1, p);
        }
        Page OtherVisible(Page p) => pages.FirstOrDefault(q => q != p && q.Visibility == "visible")
            ?? throw new InvalidOperationException("최소 하나의 표시 시트가 필요합니다.");
        public void SheetDelete(string name)
        {
            var p = Find(name);
            var other = OtherVisible(p);
            CheckReferences();
            Change();
            if (current == p)
                current = other;
            if (active == p)
                active = other;
            pages.Remove(p);
        }
        public string SheetVisibility(string name) => Find(name).Visibility;
        public void SheetHide(string name, bool veryHidden = false)
        {
            var p = Find(name);
            var other = OtherVisible(p);
            Change();
            if (active == p)
                active = other;
            p.Visibility = veryHidden ? "veryHidden" : "hidden";
        }
        public void SheetShow(string name)
        {
            var p = Find(name);
            Change();
            p.Visibility = "visible";
        }
        public void AddImage(string file, int row, int col, int width, int height)
        {
            Change();
            current.Extra.Image(file, row, col, width, height);
            current.Attached = true;
        }
        public void AddChart(string title, string categories, string values, int row, int col)
        {
            Change();
            current.Extra.Chart(title, categories, values, row, col);
            current.Attached = true;
        }
        public void AddLink(int row, int col, string url)
        {
            Change();
            current.Extra.Link(row, col, url);
            current.Attached = true;
        }
        public void AddNote(int row, int col, string text)
        {
            Change();
            current.Extra.Note(row, col, text);
            current.Attached = true;
        }
        /// <summary>원본 XLSX를 수정하지 않고 시트 이름을 순서대로 조회한다.</summary>
        public static string[] TemplateSheets(string path) => Extras.SheetNames(path);

        /// <summary>선택한 셀의 값 또는 수식 원문을 조회한다. 날짜 일련번호는 숫자로 반환한다.</summary>
        public static IDictionary<string, object> ReadTemplate(string path, string sheetName, params string[] addresses)
            => Extras.ReadValues(path, sheetName, addresses);

        /// <summary>기존 파일을 보존하고 새 XLSX에 수정한 셀만 반영한다.</summary>
        public static void UpdateTemplate(string source, string output, string sheetName, IDictionary<string, object> updates)
        {
            Dependencies.Check(s => { });
            Extras.Patch(source, output, sheetName, updates);
        }
    }
}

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

namespace ExcelMapInline
{
    using System;
    using System.Collections.Generic;
    using System.Linq;
    using System.Drawing;
    using System.Globalization;

    public partial class ExcelMapWriter
    {
        public void RowHeight(int r, double value)
        {
            Bounds(r, 1);
            if (!(value > 0 && value <= 409))
                throw new ArgumentOutOfRangeException(nameof(value));
            Change();
            current.Heights[r] = value;
        }
        public void ColumnWidth(int c, double value)
        {
            Bounds(1, c);
            if (!(value > 0 && value <= 255))
                throw new ArgumentOutOfRangeException(nameof(value));
            Change();
            current.Widths[c] = value;
        }
        public void SetRowHeight(int r, double value) => RowHeight(r, value);
        public void SetColumnWidth(int c, double value) => ColumnWidth(c, value);
        public void RowHide(int r, bool hide = true)
        {
            Bounds(r, 1);
            Change();
            if (hide)
                current.HiddenRows.Add(r);
            else
                current.HiddenRows.Remove(r);
        }
        public void ColumnHide(int c, bool hide = true)
        {
            Bounds(1, c);
            Change();
            if (hide)
                current.HiddenCols.Add(c);
            else
                current.HiddenCols.Remove(c);
        }
        // 기준 해상도 96dpi, 기본 숫자 폭 7px로 근사한다. 같은 열 및 행 전체에 적용된다.
        public void SetRangeSize(int r, int c, int endR, int endC, int widthPixels, int heightPixels)
        {
            Bounds(r, c);
            Bounds(endR, endC);
            if (r > endR || c > endC || widthPixels < 1 || widthPixels > 1785 || heightPixels < 1 || heightPixels > 545)
                throw new ArgumentException("크기 또는 범위 오류");
            for (int i = r; i <= endR; i++)
                RowHeight(i, heightPixels * 0.75);
            for (int j = c; j <= endC; j++)
                ColumnWidth(j, widthPixels / 7.0);
        }
        public void SetMapCellSize(int widthPixels, int heightPixels)
        {
            if (LastRow() == 0)
                throw new InvalidOperationException("맵 입력 후 호출하세요.");
            SetRangeSize(1, 1, LastRow(), LastColumn(), widthPixels, heightPixels);
        }
        static string Display(Entry e) => Convert.ToString(e.Value, Inv);
        static int Units(string s) => s.Sum(ch => ch < 128 ? 1 : 2);
        public void FitTextColumn(int c, int minimum = 1, int maximum = 255)
        {
            Bounds(1, c);
            if (minimum < 1 || maximum > 255 || minimum > maximum)
                throw new ArgumentException("열 너비 범위");
            double width = minimum;
            foreach (var kv in current.Cells)
                if (C(kv.Key) == c && !current.Merges.Any(a => Contains(a, R(kv.Key), c)))
                    foreach (var line in Display(kv.Value).Split('\n'))
                        width = Math.Max(width, 2 + Units(line) * kv.Value.Style.Size / 10.0);
            ColumnWidth(c, Math.Min(width, maximum));
        }
        public void AutoRowHeight(int r)
        {
            Bounds(r, 1);
            double h = 15;
            foreach (var kv in current.Cells.Where(k => R(k.Key) == r))
            {
                var e = kv.Value;
                double width = current.Widths.TryGetValue(C(kv.Key), out var t) ? t : 8.43;
                double lines = Display(e).Split('\n').Sum(s => e.Style.Wrap ? Math.Max(1, Math.Ceiling(Units(s) * e.Style.Size / 10.0 / width)) : 1);
                h = Math.Max(h, e.Style.Size * 1.5 * lines);
            }
            RowHeight(r, Math.Min(h, 409));
        }

        // 절대 위치를 갖는 개체가 있으면 행/열 변경을 거부해 잘못된 참조를 방지한다.
        void CheckMove()
        {
            if (current.Merges.Count > 0 || current.Attached || current.Options.HasCoordinates ||
                pages.Any(p => p.Cells.Values.Any(e => e.Formula != null)))
                throw new InvalidOperationException("병합, 좌표 설정, 수식, 그림을 추가하기 전에 위치 변경을 완료하세요.");
        }
        void Shift(bool rows, bool insert, int start, int count)
        {
            Change();
            CheckMove();
            int limit = rows ? MaxRow : MaxCol;
            if (start < 1 || count < 1 || count > limit - start + 1)
                throw new ArgumentOutOfRangeException(nameof(count));
            Func<int, int> move = x => x < start ? x : insert ? checked(x + count) : x < start + count ? 0 : x - count;
            int Index(int val)
            {
                int to = move(val);
                if (to > limit)
                    throw new InvalidOperationException("시트 최대 크기 초과");
                return to;
            }
            var result = new SortedDictionary<long, Entry>();
            foreach (var kv in current.Cells)
            {
                int r = R(kv.Key), c = C(kv.Key);
                if (rows)
                    r = Index(r);
                else
                    c = Index(c);
                if (r != 0 && c != 0)
                    result.Add(Key(r, c), kv.Value);
            }
            var sizes = (rows ? current.Heights : current.Widths).Where(p => Index(p.Key) > 0).ToDictionary(p => Index(p.Key), p => p.Value);
            var hidden = new HashSet<int>((rows ? current.HiddenRows : current.HiddenCols).Select(Index).Where(x => x > 0));
            current.Cells = result;
            if (rows)
            {
                current.Heights = sizes;
                current.HiddenRows = hidden;
            }
            else
            {
                current.Widths = sizes;
                current.HiddenCols = hidden;
            }
        }
        public void InsertRows(int first, int count = 1) => Shift(true, true, first, count);
        public void DeleteRows(int first, int count = 1) => Shift(true, false, first, count);
        public void InsertColumns(int first, int count = 1) => Shift(false, true, first, count);
        public void DeleteColumns(int first, int count = 1) => Shift(false, false, first, count);
        public void CopyRange(int r, int c, int endR, int endC, int toRow, int toCol)
        {
            Box(r, c, endR, endC);
            Bounds(toRow, toCol);
            Bounds(checked(toRow + (endR - r)), checked(toCol + (endC - c)));
            if (current.Merges.Any(m => Overlaps(m, r, c, endR, endC) || Overlaps(m, toRow, toCol, toRow + endR - r, toCol + endC - c)))
                throw new InvalidOperationException("병합 영역 복사 불가");
            var items = new List<KeyValuePair<long, Entry>>();
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                {
                    var e = FindCell(i, j);
                    if (e?.Formula != null)
                        throw new InvalidOperationException("수식은 복사 후 별도 지정하세요.");
                    items.Add(new KeyValuePair<long, Entry>(Key(i - r + toRow, j - c + toCol), e?.Copy()));
                }
            Change();
            foreach (var p in items)
                if (p.Value == null)
                    current.Cells.Remove(p.Key);
                else
                    current.Cells[p.Key] = p.Value;
        }
        // 표 전체 행만 정렬한다. 맵의 일부 열이 따로 움직이지 않도록 전체 행을 함께 이동한다.
        public void SortRows(int first, int last, int keyColumn, bool ascending = true)
        {
            Bounds(first, keyColumn);
            Bounds(last, keyColumn);
            if (last < first)
                throw new ArgumentException("정렬 범위");
            Change();
            CheckMove();
            if (current.Heights.Keys.Concat(current.HiddenRows).Any(k => k >= first && k <= last))
                throw new InvalidOperationException("행 숨김과 높이는 정렬 후 설정하세요.");
            var keys = Enumerable.Range(first, last - first + 1).Select(r => new { r, key = FindCell(r, keyColumn)?.Value }).ToList();
            if (keys.Any(k => k.key == null) || keys.Select(k => k.key.GetType()).Distinct().Count() > 1)
                throw new ArgumentException("정렬 키가 없거나 자료형이 다릅니다.");
            var sorted = ascending ? keys.OrderBy(k => k.key) : keys.OrderByDescending(k => k.key);
            var dst = sorted.Select((k, i) => new { k.r, n = i + first }).ToDictionary(k => k.r, k => k.n);
            var items = new SortedDictionary<long, Entry>();
            foreach (var p in current.Cells)
                items.Add(dst.TryGetValue(R(p.Key), out int n) ? Key(n, C(p.Key)) : p.Key, p.Value);
            current.Cells = items;
        }

        // 좌표 집합과 원본 개수를 별도로 검증한다. 값 0은 측정값이고 빈 셀은 제외한다.
        public void CheckMap(int top, int left, int radius, int expectedCount)
        {
            if (radius < 0 || radius > 499)
                throw new ArgumentOutOfRangeException(nameof(radius));
            Box(top, left, top + 2 * radius, left + 2 * radius);
            int count = 0;
            for (int y = 0; y <= radius * 2; y++)
                for (int x = 0; x <= radius * 2; x++)
                {
                    bool inside = Math.Abs(x - radius) + Math.Abs(y - radius) <= radius;
                    var e = FindCell(top + y, left + x);
                    if (inside != (e?.HasValue == true))
                    {
                        var addr = Ref(top + y, left + x);
                        var error = new InvalidOperationException("맵 좌표 불일치 " + addr);
                        RecordError(error, "CheckMap", current.Name + "!" + addr);
                        throw error;
                    }
                    if (inside)
                        count++;
                }
            if (count != expectedCount)
                throw new InvalidOperationException("원본 맵 건수 불일치");
        }
        public void DiamondBorder(int top, int left, int radius, Line line, string rgb)
        {
            if (radius < 0 || radius > 499)
                throw new ArgumentOutOfRangeException(nameof(radius));
            CheckMap(top, left, radius, 1 + 2 * radius * (radius + 1));
            MapOutline(top, left, top + 2 * radius, left + 2 * radius, line, rgb);
        }
        public void MapOutline(int r, int c, int endR, int endC, Line line, string rgb, bool includeHoles = true)
        {
            Box(r, c, endR, endC);
            Change();
            bool Used(int i, int j) => i >= r && i <= endR && j >= c && j <= endC && FindCell(i, j)?.HasValue == true;
            int[] dy = { -1, 0, 1, 0 }, dx = { 0, 1, 0, -1 };
            string[] sides = { "top", "right", "bottom", "left" };
            var outside = new HashSet<long>();
            if (!includeHoles)
            {
                var queue = new Queue<long>();
                void Add(int y, int x)
                {
                    if (y < r || x < c || y > endR || x > endC || Used(y, x))
                        return;
                    if (outside.Add(Key(y, x)))
                        queue.Enqueue(Key(y, x));
                }
                for (int i = r; i <= endR; i++)
                {
                    Add(i, c);
                    Add(i, endC);
                }
                for (int j = c; j <= endC; j++)
                {
                    Add(r, j);
                    Add(endR, j);
                }
                while (queue.Count > 0)
                {
                    long k = queue.Dequeue();
                    for (int d = 0; d < 4; d++)
                        Add(R(k) + dy[d], C(k) + dx[d]);
                }
            }
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                    if (Used(i, j))
                        for (int d = 0; d < 4; d++)
                        {
                            int y = i + dy[d], x = j + dx[d];
                            if (!Used(y, x) && (includeHoles || y < r || y > endR || x < c || x > endC || outside.Contains(Key(y, x))))
                                CellEdge(i, j, sides[d], line, rgb);
                        }
        }
        public int[] GradeMap(int r, int c, int endR, int endC, decimal[] thresholds, string[] colors)
        {
            Box(r, c, endR, endC);
            if (thresholds == null || colors == null || colors.Length != thresholds.Length + 1 ||
                !thresholds.SequenceEqual(thresholds.OrderBy(x => x).Distinct()))
                throw new ArgumentException("등급 경계 또는 색상 오류");
            var palette = colors.Select(Styles.Color).ToArray();
            var counts = new int[palette.Length];
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                    if (FindCell(i, j)?.Value is decimal value)
                    {
                        int grade = Array.FindIndex(thresholds, v => value < v);
                        if (grade < 0)
                            grade = thresholds.Length;
                        CellBackColor(i, j, palette[grade]);
                        counts[grade]++;
                    }
            return counts;
        }
        // 임의 모양 맵의 원본 측정값과 지정 영역의 좌표를 한 번 더 대조한다. 키는 A1 형식이다.
        public void VerifyMeasurements(int r, int c, int endR, int endC, IDictionary<string, decimal> source)
        {
            Box(r, c, endR, endC);
            if (source == null)
                throw new ArgumentNullException(nameof(source));
            int matches = 0;
            for (int y = r; y <= endR; y++)
                for (int x = c; x <= endC; x++)
                {
                    string pos = Ref(y, x);
                    bool exists = source.TryGetValue(pos, out var expected);
                    var e = FindCell(y, x);
                    if (exists ? !(e?.Value is decimal number && number == expected) : e?.HasValue == true)
                    {
                        var ex = new InvalidOperationException("원본 값 또는 좌표 불일치 " + pos);
                        RecordError(ex, "VerifyMeasurements", current.Name + "!" + pos);
                        throw ex;
                    }
                    if (exists)
                        matches++;
                }
            if (matches != source.Count)
                throw new InvalidOperationException("대상 범위 밖에 원본 좌표가 있습니다.");
        }
        public void Legend(int row, int col, string[] labels, string[] colors, int[] counts)
        {
            if (labels.Length != colors.Length || labels.Length != counts.Length)
                throw new ArgumentException("범례 크기");
            for (int i = 0; i < labels.Length; i++)
            {
                CellText(row + i, col, labels[i]);
                CellBackColor(row + i, col, colors[i]);
                CellNumber(row + i, col + 1, counts[i]);
                CellBackColor(row + i, col + 1, colors[i]);
            }
        }
    }
}

namespace ExcelMapInline
{
    using System;
    using System.Collections.Generic;
    using System.Globalization;
    using System.IO;
    using System.Linq;
    using System.Text.RegularExpressions;
    using System.Xml;
    using System.Xml.Linq;
    using DocumentFormat.OpenXml.Packaging;

    // 셀 본문과 독립된 시트별 보기·인쇄 설정. 큰 맵을 저장해도 전체 시트 DOM을 만들지 않는다.
    internal sealed class SheetOptions
    {
        const int MaxRows = 1048576, MaxCols = 16384;
        static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        int frozenRows, frozenCols, zoom = 100, firstRow = 1, firstCol = 1, activeRow, activeCol;
        bool grid = true, headers = true, selected;
        string tab, filter;
        List<XElement> scales = new List<XElement>();
        List<XElement> validations = new List<XElement>();
        XElement page, margins, captions, printOptions;
        SortedSet<int> rowBreaks = new SortedSet<int>(), colBreaks = new SortedSet<int>();
        // 좌표가 지정된 뒤에 행·열 구조를 바꾸면 인쇄 영역과 서식이 다른 곳을 가리킬 수 있다.
        internal bool HasCoordinates => filter != null || PrintArea != null || PrintTitles != null ||
            scales.Count != 0 || validations.Count != 0 || rowBreaks.Count != 0 || colBreaks.Count != 0 ||
            activeRow != 0 || frozenRows != 0 || frozenCols != 0 || firstRow != 1 || firstCol != 1;
        internal bool IsProtected
        {
            get; private set;
        }
        internal string PrintArea
        {
            get; private set;
        }
        internal string PrintTitles
        {
            get; private set;
        }

        internal SheetOptions Clone()
        {
            var result = (SheetOptions)MemberwiseClone();
            result.scales = scales.Select(x => new XElement(x)).ToList();
            result.validations = validations.Select(x => new XElement(x)).ToList();
            result.rowBreaks = new SortedSet<int>(rowBreaks);
            result.colBreaks = new SortedSet<int>(colBreaks);
            // 단일 설정은 변경할 때마다 새 XElement를 할당한다.
            return result;
        }

        static int Check(int value, int min, int max, string parameter)
        {
            if (value < min || value > max)
                throw new ArgumentOutOfRangeException(parameter);
            return value;
        }

        static string Rgb(string value)
        {
            if (value == null || !Regex.IsMatch(value, @"\A[A-Fa-f0-9]{6}\z"))
                throw new ArgumentException("색상은 RRGGBB로 입력하세요.");
            return "FF" + value.ToUpperInvariant();
        }

        static string Address(int r, int c, bool absolute = false)
        {
            string col = "";
            for (; c > 0; c = (c - 1) / 26)
                col = (char)('A' + (c - 1) % 26) + col;
            string prefix = absolute ? "$" : "";
            return prefix + col + prefix + r.ToString(Inv);
        }

        // 해당 시트 안의 단일 셀 또는 직사각형만 허용한다. 외부 통합 문서 참조와 수식은 받지 않는다.
        static string Range(string range, bool absolute = false)
        {
            string[] cells = (range ?? "").Trim().ToUpperInvariant().Split(':');
            if (cells.Length > 2)
                throw new ArgumentException("범위는 A1 또는 A1:B2 형식입니다.");
            int row = 1, col = 1;
            for (int i = 0; i < cells.Length; i++)
            {
                var m = Regex.Match(cells[i], @"\A\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})\z");
                if (!m.Success)
                    throw new ArgumentException("셀 주소 오류 " + range);
                int c = m.Groups[1].Value.Aggregate(0, (a, ch) => a * 26 + ch - 'A' + 1);
                row = Check(int.Parse(m.Groups[2].Value, Inv), row, MaxRows, "row");
                col = Check(c, col, MaxCols, "column");
                cells[i] = Address(row, col, absolute);
            }
            return string.Join(":", cells);
        }

        static XElement E(string name, params object[] content) => new XElement(Ns + name, content);
        static XAttribute A(string name, object value) => new XAttribute(name, value);

        internal void GridLines(bool visible) => grid = visible;
        internal void ShowHeaders(bool visible) => headers = visible;
        internal void Zoom(int percent) => zoom = Check(percent, 10, 400, nameof(percent));
        internal void TabColor(string rgb) => tab = Rgb(rgb);

        // Excel의 시트 편집 제한이다. 파일 암호화 기능은 제공하지 않는다.
        internal void SheetProtect(bool enabled) => IsProtected = enabled;

        internal void Freeze(int rows, int columns)
        {
            Check(rows, 0, MaxRows - 1, nameof(rows));
            Check(columns, 0, MaxCols - 1, nameof(columns));
            frozenRows = rows;
            frozenCols = columns;
        }

        internal void FirstVisible(int row, int column)
        {
            Check(row, 1, MaxRows, nameof(row));
            Check(column, 1, MaxCols, nameof(column));
            firstRow = row;
            firstCol = column;
        }

        internal void ActiveCell(int row, int column)
        {
            Check(row, 1, MaxRows, nameof(row));
            Check(column, 1, MaxCols, nameof(column));
            activeRow = row;
            activeCol = column;
        }

        internal void AutoFilter(string range) => filter = Range(range);
        internal void SetPrintArea(string range) => PrintArea = Range(range, true);

        internal void RepeatRows(int first, int last)
        {
            Check(first, 1, MaxRows, nameof(first));
            Check(last, first, MaxRows, nameof(last));
            PrintTitles = "$" + first.ToString(Inv) + ":$" + last.ToString(Inv);
        }

        // 값 범위의 최솟값과 최댓값에 대응하는 두 색을 지정한다.
        internal void ColorScale(string range, string lowRgb, string highRgb)
        {
            scales.Add(E("conditionalFormatting", A("sqref", Range(range)),
                E("cfRule", A("type", "colorScale"), A("priority", scales.Count + 1),
                    E("colorScale", E("cfvo", A("type", "min")), E("cfvo", A("type", "max")),
                        E("color", A("rgb", Rgb(lowRgb))), E("color", A("rgb", Rgb(highRgb)))))));
        }

        internal void ValidateList(string range, params string[] choices)
        {
            if (choices == null || choices.Length == 0 || choices.Any(s => string.IsNullOrWhiteSpace(s) ||
                    s.IndexOfAny(new[] { ',', '"', '\r', '\n' }) >= 0))
                throw new ArgumentException("선택 목록에 빈 값, 쉼표, 큰따옴표 또는 줄바꿈을 포함할 수 없습니다.");
            string source = XmlConvert.VerifyXmlChars(string.Join(",", choices));
            if (source.Length > 255)
                throw new ArgumentException("선택 목록은 쉼표 포함 255자 이내입니다.");
            validations.Add(E("dataValidation", A("type", "list"), A("showErrorMessage", 1),
                A("sqref", Range(range)), E("formula1", "\"" + source + "\"")));
        }

        // true는 A4, false는 Letter. 양쪽 페이지 수가 0일 때는 수동 쪽 나누기를 사용한다.
        internal void PageSetup(bool landscape, bool a4, int fitWidth, int fitHeight)
        {
            Check(fitWidth, 0, 32767, nameof(fitWidth));
            Check(fitHeight, 0, 32767, nameof(fitHeight));
            page = E("pageSetup", A("orientation", landscape ? "landscape" : "portrait"), A("paperSize", a4 ? 9 : 1));
            if (fitWidth != 0 || fitHeight != 0)
                page.Add(A("fitToWidth", fitWidth), A("fitToHeight", fitHeight));
        }

        internal void PageMargins(double left, double right, double top, double bottom, double header, double footer)
        {
            if (new[] { left, right, top, bottom, header, footer }.Any(v => !(v >= 0 && v <= 49)))
                throw new ArgumentException("여백은 0~49인치로 입력하세요.");
            margins = E("pageMargins", A("left", left), A("right", right), A("top", top), A("bottom", bottom),
                A("header", header), A("footer", footer));
        }

        internal void HeaderFooter(string header, string footer)
        {
            if (header == null || footer == null || header.Length > 255 || footer.Length > 255)
                throw new ArgumentException("머리글과 바닥글은 각각 255자 이내입니다.");
            captions = E("headerFooter", E("oddHeader", XmlConvert.VerifyXmlChars(header)),
                E("oddFooter", XmlConvert.VerifyXmlChars(footer)));
        }

        internal void PrintGridLines(bool visible) =>
            printOptions = E("printOptions", A("gridLinesSet", 1), A("gridLines", visible ? 1 : 0));

        static void AddBreak(SortedSet<int> breaks, int index)
        {
            if (!breaks.Contains(index) && breaks.Count >= 1026)
                throw new InvalidOperationException("쪽 나누기 한도를 초과했습니다.");
            breaks.Add(index);
        }

        internal void PageBreak(int afterRow) => AddBreak(rowBreaks, Check(afterRow, 1, MaxRows - 1, nameof(afterRow)));
        internal void ColumnPageBreak(int afterColumn) => AddBreak(colBreaks, Check(afterColumn, 1, MaxCols - 1, nameof(afterColumn)));

        static XElement Breaks(string name, SortedSet<int> items, int max)
        {
            return E(name, A("count", items.Count), A("manualBreakCount", items.Count),
                items.Select(i => E("brk", A("id", i), A("min", 0), A("max", max), A("man", 1))));
        }

        IEnumerable<XElement> ViewElements()
        {
            bool fit = page?.Attribute("fitToWidth") != null;
            if (tab != null || fit)
                yield return E("sheetPr", tab == null ? null : E("tabColor", A("rgb", tab)),
                    fit ? E("pageSetUpPr", A("fitToPage", 1)) : null);
            var view = E("sheetView", A("workbookViewId", 0), A("showGridLines", grid ? 1 : 0),
                A("showRowColHeaders", headers ? 1 : 0), A("zoomScale", zoom), A("tabSelected", selected ? 1 : 0));
            int r = Math.Max(firstRow, frozenRows + 1), c = Math.Max(firstCol, frozenCols + 1);
            string cell = activeRow == 0 ? Address(r, c) : Address(activeRow, activeCol);
            string pane = "topLeft";
            if (frozenRows != 0 || frozenCols != 0)
            {
                bool right = frozenCols != 0 && (activeCol == 0 || activeCol > frozenCols);
                bool bottom = frozenRows != 0 && (activeRow == 0 || activeRow > frozenRows);
                pane = bottom ? (right ? "bottomRight" : "bottomLeft") : (right ? "topRight" : "topLeft");
                view.Add(E("pane", A("xSplit", frozenCols), A("ySplit", frozenRows),
                    A("topLeftCell", Address(r, c)), A("activePane", pane), A("state", "frozen")));
            }
            else if (r != 1 || c != 1)
                view.Add(A("topLeftCell", Address(r, c)));
            view.Add(E("selection", A("pane", pane), A("activeCell", cell), A("sqref", cell)));
            yield return E("sheetViews", view);
        }

        IEnumerable<XElement> DataElements()
        {
            if (IsProtected)
                yield return E("sheetProtection", A("sheet", 1), A("objects", 1), A("scenarios", 1), A("autoFilter", 0));
            if (filter != null)
                yield return E("autoFilter", A("ref", filter));
        }

        IEnumerable<XElement> FormatElements()
        {
            foreach (var item in scales)
                yield return item;
            if (validations.Count != 0)
                yield return E("dataValidations", A("count", validations.Count), validations.Select(x => new XElement(x)));
        }

        IEnumerable<XElement> PrintElements()
        {
            if (printOptions != null)
                yield return printOptions;
            if (margins != null)
                yield return margins;
            if (page != null)
                yield return page;
            if (captions != null)
                yield return captions;
            if (rowBreaks.Count != 0)
                yield return Breaks("rowBreaks", rowBreaks, MaxCols - 1);
            if (colBreaks.Count != 0)
                yield return Breaks("colBreaks", colBreaks, MaxRows - 1);
        }

        // 시트 XML 스키마 순서를 지키도록 각 구간의 작성 위치를 구분한다.
        internal void BeforeColumns(XmlWriter writer, bool active)
        {
            selected = active;
            foreach (var item in ViewElements())
                item.WriteTo(writer);
        }

        internal void AfterData(XmlWriter writer)
        {
            foreach (var item in DataElements())
                item.WriteTo(writer);
        }

        internal void AfterMerges(XmlWriter writer)
        {
            foreach (var item in FormatElements())
                item.WriteTo(writer);
        }

        internal void Print(XmlWriter writer)
        {
            foreach (var item in PrintElements())
                item.WriteTo(writer);
        }

        // SDK가 재저장하는 경우 접두사와 속성 순서는 달라질 수 있다.
        static XElement Normalize(XElement item)
        {
            return new XElement(item.Name,
                item.Attributes().Where(x => !x.IsNamespaceDeclaration).OrderBy(x => x.Name.ToString(), StringComparer.Ordinal),
                item.HasElements ? (object)item.Elements().Select(Normalize) : (item.Value == "" ? null : item.Value));
        }

        internal void Verify(WorksheetPart part)
        {
            var expected = new Queue<XElement>(ViewElements().Concat(DataElements()).Concat(FormatElements()).Concat(PrintElements()));
            var names = new HashSet<XName>(new[] { "sheetPr", "sheetViews", "sheetProtection", "autoFilter", "conditionalFormatting",
                "dataValidations", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks" }.Select(n => Ns + n));
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
            using (var reader = XmlReader.Create(stream, settings))
            {
                reader.MoveToContent();
                reader.ReadStartElement("worksheet", Ns.NamespaceName);
                while (reader.MoveToContent() == XmlNodeType.Element)
                {
                    if (!names.Contains(XName.Get(reader.LocalName, reader.NamespaceURI)))
                    {
                        reader.Skip();
                        continue;
                    }
                    var actual = (XElement)XNode.ReadFrom(reader);
                    if (expected.Count == 0 || !XNode.DeepEquals(Normalize(expected.Dequeue()), Normalize(actual)))
                        throw new InvalidDataException("시트 설정 검증 실패 " + actual.Name.LocalName);
                }
            }
            if (expected.Count != 0)
                throw new InvalidDataException("시트 설정 누락 " + expected.Peek().Name.LocalName);
        }
    }

    // 각 호출은 현재 작업 시트에만 적용된다. 모니터의 Excel 창을 제어하지 않는다.
    public partial class ExcelMapWriter
    {
        /// <summary>화면에서 눈금선을 표시하거나 숨긴다. 인쇄용 눈금선은 PrintGridLines로 제어한다.</summary>
        public void GridLines(bool visible)
        {
            Change();
            current.Options.GridLines(visible);
        }
        /// <summary>화면의 행 번호와 열 문자를 표시하거나 숨긴다.</summary>
        public void ShowHeaders(bool visible)
        {
            Change();
            current.Options.ShowHeaders(visible);
        }
        /// <summary>파일을 처음 열 때의 배율을 10~400%로 지정한다.</summary>
        public void Zoom(int percent)
        {
            Change();
            current.Options.Zoom(percent);
        }
        /// <summary>현재 시트 탭 색상을 RRGGBB 6자리로 지정한다.</summary>
        public void TabColor(string rgb)
        {
            Change();
            current.Options.TabColor(rgb);
        }
        /// <summary>암호 없이 시트 편집을 제한하거나 해제한다. 문서 암호화와는 별개다.</summary>
        public void SheetProtect(bool enabled)
        {
            Change();
            current.Options.SheetProtect(enabled);
        }
        /// <summary>맨 위 행 수와 왼쪽 열 수를 지정한다. (0, 0)이면 틀 고정을 해제한다.</summary>
        public void Freeze(int rows, int columns)
        {
            Change();
            current.Options.Freeze(rows, columns);
        }
        /// <summary>1부터 시작하는 첫 표시 행과 열을 지정한다. 고정 영역과 겹치면 고정 영역 다음으로 조정한다.</summary>
        public void FirstVisible(int row, int column)
        {
            Change();
            current.Options.FirstVisible(row, column);
        }
        /// <summary>파일을 열 때 선택할 셀의 행과 열을 1부터 지정한다.</summary>
        public void ActiveCell(int row, int column)
        {
            Change();
            current.Options.ActiveCell(row, column);
        }
        /// <summary>첫 행을 헤더로 사용하는 필터 범위를 지정한다. 예) A1:D300</summary>
        public void AutoFilter(string range)
        {
            Change();
            current.Options.AutoFilter(range);
        }
        /// <summary>인쇄할 단일 연속 영역을 A1:D300 형식으로 지정한다.</summary>
        public void SetPrintArea(string range)
        {
            Change();
            current.Options.SetPrintArea(range);
        }
        /// <summary>매 페이지에 반복할 행 번호의 시작과 끝을 지정한다. 예) 1, 2</summary>
        public void RepeatRows(int first, int last)
        {
            Change();
            current.Options.RepeatRows(first, last);
        }
        /// <summary>숫자 영역에 최솟값과 최댓값에 해당하는 두 색의 조건부 서식을 적용한다.</summary>
        public void ColorScale(string range, string lowRgb, string highRgb)
        {
            Change();
            current.Options.ColorScale(range, lowRgb, highRgb);
        }
        /// <summary>셀에 목록 선택 규칙을 적용한다. 쉼표로 연결한 전체 목록은 255자 이내여야 한다.</summary>
        public void ValidateList(string range, params string[] choices)
        {
            Change();
            current.Options.ValidateList(range, choices);
        }
        /// <summary>가로 여부, A4 여부(아니면 Letter), 너비와 높이별 페이지 수를 지정한다. 수동 쪽 나누기는 0, 0을 사용한다.</summary>
        public void PageSetup(bool landscape, bool a4, int fitWidth, int fitHeight)
        {
            Change();
            current.Options.PageSetup(landscape, a4, fitWidth, fitHeight);
        }
        /// <summary>왼쪽, 오른쪽, 위, 아래, 머리글과 바닥글 여백을 인치로 지정한다.</summary>
        public void PageMargins(double left, double right, double top, double bottom, double header, double footer)
        {
            Change();
            current.Options.PageMargins(left, right, top, bottom, header, footer);
        }
        /// <summary>인쇄할 머리글과 바닥글을 Excel 서식으로 지정한다. 예) 오른쪽 페이지 번호는 &amp;R&amp;P</summary>
        public void HeaderFooter(string header, string footer)
        {
            Change();
            current.Options.HeaderFooter(header, footer);
        }
        /// <summary>인쇄 시 눈금선 표시를 켜거나 끈다.</summary>
        public void PrintGridLines(bool visible)
        {
            Change();
            current.Options.PrintGridLines(visible);
        }
        /// <summary>지정한 행 다음에 수동 쪽 나누기를 추가한다.</summary>
        public void PageBreak(int afterRow)
        {
            Change();
            current.Options.PageBreak(afterRow);
        }
        /// <summary>지정한 열 다음에 수동 쪽 나누기를 추가한다.</summary>
        public void ColumnPageBreak(int afterColumn)
        {
            Change();
            current.Options.ColumnPageBreak(afterColumn);
        }
    }
}

namespace ExcelMapInline
{
    using System;
    using System.Collections.Generic;
    using System.Globalization;
    using System.IO;
    using System.IO.Compression;
    using System.Linq;
    using System.Text.RegularExpressions;
    using System.Xml;
    using System.Xml.Linq;
    using DocumentFormat.OpenXml.Packaging;

    // 시트에 속한 부가 요소. 외부 파일은 등록할 때 읽고 저장 시에는 다시 열지 않는다.
    internal sealed class Extras
    {
        static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        static readonly XNamespace D = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";

        sealed class Graphic
        {
            internal string Title, Categories, Values;
            internal int Row, Col, Width, Height;
            internal byte[] Bytes;
            internal bool Png;
            internal Graphic Clone()
            {
                var item = (Graphic)MemberwiseClone();
                if (Bytes != null)
                    item.Bytes = (byte[])Bytes.Clone();
                return item;
            }
        }

        readonly List<Graphic> graphics = new List<Graphic>();
        readonly Dictionary<string, string> links = new Dictionary<string, string>();
        readonly Dictionary<string, string> notes = new Dictionary<string, string>();

        internal Extras Clone()
        {
            var copy = new Extras();
            foreach (var g in graphics)
                copy.graphics.Add(g.Clone());
            foreach (var l in links)
                copy.links.Add(l.Key, l.Value);
            foreach (var n in notes)
                copy.notes.Add(n.Key, n.Value);
            return copy;
        }

        static string Address(int row, int col)
        {
            if (row < 1 || row > 1048576 || col < 1 || col > 16384)
                throw new ArgumentOutOfRangeException("셀 범위");
            string name = "";
            while (col > 0)
            {
                col--;
                name = (char)('A' + (col % 26)) + name;
                col /= 26;
            }
            return name + row.ToString(CultureInfo.InvariantCulture);
        }

        static string Parse(string address, out int row, out int col)
        {
            var match = Regex.Match((address ?? "").ToUpperInvariant(), @"\A\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})\z");
            if (!match.Success)
                throw new ArgumentException("A1 주소 오류 " + address);
            row = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
            col = 0;
            foreach (var ch in match.Groups[1].Value)
                col = 26 * col + ch - 'A' + 1;
            return Address(row, col);
        }

        static string Series(string range, out int count)
        {
            var parts = (range ?? "").Split(':');
            if (parts.Length != 2)
                throw new ArgumentException("차트 A1:A3 범위 필요");
            string from = Parse(parts[0], out int r1, out int c1);
            string to = Parse(parts[1], out int r2, out int c2);
            if (r1 > r2 || c1 > c2 || (r1 != r2 && c1 != c2))
                throw new ArgumentException("차트 범위는 한 행 또는 한 열");
            count = r2 - r1 + c2 - c1 + 1;
            return Regex.Replace(from + ":" + to, "([A-Z]+)([0-9]+)", "$$$1$$$2");
        }

        internal void Link(int row, int col, string url)
        {
            if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) ||
                (uri.Scheme != Uri.UriSchemeHttps && uri.Scheme != Uri.UriSchemeHttp) ||
                uri.UserInfo.Length != 0 || uri.Host.Length == 0)
                throw new ArgumentException("HTTP(S) 주소만 허용합니다.");
            links[Address(row, col)] = uri.AbsoluteUri;
        }

        internal void Note(int row, int col, string text)
        {
            if (String.IsNullOrEmpty(text) || text.Length > 32767)
                throw new ArgumentException("메모 길이 오류");
            notes[Address(row, col)] = XmlConvert.VerifyXmlChars(text);
        }

        internal void Image(string pngOrJpegFile, int row, int col, int widthPixels, int heightPixels)
        {
            Address(row, col);
            if (widthPixels < 1 || heightPixels < 1 || widthPixels > 16384 || heightPixels > 16384)
                throw new ArgumentOutOfRangeException("이미지 크기");
            var info = new FileInfo(pngOrJpegFile);
            if (info.Length > 16 * 1024 * 1024)
                throw new ArgumentException("이미지 최대 16 MiB");
            byte[] bytes = File.ReadAllBytes(info.FullName);
            bool png;
            using (var ms = new MemoryStream(bytes))
            using (var image = System.Drawing.Image.FromStream(ms, false, true))
            {
                png = image.RawFormat.Guid == System.Drawing.Imaging.ImageFormat.Png.Guid;
                if (!png && image.RawFormat.Guid != System.Drawing.Imaging.ImageFormat.Jpeg.Guid)
                    throw new ArgumentException("PNG 또는 JPEG 이미지 필요");
            }
            graphics.Add(new Graphic { Row = row, Col = col, Width = widthPixels, Height = heightPixels, Png = png, Bytes = bytes });
        }

        internal void Chart(string title, string categories, string values, int row, int col)
        {
            Address(row, col);
            string cat = Series(categories, out int nc), val = Series(values, out int nv);
            if (nc != nv)
                throw new ArgumentException("차트 범위의 길이가 다릅니다.");
            graphics.Add(new Graphic
            {
                Row = row,
                Col = col,
                Width = 520,
                Height = 300,
                Title = XmlConvert.VerifyXmlChars(title ?? ""),
                Categories = cat,
                Values = val
            });
        }

        static void WritePart(OpenXmlPart part, XElement root)
        {
            using (var stream = part.GetStream(FileMode.Create, FileAccess.Write))
                root.Save(stream, SaveOptions.DisableFormatting);
        }

        static XElement Val(string name, object value) => new XElement(C + name, new XAttribute("val", value));

        // 현재 시트의 데이터 범위를 참조하므로 시트 복사와 이름 변경 후에도 해당 시트에 연결된다.
        static XElement ChartXml(Graphic g, string sheetName)
        {
            string prefix = "'" + sheetName.Replace("'", "''") + "'!";
            var title = new XElement(C + "title", new XElement(C + "tx", new XElement(C + "rich",
                new XElement(A + "bodyPr"), new XElement(A + "lstStyle"),
                new XElement(A + "p", new XElement(A + "r", new XElement(A + "t", g.Title))))));
            var series = new XElement(C + "ser", Val("idx", 0), Val("order", 0),
                new XElement(C + "cat", new XElement(C + "strRef", new XElement(C + "f", prefix + g.Categories))),
                new XElement(C + "val", new XElement(C + "numRef", new XElement(C + "f", prefix + g.Values))));
            var plot = new XElement(C + "plotArea",
                new XElement(C + "barChart", Val("barDir", "col"), Val("grouping", "clustered"), series, Val("axId", 1), Val("axId", 2)),
                new XElement(C + "catAx", Val("axId", 1), new XElement(C + "scaling", Val("orientation", "minMax")),
                    Val("axPos", "b"), Val("crossAx", 2)),
                new XElement(C + "valAx", Val("axId", 2), new XElement(C + "scaling", Val("orientation", "minMax")),
                    Val("axPos", "l"), Val("crossAx", 1)));
            return new XElement(C + "chartSpace", new XAttribute(XNamespace.Xmlns + "c", C), new XAttribute(XNamespace.Xmlns + "a", A),
                new XElement(C + "chart", title, plot, Val("plotVisOnly", 1)));
        }

        XElement Drawing(WorksheetPart sheet, string name)
        {
            var part = sheet.AddNewPart<DrawingsPart>();
            var root = new XElement(D + "wsDr", new XAttribute(XNamespace.Xmlns + "xdr", D), new XAttribute(XNamespace.Xmlns + "a", A),
                new XAttribute(XNamespace.Xmlns + "r", R));
            int id = 0;
            foreach (var g in graphics)
            {
                var label = new XElement(D + "cNvPr", new XAttribute("id", ++id), new XAttribute("name", "Item " + id));
                XElement shape;
                if (g.Bytes != null)
                {
                    var image = part.AddImagePart(g.Png ? ImagePartType.Png : ImagePartType.Jpeg);
                    using (var bytes = new MemoryStream(g.Bytes))
                        image.FeedData(bytes);
                    shape = new XElement(D + "pic", new XElement(D + "nvPicPr", label, new XElement(D + "cNvPicPr")),
                        new XElement(D + "blipFill", new XElement(A + "blip", new XAttribute(R + "embed", part.GetIdOfPart(image))),
                            new XElement(A + "stretch", new XElement(A + "fillRect"))),
                        new XElement(D + "spPr", new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))));
                }
                else
                {
                    var chart = part.AddNewPart<ChartPart>();
                    WritePart(chart, ChartXml(g, name));
                    shape = new XElement(D + "graphicFrame", new XElement(D + "nvGraphicFramePr", label, new XElement(D + "cNvGraphicFramePr")),
                        new XElement(D + "xfrm", new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                            new XElement(A + "ext", new XAttribute("cx", 0), new XAttribute("cy", 0))),
                        new XElement(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", C.NamespaceName),
                            new XElement(C + "chart", new XAttribute(R + "id", part.GetIdOfPart(chart))))));
                }
                root.Add(new XElement(D + "oneCellAnchor", new XElement(D + "from",
                    new XElement(D + "col", g.Col - 1), new XElement(D + "colOff", 0),
                    new XElement(D + "row", g.Row - 1), new XElement(D + "rowOff", 0)),
                    new XElement(D + "ext", new XAttribute("cx", g.Width * 9525), new XAttribute("cy", g.Height * 9525)),
                    shape, new XElement(D + "clientData")));
            }
            WritePart(part, root);
            return new XElement(S + "drawing", new XAttribute(R + "id", sheet.GetIdOfPart(part)));
        }

        // Excel의 기존 메모 형식은 comments.xml과 위치를 나타내는 VML 도형을 함께 저장한다.
        XElement Notes(WorksheetPart sheet)
        {
            var comments = sheet.AddNewPart<WorksheetCommentsPart>();
            var vml = sheet.AddNewPart<VmlDrawingPart>();
            var list = new XElement(S + "commentList");
            XNamespace v = "urn:schemas-microsoft-com:vml", x = "urn:schemas-microsoft-com:office:excel";
            var shapes = new XElement("xml", new XAttribute(XNamespace.Xmlns + "v", v), new XAttribute(XNamespace.Xmlns + "x", x),
                new XElement(v + "shapetype", new XAttribute("id", "_x0000_t202"), new XAttribute("coordsize", "21600,21600"),
                    new XAttribute("path", "m,l,21600r21600,l21600,xe")));
            int index = 1024;
            foreach (var pair in notes)
            {
                Parse(pair.Key, out int row, out int col);
                list.Add(new XElement(S + "comment", new XAttribute("ref", pair.Key), new XAttribute("authorId", 0),
                    new XElement(S + "text", new XElement(S + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), pair.Value))));
                shapes.Add(new XElement(v + "shape", new XAttribute("id", "_x0000_s" + ++index), new XAttribute("type", "#_x0000_t202"),
                    new XAttribute("style", "position:absolute;width:130pt;height:72pt;visibility:hidden"),
                    new XAttribute("fillcolor", "#ffffe1"), new XElement(v + "textbox", new XElement("div")),
                    new XElement(x + "ClientData", new XAttribute("ObjectType", "Note"), new XElement(x + "MoveWithCells"),
                        new XElement(x + "SizeWithCells"), new XElement(x + "AutoFill", "False"),
                        new XElement(x + "Row", row - 1), new XElement(x + "Column", col - 1))));
            }
            WritePart(comments, new XElement(S + "comments", new XElement(S + "authors", new XElement(S + "author", "ExcelMapLab")), list));
            WritePart(vml, shapes);
            return new XElement(S + "legacyDrawing", new XAttribute(R + "id", sheet.GetIdOfPart(vml)));
        }

        internal void Apply(WorksheetPart part, string sheetName)
        {
            if (graphics.Count + links.Count + notes.Count == 0)
                return;
            var linkXml = new XElement(S + "hyperlinks");
            foreach (var pair in links)
            {
                var rel = part.AddHyperlinkRelationship(new Uri(pair.Value), true);
                linkXml.Add(new XElement(S + "hyperlink", new XAttribute("ref", pair.Key), new XAttribute(R + "id", rel.Id)));
            }
            var drawing = graphics.Count == 0 ? null : Drawing(part, sheetName);
            var legacy = notes.Count == 0 ? null : Notes(part);
            // 워크시트 XML 전체를 DOM으로 만들지 않고 sheetData를 스트리밍 복사한다.
            using (var temp = new MemoryStream())
            {
                using (var input = part.GetStream(FileMode.Open, FileAccess.Read))
                using (var reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                using (var writer = XmlWriter.Create(temp))
                {
                    reader.MoveToContent();
                    writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                    writer.WriteAttributes(reader, true);
                    reader.Read();
                    bool added = false;
                    while (!reader.EOF && reader.NodeType != XmlNodeType.EndElement)
                    {
                        if (!added && reader.NodeType == XmlNodeType.Element &&
                            " printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks ".Contains(" " + reader.LocalName + " "))
                        {
                            if (linkXml.HasElements)
                                linkXml.WriteTo(writer);
                            added = true;
                        }
                        writer.WriteNode(reader, true);
                    }
                    if (!added && linkXml.HasElements)
                        linkXml.WriteTo(writer);
                    drawing?.WriteTo(writer);
                    legacy?.WriteTo(writer);
                    writer.WriteEndElement();
                }
                temp.Position = 0;
                part.FeedData(temp);
            }
        }


        // 셀 검사와 별도로 패키지 안의 실제 그림 바이트, 차트 수식, 링크 대상, 메모를 대조한다.
        internal void Verify(WorksheetPart part, string sheetName)
        {
            if (graphics.Count + links.Count + notes.Count == 0)
                return;
            var found = new HashSet<string>();
            var targets = part.HyperlinkRelationships.ToDictionary(r => r.Id, r => r.Uri.AbsoluteUri);
            bool draw = false, legacy = false;
            using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
            using (var xml = XmlReader.Create(stream, new XmlReaderSettings { XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit }))
            {
                xml.MoveToContent();
                xml.Read();
                while (!xml.EOF)
                {
                    if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "sheetData")
                    {
                        xml.Skip();
                        continue;
                    }
                    if (xml.NodeType == XmlNodeType.Element && xml.NamespaceURI == S.NamespaceName)
                    {
                        string id = xml.GetAttribute("id", R.NamespaceName);
                        if (xml.LocalName == "hyperlink")
                        {
                            string address = xml.GetAttribute("ref");
                            if (!found.Add(address) || targets[id] != links[address])
                                throw new InvalidDataException("링크 대조 실패 " + address);
                        }
                        if (xml.LocalName == "drawing")
                            draw = part.GetPartById(id) is DrawingsPart;
                        if (xml.LocalName == "legacyDrawing")
                            legacy = part.GetPartById(id) is VmlDrawingPart;
                    }
                    xml.Read();
                }
            }
            if (found.Count != links.Count || (graphics.Count > 0 && !draw) || (notes.Count > 0 && !legacy))
                throw new InvalidDataException("부가 요소 연결 누락");
            if (notes.Count > 0)
            {
                var actual = ReadPart(part.WorksheetCommentsPart).Descendants(S + "comment")
                    .ToDictionary(x => (string)x.Attribute("ref"), x => x.Value);
                if (actual.Count != notes.Count || notes.Any(n => actual[n.Key] != n.Value))
                    throw new InvalidDataException("메모 대조 실패");
            }
            if (!draw)
                return;
            var drawing = part.DrawingsPart;
            var anchors = ReadPart(drawing).Elements(D + "oneCellAnchor").ToList();
            if (anchors.Count != graphics.Count)
                throw new InvalidDataException("도형 개수 오류");
            for (int i = 0; i < graphics.Count; i++)
            {
                var g = graphics[i];
                var origin = anchors[i].Element(D + "from");
                var size = anchors[i].Element(D + "ext");
                if ((int)origin.Element(D + "row") + 1 != g.Row || (int)origin.Element(D + "col") + 1 != g.Col ||
                    (int)size.Attribute("cx") != g.Width * 9525 || (int)size.Attribute("cy") != g.Height * 9525)
                    throw new InvalidDataException("도형 위치 또는 크기 오류");
                if (g.Bytes != null)
                {
                    string rid = (string)anchors[i].Descendants(A + "blip").Single().Attribute(R + "embed");
                    using (var input = drawing.GetPartById(rid).GetStream(FileMode.Open, FileAccess.Read))
                    using (var bytes = new MemoryStream())
                    {
                        input.CopyTo(bytes);
                        if (!bytes.ToArray().SequenceEqual(g.Bytes))
                            throw new InvalidDataException("그림 대조 실패");
                    }
                }
                else
                {
                    string rid = (string)anchors[i].Descendants(C + "chart").Single().Attribute(R + "id");
                    if (!XNode.DeepEquals(ReadPart(drawing.GetPartById(rid)), ChartXml(g, sheetName)))
                        throw new InvalidDataException("차트 대조 실패");
                }
            }
        }

        static XElement ReadPart(OpenXmlPart part)
        {
            using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
                return XElement.Load(stream, LoadOptions.PreserveWhitespace);
        }

        static XElement Read(ZipArchive zip, string path)
        {
            var entry = zip.GetEntry(path) ?? throw new InvalidDataException("누락된 부분 " + path);
            if (zip.Mode == ZipArchiveMode.Read && entry.Length > 32 * 1024 * 1024)
                throw new InvalidDataException("템플릿 XML 크기 한도 초과");
            using (var stream = entry.Open())
            using (var reader = XmlReader.Create(stream, new XmlReaderSettings
            {
                XmlResolver = null,
                DtdProcessing = DtdProcessing.Prohibit,
                MaxCharactersInDocument = 32 * 1024 * 1024
            }))
                return XElement.Load(reader, LoadOptions.PreserveWhitespace);
        }

        static void Replace(ZipArchive zip, string path, XElement xml)
        {
            zip.GetEntry(path).Delete();
            using (var output = zip.CreateEntry(path).Open())
                xml.Save(output, SaveOptions.DisableFormatting);
        }

        static void ValidatePackage(ZipArchive zip)
        {
            if (zip.Entries.Count > 10000 || zip.Entries.Sum(e => e.Length) > 256L * 1024 * 1024 ||
                zip.Entries.Select(e => e.FullName).Distinct(StringComparer.OrdinalIgnoreCase).Count() != zip.Entries.Count)
                throw new InvalidDataException("중복된 항목 또는 템플릿 크기 제한 초과");
            foreach (var entry in zip.Entries)
            {
                string path = entry.FullName.ToLowerInvariant();
                if (path.Contains("..") || path.Contains("\\") || path.Contains("vbaproject") ||
                    path.StartsWith("_xmlsignatures/") || path.StartsWith("xl/activex/") || path.StartsWith("xl/embeddings/") ||
                    path.StartsWith("xl/externallinks/") || path.StartsWith("xl/connections.") || path.Contains("macrosheet"))
                    throw new InvalidDataException("지원하지 않는 템플릿 부분 " + path);
                if (!path.EndsWith(".rels", StringComparison.Ordinal))
                    continue;
                foreach (var rel in Read(zip, entry.FullName).Elements())
                    if ((string)rel.Attribute("TargetMode") == "External")
                    {
                        if (!((string)rel.Attribute("Type") ?? "").EndsWith("/hyperlink", StringComparison.Ordinal))
                            throw new InvalidDataException("템플릿 외부 연결");
                        new Extras().Link(1, 1, (string)rel.Attribute("Target"));
                    }
            }
            var types = Read(zip, "[Content_Types].xml").Elements();
            string main = types.Where(x => (string)x.Attribute("PartName") == "/xl/workbook.xml")
                .Select(x => (string)x.Attribute("ContentType")).SingleOrDefault() ??
                types.Where(x => (string)x.Attribute("Extension") == "xml")
                .Select(x => (string)x.Attribute("ContentType")).SingleOrDefault();
            if (main != "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
                throw new InvalidDataException("일반 XLSX 템플릿만 허용합니다.");
        }

        static bool InRange(string value, int row, int col, bool allowAnchor)
        {
            string[] range = value.Split(':');
            if (range.Length > 2)
                throw new InvalidDataException("잘못된 범위");
            Parse(range.First(), out int y, out int x);
            Parse(range.Last(), out int y2, out int x2);
            return row >= y && row <= y2 && col >= x && col <= x2 && !(allowAnchor && row == y && col == x);
        }

        static XElement GetCell(XElement data, string address, int row, int col)
        {
            var line = data.Elements(S + "row").FirstOrDefault(x => (int)x.Attribute("r") >= row);
            if (line == null || (int)line.Attribute("r") != row)
            {
                var next = new XElement(S + "row", new XAttribute("r", row));
                if (line == null)
                    data.Add(next);
                else
                    line.AddBeforeSelf(next);
                line = next;
            }
            line.Attribute("spans")?.Remove();
            var cell = new XElement(S + "c", new XAttribute("r", address));
            foreach (var old in line.Elements(S + "c"))
            {
                Parse((string)old.Attribute("r"), out int r, out int c);
                if (r != row)
                    throw new InvalidDataException("셀 주소와 행 번호 불일치");
                if (c == col)
                    return old;
                if (c > col)
                {
                    old.AddBeforeSelf(cell);
                    return cell;
                }
            }
            var ext = line.Element(S + "extLst");
            if (ext == null)
                line.Add(cell);
            else
                ext.AddBeforeSelf(cell);
            return cell;
        }

        static void SetValue(XElement cell, object value)
        {
            if (cell.Element(S + "f") != null || cell.Element(S + "extLst") != null ||
                cell.Attribute("cm") != null || cell.Attribute("vm") != null)
                throw new InvalidOperationException("수식 또는 메타데이터가 있는 셀은 변경할 수 없습니다.");
            cell.RemoveNodes();
            cell.Attribute("t")?.Remove();
            if (value == null)
                return;
            if (value is string text)
            {
                if (text.Length > 32767)
                    throw new ArgumentException("문자열 길이 초과");
                cell.SetAttributeValue("t", "inlineStr");
                cell.Add(new XElement(S + "is", new XElement(S + "t", new XAttribute(XNamespace.Xml + "space", "preserve"),
                    XmlConvert.VerifyXmlChars(text.Replace("\r\n", "\n").Replace('\r', '\n')))));
            }
            else if (value is bool flag)
            {
                cell.SetAttributeValue("t", "b");
                cell.Add(new XElement(S + "v", flag ? "1" : "0"));
            }
            else
            {
                if (!(value is decimal || value is int || value is long || value is short || value is double || value is float))
                    throw new ArgumentException("템플릿에는 문자열, 숫자, bool, null만 허용합니다.");
                decimal number = Convert.ToDecimal(value, CultureInfo.InvariantCulture);
                string raw = number.ToString("0.############################", CultureInfo.InvariantCulture);
                if (raw.TrimStart('-').Replace(".", "").Trim('0').Length > 15 || (decimal)(double)number != number ||
                    (value is double d && (double)number != d) || (value is float f && (float)number != f))
                    throw new ArgumentException("정밀도 손실 우려. 문자열로 전달하세요.");
                cell.Add(new XElement(S + "v", raw));
            }
        }

        // 기존 양식 조회는 원본을 읽기 전용으로 연다. 수식은 계산하지 않고 원문을 반환한다.
        internal static string[] SheetNames(string path)
        {
            using (var zip = ZipFile.OpenRead(path))
            {
                ValidatePackage(zip);
                return Read(zip, "xl/workbook.xml").Element(S + "sheets").Elements(S + "sheet")
                    .Select(s => (string)s.Attribute("name")).ToArray();
            }
        }

        internal static IDictionary<string, object> ReadValues(string source, string name, string[] addresses)
        {
            if (addresses == null || addresses.Length == 0)
                throw new ArgumentException("조회할 주소가 필요합니다.");
            var result = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            foreach (string address in addresses)
                result[Parse(address, out _, out _)] = null;
            using (var zip = ZipFile.OpenRead(source))
            {
                ValidatePackage(zip);
                var sheet = Read(zip, "xl/workbook.xml").Element(S + "sheets").Elements(S + "sheet")
                    .Single(x => String.Equals((string)x.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));
                var rel = Read(zip, "xl/_rels/workbook.xml.rels").Elements()
                    .Single(x => (string)x.Attribute("Id") == (string)sheet.Attribute(R + "id"));
                string part = new Uri(new Uri("https://local.invalid/xl/workbook.xml"), (string)rel.Attribute("Target")).AbsolutePath.TrimStart('/');
                string[] shared = null;
                foreach (var cell in Read(zip, part).Element(S + "sheetData").Descendants(S + "c"))
                {
                    string address = (string)cell.Attribute("r");
                    if (address == null || !result.ContainsKey(address))
                        continue;
                    string type = (string)cell.Attribute("t");
                    string raw = (string)cell.Element(S + "v");
                    if (cell.Element(S + "f") != null)
                        result[address] = "=" + cell.Element(S + "f").Value;
                    else if (type == "s")
                    {
                        if (shared == null)
                            shared = Read(zip, "xl/sharedStrings.xml").Elements(S + "si")
                            .Select(si => String.Concat(si.Descendants(S + "t").Select(t => t.Value))).ToArray();
                        result[address] = shared[int.Parse(raw, CultureInfo.InvariantCulture)];
                    }
                    else if (type == "inlineStr")
                        result[address] = String.Concat(cell.Descendants(S + "t").Select(t => t.Value));
                    else if (type == "b")
                        result[address] = raw == "1" || raw == "true";
                    else if ((type == null || type == "n") && raw != null)
                        result[address] = decimal.Parse(raw, NumberStyles.Float, CultureInfo.InvariantCulture);
                    else
                        result[address] = raw;
                }
            }
            return result;
        }

        // 신뢰할 수 있는 일반 XLSX를 새 경로로 복사한 뒤 지정한 셀만 변경한다. 원본을 수정하지 않는다.
        internal static void Patch(string source, string output, string sheetName, IDictionary<string, object> updates)
        {
            if (updates == null || updates.Count == 0 || String.IsNullOrWhiteSpace(sheetName))
                throw new ArgumentException("시트와 수정할 셀이 필요합니다.");
            if (!String.Equals(Path.GetExtension(source), ".xlsx", StringComparison.OrdinalIgnoreCase) ||
                !String.Equals(Path.GetExtension(output), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("일반 .xlsx 파일만 지원합니다.");
            output = Path.GetFullPath(output);
            if (File.Exists(output))
                throw new IOException("기존 파일을 보존합니다.");
            string dir = Path.GetDirectoryName(output);
            Directory.CreateDirectory(dir);
            string stage = Path.Combine(dir, "." + Guid.NewGuid().ToString("N") + ".xlsx");
            try
            {
                File.Copy(source, stage, false);
                File.SetAttributes(stage, FileAttributes.Normal);
                string path;
                var expected = new Dictionary<string, XElement>();
                using (var original = ZipFile.OpenRead(stage))
                    ValidatePackage(original);
                using (var zip = ZipFile.Open(stage, ZipArchiveMode.Update))
                {
                    var book = Read(zip, "xl/workbook.xml");
                    var sheet = book.Element(S + "sheets").Elements(S + "sheet").Single(x =>
                        String.Equals((string)x.Attribute("name"), sheetName, StringComparison.OrdinalIgnoreCase));
                    var rel = Read(zip, "xl/_rels/workbook.xml.rels").Elements().Single(x =>
                        (string)x.Attribute("Id") == (string)sheet.Attribute(R + "id"));
                    path = new Uri(new Uri("https://local.invalid/xl/workbook.xml"), (string)rel.Attribute("Target")).AbsolutePath.TrimStart('/');
                    if (!path.StartsWith("xl/worksheets/", StringComparison.Ordinal))
                        throw new InvalidDataException("워크시트 경로 오류");
                    var xml = Read(zip, path);
                    if (xml.Element(S + "sheetProtection") != null || book.Element(S + "workbookProtection") != null)
                        throw new InvalidOperationException("보호된 템플릿은 변경할 수 없습니다.");
                    var data = xml.Element(S + "sheetData") ?? throw new InvalidDataException("시트 데이터 없음");
                    string[] merges = xml.Descendants(S + "mergeCell").Select(x => (string)x.Attribute("ref")).ToArray();
                    string[] formulas = data.Descendants(S + "f").Attributes("ref").Select(x => x.Value).ToArray();
                    foreach (var edit in updates)
                    {
                        string address = Parse(edit.Key, out int row, out int col);
                        if (merges.Any(r => InRange(r, row, col, true)) || formulas.Any(r => InRange(r, row, col, false)))
                            throw new InvalidOperationException("병합 내부 또는 배열 수식 " + address);
                        var cell = GetCell(data, address, row, col);
                        SetValue(cell, edit.Value);
                        expected.Add(address, new XElement(cell));
                    }
                    xml.Element(S + "dimension")?.Remove();
                    Replace(zip, path, xml);
                    var calc = book.Element(S + "calcPr");
                    if (calc == null)
                    {
                        calc = new XElement(S + "calcPr");
                        var next = book.Elements().FirstOrDefault(e => new[] { "oleSize", "customWorkbookViews", "pivotCaches",
                            "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst" }.Contains(e.Name.LocalName));
                        if (next == null)
                            book.Add(calc);
                        else
                            next.AddBeforeSelf(calc);
                    }
                    calc.SetAttributeValue("fullCalcOnLoad", 1);
                    Replace(zip, "xl/workbook.xml", book);
                }
                using (var zip = ZipFile.OpenRead(stage))
                {
                    foreach (var cell in Read(zip, path).Descendants(S + "c"))
                    {
                        string address = (string)cell.Attribute("r");
                        if (!expected.TryGetValue(address, out var want))
                            continue;
                        if (!XNode.DeepEquals(want, cell))
                            throw new InvalidDataException("템플릿 저장 검증 실패 " + address);
                        expected.Remove(address);
                    }
                    if (expected.Count != 0)
                        throw new InvalidDataException("템플릿 변경 누락");
                }
                File.Move(stage, output);
            }
            finally { if (File.Exists(stage)) File.Delete(stage); }
        }
    }
}

namespace ExcelMapInline
{
    using System;
    using System.IO;
    using System.Linq;
    using System.Xml;
    using System.Xml.Linq;
    using System.Collections.Generic;
    using System.Threading;
    using DocumentFormat.OpenXml.Packaging;
    using X = DocumentFormat.OpenXml.Spreadsheet;

    public partial class ExcelMapWriter
    {
        const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        // 셀 좌표와 값은 원본 버퍼에서 기록하고 다시 읽어 비교한다. 파일명 충돌 시 작업을 버리지 않는다.
        public string SaveAs(string path)
        {
            if (Interlocked.CompareExchange(ref busy, 1, 0) != 0)
                throw new InvalidOperationException("저장 진행 중");
            string temp = null;
            try
            {
                cancel = false;
                Progress = 0;
                ClearError();
                LastOperation = "Prepare";
                State = JobState.Saving;
                if (current == null)
                    throw new InvalidOperationException("먼저 Begin을 호출하세요.");
                if (String.IsNullOrWhiteSpace(path) || !Same(Path.GetExtension(path), ".xlsx"))
                    throw new ArgumentException("새 .xlsx 경로 필요");
                var full = Path.GetFullPath(path);
                string dir = Path.GetDirectoryName(full);
                Directory.CreateDirectory(dir);
                if (File.Exists(full) || Directory.Exists(full))
                    throw new IOException("기존 파일을 보존합니다. 새 이름을 선택하세요.");
                Dependencies.Check(log);
                Report(1);
                var styles = new Styles();
                int total = 0;
                foreach (var page in pages)
                {
                    int count = 0;
                    foreach (var kv in page.Cells)
                    {
                        var e = kv.Value;
                        if (e.HasValue)
                        {
                            count++;
                            if (page.RequireFill && e.Style.Fill == null)
                            {
                                LastErrorCell = page.Name + "!" + Ref(R(kv.Key), C(kv.Key));
                                throw new InvalidDataException("배경색 누락 " + LastErrorCell);
                            }
                        }
                        e.Id = styles.Register(e.Style);
                        if ((++total & 8191) == 0)
                            Report(2);
                    }
                    if (page.Expected.HasValue && page.Expected.Value != count)
                        throw new InvalidDataException(page.Name + " 값 개수 오류. 예상 " + page.Expected + " 실제 " + count);
                }
                temp = Path.Combine(dir, "." + Guid.NewGuid().ToString("N") + ".xlsx");
                LastOperation = "Write";
                Report(8);
                Generate(temp, styles, total);
                LastOperation = "Verify";
                State = JobState.Verifying;
                Report(65);
                Verify(temp, styles, total);
                LastOperation = "Commit";
                Report(99);
                File.Move(temp, full);
                temp = null;
                SavedPath = full;
                State = JobState.Saved;
                IsModified = false;
                LastOperation = "Saved";
                Report(100);
                return full;
            }
            catch (Exception e)
            {
                RecordError(e, LastOperation, LastErrorCell);
                State = e is OperationCanceledException ? JobState.Cancelled : JobState.Failed;
                throw;
            }
            finally
            {
                if (temp != null)
                    try
                    {
                        File.Delete(temp);
                    }
                    catch (Exception cleanup) { LastErrorMessage += " / 임시 파일 정리 실패 " + cleanup.Message; }
                Volatile.Write(ref busy, 0);
            }
        }
        void Generate(string path, Styles styles, int total)
        {
            using (var doc = SpreadsheetDocument.Create(path, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook))
            {
                var wb = doc.AddWorkbookPart();
                var tabs = new X.Sheets();
                var names = new X.DefinedNames();
                wb.Workbook = new X.Workbook();
                if (protect)
                    wb.Workbook.Append(new X.WorkbookProtection { LockStructure = true });
                wb.Workbook.Append(new X.BookViews(new X.WorkbookView { ActiveTab = (uint)pages.IndexOf(active) }), tabs);
                styles.Write(wb.AddNewPart<WorkbookStylesPart>());
                int n = 0;
                for (int i = 0; i < pages.Count; i++)
                {
                    var page = pages[i];
                    var part = wb.AddNewPart<WorksheetPart>();
                    var tab = new X.Sheet { Name = page.Name, Id = wb.GetIdOfPart(part), SheetId = (uint)i + 1 };
                    if (page.Visibility == "hidden")
                        tab.State = X.SheetStateValues.Hidden;
                    if (page.Visibility == "veryHidden")
                        tab.State = X.SheetStateValues.VeryHidden;
                    tabs.Append(tab);
                    if (page.Options.PrintArea != null)
                        names.Append(new X.DefinedName { Name = "_xlnm.Print_Area", LocalSheetId = (uint)i, Text = Prefix(page.Name) + page.Options.PrintArea });
                    if (page.Options.PrintTitles != null)
                        names.Append(new X.DefinedName { Name = "_xlnm.Print_Titles", LocalSheetId = (uint)i, Text = Prefix(page.Name) + page.Options.PrintTitles });
                    using (var output = part.GetStream(FileMode.Create, FileAccess.Write))
                    using (var w = XmlWriter.Create(output, new XmlWriterSettings { CheckCharacters = true }))
                    {
                        w.WriteStartElement("worksheet", Ns);
                        page.Options.BeforeColumns(w, page == active);
                        if (page.Widths.Count + page.HiddenCols.Count > 0)
                        {
                            w.WriteStartElement("cols", Ns);
                            foreach (var c in page.Widths.Keys.Union(page.HiddenCols).OrderBy(x => x))
                            {
                                w.WriteStartElement("col", Ns);
                                Attr(w, "min", c);
                                Attr(w, "max", c);
                                if (page.Widths.TryGetValue(c, out var width))
                                {
                                    Attr(w, "width", width);
                                    Attr(w, "customWidth", 1);
                                }
                                if (page.HiddenCols.Contains(c))
                                    Attr(w, "hidden", 1);
                                w.WriteEndElement();
                            }
                            w.WriteEndElement();
                        }
                        w.WriteStartElement("sheetData", Ns);
                        using (var it = page.Cells.GetEnumerator())
                        {
                            bool more = it.MoveNext();
                            var rows = new SortedSet<int>(page.Heights.Keys);
                            rows.UnionWith(page.HiddenRows);
                            while (more || rows.Count > 0)
                            {
                                int r = more ? R(it.Current.Key) : int.MaxValue;
                                if (rows.Count > 0 && rows.Min <= r)
                                {
                                    r = rows.Min;
                                    rows.Remove(r);
                                }
                                w.WriteStartElement("row", Ns);
                                Attr(w, "r", r);
                                if (page.Heights.TryGetValue(r, out var h))
                                {
                                    Attr(w, "ht", h);
                                    Attr(w, "customHeight", 1);
                                }
                                if (page.HiddenRows.Contains(r))
                                    Attr(w, "hidden", 1);
                                while (more && R(it.Current.Key) == r)
                                {
                                    WriteCell(w, Ref(r, C(it.Current.Key)), it.Current.Value);
                                    if ((++n & 4095) == 0)
                                        Report(8 + (int)(55L * n / Math.Max(1, total)));
                                    more = it.MoveNext();
                                }
                                w.WriteEndElement();
                            }
                        }
                        w.WriteEndElement();
                        page.Options.AfterData(w);
                        if (page.Merges.Count > 0)
                        {
                            w.WriteStartElement("mergeCells", Ns);
                            Attr(w, "count", page.Merges.Count);
                            foreach (var a in page.Merges)
                            {
                                w.WriteStartElement("mergeCell", Ns);
                                Attr(w, "ref", Area(a));
                                w.WriteEndElement();
                            }
                            w.WriteEndElement();
                        }
                        page.Options.AfterMerges(w);
                        page.Options.Print(w);
                        w.WriteEndElement();
                    }
                    page.Extra.Apply(part, page.Name);
                }
                if (names.HasChildren)
                    wb.Workbook.Append(names);
                wb.Workbook.Append(new X.CalculationProperties { FullCalculationOnLoad = true, ForceFullCalculation = true });
            }
        }
        static void Attr(XmlWriter w, string name, object value) => w.WriteAttributeString(name, Convert.ToString(value, Inv));
        static string Serialized(Entry e)
        {
            if (e.Formula != null)
                return e.Formula;
            if (e.Value is bool flag)
                return flag ? "1" : "0";
            if (e.Value is DateTime dt)
                return dt.ToOADate().ToString("R", Inv);
            return Convert.ToString(e.Value, Inv);
        }
        static void WriteText(XmlWriter w, string text)
        {
            w.WriteStartElement("t", Ns);
            w.WriteAttributeString("xml", "space", null, "preserve");
            w.WriteString(text);
            w.WriteEndElement();
        }
        static void WriteCell(XmlWriter w, string address, Entry e)
        {
            w.WriteStartElement("c", Ns);
            Attr(w, "r", address);
            Attr(w, "s", e.Id);
            if (e.Formula != null)
                w.WriteElementString("f", Ns, e.Formula);
            else if (e.Value is string text)
            {
                Attr(w, "t", "inlineStr");
                w.WriteStartElement("is", Ns);
                if (e.Runs == null)
                    WriteText(w, text);
                else
                    for (int i = 0; i < e.Runs.Length; i++)
                    {
                        if (e.Runs[i].Length == 0)
                            continue;
                        w.WriteStartElement("r", Ns);
                        if (i == 1)
                        {
                            w.WriteStartElement("rPr", Ns);
                            w.WriteElementString("b", Ns, "");
                            w.WriteStartElement("color", Ns);
                            Attr(w, "rgb", "FF" + e.RichColor);
                            w.WriteEndElement();
                            w.WriteEndElement();
                        }
                        WriteText(w, e.Runs[i]);
                        w.WriteEndElement();
                    }
                w.WriteEndElement();
            }
            else if (e.Value != null)
            {
                if (e.Value is bool)
                    Attr(w, "t", "b");
                w.WriteElementString("v", Ns, Serialized(e));
            }
            w.WriteEndElement();
        }

        // 검증용 판독기는 시트 전체를 메모리에 올리지 않는다.
        void Verify(string path, Styles styles, int total)
        {
            using (var doc = SpreadsheetDocument.Open(path, false))
            {
                var wb = doc.WorkbookPart;
                styles.Verify(wb.WorkbookStylesPart);
                var tabs = wb.Workbook.Sheets.Elements<X.Sheet>().ToArray();
                if ((wb.Workbook.WorkbookProtection?.LockStructure?.Value ?? false) != protect)
                    throw new InvalidDataException("통합 문서 구조 보호 불일치");
                if (tabs.Length != pages.Count || wb.Workbook.BookViews.GetFirstChild<X.WorkbookView>().ActiveTab.Value != pages.IndexOf(active))
                    throw new InvalidDataException("시트 수 또는 시작 탭 불일치");
                int n = 0;
                for (int i = 0; i < tabs.Length; i++)
                {
                    var page = pages[i];
                    foreach (var pair in new[] { new { Name = "_xlnm.Print_Area", Value = page.Options.PrintArea }, new { Name = "_xlnm.Print_Titles", Value = page.Options.PrintTitles } })
                    {
                        var entry = wb.Workbook.DefinedNames?.Elements<X.DefinedName>().SingleOrDefault(a => a.LocalSheetId.Value == i && a.Name.Value == pair.Name);
                        if (entry?.Text != (pair.Value == null ? null : Prefix(page.Name) + pair.Value))
                            throw new InvalidDataException("인쇄 범위 또는 반복 제목 불일치");
                    }
                    if (tabs[i].Name.Value != page.Name || (tabs[i].State?.InnerText ?? "visible") != page.Visibility)
                        throw new InvalidDataException("시트 이름 또는 표시 상태 불일치");
                    var part = (WorksheetPart)wb.GetPartById(tabs[i].Id.Value);
                    page.Options.Verify(part);
                    var heights = new HashSet<int>(page.Heights.Keys);
                    var widths = new HashSet<int>(page.Widths.Keys);
                    var hiddenRows = new HashSet<int>(page.HiddenRows);
                    var hiddenColumns = new HashSet<int>(page.HiddenCols);
                    page.Extra.Verify(part, page.Name);
                    var merges = new HashSet<string>(page.Merges.Select(Area));
                    using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
                    using (var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                    using (var it = page.Cells.GetEnumerator())
                    {
                        while (reader.Read())
                        {
                            if (reader.NodeType != XmlNodeType.Element)
                                continue;
                            if (reader.LocalName == "row" || reader.LocalName == "col")
                            {
                                bool row = reader.LocalName == "row";
                                int index = int.Parse(reader.GetAttribute(row ? "r" : "min"), Inv);
                                string size = reader.GetAttribute(row ? "ht" : "width");
                                if (size != null && (!(row ? heights : widths).Remove(index) ||
                                    Math.Abs(double.Parse(size, Inv) - (row ? page.Heights : page.Widths)[index]) > 0.00001))
                                    throw new InvalidDataException("행 또는 열 크기 불일치 " + index);
                                if (reader.GetAttribute("hidden") == "1" && !(row ? hiddenRows : hiddenColumns).Remove(index))
                                    throw new InvalidDataException("숨김 불일치 " + index);
                            }
                            if (reader.LocalName == "mergeCell" && !merges.Remove(reader.GetAttribute("ref")))
                                throw new InvalidDataException("병합 불일치");
                            if (reader.LocalName != "c")
                                continue;
                            if (!it.MoveNext())
                                throw new InvalidDataException("셀 초과");
                            string pos = Ref(R(it.Current.Key), C(it.Current.Key));
                            var e = it.Current.Value;
                            string typ = e.Value is string ? "inlineStr" : e.Value is bool ? "b" : "n";
                            bool ok = reader.GetAttribute("r") == pos && reader.GetAttribute("s") == e.Id.ToString(Inv)
                                && (reader.GetAttribute("t") ?? "n") == typ;
                            string data = "";
                            bool formula = false;
                            if (!reader.IsEmptyElement)
                            {
                                while (reader.Read() && !(reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "c"))
                                {
                                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "f")
                                        formula = true;
                                    if (reader.NodeType == XmlNodeType.Text || reader.NodeType == XmlNodeType.SignificantWhitespace ||
                                        reader.NodeType == XmlNodeType.Whitespace)
                                        data += reader.Value;
                                }
                            }
                            if (!ok || formula != (e.Formula != null) || data != Serialized(e))
                            {
                                LastErrorCell = page.Name + "!" + pos;
                                throw new InvalidDataException("값, 서식 또는 수식 불일치 " + LastErrorCell);
                            }
                            if ((++n & 4095) == 0)
                                Report(65 + (int)(32L * n / Math.Max(1, total)));
                        }
                        if (heights.Count + widths.Count + hiddenRows.Count + hiddenColumns.Count != 0)
                            throw new InvalidDataException("행 또는 열 크기/숨김 누락");
                        if (it.MoveNext() || merges.Count != 0)
                            throw new InvalidDataException("셀 또는 병합 누락");
                    }
                }
            }
        }
    }
}
