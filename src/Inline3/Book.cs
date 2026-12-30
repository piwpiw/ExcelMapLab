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
