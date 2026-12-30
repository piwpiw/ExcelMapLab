using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Linq;

namespace MapLab
{
    internal sealed partial class ComEngine
    {
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);
        static int Ole(string rgb)
        {
            int n = Convert.ToInt32(rgb, 16);
            return (n >> 16) | (n & 65280) | ((n & 255) << 16);
        }
        static void Release(object o)
        {
            if (o != null && Marshal.IsComObject(o))
                Marshal.ReleaseComObject(o);
        }
        static void Format(dynamic range, Style f)
        {
            dynamic font = null, fill = null, borders = null;
            try
            {
                range.NumberFormat = f.Format;
                range.HorizontalAlignment = f.H == Align.Center ? -4108 : f.H == Align.Left ? -4131 : -4152;
                range.VerticalAlignment = f.V == Vertical.Center ? -4108 : f.V == Vertical.Top ? -4160 : -4107;
                range.Orientation = f.Rotation;
                range.WrapText = f.Wrap;
                font = range.Font;
                font.Name = f.Font;
                font.Size = f.Size;
                font.Color = Ole(f.Ink);
                font.Bold = f.Bold;
                font.Italic = f.Italic;
                font.Underline = f.Underline ? 2 : -4142;
                if (f.Fill != null)
                {
                    fill = range.Interior;
                    fill.Pattern = 1;
                    fill.Color = Ole(f.Fill);
                }
                if (f.Border != Line.None)
                {
                    borders = range.Borders;
                    borders.LineStyle = f.Border == Line.Double ? -4119 : f.Border == Line.Dashed ? -4115 : 1;
                    if (f.Border != Line.Double)
                        borders.Weight = f.Border == Line.Thick ? 4 : f.Border == Line.Medium ? -4138 : 2;
                    borders.Color = Ole(f.Edge);
                }
            }
            finally { Release(borders); Release(fill); Release(font); }
        }
        readonly RangeGuard guard;
        ComEngine(Action<string> log)
        {
            guard = new RangeGuard(log);
        }
        void RangeDo(dynamic sheet, string address, Action<dynamic> act)
        {
            dynamic range = guard.GetRange<object>(address, () => sheet.Range[address]);
            try
            {
                act(range);
            }
            catch (COMException ex) { ex.Data["Range"] = address; throw; }
            finally { Release(range); }
        }
        void Apply(dynamic sheet, string address, Style style)
        {
            dynamic range = guard.GetRange<object>(address, () => sheet.Range[address]);
            try
            {
                Format(range, style);
            }
            catch (COMException ex) { ex.Data["Range"] = address; throw; }
            finally { Release(range); }
        }
        void Render(object ws, object win, Sheet s, MapBook book, Action<string> log)
        {
            dynamic sheet = ws, window = win;
            log("COM / " + s.Name + " / 시트 이름");
            sheet.Name = s.Name;
            sheet.Activate();
            window.DisplayGridlines = s.Grid;
            if (s.FreezeC + s.FreezeR > 0)
            {
                log("COM / " + s.Name + " / 틀 고정");
                RangeDo(ws, Sheet.Ref(s.FreezeR + 1, s.FreezeC + 1), a => a.Select());
                window.FreezePanes = true;
            }
            // 크기가 같은 연속 행과 열을 묶어 COM 호출 횟수를 줄인다.
            foreach (bool columns in new[] { false, true })
            {
                var sizes = (columns ? s.Width : s.Height).ToArray();
                for (int i = 0; i < sizes.Length; i++)
                {
                    int first = sizes[i].Key;
                    while (i + 1 < sizes.Length && sizes[i + 1].Key == sizes[i].Key + 1 && sizes[i + 1].Value == sizes[i].Value)
                        i++;
                    int last = sizes[i].Key;
                    double size = sizes[i].Value;
                    if (columns)
                        RangeDo(ws, Sheet.Ref(1, first) + ":" + Sheet.Ref(1, last), a => a.ColumnWidth = size);
                    else
                        RangeDo(ws, "A" + first + ":A" + last, a => a.RowHeight = size);
                }
            }
            var pending = new string[book.Styles.Count];
            // 수치는 배열로 전달하고 문자와 수식은 서로 다른 속성으로 입력한다.
            const int batch = 128;
            if (s.MaxC > 2000)
                throw new InvalidOperationException("COM 예제 열 한도 2000");
            for (int r0 = 1; r0 <= s.MaxR; r0 += batch)
            {
                int last = Math.Min(s.MaxR, r0 + batch - 1);
                var matrix = new object[last - r0 + 1, s.MaxC];
                var text = new List<KeyValuePair<string, Item>>();
                for (int r = r0; r <= last; r++)
                {
                    if (!s.Rows.TryGetValue(r, out var row))
                        continue;
                    foreach (var kv in row)
                    {
                        var cell = kv.Value;
                        if (cell.Type == Kind.Number)
                            matrix[r - r0, kv.Key - 1] = double.Parse(cell.Value, Sheet.Inv);
                        else if (cell.Type == Kind.Boolean)
                            matrix[r - r0, kv.Key - 1] = cell.Value == "1";
                        else
                            text.Add(new KeyValuePair<string, Item>(Sheet.Ref(r, kv.Key), cell));
                    }
                }
                log("COM / " + s.Name + " / 값 R" + r0 + "~" + last);
                RangeDo(ws, "A" + r0 + ":" + Sheet.Ref(last, s.MaxC), a => a.Value2 = matrix);
                foreach (var kv in text)
                    RangeDo(ws, kv.Key, a =>
                    {
                        if (kv.Value.Type == Kind.Text)
                        {
                            a.NumberFormat = "@";
                            a.Value2 = kv.Value.Value;
                        }
                        else
                            a.Formula = "=" + kv.Value.Value;
                    });
            }
            log("COM / " + s.Name + " / 서식");
            foreach (var row in s.Rows)
            {
                var cells = row.Value.ToArray();
                for (int i = 0; i < cells.Length; i++)
                {
                    int id = cells[i].Value.Id;
                    string address = Sheet.Ref(row.Key, cells[i].Key);
                    int start = i;
                    while (i + 1 < cells.Length && cells[i + 1].Key == cells[i].Key + 1 && cells[i + 1].Value.Id == id)
                        i++;
                    if (i != start)
                        address += ":" + Sheet.Ref(row.Key, cells[i].Key);
                    if (pending[id] != null && pending[id].Length + address.Length > 210)
                    {
                        Apply(ws, pending[id], book.Styles[id]);
                        pending[id] = null;
                    }
                    pending[id] = pending[id] == null ? address : pending[id] + "," + address;
                }
            }
            for (int i = 0; i < pending.Length; i++)
                if (pending[i] != null)
                    Apply(ws, pending[i], book.Styles[i]);
            foreach (var m in s.Merges)
                RangeDo(ws, m.Address, a => a.Merge());
        }
        internal static void Write(MapBook book, string path, Action<string> log)
        {
            var job = new ComEngine(log);
            log("COM / 전용 Excel 시작");
            var type = Type.GetTypeFromProgID("Excel.Application");
            if (type == null)
                throw new InvalidOperationException("Excel COM 미등록");
            // 실행 전부터 열려 있는 Excel은 닫거나 조작하지 않는다.
            var existing = Process.GetProcessesByName("EXCEL");
            dynamic app = null, books = null, wb = null, sheets = null, win = null, prev = null;
            bool own = false;
            Exception failure = null;
            try
            {
                app = Activator.CreateInstance(type);
                int pid;
                GetWindowThreadProcessId((IntPtr)(int)app.Hwnd, out pid);
                if (pid == 0 || existing.Any(p => p.Id == pid))
                    throw new InvalidOperationException("기존 Excel 보호를 위해 분리 실행 중단");
                own = true;
                log("COM / Excel " + app.Version + " PID " + pid);
                app.Visible = false;
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                books = app.Workbooks;
                wb = books.Add(-4167);
                sheets = wb.Worksheets;
                win = app.ActiveWindow;
                foreach (var s in book.Sheets)
                {
                    dynamic current = prev == null ? sheets[1] : sheets.Add(After: prev);
                    Release(prev);
                    prev = current;
                    job.Render((object)current, (object)win, s, book, log);
                }
                job.guard.EnsureActive();
                dynamic first = sheets[1];
                try
                {
                    first.Activate();
                }
                finally { Release(first); }
                log("COM / SaveAs");
                wb.SaveAs(path, 51, AddToMru: false);
            }
            catch (Exception e) { failure = e; if (e.Data.Contains("Range")) log("COM / Range " + e.Data["Range"]); throw; }
            finally
            {
                Exception cleanup = null;
                try
                {
                    if (wb != null)
                        wb.Close(false);
                }
                catch (Exception ex) { cleanup = ex; }
                try
                {
                    if (own)
                        app.Quit();
                }
                catch (Exception ex) { cleanup = ex; }
                foreach (object o in new object[] { prev, win, sheets, wb, books, app })
                    try
                    {
                        Release(o);
                    }
                    catch (Exception ex) { cleanup = ex; }
                if (cleanup != null)
                {
                    log("COM 정리 오류 " + cleanup.Message);
                    if (failure == null)
                        throw cleanup;
                }
            }
        }
    }
}
