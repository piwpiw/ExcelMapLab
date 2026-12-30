// 독립된 Excel 세션의 범위 취득 실험이다. 기본 시험에서는 실행하지 않는다.
using System;
using System.Linq;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.IO;
class LiveRange
{
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);
    [STAThread]
    static int Main(string[] args)
    {
        var old = Process.GetProcessesByName("EXCEL").Select(p => p.Id).ToArray();
        dynamic app = null, wb = null, ws = null;
        bool own = false, restore = false;
        int observed = 0;
        try
        {
            app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
            int pid;
            GetWindowThreadProcessId((IntPtr)(int)app.Hwnd, out pid);
            if (pid <= 0 || old.Contains(pid))
                throw new Exception("No isolated Excel process");
            own = true;
            app.Visible = false;
            app.EnableEvents = false;
            app.AutomationSecurity = 3;
            Console.WriteLine("Live Excel " + app.Version + " pid=" + pid + " / read only");
            wb = app.Workbooks.Open(Path.GetFullPath(args[0]), UpdateLinks: 0, ReadOnly: true, AddToMru: false, IgnoreReadOnlyRecommended: true);
            ws = wb.Worksheets[1];
            if (!app.Interactive)
                throw new Exception("Unexpected initial state");
            foreach (var mode in new[] { true, false, true })
            {
                if (!mode)
                {
                    restore = true;
                    app.Interactive = false;
                }
                else if (restore)
                {
                    app.Interactive = true;
                    restore = false;
                }
                Console.WriteLine("Interactive=" + mode);
                for (int i = 0; i < 5; i++)
                {
                    string phase = "get_Range";
                    dynamic range = null;
                    try
                    {
                        range = ws.Range["P2"];
                        phase = "Value2";
                        object val = range.Value2;
                        if (val == null)
                            throw new Exception("Empty sample cell");
                        Console.WriteLine("  " + i + " OK");
                    }
                    catch (COMException e)
                    {
                        Console.WriteLine(phase + " 0x" + e.HResult.ToString("X8") + " " + e.Message);
                        if (e.HResult == unchecked((int)0x800AC472))
                            observed++;
                        break;
                    }
                    finally { if (range != null) Marshal.ReleaseComObject(range); }
                }
            }
            Console.WriteLine("Actual 0x800AC472 count=" + observed);
            return 0;
        }
        catch (Exception e) { Console.WriteLine("FAIL 0x" + e.HResult.ToString("X8") + " " + e.Message); return 1; }
        finally
        {
            if (restore)
                try
                {
                    app.Interactive = true;
                }
                catch (Exception e) { Console.WriteLine(e.Message); }
            if (wb != null)
                try
                {
                    wb.Close(false);
                }
                catch (Exception e) { Console.WriteLine(e.Message); }
            if (own)
                app.Quit();
        }
    }
}
