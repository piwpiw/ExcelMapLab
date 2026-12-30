using System;
using System.Diagnostics;
using System.Linq;
using System.Threading;

namespace MapLab
{
    // 이 확장은 1번 시험에서만 컴파일한다. 사용자 Excel 인스턴스에 연결하지 않는다.
    internal sealed partial class ComEngine : IDisposable
    {
        private dynamic app, books, wb, sheets, ws, window;
        private bool owner;
        internal static ComEngine OpenGrid()
        {
            if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
                throw new InvalidOperationException("Excel COM은 STA에서 실행하세요.");
            var job = new ComEngine(Console.WriteLine);
            try { job.OpenHidden(); return job; }
            catch { job.Dispose(); throw; }
        }

        private void OpenHidden()
        {
            int[] previous = Process.GetProcessesByName("EXCEL").Select(p => p.Id).ToArray();
            Console.WriteLine("ExcelOpen / Excel.Application");
            app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application", true));
            int pid;
            GetWindowThreadProcessId((IntPtr)(int)app.Hwnd, out pid);
            if (pid <= 0 || previous.Contains(pid)) throw new InvalidOperationException("기존 Excel 보호");
            owner = true;
            Console.WriteLine("ExcelOpen / Visible, DisplayAlerts");
            app.Visible = false;
            app.DisplayAlerts = false;
            app.EnableEvents = false;
            // DefaultFilePath는 사용자 설정으로 남을 수 있다. 저장할 때 절대 경로를 넘긴다.
            Console.WriteLine("ExcelOpen / Workbooks.Add");
            books = app.Workbooks;
            wb = books.Add(System.Reflection.Missing.Value);
            sheets = wb.Worksheets;
            ws = sheets[1];
            window = app.ActiveWindow;
            Console.WriteLine("ExcelOpen / Worksheets[1] OK");
        }

        internal void SaveGrid(MapBook book, string file)
        {
            // 새 통합 문서의 기본 시트 수가 PC마다 다를 수 있다.
            while (sheets.Count > 1)
            {
                dynamic extra = sheets[sheets.Count];
                try { extra.Delete(); } finally { Release(extra); }
            }
            Render((object)ws, (object)window, book.Sheets[0], book, Console.WriteLine);
            RangeDo((object)ws, "A1", a => a.Select());
            guard.EnsureActive();
            wb.SaveAs(file, 51, AddToMru: false);
            // 검증과 최종 이동 전에 Excel의 파일 잠금을 해제한다.
            wb.Close(false);
            Release(wb);
            wb = null;
        }

        public void Dispose()
        {
            if (owner)
            {
                try { if (wb != null) wb.Close(false); } catch (Exception e) { Console.Error.WriteLine(e.Message); }
                try { app.Quit(); } catch (Exception e) { Console.Error.WriteLine(e.Message); }
            }
            foreach (object o in new object[] { window, ws, sheets, wb, books, app })
                try { Release(o); } catch (Exception e) { Console.Error.WriteLine(e.Message); }
            owner = false;
            window = ws = sheets = wb = books = app = null;
        }
    }
}
