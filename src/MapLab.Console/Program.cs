using System;
using System.IO;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Runtime.InteropServices;

namespace MapLab
{
    internal static class Program
    {
        static StreamWriter writer;
        static readonly Stopwatch Time = Stopwatch.StartNew();
        static void Log(string message)
        {
            string line = Time.ElapsedMilliseconds + "ms | " + message;
            Console.WriteLine(line);
            if (writer != null)
                try
                {
                    writer.WriteLine(line);
                    writer.Flush();
                }
                catch (IOException e) { Console.WriteLine("로그 기록 실패 " + e.Message); writer = null; }
        }
        // VS2017 F5 실행에서는 인수를 직접 설정하지 않아도 된다.
        [STAThread]
        static int Main(string[] args)
        {
            bool menu = args.Length == 0 && !Console.IsInputRedirected;
            try
            {
                if (menu)
                {
                    Console.WriteLine("ExcelMapLab | 1 COM / 2 ClosedXML / 3 Open XML / 4 전체 / 5 예외 모의 시험");
                    Console.Write("방식 선택 > ");
                    string choice = Console.ReadLine();
                    if (choice == "5")
                        args = new[] { "test472" };
                    else
                    {
                        Console.Write("맵 개수 1~900 > ");
                        args = new[] { choice == "4" ? "all" : choice, Console.ReadLine() };
                    }
                }
                return Run(args);
            }
            finally
            {
                if (menu)
                {
                    Console.WriteLine("Enter 키로 종료합니다.");
                    Console.ReadLine();
                }
            }
        }
        static int Run(string[] args)
        {
            Console.OutputEncoding = new UTF8Encoding(false);
            try
            {
                var id = DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + "-" + Guid.NewGuid().ToString("N").Substring(0, 5);
                string home = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MapLab");
                try
                {
                    Directory.CreateDirectory(home);
                    string log = Path.Combine(home, id + ".log");
                    writer = new StreamWriter(log, false, Encoding.UTF8);
                    Log("진단 " + log);
                }
                catch (Exception ex) { Console.WriteLine("로그 파일 생성 실패 " + ex.Message); }
                if (args.Length == 1 && args[0] == "test472")
                {
                    FaultTests.Run(Log);
                    return 0;
                }
                if (args.Length < 2 || args.Length > 3)
                    throw new ArgumentException("MapLab.exe 1|2|3|all 맵개수 [결과폴더] 또는 verify 맵개수 파일");
                int n = int.Parse(args[1]);
                if (args[0] == "verify")
                {
                    if (args.Length != 3)
                        throw new ArgumentException("검사할 샘플 파일이 필요합니다.");
                    var fixture = Fixture.Make(n);
                    fixture.Prepare();
                    Readback.Check(args[2], fixture, Log);
                    Log("PASS readback");
                    return 0;
                }
                var modes = args[0] == "all" ? new[] { 2, 3, 1 } : new[] { int.Parse(args[0]) };
                if (modes.Any(x => x < 1 || x > 3))
                    throw new ArgumentException("방식은 1, 2, 3 또는 all");
                string dir = Path.GetFullPath(args.Length == 3 ? args[2] : Path.Combine(home, id));
                Log("저장 폴더 " + dir);
                var book = Fixture.Make(n);
                int failed = 0;
                foreach (int mode in modes)
                {
                    var engine = (Engine)mode;
                    string target = Path.Combine(dir, mode + "-" + engine + "-" + n + ".xlsx");
                    var watch = Stopwatch.StartNew();
                    try
                    {
                        Export.SaveChecked(book, engine, target, Log);
                        Log("PASS " + engine + " " + watch.ElapsedMilliseconds + " ms / " + target);
                    }
                    catch (Exception ex)
                    {
                        failed++;
                        Error(engine.ToString(), ex);
                    }
                    // 다른 엔진의 결과를 재사용하지 않고 방식별 성공 여부를 따로 기록한다.
                }
                Log("통과 " + (modes.Length - failed) + " / 실패 " + failed + " / 최대 작업 메모리 " + Process.GetCurrentProcess().PeakWorkingSet64 / 1048576 + " MiB");
                return failed == 0 ? 0 : 1;
            }
            catch (Exception ex) { Error("검사", ex); return 2; }
            finally { if (writer != null) writer.Dispose(); }
        }
        static void Error(string tag, Exception e)
        {
            for (var ex = e; ex != null; ex = ex.InnerException)
                Log("FAIL " + tag + " / " + ex.GetType().Name + " 0x" + ex.HResult.ToString("X8") + " " + ex.Message);
            if (e is COMException)
                Log(ComDiagnosis.Explain(e.HResult, e.Message));
            Log(e.StackTrace ?? "");
        }
    }
}
