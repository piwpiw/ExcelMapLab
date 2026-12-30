using System;
using System.IO;
using System.Diagnostics;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
using Microsoft.Win32;

namespace MapLab
{
    public static class Export
    {
        /// <summary>작업에 필요한 DLL의 버전과 실제 로드된 파일을 확인한다.</summary>
        public static void Preflight(Engine engine, Action<string> log)
        {
            if (log == null)
                throw new ArgumentNullException("log");
            if (!Enum.IsDefined(typeof(Engine), engine))
                throw new ArgumentException("방식 번호 오류");
            int release = Convert.ToInt32(Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full", "Release", 0));
            log("Framework " + release + " / " + IntPtr.Size * 8 + "bit");
            if (release < 528040)
                throw new NotSupportedException(".NET Framework 4.8 이상 필요");
            if (engine == Engine.ExcelCom)
                return;
            Assembly closedXml = null;
            foreach (var pair in Kit.Sha256)
            {
                if (engine == Engine.OpenXml && !pair.Key.StartsWith("DocumentFormat."))
                    continue;
                var file = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, pair.Key);
                if (!File.Exists(file))
                    throw new FileNotFoundException("DLL 누락 " + pair.Key);
                using (var h = SHA256.Create())
                using (var stream = File.OpenRead(file))
                    if (BitConverter.ToString(h.ComputeHash(stream)).Replace("-", "") != pair.Value)
                        throw new FileLoadException("DLL 해시 불일치 " + pair.Key);
                var actual = Assembly.Load(AssemblyName.GetAssemblyName(file));
                if (!String.Equals(actual.Location, file, StringComparison.OrdinalIgnoreCase))
                {
                    using (var h = SHA256.Create())
                    using (var stream = File.OpenRead(actual.Location))
                        if (BitConverter.ToString(h.ComputeHash(stream)).Replace("-", "") != pair.Value)
                            throw new FileLoadException("다른 DLL 로드 " + actual.Location);
                    log("동일 파일 로드 " + actual.Location);
                }
                if (pair.Key == "ClosedXML.dll")
                    closedXml = actual;
                log("DLL OK " + pair.Key + " " + actual.GetName().Version);
            }
            if (closedXml != null)
                CheckBinding(closedXml, log);
        }

        // DLL이 모두 있어도 EXE의 버전 연결 설정이 없으면 ClosedXML이 다른 버전을 요청할 수 있다.
        static void CheckBinding(Assembly closedXml, Action<string> log)
        {
            foreach (var reference in closedXml.GetReferencedAssemblies())
            {
                if (!reference.Name.StartsWith("DocumentFormat.OpenXml", StringComparison.Ordinal))
                    continue;
                try
                {
                    var resolved = Assembly.Load(reference);
                    var expected = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, reference.Name + ".dll");
                    if (resolved.FullName != AssemblyName.GetAssemblyName(expected).FullName)
                        throw new FileLoadException("다른 버전 로드 " + resolved.FullName);
                    log("BINDING OK " + reference.Name + " " + reference.Version + " -> " + resolved.GetName().Version);
                }
                catch (Exception ex) when (ex is FileLoadException || ex is FileNotFoundException)
                {
                    log("BINDING_FAIL 요청 " + reference.FullName + " / 0x" + ex.HResult.ToString("X8")
                        + " / EXE.config bindingRedirect 확인 " + AppDomain.CurrentDomain.SetupInformation.ConfigurationFile);
                    throw;
                }
            }
        }

        /// <summary>임시 파일을 재검증한 후 최종 경로에 저장한다. 기존 파일은 변경하지 않는다.</summary>
        public static void SaveChecked(MapBook book, Engine engine, string path, Action<string> log)
        {
            if (log == null)
                throw new ArgumentNullException("log");
            if (!Enum.IsDefined(typeof(Engine), engine))
                throw new ArgumentException("방식 번호 오류");
            if (engine == Engine.ExcelCom && System.Threading.Thread.CurrentThread.GetApartmentState() != System.Threading.ApartmentState.STA)
                throw new InvalidOperationException("COM 실행에는 STA 스레드가 필요합니다.");
            if (book == null)
                throw new ArgumentNullException("book");
            Preflight(engine, log);
            path = Path.GetFullPath(path);
            if (!String.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("xlsx 전용");
            log("입력 검사 / " + engine);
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
                switch (engine)
                {
                    case Engine.ExcelCom:
                        ComEngine.Write(book, stage, log);
                        break;
                    case Engine.ClosedXml:
                        ClosedEngine.Write(book, stage, log);
                        break;
                    case Engine.OpenXml:
                        OpenXmlEngine.Write(book, stage, log);
                        break;
                }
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
