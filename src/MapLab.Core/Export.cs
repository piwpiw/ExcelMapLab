using System;
using System.IO;
using System.Linq;
using System.Reflection;

namespace MapLab
{
    public enum Engine
    {
        ExcelCom = 1, ClosedXml = 2, OpenXml = 3
    }
    public static class Export
    {
        /// <summary>작업에 필요한 DLL의 버전과 실제 로드된 파일을 확인한다.</summary>
        public static void Preflight(Engine engine, Action<string> log)
        {
            if (log == null)
                throw new ArgumentNullException("log");
            if (!Enum.IsDefined(typeof(Engine), engine))
                throw new ArgumentException("방식 번호 오류");
            CheckedFile.RequireRuntime(log);
            if (engine == Engine.ExcelCom)
                return;
            Assembly closedXml = null;
            foreach (var pair in Kit.Sha256)
            {
                if (engine == Engine.OpenXml && !pair.Key.StartsWith("DocumentFormat."))
                    continue;
                var actual = CheckedFile.Load(pair.Key, pair.Value, log);
                if (pair.Key == "ClosedXML.dll")
                    closedXml = actual;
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
            CheckedFile.Write(book, path, log, engine.ToString(), stage =>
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
            });
        }
    }

}
