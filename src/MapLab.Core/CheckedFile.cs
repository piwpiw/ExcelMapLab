using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using Microsoft.Win32;

namespace MapLab
{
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
