using System;
using System.IO;
using System.Security.Cryptography;

namespace MapLab
{
    // 추가 파일 보관이 허용될 때만 사용한다. 보관 경로와 기한은 호출자가 정한다.
    public sealed class SavedCopy
    {
        public string LocalFile
        {
            get; private set;
        }
        public string SHA256Hex
        {
            get; private set;
        }
        internal SavedCopy(string path, string hash)
        {
            LocalFile = path;
            SHA256Hex = hash;
        }
    }

    public static class Delivery
    {
        static string Hash(Stream input)
        {
            using (var h = SHA256.Create())
                return BitConverter.ToString(h.ComputeHash(input)).Replace("-", "");
        }
        static void VerifyHash(string path, string expected)
        {
            using (var input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                if (Hash(input) != expected)
                    throw new InvalidDataException("파일 해시 불일치. 다른 파일 또는 손상된 파일입니다.");
        }
        static string Full(string path)
        {
            if (String.IsNullOrWhiteSpace(path) || !Path.IsPathRooted(path) ||
                (!path.StartsWith(@"\\", StringComparison.Ordinal) && (path.Length < 3 || path[1] != ':' || (path[2] != '\\' && path[2] != '/'))))
                throw new ArgumentException("절대 경로가 필요합니다.");
            return Path.GetFullPath(path);
        }
        static string WorkbookPath(string file)
        {
            string full = Full(file);
            if (!String.Equals(Path.GetExtension(full), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("xlsx 전용입니다.");
            return full;
        }

        // 전달에 성공해도 검증본은 보존한다. 자동 전송이나 자동 삭제는 하지 않는다.
        public static SavedCopy Prepare(MapBook data, Engine engine, string approvedFolder, Action<string> log)
        {
            string dir = Full(approvedFolder);
            if (!Directory.Exists(dir))
                throw new DirectoryNotFoundException("승인된 보관 폴더가 없습니다.");
            string path = Path.Combine(dir, "verified-" + Guid.NewGuid().ToString("N") + ".xlsx");
            Export.SaveChecked(data, engine, path, log);
            using (var input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                // 검증과 해시 계산 사이에 파일을 다른 프로세스가 덮어쓰지 못하도록 유지한다.
                Readback.Check(path, data, log);
                string hash = Hash(input);
                log("검증본 " + path + " / SHA256 " + hash);
                return new SavedCopy(path, hash);
            }
        }

        // 재시작 시 기존 작업 기록의 경로와 해시로 보관본을 검사한다.
        public static SavedCopy Resume(string path, string originalHash)
        {
            string file = WorkbookPath(path);
            if (originalHash == null || originalHash.Length != 64)
                throw new ArgumentException("원래 기록한 SHA256이 필요합니다.");
            string hash = originalHash.ToUpperInvariant();
            VerifyHash(file, hash);
            return new SavedCopy(file, hash);
        }

        // 신규 전달은 true, 동일 내용이 이미 있으면 false다.
        // 다른 내용이 있거나 복사에 실패하면 예외를 전달하므로 성공으로 표시하면 안 된다.
        public static bool CopyChecked(SavedCopy source, string destination)
        {
            if (source == null)
                throw new ArgumentNullException("source");
            string target = WorkbookPath(destination);
            string dir = Path.GetDirectoryName(target);
            if (!Directory.Exists(dir))
                throw new DirectoryNotFoundException("대상 폴더에 접근할 수 없습니다.");
            if (String.Equals(source.LocalFile, target, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("검증본과 다른 대상 경로가 필요합니다.");
            using (var original = new FileStream(source.LocalFile, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (Hash(original) != source.SHA256Hex)
                    throw new InvalidDataException("보관본이 변경되었습니다.");
                if (File.Exists(target))
                {
                    VerifyHash(target, source.SHA256Hex);
                    return false;
                }
                original.Position = 0;
                string temp = Path.Combine(dir, "." + Guid.NewGuid().ToString("N") + ".pending");
                bool created = false;
                try
                {
                    using (var output = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        created = true;
                        original.CopyTo(output);
                        output.Flush(true);
                    }
                    VerifyHash(temp, source.SHA256Hex);
                    File.Move(temp, target);
                    created = false;
                    VerifyHash(target, source.SHA256Hex);
                    return true;
                }
                finally
                {
                    if (created)
                        File.Delete(temp);
                }
            }
        }
    }
}
