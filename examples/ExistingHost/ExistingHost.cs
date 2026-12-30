using System;
using System.IO;
using System.Drawing;
using MapLab;

namespace Example
{
    // 기존 셀 함수의 호출부를 유지하려면 어댑터의 인수와 자료형부터 현장 코드에 맞춘다.
    public sealed class MapAdapter
    {
        readonly MapBook book = new MapBook();
        readonly Sheet sheet;
        public MapAdapter(int expectedCount)
        {
            if (expectedCount <= 0)
                throw new ArgumentOutOfRangeException("expectedCount");
            sheet = book.AddSheet("Results");
            sheet.ExpectCells(expectedCount, true);
        }
        public void CellText(int row, int column, string text)
        {
            sheet.CellText(row, column, text);
        }
        public void CellText(int row, int column, decimal value)
        {
            sheet.CellNumber(row, column, value);
        }
        public void CellBackColor(int row, int column, Color color)
        {
            sheet.CellBackColor(row, column, color, Color.White);
        }
        public void CellBorder(int row, int column)
        {
            sheet.CellBorder(row, column, Line.Thin, "C2D8D7");
        }
        public void CellMerge(int r1, int c1, int r2, int c2)
        {
            sheet.CellMerge(r1, c1, r2, c2);
        }
        public void SetFormat(int row, int column, string format)
        {
            sheet.NumberFormat(row, column, format);
        }
        public void Save(string file, Engine engine, Action<string> log)
        {
            Export.SaveChecked(book, engine, file, log);
        }
        public SavedCopy Prepare(string dir, Engine engine, Action<string> log)
        {
            return Delivery.Prepare(book, engine, dir, log);
        }
    }
    class ExistingHost
    {
        internal static MapAdapter Draw()
        {
            var x = new MapAdapter(3); // 측정값 2개와 제목 1개. 예상 개수는 출력과 독립적으로 계산한다.
            x.CellText(1, 1, "000017");
            x.CellMerge(1, 1, 1, 2);
            x.CellBackColor(1, 1, Color.LightBlue);
            x.CellText(2, 1, -0.125m);
            x.CellText(2, 2, 0.375m);
            for (int c = 1; c <= 2; c++)
            {
                x.CellBackColor(2, c, c == 1 ? Color.MistyRose : Color.LightGreen);
                x.CellBorder(2, c);
                x.SetFormat(2, c, "0.000");
            }
            return x;
        }

        // 복구 시험은 새 프로세스에서 원래의 경로와 해시를 다시 전달한다.
        [STAThread]
        static int Main(string[] args)
        {
            try
            {
                if (args.Length == 4 && args[0] == "resume")
                {
                    var prior = Delivery.Resume(args[1], args[2]);
                    Console.WriteLine(Delivery.CopyChecked(prior, args[3]) ? "DELIVERED" : "ALREADY_VERIFIED");
                    return 0;
                }
                if (args.Length != 3)
                    throw new ArgumentException("ExistingHost.exe <1|2|3> <existing recovery directory> <target.xlsx>");
                var engine = (Engine)int.Parse(args[0]);
                var copy = Draw().Prepare(args[1], engine, Console.WriteLine);
                // 운영에서는 전달 전 보관 파일의 경로와 원본 해시를 작업 기록에 저장한다.
                Console.WriteLine("LOCAL_VERIFIED " + copy.LocalFile + " " + copy.SHA256Hex);
                try
                {
                    bool fresh = Delivery.CopyChecked(copy, args[2]);
                    Console.WriteLine(fresh ? "DELIVERED" : "ALREADY_VERIFIED");
                    return 0;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("TARGET_NOT_CONFIRMED 0x" + ex.HResult.ToString("X8") + " " + ex.Message);
                    return 2;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("FAILED 0x" + ex.HResult.ToString("X8") + " " + ex.Message);
                return 1;
            }
        }
    }
}
