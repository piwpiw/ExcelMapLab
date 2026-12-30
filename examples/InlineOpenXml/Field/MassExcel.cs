using System;
using System.Drawing;
using System.Reflection;
using ExcelMapInline;
using Forms = System.Windows.Forms;

// 예제 EXE의 호출 규격이다. 운영 코드에는 기존 프로젝트의 버전과 네임스페이스를 유지한다.
[assembly: AssemblyVersion("1.0.0.0")]

namespace LegacyReport
{
    public sealed class MassExcel
    {
        // 작업 하나당 인스턴스 하나를 사용한다. 기존 클래스의 상속 관계는 그대로 둔다.
        private readonly ExcelMapWriter map = new ExcelMapWriter();

        // 제목을 포함한 값 셀의 개수와 배경색을 저장 시 확인한다.
        public void Begin(int expectedCells)
        {
            map.Begin(expectedCells);
        }

        public void CellText(int r, int c, string text)
        {
            map.CellText(r, c, text);
        }

        public void CellText(int r, int c, decimal value)
        {
            map.CellNumber(r, c, value);
        }

        public void CellBackColor(int r, int c, Color color)
        {
            map.CellBackColor(r, c, color);
        }

        public void SetFormat(int r, int c, string format)
        {
            map.SetFormat(r, c, format);
        }

        public void CellMerge(int r1, int c1, int r2, int c2)
        {
            map.CellMerge(r1, c1, r2, c2);
        }

        public void CellBorder(int r, int c)
        {
            map.CellBorder(r, c);
        }

        public void SaveAs(string path)
        {
            try
            {
                map.SaveAs(path);
            }
            catch (Exception error)
            {
                System.Diagnostics.Trace.WriteLine(
                    $"저장 실패 {map.LastErrorStage} {map.LastErrorCell} 0x{error.HResult:X8} {error.Message}");
                throw;
            }
        }

        // 화면 표시만 UI 스레드에서 한다. 백그라운드 작업은 SaveAs로 마친다.
        public void ShowExcel()
        {
            if (System.Threading.Thread.CurrentThread.GetApartmentState() != System.Threading.ApartmentState.STA)
                throw new InvalidOperationException("ShowExcel은 STA UI 스레드에서 호출하세요.");

            SaveAndOpen(ChoosePath, path => System.Diagnostics.Process.Start(
                new System.Diagnostics.ProcessStartInfo(path) { UseShellExecute = true }));
        }

        private static string ChoosePath()
        {
            using (var dialog = new Forms.SaveFileDialog
            {
                Title = "새 파일 이름을 선택하세요 (기존 파일 보존)",
                Filter = "Excel 통합 문서 (*.xlsx)|*.xlsx",
                DefaultExt = "xlsx",
                FileName = "Map-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".xlsx",
                OverwritePrompt = false
            })
                return dialog.ShowDialog() == Forms.DialogResult.OK ? dialog.FileName : null;
        }

        // 저장 실패, 경로 선택 취소, 저장 후 열기 실패를 구별한다.
        internal void SaveAndOpen(Func<string> choosePath, Action<string> open)
        {
            if (!map.IsSaved)
            {
                string path = choosePath();
                if (string.IsNullOrWhiteSpace(path))
                    throw new OperationCanceledException("저장을 취소했습니다.");
                SaveAs(path);
            }

            try
            {
                open(map.SavedPath);
            }
            catch (Exception error)
            {
                throw new InvalidOperationException("저장 완료, 열기 실패 " + map.SavedPath, error);
            }
        }
    }
}
