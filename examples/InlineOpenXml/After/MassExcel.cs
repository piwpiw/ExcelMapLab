using System;
using System.Drawing;
using System.Reflection;
using System.Diagnostics;
using ExcelMapInline;

[assembly: AssemblyVersion("1.0.0.0")]

namespace LegacyReport
{
    // 기존 DLL의 이름, 버전과 공개 메서드를 유지한다. 새 기능은 ExcelMapWriter에서 제공한다.
    public sealed class MassExcel : ExcelMapWriter
    {
        public new void Begin(int expectedCells) => base.Begin(expectedCells);
        public new void CellText(int r, int c, string text) => base.CellText(r, c, text);
        public new void CellText(int r, int c, decimal value) => base.CellText(r, c, value);
        public new void CellBackColor(int r, int c, Color color) => base.CellBackColor(r, c, color);
        public new void SetFormat(int r, int c, string format) => base.SetFormat(r, c, format);
        public new void CellMerge(int r1, int c1, int r2, int c2) => base.CellMerge(r1, c1, r2, c2);
        public new void CellBorder(int r, int c) => base.CellBorder(r, c);
        public new void SaveAs(string path) => base.SaveAs(path);

        // 대화형 UI에서만 호출한다. 저장 실패나 취소 시 작성한 문서가 유지된다.
        public void ShowExcel()
        {
            ShowExcel(ChoosePath, path => Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }));
        }

        static string ChoosePath()
        {
            if (System.Threading.Thread.CurrentThread.GetApartmentState() != System.Threading.ApartmentState.STA)
                throw new InvalidOperationException("저장 창은 STA UI 스레드에서 호출하세요.");
            using (var dialog = new System.Windows.Forms.SaveFileDialog
            {
                Filter = "Excel 통합 문서 (*.xlsx)|*.xlsx",
                DefaultExt = "xlsx",
                FileName = "Map-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".xlsx",
                OverwritePrompt = false
            })
                return dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK ? dialog.FileName : null;
        }

        // 기존 프로그램의 경로 선택기와 화면 열기 함수를 그대로 연결할 수 있다.
        public void ShowExcel(Func<string> choosePath, Action<string> open)
        {
            if (open == null || choosePath == null)
                throw new ArgumentNullException();
            if (!IsSaved)
            {
                string target = choosePath();
                if (String.IsNullOrWhiteSpace(target))
                {
                    var error = new OperationCanceledException("저장을 취소했습니다.");
                    RecordError(error, "ChoosePath");
                    throw error;
                }
                SaveAs(target);
            }
            // 대화형 UI 스레드에서만 호출한다. 표시 실패와 저장 실패를 구분한다.
            try
            {
                open(SavedPath);
            }
            catch (Exception error)
            {
                RecordError(error, "Open");
                throw new InvalidOperationException("저장 완료, 열기 실패 " + SavedPath, error);
            }
        }
    }
}
