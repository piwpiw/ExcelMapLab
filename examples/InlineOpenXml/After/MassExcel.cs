using System;
using System.Drawing;
using System.Reflection;
using System.Diagnostics;
using ExcelMapInline;

[assembly: AssemblyVersion("1.0.0.0")]

namespace LegacyReport
{
    public sealed class MassExcel
    {
        // ① 기존 app, work, sheet 대신 작업별 버퍼를 둔다. 기존 메서드 이름과 자료형을 유지한다.
        ExcelMapWriter writer;
        string savedPath;

        public void Begin(int expectedCells)
        {
            writer = null;
            savedPath = null;
            if (expectedCells < 1)
                throw new ArgumentOutOfRangeException(nameof(expectedCells));
            var next = new ExcelMapWriter(message => Trace.WriteLine(message));
            // 이 예제는 제목을 포함해 모든 셀이 색상 필수다. 실제 원본의 건수와 규칙을 적용한다.
            next.Sheet.ExpectCells(expectedCells, true);
            writer = next;
        }

        Sheet Current => writer?.Sheet ?? throw new InvalidOperationException("먼저 Begin을 호출하세요.");

        // ② 기존 맵 그리기 루프는 그대로 두고 COM 호출부만 교체한다.
        public void CellText(int r, int c, string text)
        {
            Current.CellText(r, c, text);
        }
        public void CellText(int r, int c, decimal value)
        {
            Current.CellNumber(r, c, value);
        }
        public void CellBackColor(int r, int c, Color color)
        {
            Current.CellBackColor(r, c, color, Color.White);
        }
        public void SetFormat(int r, int c, string format)
        {
            Current.NumberFormat(r, c, format);
        }
        public void CellMerge(int r1, int c1, int r2, int c2)
        {
            Current.CellMerge(r1, c1, r2, c2);
        }
        public void CellBorder(int r, int c)
        {
            Current.CellBorder(r, c, Line.Thin, "FFFFFF");
        }

        // ③ 저장이 끝나기 전에는 파일을 열지 않는다. 저장 실패 시 예외를 호출자에게 전달한다.
        public void SaveAs(string path)
        {
            if (writer == null)
                throw new InvalidOperationException("저장할 작업이 없습니다. Begin부터 시작하세요.");
            var pending = writer;
            writer = null;
            savedPath = pending.SaveAs(path);
        }

        // 기존 ShowExcel() 호출만 있는 경우를 위한 예제다. 저장 위치는 업무 정책에 맞춰 변경한다.
        public void ShowExcel()
        {
            if (savedPath == null)
            {
                using (var dialog = new System.Windows.Forms.SaveFileDialog
                {
                    Filter = "Excel 통합 문서 (*.xlsx)|*.xlsx",
                    DefaultExt = "xlsx",
                    FileName = "Map-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".xlsx",
                    OverwritePrompt = false
                })
                {
                    if (dialog.ShowDialog() != System.Windows.Forms.DialogResult.OK)
                        throw new OperationCanceledException("저장을 취소했습니다.");
                    SaveAs(dialog.FileName);
                }
            }
            // 대화형 UI 스레드에서만 호출한다. 표시 실패와 저장 실패를 구분한다.
            try
            {
                Process.Start(new ProcessStartInfo(savedPath) { UseShellExecute = true });
            }
            catch (Exception error)
            {
                throw new InvalidOperationException("저장 완료, 열기 실패 " + savedPath, error);
            }
        }
    }
}
