using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

static class GridTest
{
    [STAThread]
    static int Main(string[] args)
    {
        try
        {
            // 좌표가 0이 아닌 그리드에서 크기가 다른 맵 6개를 뽑는다.
            using (var dv = new DataGridView { AllowUserToAddRows = false, ColumnCount = 92, RowCount = 22 })
            {
                dv.DefaultCellStyle.BackColor = Color.FromArgb(255, 219, 234, 254);
                var rects = new Dictionary<int, Rectangle>();
                var spec = new HashSet<Point>();
                var groups = new SortedDictionary<int, List<int>>();
                int total = 0, left = 1;
                int[] radii = { 8, 7, 6, 6, 7, 8 };
                for (int i = 0; i < 6; i++)
                {
                    int r = radii[i], top = 2;
                    var rect = new Rectangle(left, top, 2*r+1, 2*r+1);
                    rects.Add(i, rect);
                    if (i % 3 == 0) groups.Add(i/3, new List<int>());
                    groups[i/3].Add(i);
                    for (int dy = -r; dy <= r; dy++)
                        for (int dx = -r; dx <= r; dx++)
                        {
                            if (Math.Abs(dx) + Math.Abs(dy) > r) continue;
                            int x = left + r + dx, y = top + r + dy;
                            int n = (17*i + 5*dx + 11*dy + 200) % 100;
                            var cell = dv.Rows[y].Cells[x];
                            cell.Value = (dx == 0 && dy == 0) ? (i + 1).ToString("00000") : n.ToString("00");
                            if (dx != 0 || dy != 0)
                                cell.Style.BackColor = n < 10 ? Color.FromArgb(254, 202, 202) :
                                    n < 30 ? Color.FromArgb(254, 240, 138) : Color.FromArgb(167, 243, 208);
                            if (n < 5) spec.Add(new Point(x, y));
                            total++;
                        }
                    left += rect.Width;
                }
                bool test = args.Length > 0 && args[0] != "--open";
                string output = test ? Path.GetFullPath(args[0]) : Path.Combine(Path.GetTempPath(), "ExcelMapLab", "temp");
                int calls = 0;
                Action<string> check = path =>
                {
                    if (Path.GetDirectoryName(path) != output || !File.Exists(path))
                        throw new Exception("표시 전에 저장되지 않았습니다.");
                    calls++;
                };
                Console.WriteLine($"INPUT 6 maps, {total} values, {spec.Count} borders");
                string saved = GridMapPanel.Export(dv, groups, i => rects[i], p => spec.Contains(p),
                    key => key == "temp" ? output : null, open: test ? check : null);
                if (test && calls != 1) throw new Exception("열기 횟수 오류");
                Console.WriteLine("OUTPUT " + saved);
                Console.WriteLine("PASS saved before display request");
                return 0;
            }
        }
        catch (Exception error)
        {
            string message = $"FAILED 0x{error.HResult:X8} {error.Message}";
            Console.Error.WriteLine(message);
            if (args.Length == 0 || args[0] == "--open")
                MessageBox.Show(message, "ExcelMapLab", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }
}
