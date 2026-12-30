namespace ExcelMapInline
{
    using System;
    using System.Collections.Generic;
    using System.Linq;
    using System.Drawing;
    using System.Globalization;

    public partial class ExcelMapWriter
    {
        public void RowHeight(int r, double value)
        {
            Bounds(r, 1);
            if (!(value > 0 && value <= 409))
                throw new ArgumentOutOfRangeException(nameof(value));
            Change();
            current.Heights[r] = value;
        }
        public void ColumnWidth(int c, double value)
        {
            Bounds(1, c);
            if (!(value > 0 && value <= 255))
                throw new ArgumentOutOfRangeException(nameof(value));
            Change();
            current.Widths[c] = value;
        }
        public void SetRowHeight(int r, double value) => RowHeight(r, value);
        public void SetColumnWidth(int c, double value) => ColumnWidth(c, value);
        public void RowHide(int r, bool hide = true)
        {
            Bounds(r, 1);
            Change();
            if (hide)
                current.HiddenRows.Add(r);
            else
                current.HiddenRows.Remove(r);
        }
        public void ColumnHide(int c, bool hide = true)
        {
            Bounds(1, c);
            Change();
            if (hide)
                current.HiddenCols.Add(c);
            else
                current.HiddenCols.Remove(c);
        }
        // 기준 해상도 96dpi, 기본 숫자 폭 7px로 근사한다. 같은 열 및 행 전체에 적용된다.
        public void SetRangeSize(int r, int c, int endR, int endC, int widthPixels, int heightPixels)
        {
            Bounds(r, c);
            Bounds(endR, endC);
            if (r > endR || c > endC || widthPixels < 1 || widthPixels > 1785 || heightPixels < 1 || heightPixels > 545)
                throw new ArgumentException("크기 또는 범위 오류");
            for (int i = r; i <= endR; i++)
                RowHeight(i, heightPixels * 0.75);
            for (int j = c; j <= endC; j++)
                ColumnWidth(j, widthPixels / 7.0);
        }
        public void SetMapCellSize(int widthPixels, int heightPixels)
        {
            if (LastRow() == 0)
                throw new InvalidOperationException("맵 입력 후 호출하세요.");
            SetRangeSize(1, 1, LastRow(), LastColumn(), widthPixels, heightPixels);
        }
        static string Display(Entry e) => Convert.ToString(e.Value, Inv);
        static int Units(string s) => s.Sum(ch => ch < 128 ? 1 : 2);
        public void FitTextColumn(int c, int minimum = 1, int maximum = 255)
        {
            Bounds(1, c);
            if (minimum < 1 || maximum > 255 || minimum > maximum)
                throw new ArgumentException("열 너비 범위");
            double width = minimum;
            foreach (var kv in current.Cells)
                if (C(kv.Key) == c && !current.Merges.Any(a => Contains(a, R(kv.Key), c)))
                    foreach (var line in Display(kv.Value).Split('\n'))
                        width = Math.Max(width, 2 + Units(line) * kv.Value.Style.Size / 10.0);
            ColumnWidth(c, Math.Min(width, maximum));
        }
        public void AutoRowHeight(int r)
        {
            Bounds(r, 1);
            double h = 15;
            foreach (var kv in current.Cells.Where(k => R(k.Key) == r))
            {
                var e = kv.Value;
                double width = current.Widths.TryGetValue(C(kv.Key), out var t) ? t : 8.43;
                double lines = Display(e).Split('\n').Sum(s => e.Style.Wrap ? Math.Max(1, Math.Ceiling(Units(s) * e.Style.Size / 10.0 / width)) : 1);
                h = Math.Max(h, e.Style.Size * 1.5 * lines);
            }
            RowHeight(r, Math.Min(h, 409));
        }

        // 절대 위치를 갖는 개체가 있으면 행/열 변경을 거부해 잘못된 참조를 방지한다.
        void CheckMove()
        {
            if (current.Merges.Count > 0 || current.Attached || current.Options.HasCoordinates ||
                pages.Any(p => p.Cells.Values.Any(e => e.Formula != null)))
                throw new InvalidOperationException("병합, 좌표 설정, 수식, 그림을 추가하기 전에 위치 변경을 완료하세요.");
        }
        void Shift(bool rows, bool insert, int start, int count)
        {
            Change();
            CheckMove();
            int limit = rows ? MaxRow : MaxCol;
            if (start < 1 || count < 1 || count > limit - start + 1)
                throw new ArgumentOutOfRangeException(nameof(count));
            Func<int, int> move = x => x < start ? x : insert ? checked(x + count) : x < start + count ? 0 : x - count;
            int Index(int val)
            {
                int to = move(val);
                if (to > limit)
                    throw new InvalidOperationException("시트 최대 크기 초과");
                return to;
            }
            var result = new SortedDictionary<long, Entry>();
            foreach (var kv in current.Cells)
            {
                int r = R(kv.Key), c = C(kv.Key);
                if (rows)
                    r = Index(r);
                else
                    c = Index(c);
                if (r != 0 && c != 0)
                    result.Add(Key(r, c), kv.Value);
            }
            var sizes = (rows ? current.Heights : current.Widths).Where(p => Index(p.Key) > 0).ToDictionary(p => Index(p.Key), p => p.Value);
            var hidden = new HashSet<int>((rows ? current.HiddenRows : current.HiddenCols).Select(Index).Where(x => x > 0));
            current.Cells = result;
            if (rows)
            {
                current.Heights = sizes;
                current.HiddenRows = hidden;
            }
            else
            {
                current.Widths = sizes;
                current.HiddenCols = hidden;
            }
        }
        public void InsertRows(int first, int count = 1) => Shift(true, true, first, count);
        public void DeleteRows(int first, int count = 1) => Shift(true, false, first, count);
        public void InsertColumns(int first, int count = 1) => Shift(false, true, first, count);
        public void DeleteColumns(int first, int count = 1) => Shift(false, false, first, count);
        public void CopyRange(int r, int c, int endR, int endC, int toRow, int toCol)
        {
            Box(r, c, endR, endC);
            Bounds(toRow, toCol);
            Bounds(checked(toRow + (endR - r)), checked(toCol + (endC - c)));
            if (current.Merges.Any(m => Overlaps(m, r, c, endR, endC) || Overlaps(m, toRow, toCol, toRow + endR - r, toCol + endC - c)))
                throw new InvalidOperationException("병합 영역 복사 불가");
            var items = new List<KeyValuePair<long, Entry>>();
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                {
                    var e = FindCell(i, j);
                    if (e?.Formula != null)
                        throw new InvalidOperationException("수식은 복사 후 별도 지정하세요.");
                    items.Add(new KeyValuePair<long, Entry>(Key(i - r + toRow, j - c + toCol), e?.Copy()));
                }
            Change();
            foreach (var p in items)
                if (p.Value == null)
                    current.Cells.Remove(p.Key);
                else
                    current.Cells[p.Key] = p.Value;
        }
        // 표 전체 행만 정렬한다. 맵의 일부 열이 따로 움직이지 않도록 전체 행을 함께 이동한다.
        public void SortRows(int first, int last, int keyColumn, bool ascending = true)
        {
            Bounds(first, keyColumn);
            Bounds(last, keyColumn);
            if (last < first)
                throw new ArgumentException("정렬 범위");
            Change();
            CheckMove();
            if (current.Heights.Keys.Concat(current.HiddenRows).Any(k => k >= first && k <= last))
                throw new InvalidOperationException("행 숨김과 높이는 정렬 후 설정하세요.");
            var keys = Enumerable.Range(first, last - first + 1).Select(r => new { r, key = FindCell(r, keyColumn)?.Value }).ToList();
            if (keys.Any(k => k.key == null) || keys.Select(k => k.key.GetType()).Distinct().Count() > 1)
                throw new ArgumentException("정렬 키가 없거나 자료형이 다릅니다.");
            var sorted = ascending ? keys.OrderBy(k => k.key) : keys.OrderByDescending(k => k.key);
            var dst = sorted.Select((k, i) => new { k.r, n = i + first }).ToDictionary(k => k.r, k => k.n);
            var items = new SortedDictionary<long, Entry>();
            foreach (var p in current.Cells)
                items.Add(dst.TryGetValue(R(p.Key), out int n) ? Key(n, C(p.Key)) : p.Key, p.Value);
            current.Cells = items;
        }

        // 좌표 집합과 원본 개수를 별도로 검증한다. 값 0은 측정값이고 빈 셀은 제외한다.
        public void CheckMap(int top, int left, int radius, int expectedCount)
        {
            if (radius < 0 || radius > 499)
                throw new ArgumentOutOfRangeException(nameof(radius));
            Box(top, left, top + 2 * radius, left + 2 * radius);
            int count = 0;
            for (int y = 0; y <= radius * 2; y++)
                for (int x = 0; x <= radius * 2; x++)
                {
                    bool inside = Math.Abs(x - radius) + Math.Abs(y - radius) <= radius;
                    var e = FindCell(top + y, left + x);
                    if (inside != (e?.HasValue == true))
                    {
                        var addr = Ref(top + y, left + x);
                        var error = new InvalidOperationException("맵 좌표 불일치 " + addr);
                        RecordError(error, "CheckMap", current.Name + "!" + addr);
                        throw error;
                    }
                    if (inside)
                        count++;
                }
            if (count != expectedCount)
                throw new InvalidOperationException("원본 맵 건수 불일치");
        }
        public void DiamondBorder(int top, int left, int radius, Line line, string rgb)
        {
            if (radius < 0 || radius > 499)
                throw new ArgumentOutOfRangeException(nameof(radius));
            CheckMap(top, left, radius, 1 + 2 * radius * (radius + 1));
            MapOutline(top, left, top + 2 * radius, left + 2 * radius, line, rgb);
        }
        public void MapOutline(int r, int c, int endR, int endC, Line line, string rgb, bool includeHoles = true)
        {
            Box(r, c, endR, endC);
            Change();
            bool Used(int i, int j) => i >= r && i <= endR && j >= c && j <= endC && FindCell(i, j)?.HasValue == true;
            int[] dy = { -1, 0, 1, 0 }, dx = { 0, 1, 0, -1 };
            string[] sides = { "top", "right", "bottom", "left" };
            var outside = new HashSet<long>();
            if (!includeHoles)
            {
                var queue = new Queue<long>();
                void Add(int y, int x)
                {
                    if (y < r || x < c || y > endR || x > endC || Used(y, x))
                        return;
                    if (outside.Add(Key(y, x)))
                        queue.Enqueue(Key(y, x));
                }
                for (int i = r; i <= endR; i++)
                {
                    Add(i, c);
                    Add(i, endC);
                }
                for (int j = c; j <= endC; j++)
                {
                    Add(r, j);
                    Add(endR, j);
                }
                while (queue.Count > 0)
                {
                    long k = queue.Dequeue();
                    for (int d = 0; d < 4; d++)
                        Add(R(k) + dy[d], C(k) + dx[d]);
                }
            }
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                    if (Used(i, j))
                        for (int d = 0; d < 4; d++)
                        {
                            int y = i + dy[d], x = j + dx[d];
                            if (!Used(y, x) && (includeHoles || y < r || y > endR || x < c || x > endC || outside.Contains(Key(y, x))))
                                CellEdge(i, j, sides[d], line, rgb);
                        }
        }
        public int[] GradeMap(int r, int c, int endR, int endC, decimal[] thresholds, string[] colors)
        {
            Box(r, c, endR, endC);
            if (thresholds == null || colors == null || colors.Length != thresholds.Length + 1 ||
                !thresholds.SequenceEqual(thresholds.OrderBy(x => x).Distinct()))
                throw new ArgumentException("등급 경계 또는 색상 오류");
            var palette = colors.Select(Styles.Color).ToArray();
            var counts = new int[palette.Length];
            for (int i = r; i <= endR; i++)
                for (int j = c; j <= endC; j++)
                    if (FindCell(i, j)?.Value is decimal value)
                    {
                        int grade = Array.FindIndex(thresholds, v => value < v);
                        if (grade < 0)
                            grade = thresholds.Length;
                        CellBackColor(i, j, palette[grade]);
                        counts[grade]++;
                    }
            return counts;
        }
        // 임의 모양 맵의 원본 측정값과 지정 영역의 좌표를 한 번 더 대조한다. 키는 A1 형식이다.
        public void VerifyMeasurements(int r, int c, int endR, int endC, IDictionary<string, decimal> source)
        {
            Box(r, c, endR, endC);
            if (source == null)
                throw new ArgumentNullException(nameof(source));
            int matches = 0;
            for (int y = r; y <= endR; y++)
                for (int x = c; x <= endC; x++)
                {
                    string pos = Ref(y, x);
                    bool exists = source.TryGetValue(pos, out var expected);
                    var e = FindCell(y, x);
                    if (exists ? !(e?.Value is decimal number && number == expected) : e?.HasValue == true)
                    {
                        var ex = new InvalidOperationException("원본 값 또는 좌표 불일치 " + pos);
                        RecordError(ex, "VerifyMeasurements", current.Name + "!" + pos);
                        throw ex;
                    }
                    if (exists)
                        matches++;
                }
            if (matches != source.Count)
                throw new InvalidOperationException("대상 범위 밖에 원본 좌표가 있습니다.");
        }
        public void Legend(int row, int col, string[] labels, string[] colors, int[] counts)
        {
            if (labels.Length != colors.Length || labels.Length != counts.Length)
                throw new ArgumentException("범례 크기");
            for (int i = 0; i < labels.Length; i++)
            {
                CellText(row + i, col, labels[i]);
                CellBackColor(row + i, col, colors[i]);
                CellNumber(row + i, col + 1, counts[i]);
                CellBackColor(row + i, col + 1, colors[i]);
            }
        }
    }
}
