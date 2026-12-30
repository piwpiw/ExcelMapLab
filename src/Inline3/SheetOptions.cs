namespace ExcelMapInline
{
    using System;
    using System.Collections.Generic;
    using System.Globalization;
    using System.IO;
    using System.Linq;
    using System.Text.RegularExpressions;
    using System.Xml;
    using System.Xml.Linq;
    using DocumentFormat.OpenXml.Packaging;

    // 셀 본문과 독립된 시트별 보기·인쇄 설정. 큰 맵을 저장해도 전체 시트 DOM을 만들지 않는다.
    internal sealed class SheetOptions
    {
        const int MaxRows = 1048576, MaxCols = 16384;
        static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        int frozenRows, frozenCols, zoom = 100, firstRow = 1, firstCol = 1, activeRow, activeCol;
        bool grid = true, headers = true, selected;
        string tab, filter;
        List<XElement> scales = new List<XElement>();
        List<XElement> validations = new List<XElement>();
        XElement page, margins, captions, printOptions;
        SortedSet<int> rowBreaks = new SortedSet<int>(), colBreaks = new SortedSet<int>();
        // 좌표가 지정된 뒤에 행·열 구조를 바꾸면 인쇄 영역과 서식이 다른 곳을 가리킬 수 있다.
        internal bool HasCoordinates => filter != null || PrintArea != null || PrintTitles != null ||
            scales.Count != 0 || validations.Count != 0 || rowBreaks.Count != 0 || colBreaks.Count != 0 ||
            activeRow != 0 || frozenRows != 0 || frozenCols != 0 || firstRow != 1 || firstCol != 1;
        internal bool IsProtected
        {
            get; private set;
        }
        internal string PrintArea
        {
            get; private set;
        }
        internal string PrintTitles
        {
            get; private set;
        }

        internal SheetOptions Clone()
        {
            var result = (SheetOptions)MemberwiseClone();
            result.scales = scales.Select(x => new XElement(x)).ToList();
            result.validations = validations.Select(x => new XElement(x)).ToList();
            result.rowBreaks = new SortedSet<int>(rowBreaks);
            result.colBreaks = new SortedSet<int>(colBreaks);
            // 단일 설정은 변경할 때마다 새 XElement를 할당한다.
            return result;
        }

        static int Check(int value, int min, int max, string parameter)
        {
            if (value < min || value > max)
                throw new ArgumentOutOfRangeException(parameter);
            return value;
        }

        static string Rgb(string value)
        {
            if (value == null || !Regex.IsMatch(value, @"\A[A-Fa-f0-9]{6}\z"))
                throw new ArgumentException("색상은 RRGGBB로 입력하세요.");
            return "FF" + value.ToUpperInvariant();
        }

        static string Address(int r, int c, bool absolute = false)
        {
            string col = "";
            for (; c > 0; c = (c - 1) / 26)
                col = (char)('A' + (c - 1) % 26) + col;
            string prefix = absolute ? "$" : "";
            return prefix + col + prefix + r.ToString(Inv);
        }

        // 해당 시트 안의 단일 셀 또는 직사각형만 허용한다. 외부 통합 문서 참조와 수식은 받지 않는다.
        static string Range(string range, bool absolute = false)
        {
            string[] cells = (range ?? "").Trim().ToUpperInvariant().Split(':');
            if (cells.Length > 2)
                throw new ArgumentException("범위는 A1 또는 A1:B2 형식입니다.");
            int row = 1, col = 1;
            for (int i = 0; i < cells.Length; i++)
            {
                var m = Regex.Match(cells[i], @"\A\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})\z");
                if (!m.Success)
                    throw new ArgumentException("셀 주소 오류 " + range);
                int c = m.Groups[1].Value.Aggregate(0, (a, ch) => a * 26 + ch - 'A' + 1);
                row = Check(int.Parse(m.Groups[2].Value, Inv), row, MaxRows, "row");
                col = Check(c, col, MaxCols, "column");
                cells[i] = Address(row, col, absolute);
            }
            return string.Join(":", cells);
        }

        static XElement E(string name, params object[] content) => new XElement(Ns + name, content);
        static XAttribute A(string name, object value) => new XAttribute(name, value);

        internal void GridLines(bool visible) => grid = visible;
        internal void ShowHeaders(bool visible) => headers = visible;
        internal void Zoom(int percent) => zoom = Check(percent, 10, 400, nameof(percent));
        internal void TabColor(string rgb) => tab = Rgb(rgb);

        // Excel의 시트 편집 제한이다. 파일 암호화 기능은 제공하지 않는다.
        internal void SheetProtect(bool enabled) => IsProtected = enabled;

        internal void Freeze(int rows, int columns)
        {
            Check(rows, 0, MaxRows - 1, nameof(rows));
            Check(columns, 0, MaxCols - 1, nameof(columns));
            frozenRows = rows;
            frozenCols = columns;
        }

        internal void FirstVisible(int row, int column)
        {
            Check(row, 1, MaxRows, nameof(row));
            Check(column, 1, MaxCols, nameof(column));
            firstRow = row;
            firstCol = column;
        }

        internal void ActiveCell(int row, int column)
        {
            Check(row, 1, MaxRows, nameof(row));
            Check(column, 1, MaxCols, nameof(column));
            activeRow = row;
            activeCol = column;
        }

        internal void AutoFilter(string range) => filter = Range(range);
        internal void SetPrintArea(string range) => PrintArea = Range(range, true);

        internal void RepeatRows(int first, int last)
        {
            Check(first, 1, MaxRows, nameof(first));
            Check(last, first, MaxRows, nameof(last));
            PrintTitles = "$" + first.ToString(Inv) + ":$" + last.ToString(Inv);
        }

        // 값 범위의 최솟값과 최댓값에 대응하는 두 색을 지정한다.
        internal void ColorScale(string range, string lowRgb, string highRgb)
        {
            scales.Add(E("conditionalFormatting", A("sqref", Range(range)),
                E("cfRule", A("type", "colorScale"), A("priority", scales.Count + 1),
                    E("colorScale", E("cfvo", A("type", "min")), E("cfvo", A("type", "max")),
                        E("color", A("rgb", Rgb(lowRgb))), E("color", A("rgb", Rgb(highRgb)))))));
        }

        internal void ValidateList(string range, params string[] choices)
        {
            if (choices == null || choices.Length == 0 || choices.Any(s => string.IsNullOrWhiteSpace(s) ||
                    s.IndexOfAny(new[] { ',', '"', '\r', '\n' }) >= 0))
                throw new ArgumentException("선택 목록에 빈 값, 쉼표, 큰따옴표 또는 줄바꿈을 포함할 수 없습니다.");
            string source = XmlConvert.VerifyXmlChars(string.Join(",", choices));
            if (source.Length > 255)
                throw new ArgumentException("선택 목록은 쉼표 포함 255자 이내입니다.");
            validations.Add(E("dataValidation", A("type", "list"), A("showErrorMessage", 1),
                A("sqref", Range(range)), E("formula1", "\"" + source + "\"")));
        }

        // true는 A4, false는 Letter. 양쪽 페이지 수가 0일 때는 수동 쪽 나누기를 사용한다.
        internal void PageSetup(bool landscape, bool a4, int fitWidth, int fitHeight)
        {
            Check(fitWidth, 0, 32767, nameof(fitWidth));
            Check(fitHeight, 0, 32767, nameof(fitHeight));
            page = E("pageSetup", A("orientation", landscape ? "landscape" : "portrait"), A("paperSize", a4 ? 9 : 1));
            if (fitWidth != 0 || fitHeight != 0)
                page.Add(A("fitToWidth", fitWidth), A("fitToHeight", fitHeight));
        }

        internal void PageMargins(double left, double right, double top, double bottom, double header, double footer)
        {
            if (new[] { left, right, top, bottom, header, footer }.Any(v => !(v >= 0 && v <= 49)))
                throw new ArgumentException("여백은 0~49인치로 입력하세요.");
            margins = E("pageMargins", A("left", left), A("right", right), A("top", top), A("bottom", bottom),
                A("header", header), A("footer", footer));
        }

        internal void HeaderFooter(string header, string footer)
        {
            if (header == null || footer == null || header.Length > 255 || footer.Length > 255)
                throw new ArgumentException("머리글과 바닥글은 각각 255자 이내입니다.");
            captions = E("headerFooter", E("oddHeader", XmlConvert.VerifyXmlChars(header)),
                E("oddFooter", XmlConvert.VerifyXmlChars(footer)));
        }

        internal void PrintGridLines(bool visible) =>
            printOptions = E("printOptions", A("gridLinesSet", 1), A("gridLines", visible ? 1 : 0));

        static void AddBreak(SortedSet<int> breaks, int index)
        {
            if (!breaks.Contains(index) && breaks.Count >= 1026)
                throw new InvalidOperationException("쪽 나누기 한도를 초과했습니다.");
            breaks.Add(index);
        }

        internal void PageBreak(int afterRow) => AddBreak(rowBreaks, Check(afterRow, 1, MaxRows - 1, nameof(afterRow)));
        internal void ColumnPageBreak(int afterColumn) => AddBreak(colBreaks, Check(afterColumn, 1, MaxCols - 1, nameof(afterColumn)));

        static XElement Breaks(string name, SortedSet<int> items, int max)
        {
            return E(name, A("count", items.Count), A("manualBreakCount", items.Count),
                items.Select(i => E("brk", A("id", i), A("min", 0), A("max", max), A("man", 1))));
        }

        IEnumerable<XElement> ViewElements()
        {
            bool fit = page?.Attribute("fitToWidth") != null;
            if (tab != null || fit)
                yield return E("sheetPr", tab == null ? null : E("tabColor", A("rgb", tab)),
                    fit ? E("pageSetUpPr", A("fitToPage", 1)) : null);
            var view = E("sheetView", A("workbookViewId", 0), A("showGridLines", grid ? 1 : 0),
                A("showRowColHeaders", headers ? 1 : 0), A("zoomScale", zoom), A("tabSelected", selected ? 1 : 0));
            int r = Math.Max(firstRow, frozenRows + 1), c = Math.Max(firstCol, frozenCols + 1);
            string cell = activeRow == 0 ? Address(r, c) : Address(activeRow, activeCol);
            string pane = "topLeft";
            if (frozenRows != 0 || frozenCols != 0)
            {
                bool right = frozenCols != 0 && (activeCol == 0 || activeCol > frozenCols);
                bool bottom = frozenRows != 0 && (activeRow == 0 || activeRow > frozenRows);
                pane = bottom ? (right ? "bottomRight" : "bottomLeft") : (right ? "topRight" : "topLeft");
                view.Add(E("pane", A("xSplit", frozenCols), A("ySplit", frozenRows),
                    A("topLeftCell", Address(r, c)), A("activePane", pane), A("state", "frozen")));
            }
            else if (r != 1 || c != 1)
                view.Add(A("topLeftCell", Address(r, c)));
            view.Add(E("selection", A("pane", pane), A("activeCell", cell), A("sqref", cell)));
            yield return E("sheetViews", view);
        }

        IEnumerable<XElement> DataElements()
        {
            if (IsProtected)
                yield return E("sheetProtection", A("sheet", 1), A("objects", 1), A("scenarios", 1), A("autoFilter", 0));
            if (filter != null)
                yield return E("autoFilter", A("ref", filter));
        }

        IEnumerable<XElement> FormatElements()
        {
            foreach (var item in scales)
                yield return item;
            if (validations.Count != 0)
                yield return E("dataValidations", A("count", validations.Count), validations.Select(x => new XElement(x)));
        }

        IEnumerable<XElement> PrintElements()
        {
            if (printOptions != null)
                yield return printOptions;
            if (margins != null)
                yield return margins;
            if (page != null)
                yield return page;
            if (captions != null)
                yield return captions;
            if (rowBreaks.Count != 0)
                yield return Breaks("rowBreaks", rowBreaks, MaxCols - 1);
            if (colBreaks.Count != 0)
                yield return Breaks("colBreaks", colBreaks, MaxRows - 1);
        }

        // 시트 XML 스키마 순서를 지키도록 각 구간의 작성 위치를 구분한다.
        internal void BeforeColumns(XmlWriter writer, bool active)
        {
            selected = active;
            foreach (var item in ViewElements())
                item.WriteTo(writer);
        }

        internal void AfterData(XmlWriter writer)
        {
            foreach (var item in DataElements())
                item.WriteTo(writer);
        }

        internal void AfterMerges(XmlWriter writer)
        {
            foreach (var item in FormatElements())
                item.WriteTo(writer);
        }

        internal void Print(XmlWriter writer)
        {
            foreach (var item in PrintElements())
                item.WriteTo(writer);
        }

        // SDK가 재저장하는 경우 접두사와 속성 순서는 달라질 수 있다.
        static XElement Normalize(XElement item)
        {
            return new XElement(item.Name,
                item.Attributes().Where(x => !x.IsNamespaceDeclaration).OrderBy(x => x.Name.ToString(), StringComparer.Ordinal),
                item.HasElements ? (object)item.Elements().Select(Normalize) : (item.Value == "" ? null : item.Value));
        }

        internal void Verify(WorksheetPart part)
        {
            var expected = new Queue<XElement>(ViewElements().Concat(DataElements()).Concat(FormatElements()).Concat(PrintElements()));
            var names = new HashSet<XName>(new[] { "sheetPr", "sheetViews", "sheetProtection", "autoFilter", "conditionalFormatting",
                "dataValidations", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks" }.Select(n => Ns + n));
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
            using (var reader = XmlReader.Create(stream, settings))
            {
                reader.MoveToContent();
                reader.ReadStartElement("worksheet", Ns.NamespaceName);
                while (reader.MoveToContent() == XmlNodeType.Element)
                {
                    if (!names.Contains(XName.Get(reader.LocalName, reader.NamespaceURI)))
                    {
                        reader.Skip();
                        continue;
                    }
                    var actual = (XElement)XNode.ReadFrom(reader);
                    if (expected.Count == 0 || !XNode.DeepEquals(Normalize(expected.Dequeue()), Normalize(actual)))
                        throw new InvalidDataException("시트 설정 검증 실패 " + actual.Name.LocalName);
                }
            }
            if (expected.Count != 0)
                throw new InvalidDataException("시트 설정 누락 " + expected.Peek().Name.LocalName);
        }
    }

    // 각 호출은 현재 작업 시트에만 적용된다. 모니터의 Excel 창을 제어하지 않는다.
    public partial class ExcelMapWriter
    {
        /// <summary>화면에서 눈금선을 표시하거나 숨긴다. 인쇄용 눈금선은 PrintGridLines로 제어한다.</summary>
        public void GridLines(bool visible)
        {
            Change();
            current.Options.GridLines(visible);
        }
        /// <summary>화면의 행 번호와 열 문자를 표시하거나 숨긴다.</summary>
        public void ShowHeaders(bool visible)
        {
            Change();
            current.Options.ShowHeaders(visible);
        }
        /// <summary>파일을 처음 열 때의 배율을 10~400%로 지정한다.</summary>
        public void Zoom(int percent)
        {
            Change();
            current.Options.Zoom(percent);
        }
        /// <summary>현재 시트 탭 색상을 RRGGBB 6자리로 지정한다.</summary>
        public void TabColor(string rgb)
        {
            Change();
            current.Options.TabColor(rgb);
        }
        /// <summary>암호 없이 시트 편집을 제한하거나 해제한다. 문서 암호화와는 별개다.</summary>
        public void SheetProtect(bool enabled)
        {
            Change();
            current.Options.SheetProtect(enabled);
        }
        /// <summary>맨 위 행 수와 왼쪽 열 수를 지정한다. (0, 0)이면 틀 고정을 해제한다.</summary>
        public void Freeze(int rows, int columns)
        {
            Change();
            current.Options.Freeze(rows, columns);
        }
        /// <summary>1부터 시작하는 첫 표시 행과 열을 지정한다. 고정 영역과 겹치면 고정 영역 다음으로 조정한다.</summary>
        public void FirstVisible(int row, int column)
        {
            Change();
            current.Options.FirstVisible(row, column);
        }
        /// <summary>파일을 열 때 선택할 셀의 행과 열을 1부터 지정한다.</summary>
        public void ActiveCell(int row, int column)
        {
            Change();
            current.Options.ActiveCell(row, column);
        }
        /// <summary>첫 행을 헤더로 사용하는 필터 범위를 지정한다. 예) A1:D300</summary>
        public void AutoFilter(string range)
        {
            Change();
            current.Options.AutoFilter(range);
        }
        /// <summary>인쇄할 단일 연속 영역을 A1:D300 형식으로 지정한다.</summary>
        public void SetPrintArea(string range)
        {
            Change();
            current.Options.SetPrintArea(range);
        }
        /// <summary>매 페이지에 반복할 행 번호의 시작과 끝을 지정한다. 예) 1, 2</summary>
        public void RepeatRows(int first, int last)
        {
            Change();
            current.Options.RepeatRows(first, last);
        }
        /// <summary>숫자 영역에 최솟값과 최댓값에 해당하는 두 색의 조건부 서식을 적용한다.</summary>
        public void ColorScale(string range, string lowRgb, string highRgb)
        {
            Change();
            current.Options.ColorScale(range, lowRgb, highRgb);
        }
        /// <summary>셀에 목록 선택 규칙을 적용한다. 쉼표로 연결한 전체 목록은 255자 이내여야 한다.</summary>
        public void ValidateList(string range, params string[] choices)
        {
            Change();
            current.Options.ValidateList(range, choices);
        }
        /// <summary>가로 여부, A4 여부(아니면 Letter), 너비와 높이별 페이지 수를 지정한다. 수동 쪽 나누기는 0, 0을 사용한다.</summary>
        public void PageSetup(bool landscape, bool a4, int fitWidth, int fitHeight)
        {
            Change();
            current.Options.PageSetup(landscape, a4, fitWidth, fitHeight);
        }
        /// <summary>왼쪽, 오른쪽, 위, 아래, 머리글과 바닥글 여백을 인치로 지정한다.</summary>
        public void PageMargins(double left, double right, double top, double bottom, double header, double footer)
        {
            Change();
            current.Options.PageMargins(left, right, top, bottom, header, footer);
        }
        /// <summary>인쇄할 머리글과 바닥글을 Excel 서식으로 지정한다. 예) 오른쪽 페이지 번호는 &amp;R&amp;P</summary>
        public void HeaderFooter(string header, string footer)
        {
            Change();
            current.Options.HeaderFooter(header, footer);
        }
        /// <summary>인쇄 시 눈금선 표시를 켜거나 끈다.</summary>
        public void PrintGridLines(bool visible)
        {
            Change();
            current.Options.PrintGridLines(visible);
        }
        /// <summary>지정한 행 다음에 수동 쪽 나누기를 추가한다.</summary>
        public void PageBreak(int afterRow)
        {
            Change();
            current.Options.PageBreak(afterRow);
        }
        /// <summary>지정한 열 다음에 수동 쪽 나누기를 추가한다.</summary>
        public void ColumnPageBreak(int afterColumn)
        {
            Change();
            current.Options.ColumnPageBreak(afterColumn);
        }
    }
}
