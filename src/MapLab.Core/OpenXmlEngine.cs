using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using System.Xml;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace MapLab
{
    // 공통 버퍼를 좌표 순서로 읽어 XML에 행 단위로 기록한다. Excel 프로세스는 시작하지 않는다.
    internal static class OpenXmlEngine
    {
        internal static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static XElement E(string tag, params object[] items) => new XElement(Ns + tag, items);
        static XAttribute A(string tag, object value) => new XAttribute(tag, value);
        static string Lower(object v) => v.ToString().ToLowerInvariant();
        // 숫자 형식과 팔레트를 먼저 확정해야 셀이 올바른 서식 번호를 참조한다.
        static void Styles(WorkbookStylesPart part, MapBook book)
        {
            var formats = E("numFmts");
            var fonts = E("fonts", E("font", E("sz", A("val", 11)), E("name", A("val", "Calibri"))));
            var fills = E("fills", E("fill", E("patternFill", A("patternType", "none"))), E("fill", E("patternFill", A("patternType", "gray125"))));
            var borders = E("borders", E("border"));
            var xfs = E("cellXfs", E("xf", A("numFmtId", 0), A("fontId", 0), A("fillId", 0), A("borderId", 0), A("xfId", 0)));
            var custom = book.Styles.Select(s => s.Format).Distinct().Where(f => f != "General" && f != "@").ToList();
            for (int i = 0; i < custom.Count; i++)
                formats.Add(E("numFmt", A("numFmtId", 164 + i), A("formatCode", custom[i])));
            var colors = book.Styles.Select(s => s.Fill).Where(c => c != null).Distinct().ToList();
            foreach (string color in colors)
                fills.Add(E("fill", E("patternFill", A("patternType", "solid"), E("fgColor", A("rgb", "FF" + color)))));
            for (int i = 0; i < book.Styles.Count; i++)
            {
                var s = book.Styles[i];
                fonts.Add(E("font", s.Bold ? E("b") : null, s.Italic ? E("i") : null, s.Underline ? E("u") : null,
                    E("sz", A("val", s.Size)), E("color", A("rgb", "FF" + s.Ink)), E("name", A("val", s.Font))));
                var border = E("border");
                if (s.Border != Line.None)
                    foreach (string edge in new[] { "left", "right", "top", "bottom" })
                        border.Add(E(edge, A("style", Lower(s.Border)), E("color", A("rgb", "FF" + s.Edge))));
                borders.Add(border);
                int n = s.Format == "General" ? 0 : s.Format == "@" ? 49 : 164 + custom.IndexOf(s.Format);
                xfs.Add(E("xf", A("numFmtId", n), A("fontId", i + 1), A("fillId", s.Fill == null ? 0 : 2 + colors.IndexOf(s.Fill)),
                    A("borderId", i + 1), A("xfId", 0), A("applyFont", 1), A("applyFill", 1), A("applyBorder", 1), A("applyAlignment", 1), A("applyNumberFormat", 1),
                    E("alignment", A("horizontal", Lower(s.H)), A("vertical", Lower(s.V)), A("wrapText", s.Wrap ? 1 : 0), A("textRotation", s.Rotation < 0 ? 90 - s.Rotation : s.Rotation))));
            }
            var root = E("styleSheet", custom.Count > 0 ? formats : null, fonts, fills, borders,
                E("cellStyleXfs", E("xf", A("numFmtId", 0), A("fontId", 0), A("fillId", 0), A("borderId", 0))), xfs,
                E("cellStyles", E("cellStyle", A("name", "Normal"), A("xfId", 0), A("builtinId", 0))));
            using (var stream = part.GetStream(FileMode.Create, FileAccess.Write))
                root.Save(stream, SaveOptions.DisableFormatting);
        }
        internal static void Write(MapBook book, string path, Action<string> log)
        {
            using (var output = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
            {
                var wb = output.AddWorkbookPart();
                var sheets = new Sheets();
                wb.Workbook = new Workbook(sheets, new CalculationProperties { FullCalculationOnLoad = true });
                Styles(wb.AddNewPart<WorkbookStylesPart>(), book);
                uint index = 0;
                foreach (var s in book.Sheets)
                {
                    log("Open XML / " + s.Name);
                    var part = wb.AddNewPart<WorksheetPart>();
                    sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet { Name = s.Name, Id = wb.GetIdOfPart(part), SheetId = ++index });
                    using (var w = OpenXmlWriter.Create(part))
                    {
                        w.WriteStartElement(new Worksheet());
                        var view = new SheetView { WorkbookViewId = 0, ShowGridLines = s.Grid };
                        if (s.FreezeR + s.FreezeC > 0)
                            view.Append(new Pane
                            {
                                HorizontalSplit = s.FreezeC,
                                VerticalSplit = s.FreezeR,
                                TopLeftCell = Sheet.Ref(s.FreezeR + 1, s.FreezeC + 1),
                                State = PaneStateValues.Frozen,
                                ActivePane = s.FreezeC == 0 ? PaneValues.BottomLeft : s.FreezeR == 0 ? PaneValues.TopRight : PaneValues.BottomRight
                            });
                        w.WriteElement(new SheetViews(view));
                        if (s.Width.Count > 0)
                        {
                            var cols = new Columns();
                            foreach (var kv in s.Width)
                                cols.Append(new Column { Min = (uint)kv.Key, Max = (uint)kv.Key, Width = kv.Value + 0.71, CustomWidth = true });
                            w.WriteElement(cols);
                        }
                        w.WriteStartElement(new SheetData());
                        foreach (int r in s.Rows.Keys.Union(s.Height.Keys).OrderBy(y => y))
                        {
                            var row = new Row { RowIndex = (uint)r };
                            if (s.Height.TryGetValue(r, out double height))
                            {
                                row.Height = height;
                                row.CustomHeight = true;
                            }
                            w.WriteStartElement(row);
                            if (s.Rows.TryGetValue(r, out var values))
                                foreach (var kv in values)
                                {
                                    var a = kv.Value;
                                    var cell = new Cell { CellReference = Sheet.Ref(r, kv.Key), StyleIndex = (uint)a.Id + 1 };
                                    switch (a.Type)
                                    {
                                        case Kind.Text:
                                            cell.DataType = CellValues.InlineString;
                                            cell.InlineString = new InlineString(new Text(a.Value) { Space = SpaceProcessingModeValues.Preserve });
                                            break;
                                        case Kind.Boolean:
                                            cell.DataType = CellValues.Boolean;
                                            cell.CellValue = new CellValue(a.Value);
                                            break;
                                        case Kind.Formula:
                                            cell.CellFormula = new CellFormula(a.Value);
                                            break;
                                        default:
                                            cell.CellValue = new CellValue(a.Value);
                                            break;
                                    }
                                    w.WriteElement(cell);
                                }
                            w.WriteEndElement();
                        }
                        w.WriteEndElement();
                        if (s.Merges.Count > 0)
                            w.WriteElement(new MergeCells(s.Merges.Select(a => new MergeCell { Reference = a.Address })));
                        w.WriteEndElement();
                    }
                }
            }
        }
    }
}
