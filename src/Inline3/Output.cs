namespace ExcelMapInline
{
    using System;
    using System.IO;
    using System.Linq;
    using System.Xml;
    using System.Xml.Linq;
    using System.Collections.Generic;
    using System.Threading;
    using DocumentFormat.OpenXml.Packaging;
    using X = DocumentFormat.OpenXml.Spreadsheet;

    public partial class ExcelMapWriter
    {
        const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        // 셀 좌표와 값은 원본 버퍼에서 기록하고 다시 읽어 비교한다. 파일명 충돌 시 작업을 버리지 않는다.
        public string SaveAs(string path)
        {
            if (Interlocked.CompareExchange(ref busy, 1, 0) != 0)
                throw new InvalidOperationException("저장 진행 중");
            string temp = null;
            try
            {
                cancel = false;
                Progress = 0;
                ClearError();
                LastOperation = "Prepare";
                State = JobState.Saving;
                if (current == null)
                    throw new InvalidOperationException("먼저 Begin을 호출하세요.");
                if (String.IsNullOrWhiteSpace(path) || !Same(Path.GetExtension(path), ".xlsx"))
                    throw new ArgumentException("새 .xlsx 경로 필요");
                var full = Path.GetFullPath(path);
                string dir = Path.GetDirectoryName(full);
                Directory.CreateDirectory(dir);
                if (File.Exists(full) || Directory.Exists(full))
                    throw new IOException("기존 파일을 보존합니다. 새 이름을 선택하세요.");
                Dependencies.Check(log);
                Report(1);
                var styles = new Styles();
                int total = 0;
                foreach (var page in pages)
                {
                    int count = 0;
                    foreach (var kv in page.Cells)
                    {
                        var e = kv.Value;
                        if (e.HasValue)
                        {
                            count++;
                            if (page.RequireFill && e.Style.Fill == null)
                            {
                                LastErrorCell = page.Name + "!" + Ref(R(kv.Key), C(kv.Key));
                                throw new InvalidDataException("배경색 누락 " + LastErrorCell);
                            }
                        }
                        e.Id = styles.Register(e.Style);
                        if ((++total & 8191) == 0)
                            Report(2);
                    }
                    if (page.Expected.HasValue && page.Expected.Value != count)
                        throw new InvalidDataException(page.Name + " 값 개수 오류. 예상 " + page.Expected + " 실제 " + count);
                }
                temp = Path.Combine(dir, "." + Guid.NewGuid().ToString("N") + ".xlsx");
                LastOperation = "Write";
                Report(8);
                Generate(temp, styles, total);
                LastOperation = "Verify";
                State = JobState.Verifying;
                Report(65);
                Verify(temp, styles, total);
                LastOperation = "Commit";
                Report(99);
                File.Move(temp, full);
                temp = null;
                SavedPath = full;
                State = JobState.Saved;
                IsModified = false;
                LastOperation = "Saved";
                Report(100);
                return full;
            }
            catch (Exception e)
            {
                RecordError(e, LastOperation, LastErrorCell);
                State = e is OperationCanceledException ? JobState.Cancelled : JobState.Failed;
                throw;
            }
            finally
            {
                if (temp != null)
                    try
                    {
                        File.Delete(temp);
                    }
                    catch (Exception cleanup) { LastErrorMessage += " / 임시 파일 정리 실패 " + cleanup.Message; }
                Volatile.Write(ref busy, 0);
            }
        }
        void Generate(string path, Styles styles, int total)
        {
            using (var doc = SpreadsheetDocument.Create(path, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook))
            {
                var wb = doc.AddWorkbookPart();
                var tabs = new X.Sheets();
                var names = new X.DefinedNames();
                wb.Workbook = new X.Workbook();
                if (protect)
                    wb.Workbook.Append(new X.WorkbookProtection { LockStructure = true });
                wb.Workbook.Append(new X.BookViews(new X.WorkbookView { ActiveTab = (uint)pages.IndexOf(active) }), tabs);
                styles.Write(wb.AddNewPart<WorkbookStylesPart>());
                int n = 0;
                for (int i = 0; i < pages.Count; i++)
                {
                    var page = pages[i];
                    var part = wb.AddNewPart<WorksheetPart>();
                    var tab = new X.Sheet { Name = page.Name, Id = wb.GetIdOfPart(part), SheetId = (uint)i + 1 };
                    if (page.Visibility == "hidden")
                        tab.State = X.SheetStateValues.Hidden;
                    if (page.Visibility == "veryHidden")
                        tab.State = X.SheetStateValues.VeryHidden;
                    tabs.Append(tab);
                    if (page.Options.PrintArea != null)
                        names.Append(new X.DefinedName { Name = "_xlnm.Print_Area", LocalSheetId = (uint)i, Text = Prefix(page.Name) + page.Options.PrintArea });
                    if (page.Options.PrintTitles != null)
                        names.Append(new X.DefinedName { Name = "_xlnm.Print_Titles", LocalSheetId = (uint)i, Text = Prefix(page.Name) + page.Options.PrintTitles });
                    using (var output = part.GetStream(FileMode.Create, FileAccess.Write))
                    using (var w = XmlWriter.Create(output, new XmlWriterSettings { CheckCharacters = true }))
                    {
                        w.WriteStartElement("worksheet", Ns);
                        page.Options.BeforeColumns(w, page == active);
                        if (page.Widths.Count + page.HiddenCols.Count > 0)
                        {
                            w.WriteStartElement("cols", Ns);
                            foreach (var c in page.Widths.Keys.Union(page.HiddenCols).OrderBy(x => x))
                            {
                                w.WriteStartElement("col", Ns);
                                Attr(w, "min", c);
                                Attr(w, "max", c);
                                if (page.Widths.TryGetValue(c, out var width))
                                {
                                    Attr(w, "width", width);
                                    Attr(w, "customWidth", 1);
                                }
                                if (page.HiddenCols.Contains(c))
                                    Attr(w, "hidden", 1);
                                w.WriteEndElement();
                            }
                            w.WriteEndElement();
                        }
                        w.WriteStartElement("sheetData", Ns);
                        using (var it = page.Cells.GetEnumerator())
                        {
                            bool more = it.MoveNext();
                            var rows = new SortedSet<int>(page.Heights.Keys);
                            rows.UnionWith(page.HiddenRows);
                            while (more || rows.Count > 0)
                            {
                                int r = more ? R(it.Current.Key) : int.MaxValue;
                                if (rows.Count > 0 && rows.Min <= r)
                                {
                                    r = rows.Min;
                                    rows.Remove(r);
                                }
                                w.WriteStartElement("row", Ns);
                                Attr(w, "r", r);
                                if (page.Heights.TryGetValue(r, out var h))
                                {
                                    Attr(w, "ht", h);
                                    Attr(w, "customHeight", 1);
                                }
                                if (page.HiddenRows.Contains(r))
                                    Attr(w, "hidden", 1);
                                while (more && R(it.Current.Key) == r)
                                {
                                    WriteCell(w, Ref(r, C(it.Current.Key)), it.Current.Value);
                                    if ((++n & 4095) == 0)
                                        Report(8 + (int)(55L * n / Math.Max(1, total)));
                                    more = it.MoveNext();
                                }
                                w.WriteEndElement();
                            }
                        }
                        w.WriteEndElement();
                        page.Options.AfterData(w);
                        if (page.Merges.Count > 0)
                        {
                            w.WriteStartElement("mergeCells", Ns);
                            Attr(w, "count", page.Merges.Count);
                            foreach (var a in page.Merges)
                            {
                                w.WriteStartElement("mergeCell", Ns);
                                Attr(w, "ref", Area(a));
                                w.WriteEndElement();
                            }
                            w.WriteEndElement();
                        }
                        page.Options.AfterMerges(w);
                        page.Options.Print(w);
                        w.WriteEndElement();
                    }
                    page.Extra.Apply(part, page.Name);
                }
                if (names.HasChildren)
                    wb.Workbook.Append(names);
                wb.Workbook.Append(new X.CalculationProperties { FullCalculationOnLoad = true, ForceFullCalculation = true });
            }
        }
        static void Attr(XmlWriter w, string name, object value) => w.WriteAttributeString(name, Convert.ToString(value, Inv));
        static string Serialized(Entry e)
        {
            if (e.Formula != null)
                return e.Formula;
            if (e.Value is bool flag)
                return flag ? "1" : "0";
            if (e.Value is DateTime dt)
                return dt.ToOADate().ToString("R", Inv);
            return Convert.ToString(e.Value, Inv);
        }
        static void WriteText(XmlWriter w, string text)
        {
            w.WriteStartElement("t", Ns);
            w.WriteAttributeString("xml", "space", null, "preserve");
            w.WriteString(text);
            w.WriteEndElement();
        }
        static void WriteCell(XmlWriter w, string address, Entry e)
        {
            w.WriteStartElement("c", Ns);
            Attr(w, "r", address);
            Attr(w, "s", e.Id);
            if (e.Formula != null)
                w.WriteElementString("f", Ns, e.Formula);
            else if (e.Value is string text)
            {
                Attr(w, "t", "inlineStr");
                w.WriteStartElement("is", Ns);
                if (e.Runs == null)
                    WriteText(w, text);
                else
                    for (int i = 0; i < e.Runs.Length; i++)
                    {
                        if (e.Runs[i].Length == 0)
                            continue;
                        w.WriteStartElement("r", Ns);
                        if (i == 1)
                        {
                            w.WriteStartElement("rPr", Ns);
                            w.WriteElementString("b", Ns, "");
                            w.WriteStartElement("color", Ns);
                            Attr(w, "rgb", "FF" + e.RichColor);
                            w.WriteEndElement();
                            w.WriteEndElement();
                        }
                        WriteText(w, e.Runs[i]);
                        w.WriteEndElement();
                    }
                w.WriteEndElement();
            }
            else if (e.Value != null)
            {
                if (e.Value is bool)
                    Attr(w, "t", "b");
                w.WriteElementString("v", Ns, Serialized(e));
            }
            w.WriteEndElement();
        }

        // 검증용 판독기는 시트 전체를 메모리에 올리지 않는다.
        void Verify(string path, Styles styles, int total)
        {
            using (var doc = SpreadsheetDocument.Open(path, false))
            {
                var wb = doc.WorkbookPart;
                styles.Verify(wb.WorkbookStylesPart);
                var tabs = wb.Workbook.Sheets.Elements<X.Sheet>().ToArray();
                if ((wb.Workbook.WorkbookProtection?.LockStructure?.Value ?? false) != protect)
                    throw new InvalidDataException("통합 문서 구조 보호 불일치");
                if (tabs.Length != pages.Count || wb.Workbook.BookViews.GetFirstChild<X.WorkbookView>().ActiveTab.Value != pages.IndexOf(active))
                    throw new InvalidDataException("시트 수 또는 시작 탭 불일치");
                int n = 0;
                for (int i = 0; i < tabs.Length; i++)
                {
                    var page = pages[i];
                    foreach (var pair in new[] { new { Name = "_xlnm.Print_Area", Value = page.Options.PrintArea }, new { Name = "_xlnm.Print_Titles", Value = page.Options.PrintTitles } })
                    {
                        var entry = wb.Workbook.DefinedNames?.Elements<X.DefinedName>().SingleOrDefault(a => a.LocalSheetId.Value == i && a.Name.Value == pair.Name);
                        if (entry?.Text != (pair.Value == null ? null : Prefix(page.Name) + pair.Value))
                            throw new InvalidDataException("인쇄 범위 또는 반복 제목 불일치");
                    }
                    if (tabs[i].Name.Value != page.Name || (tabs[i].State?.InnerText ?? "visible") != page.Visibility)
                        throw new InvalidDataException("시트 이름 또는 표시 상태 불일치");
                    var part = (WorksheetPart)wb.GetPartById(tabs[i].Id.Value);
                    page.Options.Verify(part);
                    var heights = new HashSet<int>(page.Heights.Keys);
                    var widths = new HashSet<int>(page.Widths.Keys);
                    var hiddenRows = new HashSet<int>(page.HiddenRows);
                    var hiddenColumns = new HashSet<int>(page.HiddenCols);
                    page.Extra.Verify(part, page.Name);
                    var merges = new HashSet<string>(page.Merges.Select(Area));
                    using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
                    using (var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                    using (var it = page.Cells.GetEnumerator())
                    {
                        while (reader.Read())
                        {
                            if (reader.NodeType != XmlNodeType.Element)
                                continue;
                            if (reader.LocalName == "row" || reader.LocalName == "col")
                            {
                                bool row = reader.LocalName == "row";
                                int index = int.Parse(reader.GetAttribute(row ? "r" : "min"), Inv);
                                string size = reader.GetAttribute(row ? "ht" : "width");
                                if (size != null && (!(row ? heights : widths).Remove(index) ||
                                    Math.Abs(double.Parse(size, Inv) - (row ? page.Heights : page.Widths)[index]) > 0.00001))
                                    throw new InvalidDataException("행 또는 열 크기 불일치 " + index);
                                if (reader.GetAttribute("hidden") == "1" && !(row ? hiddenRows : hiddenColumns).Remove(index))
                                    throw new InvalidDataException("숨김 불일치 " + index);
                            }
                            if (reader.LocalName == "mergeCell" && !merges.Remove(reader.GetAttribute("ref")))
                                throw new InvalidDataException("병합 불일치");
                            if (reader.LocalName != "c")
                                continue;
                            if (!it.MoveNext())
                                throw new InvalidDataException("셀 초과");
                            string pos = Ref(R(it.Current.Key), C(it.Current.Key));
                            var e = it.Current.Value;
                            string typ = e.Value is string ? "inlineStr" : e.Value is bool ? "b" : "n";
                            bool ok = reader.GetAttribute("r") == pos && reader.GetAttribute("s") == e.Id.ToString(Inv)
                                && (reader.GetAttribute("t") ?? "n") == typ;
                            string data = "";
                            bool formula = false;
                            if (!reader.IsEmptyElement)
                            {
                                while (reader.Read() && !(reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "c"))
                                {
                                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "f")
                                        formula = true;
                                    if (reader.NodeType == XmlNodeType.Text || reader.NodeType == XmlNodeType.SignificantWhitespace ||
                                        reader.NodeType == XmlNodeType.Whitespace)
                                        data += reader.Value;
                                }
                            }
                            if (!ok || formula != (e.Formula != null) || data != Serialized(e))
                            {
                                LastErrorCell = page.Name + "!" + pos;
                                throw new InvalidDataException("값, 서식 또는 수식 불일치 " + LastErrorCell);
                            }
                            if ((++n & 4095) == 0)
                                Report(65 + (int)(32L * n / Math.Max(1, total)));
                        }
                        if (heights.Count + widths.Count + hiddenRows.Count + hiddenColumns.Count != 0)
                            throw new InvalidDataException("행 또는 열 크기/숨김 누락");
                        if (it.MoveNext() || merges.Count != 0)
                            throw new InvalidDataException("셀 또는 병합 누락");
                    }
                }
            }
        }
    }
}
