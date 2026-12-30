using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using System.Xml.Linq;
using System.Collections.Generic;
using System.Globalization;

namespace MapLab
{
    // 엔진과 독립된 ZIP·XML 판독기로 공통 출력 규격을 검사한다. 임의의 Excel 문서용이 아니다.
    internal sealed class Readback
    {
        static readonly XNamespace N = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        readonly XmlReaderSettings safe = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreWhitespace = false, MaxCharactersInDocument = 268435456 };
        readonly ZipArchive zip;
        XElement[] fills, fonts, borders, formats;
        readonly Dictionary<int, string> numbers = new Dictionary<int, string> { { 0, "General" }, { 1, "0" }, { 2, "0.00" }, { 3, "#,##0" }, { 4, "#,##0.00" }, { 9, "0%" }, { 10, "0.00%" }, { 49, "@" } };
        string[] strings;
        readonly HashSet<long> checkedStyles = new HashSet<long>();
        Readback(ZipArchive z)
        {
            zip = z;
        }
        static void Need(bool ok, string reason)
        {
            if (!ok)
                throw new InvalidDataException(reason);
        }
        Stream Part(string name)
        {
            var e = zip.GetEntry(name);
            if (e == null || e.Length > 268435456)
                throw new InvalidDataException("파트 누락 또는 검사 크기 초과 " + name);
            return e.Open();
        }
        XElement Load(string name)
        {
            using (var s = Part(name))
            using (var x = XmlReader.Create(s, safe))
                return XElement.Load(x, LoadOptions.PreserveWhitespace);
        }
        static bool Yes(string text) => text == "1" || text == "true";
        static string Text(XElement cell) => string.Concat(cell.Descendants(N + "t").Select(a => a.Value));
        static string Rgb(XElement e)
        {
            string hex = (string)e?.Attribute("rgb");
            return hex != null && hex.Length == 8 ? hex.Substring(2).ToUpperInvariant() : hex;
        }
        static string RelPath(string s) => s.StartsWith("/") ? s.Substring(1) : "xl/" + s;
        internal static void Check(string file, MapBook expected, Action<string> log)
        {
            using (var zip = ZipFile.OpenRead(file))
                new Readback(zip).Run(expected, log);
        }
        void Run(MapBook expected, Action<string> log)
        {
            Need(zip.Entries.Select(e => e.FullName).Distinct().Count() == zip.Entries.Count, "중복 ZIP 항목");
            Load("[Content_Types].xml");
            var rels = Load("xl/_rels/workbook.xml.rels").Elements().ToDictionary(e => (string)e.Attribute("Id"), e => RelPath((string)e.Attribute("Target")));
            var workbook = Load("xl/workbook.xml");
            Need(!Yes((string)workbook.Element(N + "workbookPr")?.Attribute("date1904")), "날짜 기준 불일치");
            var tabs = workbook.Element(N + "sheets").Elements(N + "sheet").ToArray();
            Need(tabs.Length == expected.Sheets.Count, "시트 수");
            var styles = Load("xl/styles.xml");
            fills = styles.Element(N + "fills").Elements(N + "fill").ToArray();
            fonts = styles.Element(N + "fonts").Elements(N + "font").ToArray();
            borders = styles.Element(N + "borders").Elements(N + "border").ToArray();
            formats = styles.Element(N + "cellXfs").Elements(N + "xf").ToArray();
            if (styles.Element(N + "numFmts") != null)
                foreach (var e in styles.Element(N + "numFmts").Elements(N + "numFmt"))
                    numbers[(int)e.Attribute("numFmtId")] = (string)e.Attribute("formatCode");
            strings = zip.GetEntry("xl/sharedStrings.xml") == null ? new string[0] :
                Load("xl/sharedStrings.xml").Elements(N + "si").Select(Text).ToArray();
            for (int k = 0; k < tabs.Length; k++)
            {
                var s = expected.Sheets[k];
                Need((string)tabs[k].Attribute("name") == s.Name && ((string)tabs[k].Attribute("state") ?? "visible") == "visible", "시트 이름 또는 숨김 " + s.Name);
                using (var stream = Part(rels[(string)tabs[k].Attribute(Rel + "id")]))
                using (var reader = XmlReader.Create(stream, safe))
                    ReadSheet(reader, s, log);
            }
        }
        void ReadSheet(XmlReader x, Sheet s, Action<string> log)
        {
            var merges = new HashSet<string>(s.Merges.Select(a => a.Address));
            var widths = new HashSet<int>(s.Width.Keys);
            var heights = new HashSet<int>(s.Height.Keys);
            bool viewSeen = false, frozen = false;
            int count = 0, lastRow = 0;
            x.MoveToContent();
            Need(x.LocalName == "worksheet" && x.NamespaceURI == N.NamespaceName, "워크시트 누락");
            while (!x.EOF)
            {
                if (x.NodeType != XmlNodeType.Element || x.NamespaceURI != N.NamespaceName)
                {
                    x.Read();
                    continue;
                }
                switch (x.LocalName)
                {
                    case "sheetView":
                        viewSeen = true;
                        Need((x.GetAttribute("showGridLines") == null || Yes(x.GetAttribute("showGridLines"))) == s.Grid, "눈금선 " + s.Name);
                        break;
                    case "pane":
                        frozen = x.GetAttribute("state") == "frozen" || x.GetAttribute("state") == "frozenSplit";
                        Need(double.Parse(x.GetAttribute("xSplit") ?? "0", Sheet.Inv) == s.FreezeC && double.Parse(x.GetAttribute("ySplit") ?? "0", Sheet.Inv) == s.FreezeR, "틀 고정 " + s.Name);
                        break;
                    case "col":
                        int a = int.Parse(x.GetAttribute("min")), b = int.Parse(x.GetAttribute("max"));
                        Need(a > 0 && b <= 16384 && a <= b, "열 범위");
                        for (int col = a; col <= b; col++)
                            if (s.Width.TryGetValue(col, out double width))
                            {
                                Need(!Yes(x.GetAttribute("hidden")) && Math.Abs(double.Parse(x.GetAttribute("width"), Sheet.Inv) - width - 0.71) < 0.35, "열 너비 " + s.Name + " C" + col + " actual=" + x.GetAttribute("width"));
                                widths.Remove(col);
                            }
                        break;
                    case "mergeCell":
                        Need(merges.Remove(x.GetAttribute("ref")), "병합 오류 " + s.Name + " " + x.GetAttribute("ref"));
                        break;
                    case "row":
                        int r = int.Parse(x.GetAttribute("r"));
                        Need(r > lastRow && !Yes(x.GetAttribute("hidden")), "행 순서 또는 숨김 " + r);
                        lastRow = r;
                        if (s.Height.TryGetValue(r, out double height))
                        {
                            Need(Math.Abs(double.Parse(x.GetAttribute("ht") ?? "0", Sheet.Inv) - height) < 0.6, "행 높이 " + s.Name + " R" + r);
                            heights.Remove(r);
                        }
                        var row = (XElement)XNode.ReadFrom(x);
                        s.Rows.TryGetValue(r, out var expected);
                        var actual = row.Elements(N + "c").Where(c => c.Element(N + "v") != null || c.Element(N + "is") != null || c.Element(N + "f") != null).ToArray();
                        Need((expected?.Count ?? 0) == actual.Length, s.Name + " R" + r + " 값 누락 또는 추가");
                        int at = 0;
                        if (expected != null)
                            foreach (var p in expected)
                            {
                                string pos = Sheet.Ref(r, p.Key);
                                var c = actual[at++];
                                Need((string)c.Attribute("r") == pos, s.Name + "!" + pos + " 좌표");
                                var entry = p.Value;
                                string type = (string)c.Attribute("t") ?? "n";
                                string value = (string)c.Element(N + "v");
                                string formula = (string)c.Element(N + "f");
                                bool ok = false;
                                if (entry.Type == Kind.Formula)
                                    ok = formula == entry.Value && type != "e";
                                else if (formula == null)
                                {
                                    switch (entry.Type)
                                    {
                                        case Kind.Text:
                                            ok = (type == "s" ? strings[int.Parse(value)] : type == "inlineStr" ? Text(c) : null) == entry.Value;
                                            break;
                                        case Kind.Boolean:
                                            ok = type == "b" && value == entry.Value;
                                            break;
                                        case Kind.Number:
                                            ok = type == "n" && decimal.TryParse(value, NumberStyles.Float, Sheet.Inv, out decimal number) && number == decimal.Parse(entry.Value, Sheet.Inv);
                                            break;
                                    }
                                }
                                Need(ok, s.Name + "!" + pos + " 값 또는 자료형 " + entry.Type + " / " + type);
                                int style = (int?)c.Attribute("s") ?? 0;
                                if (checkedStyles.Add(((long)entry.Id << 32) + (uint)style))
                                    CheckStyle(entry.Style, style, s.Name + "!" + pos);
                                count++;
                            }
                        continue;
                }
                x.Read();
            }
            Need(count == s.Rows.Values.Sum(v => v.Count), s.Name + " 전체 셀 개수");
            Need(merges.Count == 0 && widths.Count == 0 && heights.Count == 0, s.Name + " 병합 또는 크기 누락");
            Need((viewSeen || s.Grid) && frozen == (s.FreezeR + s.FreezeC > 0), s.Name + " 화면 설정");
            log(s.Name + " / " + count + "셀 / 병합 " + s.Merges.Count + " / 값·서식 대조 통과");
        }
        static bool On(XElement e) => e != null && (e.Attribute("val") == null || Yes((string)e.Attribute("val")));
        // 실제 서식 번호는 작성기마다 달라서 글꼴, 채우기, 표시 형식, 테두리를 직접 비교한다.
        void CheckStyle(Style f, int id, string pos)
        {
            var xf = formats[id];
            var font = fonts[(int?)xf.Attribute("fontId") ?? 0];
            var fill = fills[(int?)xf.Attribute("fillId") ?? 0].Element(N + "patternFill");
            var border = borders[(int?)xf.Attribute("borderId") ?? 0];
            var align = xf.Element(N + "alignment");
            string code = numbers.TryGetValue((int?)xf.Attribute("numFmtId") ?? 0, out string fmt) ? fmt : "?";
            Need(code.Replace("\\", "") == f.Format, pos + " 표시 형식 " + code);
            Need((string)font.Element(N + "name")?.Attribute("val") == f.Font && (double?)font.Element(N + "sz")?.Attribute("val") == f.Size &&
                Rgb(font.Element(N + "color")) == f.Ink, pos + " 폰트");
            Need(On(font.Element(N + "b")) == f.Bold && On(font.Element(N + "i")) == f.Italic &&
                (font.Element(N + "u") != null && (string)font.Element(N + "u").Attribute("val") != "none") == f.Underline, pos + " 글자 속성");
            string pattern = (string)fill?.Attribute("patternType") ?? "none";
            Need(f.Fill == null ? pattern == "none" : pattern == "solid" && Rgb(fill.Element(N + "fgColor")) == f.Fill, pos + " 배경색");
            foreach (var side in new[] { "left", "right", "top", "bottom" })
            {
                var e = border.Element(N + side);
                Need(((string)e?.Attribute("style") ?? "none") == f.Border.ToString().ToLowerInvariant() &&
                    (f.Border == Line.None || Rgb(e.Element(N + "color")) == f.Edge), pos + " 테두리 " + side);
            }
            Need((string)align?.Attribute("horizontal") == f.H.ToString().ToLowerInvariant() &&
                ((string)align?.Attribute("vertical") ?? "bottom") == f.V.ToString().ToLowerInvariant(), pos + " 정렬");
            Need(Yes((string)align?.Attribute("wrapText")) == f.Wrap && ((int?)align?.Attribute("textRotation") ?? 0) == (f.Rotation < 0 ? 90 - f.Rotation : f.Rotation), pos + " 줄바꿈 또는 회전");
        }
    }
}
