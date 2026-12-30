namespace ExcelMapInline
{
    using System;
    using System.Collections.Generic;
    using System.Globalization;
    using System.IO;
    using System.IO.Compression;
    using System.Linq;
    using System.Text.RegularExpressions;
    using System.Xml;
    using System.Xml.Linq;
    using DocumentFormat.OpenXml.Packaging;

    // 시트에 속한 부가 요소. 외부 파일은 등록할 때 읽고 저장 시에는 다시 열지 않는다.
    internal sealed class Extras
    {
        static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        static readonly XNamespace D = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";

        sealed class Graphic
        {
            internal string Title, Categories, Values;
            internal int Row, Col, Width, Height;
            internal byte[] Bytes;
            internal bool Png;
            internal Graphic Clone()
            {
                var item = (Graphic)MemberwiseClone();
                if (Bytes != null)
                    item.Bytes = (byte[])Bytes.Clone();
                return item;
            }
        }

        readonly List<Graphic> graphics = new List<Graphic>();
        readonly Dictionary<string, string> links = new Dictionary<string, string>();
        readonly Dictionary<string, string> notes = new Dictionary<string, string>();

        internal Extras Clone()
        {
            var copy = new Extras();
            foreach (var g in graphics)
                copy.graphics.Add(g.Clone());
            foreach (var l in links)
                copy.links.Add(l.Key, l.Value);
            foreach (var n in notes)
                copy.notes.Add(n.Key, n.Value);
            return copy;
        }

        static string Address(int row, int col)
        {
            if (row < 1 || row > 1048576 || col < 1 || col > 16384)
                throw new ArgumentOutOfRangeException("셀 범위");
            string name = "";
            while (col > 0)
            {
                col--;
                name = (char)('A' + (col % 26)) + name;
                col /= 26;
            }
            return name + row.ToString(CultureInfo.InvariantCulture);
        }

        static string Parse(string address, out int row, out int col)
        {
            var match = Regex.Match((address ?? "").ToUpperInvariant(), @"\A\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})\z");
            if (!match.Success)
                throw new ArgumentException("A1 주소 오류 " + address);
            row = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
            col = 0;
            foreach (var ch in match.Groups[1].Value)
                col = 26 * col + ch - 'A' + 1;
            return Address(row, col);
        }

        static string Series(string range, out int count)
        {
            var parts = (range ?? "").Split(':');
            if (parts.Length != 2)
                throw new ArgumentException("차트 A1:A3 범위 필요");
            string from = Parse(parts[0], out int r1, out int c1);
            string to = Parse(parts[1], out int r2, out int c2);
            if (r1 > r2 || c1 > c2 || (r1 != r2 && c1 != c2))
                throw new ArgumentException("차트 범위는 한 행 또는 한 열");
            count = r2 - r1 + c2 - c1 + 1;
            return Regex.Replace(from + ":" + to, "([A-Z]+)([0-9]+)", "$$$1$$$2");
        }

        internal void Link(int row, int col, string url)
        {
            if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) ||
                (uri.Scheme != Uri.UriSchemeHttps && uri.Scheme != Uri.UriSchemeHttp) ||
                uri.UserInfo.Length != 0 || uri.Host.Length == 0)
                throw new ArgumentException("HTTP(S) 주소만 허용합니다.");
            links[Address(row, col)] = uri.AbsoluteUri;
        }

        internal void Note(int row, int col, string text)
        {
            if (String.IsNullOrEmpty(text) || text.Length > 32767)
                throw new ArgumentException("메모 길이 오류");
            notes[Address(row, col)] = XmlConvert.VerifyXmlChars(text);
        }

        internal void Image(string pngOrJpegFile, int row, int col, int widthPixels, int heightPixels)
        {
            Address(row, col);
            if (widthPixels < 1 || heightPixels < 1 || widthPixels > 16384 || heightPixels > 16384)
                throw new ArgumentOutOfRangeException("이미지 크기");
            var info = new FileInfo(pngOrJpegFile);
            if (info.Length > 16 * 1024 * 1024)
                throw new ArgumentException("이미지 최대 16 MiB");
            byte[] bytes = File.ReadAllBytes(info.FullName);
            bool png;
            using (var ms = new MemoryStream(bytes))
            using (var image = System.Drawing.Image.FromStream(ms, false, true))
            {
                png = image.RawFormat.Guid == System.Drawing.Imaging.ImageFormat.Png.Guid;
                if (!png && image.RawFormat.Guid != System.Drawing.Imaging.ImageFormat.Jpeg.Guid)
                    throw new ArgumentException("PNG 또는 JPEG 이미지 필요");
            }
            graphics.Add(new Graphic { Row = row, Col = col, Width = widthPixels, Height = heightPixels, Png = png, Bytes = bytes });
        }

        internal void Chart(string title, string categories, string values, int row, int col)
        {
            Address(row, col);
            string cat = Series(categories, out int nc), val = Series(values, out int nv);
            if (nc != nv)
                throw new ArgumentException("차트 범위의 길이가 다릅니다.");
            graphics.Add(new Graphic
            {
                Row = row,
                Col = col,
                Width = 520,
                Height = 300,
                Title = XmlConvert.VerifyXmlChars(title ?? ""),
                Categories = cat,
                Values = val
            });
        }

        static void WritePart(OpenXmlPart part, XElement root)
        {
            using (var stream = part.GetStream(FileMode.Create, FileAccess.Write))
                root.Save(stream, SaveOptions.DisableFormatting);
        }

        static XElement Val(string name, object value) => new XElement(C + name, new XAttribute("val", value));

        // 현재 시트의 데이터 범위를 참조하므로 시트 복사와 이름 변경 후에도 해당 시트에 연결된다.
        static XElement ChartXml(Graphic g, string sheetName)
        {
            string prefix = "'" + sheetName.Replace("'", "''") + "'!";
            var title = new XElement(C + "title", new XElement(C + "tx", new XElement(C + "rich",
                new XElement(A + "bodyPr"), new XElement(A + "lstStyle"),
                new XElement(A + "p", new XElement(A + "r", new XElement(A + "t", g.Title))))));
            var series = new XElement(C + "ser", Val("idx", 0), Val("order", 0),
                new XElement(C + "cat", new XElement(C + "strRef", new XElement(C + "f", prefix + g.Categories))),
                new XElement(C + "val", new XElement(C + "numRef", new XElement(C + "f", prefix + g.Values))));
            var plot = new XElement(C + "plotArea",
                new XElement(C + "barChart", Val("barDir", "col"), Val("grouping", "clustered"), series, Val("axId", 1), Val("axId", 2)),
                new XElement(C + "catAx", Val("axId", 1), new XElement(C + "scaling", Val("orientation", "minMax")),
                    Val("axPos", "b"), Val("crossAx", 2)),
                new XElement(C + "valAx", Val("axId", 2), new XElement(C + "scaling", Val("orientation", "minMax")),
                    Val("axPos", "l"), Val("crossAx", 1)));
            return new XElement(C + "chartSpace", new XAttribute(XNamespace.Xmlns + "c", C), new XAttribute(XNamespace.Xmlns + "a", A),
                new XElement(C + "chart", title, plot, Val("plotVisOnly", 1)));
        }

        XElement Drawing(WorksheetPart sheet, string name)
        {
            var part = sheet.AddNewPart<DrawingsPart>();
            var root = new XElement(D + "wsDr", new XAttribute(XNamespace.Xmlns + "xdr", D), new XAttribute(XNamespace.Xmlns + "a", A),
                new XAttribute(XNamespace.Xmlns + "r", R));
            int id = 0;
            foreach (var g in graphics)
            {
                var label = new XElement(D + "cNvPr", new XAttribute("id", ++id), new XAttribute("name", "Item " + id));
                XElement shape;
                if (g.Bytes != null)
                {
                    var image = part.AddImagePart(g.Png ? ImagePartType.Png : ImagePartType.Jpeg);
                    using (var bytes = new MemoryStream(g.Bytes))
                        image.FeedData(bytes);
                    shape = new XElement(D + "pic", new XElement(D + "nvPicPr", label, new XElement(D + "cNvPicPr")),
                        new XElement(D + "blipFill", new XElement(A + "blip", new XAttribute(R + "embed", part.GetIdOfPart(image))),
                            new XElement(A + "stretch", new XElement(A + "fillRect"))),
                        new XElement(D + "spPr", new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))));
                }
                else
                {
                    var chart = part.AddNewPart<ChartPart>();
                    WritePart(chart, ChartXml(g, name));
                    shape = new XElement(D + "graphicFrame", new XElement(D + "nvGraphicFramePr", label, new XElement(D + "cNvGraphicFramePr")),
                        new XElement(D + "xfrm", new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                            new XElement(A + "ext", new XAttribute("cx", 0), new XAttribute("cy", 0))),
                        new XElement(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", C.NamespaceName),
                            new XElement(C + "chart", new XAttribute(R + "id", part.GetIdOfPart(chart))))));
                }
                root.Add(new XElement(D + "oneCellAnchor", new XElement(D + "from",
                    new XElement(D + "col", g.Col - 1), new XElement(D + "colOff", 0),
                    new XElement(D + "row", g.Row - 1), new XElement(D + "rowOff", 0)),
                    new XElement(D + "ext", new XAttribute("cx", g.Width * 9525), new XAttribute("cy", g.Height * 9525)),
                    shape, new XElement(D + "clientData")));
            }
            WritePart(part, root);
            return new XElement(S + "drawing", new XAttribute(R + "id", sheet.GetIdOfPart(part)));
        }

        // Excel의 기존 메모 형식은 comments.xml과 위치를 나타내는 VML 도형을 함께 저장한다.
        XElement Notes(WorksheetPart sheet)
        {
            var comments = sheet.AddNewPart<WorksheetCommentsPart>();
            var vml = sheet.AddNewPart<VmlDrawingPart>();
            var list = new XElement(S + "commentList");
            XNamespace v = "urn:schemas-microsoft-com:vml", x = "urn:schemas-microsoft-com:office:excel";
            var shapes = new XElement("xml", new XAttribute(XNamespace.Xmlns + "v", v), new XAttribute(XNamespace.Xmlns + "x", x),
                new XElement(v + "shapetype", new XAttribute("id", "_x0000_t202"), new XAttribute("coordsize", "21600,21600"),
                    new XAttribute("path", "m,l,21600r21600,l21600,xe")));
            int index = 1024;
            foreach (var pair in notes)
            {
                Parse(pair.Key, out int row, out int col);
                list.Add(new XElement(S + "comment", new XAttribute("ref", pair.Key), new XAttribute("authorId", 0),
                    new XElement(S + "text", new XElement(S + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), pair.Value))));
                shapes.Add(new XElement(v + "shape", new XAttribute("id", "_x0000_s" + ++index), new XAttribute("type", "#_x0000_t202"),
                    new XAttribute("style", "position:absolute;width:130pt;height:72pt;visibility:hidden"),
                    new XAttribute("fillcolor", "#ffffe1"), new XElement(v + "textbox", new XElement("div")),
                    new XElement(x + "ClientData", new XAttribute("ObjectType", "Note"), new XElement(x + "MoveWithCells"),
                        new XElement(x + "SizeWithCells"), new XElement(x + "AutoFill", "False"),
                        new XElement(x + "Row", row - 1), new XElement(x + "Column", col - 1))));
            }
            WritePart(comments, new XElement(S + "comments", new XElement(S + "authors", new XElement(S + "author", "ExcelMapLab")), list));
            WritePart(vml, shapes);
            return new XElement(S + "legacyDrawing", new XAttribute(R + "id", sheet.GetIdOfPart(vml)));
        }

        internal void Apply(WorksheetPart part, string sheetName)
        {
            if (graphics.Count + links.Count + notes.Count == 0)
                return;
            var linkXml = new XElement(S + "hyperlinks");
            foreach (var pair in links)
            {
                var rel = part.AddHyperlinkRelationship(new Uri(pair.Value), true);
                linkXml.Add(new XElement(S + "hyperlink", new XAttribute("ref", pair.Key), new XAttribute(R + "id", rel.Id)));
            }
            var drawing = graphics.Count == 0 ? null : Drawing(part, sheetName);
            var legacy = notes.Count == 0 ? null : Notes(part);
            // 워크시트 XML 전체를 DOM으로 만들지 않고 sheetData를 스트리밍 복사한다.
            using (var temp = new MemoryStream())
            {
                using (var input = part.GetStream(FileMode.Open, FileAccess.Read))
                using (var reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                using (var writer = XmlWriter.Create(temp))
                {
                    reader.MoveToContent();
                    writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                    writer.WriteAttributes(reader, true);
                    reader.Read();
                    bool added = false;
                    while (!reader.EOF && reader.NodeType != XmlNodeType.EndElement)
                    {
                        if (!added && reader.NodeType == XmlNodeType.Element &&
                            " printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks ".Contains(" " + reader.LocalName + " "))
                        {
                            if (linkXml.HasElements)
                                linkXml.WriteTo(writer);
                            added = true;
                        }
                        writer.WriteNode(reader, true);
                    }
                    if (!added && linkXml.HasElements)
                        linkXml.WriteTo(writer);
                    drawing?.WriteTo(writer);
                    legacy?.WriteTo(writer);
                    writer.WriteEndElement();
                }
                temp.Position = 0;
                part.FeedData(temp);
            }
        }


        // 셀 검사와 별도로 패키지 안의 실제 그림 바이트, 차트 수식, 링크 대상, 메모를 대조한다.
        internal void Verify(WorksheetPart part, string sheetName)
        {
            if (graphics.Count + links.Count + notes.Count == 0)
                return;
            var found = new HashSet<string>();
            var targets = part.HyperlinkRelationships.ToDictionary(r => r.Id, r => r.Uri.AbsoluteUri);
            bool draw = false, legacy = false;
            using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
            using (var xml = XmlReader.Create(stream, new XmlReaderSettings { XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit }))
            {
                xml.MoveToContent();
                xml.Read();
                while (!xml.EOF)
                {
                    if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "sheetData")
                    {
                        xml.Skip();
                        continue;
                    }
                    if (xml.NodeType == XmlNodeType.Element && xml.NamespaceURI == S.NamespaceName)
                    {
                        string id = xml.GetAttribute("id", R.NamespaceName);
                        if (xml.LocalName == "hyperlink")
                        {
                            string address = xml.GetAttribute("ref");
                            if (!found.Add(address) || targets[id] != links[address])
                                throw new InvalidDataException("링크 대조 실패 " + address);
                        }
                        if (xml.LocalName == "drawing")
                            draw = part.GetPartById(id) is DrawingsPart;
                        if (xml.LocalName == "legacyDrawing")
                            legacy = part.GetPartById(id) is VmlDrawingPart;
                    }
                    xml.Read();
                }
            }
            if (found.Count != links.Count || (graphics.Count > 0 && !draw) || (notes.Count > 0 && !legacy))
                throw new InvalidDataException("부가 요소 연결 누락");
            if (notes.Count > 0)
            {
                var actual = ReadPart(part.WorksheetCommentsPart).Descendants(S + "comment")
                    .ToDictionary(x => (string)x.Attribute("ref"), x => x.Value);
                if (actual.Count != notes.Count || notes.Any(n => actual[n.Key] != n.Value))
                    throw new InvalidDataException("메모 대조 실패");
            }
            if (!draw)
                return;
            var drawing = part.DrawingsPart;
            var anchors = ReadPart(drawing).Elements(D + "oneCellAnchor").ToList();
            if (anchors.Count != graphics.Count)
                throw new InvalidDataException("도형 개수 오류");
            for (int i = 0; i < graphics.Count; i++)
            {
                var g = graphics[i];
                var origin = anchors[i].Element(D + "from");
                var size = anchors[i].Element(D + "ext");
                if ((int)origin.Element(D + "row") + 1 != g.Row || (int)origin.Element(D + "col") + 1 != g.Col ||
                    (int)size.Attribute("cx") != g.Width * 9525 || (int)size.Attribute("cy") != g.Height * 9525)
                    throw new InvalidDataException("도형 위치 또는 크기 오류");
                if (g.Bytes != null)
                {
                    string rid = (string)anchors[i].Descendants(A + "blip").Single().Attribute(R + "embed");
                    using (var input = drawing.GetPartById(rid).GetStream(FileMode.Open, FileAccess.Read))
                    using (var bytes = new MemoryStream())
                    {
                        input.CopyTo(bytes);
                        if (!bytes.ToArray().SequenceEqual(g.Bytes))
                            throw new InvalidDataException("그림 대조 실패");
                    }
                }
                else
                {
                    string rid = (string)anchors[i].Descendants(C + "chart").Single().Attribute(R + "id");
                    if (!XNode.DeepEquals(ReadPart(drawing.GetPartById(rid)), ChartXml(g, sheetName)))
                        throw new InvalidDataException("차트 대조 실패");
                }
            }
        }

        static XElement ReadPart(OpenXmlPart part)
        {
            using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
                return XElement.Load(stream, LoadOptions.PreserveWhitespace);
        }

        static XElement Read(ZipArchive zip, string path)
        {
            var entry = zip.GetEntry(path) ?? throw new InvalidDataException("누락된 부분 " + path);
            if (zip.Mode == ZipArchiveMode.Read && entry.Length > 32 * 1024 * 1024)
                throw new InvalidDataException("템플릿 XML 크기 한도 초과");
            using (var stream = entry.Open())
            using (var reader = XmlReader.Create(stream, new XmlReaderSettings
            {
                XmlResolver = null,
                DtdProcessing = DtdProcessing.Prohibit,
                MaxCharactersInDocument = 32 * 1024 * 1024
            }))
                return XElement.Load(reader, LoadOptions.PreserveWhitespace);
        }

        static void Replace(ZipArchive zip, string path, XElement xml)
        {
            zip.GetEntry(path).Delete();
            using (var output = zip.CreateEntry(path).Open())
                xml.Save(output, SaveOptions.DisableFormatting);
        }

        static void ValidatePackage(ZipArchive zip)
        {
            if (zip.Entries.Count > 10000 || zip.Entries.Sum(e => e.Length) > 256L * 1024 * 1024 ||
                zip.Entries.Select(e => e.FullName).Distinct(StringComparer.OrdinalIgnoreCase).Count() != zip.Entries.Count)
                throw new InvalidDataException("중복된 항목 또는 템플릿 크기 제한 초과");
            foreach (var entry in zip.Entries)
            {
                string path = entry.FullName.ToLowerInvariant();
                if (path.Contains("..") || path.Contains("\\") || path.Contains("vbaproject") ||
                    path.StartsWith("_xmlsignatures/") || path.StartsWith("xl/activex/") || path.StartsWith("xl/embeddings/") ||
                    path.StartsWith("xl/externallinks/") || path.StartsWith("xl/connections.") || path.Contains("macrosheet"))
                    throw new InvalidDataException("지원하지 않는 템플릿 부분 " + path);
                if (!path.EndsWith(".rels", StringComparison.Ordinal))
                    continue;
                foreach (var rel in Read(zip, entry.FullName).Elements())
                    if ((string)rel.Attribute("TargetMode") == "External")
                    {
                        if (!((string)rel.Attribute("Type") ?? "").EndsWith("/hyperlink", StringComparison.Ordinal))
                            throw new InvalidDataException("템플릿 외부 연결");
                        new Extras().Link(1, 1, (string)rel.Attribute("Target"));
                    }
            }
            var types = Read(zip, "[Content_Types].xml").Elements();
            string main = types.Where(x => (string)x.Attribute("PartName") == "/xl/workbook.xml")
                .Select(x => (string)x.Attribute("ContentType")).SingleOrDefault() ??
                types.Where(x => (string)x.Attribute("Extension") == "xml")
                .Select(x => (string)x.Attribute("ContentType")).SingleOrDefault();
            if (main != "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
                throw new InvalidDataException("일반 XLSX 템플릿만 허용합니다.");
        }

        static bool InRange(string value, int row, int col, bool allowAnchor)
        {
            string[] range = value.Split(':');
            if (range.Length > 2)
                throw new InvalidDataException("잘못된 범위");
            Parse(range.First(), out int y, out int x);
            Parse(range.Last(), out int y2, out int x2);
            return row >= y && row <= y2 && col >= x && col <= x2 && !(allowAnchor && row == y && col == x);
        }

        static XElement GetCell(XElement data, string address, int row, int col)
        {
            var line = data.Elements(S + "row").FirstOrDefault(x => (int)x.Attribute("r") >= row);
            if (line == null || (int)line.Attribute("r") != row)
            {
                var next = new XElement(S + "row", new XAttribute("r", row));
                if (line == null)
                    data.Add(next);
                else
                    line.AddBeforeSelf(next);
                line = next;
            }
            line.Attribute("spans")?.Remove();
            var cell = new XElement(S + "c", new XAttribute("r", address));
            foreach (var old in line.Elements(S + "c"))
            {
                Parse((string)old.Attribute("r"), out int r, out int c);
                if (r != row)
                    throw new InvalidDataException("셀 주소와 행 번호 불일치");
                if (c == col)
                    return old;
                if (c > col)
                {
                    old.AddBeforeSelf(cell);
                    return cell;
                }
            }
            var ext = line.Element(S + "extLst");
            if (ext == null)
                line.Add(cell);
            else
                ext.AddBeforeSelf(cell);
            return cell;
        }

        static void SetValue(XElement cell, object value)
        {
            if (cell.Element(S + "f") != null || cell.Element(S + "extLst") != null ||
                cell.Attribute("cm") != null || cell.Attribute("vm") != null)
                throw new InvalidOperationException("수식 또는 메타데이터가 있는 셀은 변경할 수 없습니다.");
            cell.RemoveNodes();
            cell.Attribute("t")?.Remove();
            if (value == null)
                return;
            if (value is string text)
            {
                if (text.Length > 32767)
                    throw new ArgumentException("문자열 길이 초과");
                cell.SetAttributeValue("t", "inlineStr");
                cell.Add(new XElement(S + "is", new XElement(S + "t", new XAttribute(XNamespace.Xml + "space", "preserve"),
                    XmlConvert.VerifyXmlChars(text.Replace("\r\n", "\n").Replace('\r', '\n')))));
            }
            else if (value is bool flag)
            {
                cell.SetAttributeValue("t", "b");
                cell.Add(new XElement(S + "v", flag ? "1" : "0"));
            }
            else
            {
                if (!(value is decimal || value is int || value is long || value is short || value is double || value is float))
                    throw new ArgumentException("템플릿에는 문자열, 숫자, bool, null만 허용합니다.");
                decimal number = Convert.ToDecimal(value, CultureInfo.InvariantCulture);
                string raw = number.ToString("0.############################", CultureInfo.InvariantCulture);
                if (raw.TrimStart('-').Replace(".", "").Trim('0').Length > 15 || (decimal)(double)number != number ||
                    (value is double d && (double)number != d) || (value is float f && (float)number != f))
                    throw new ArgumentException("정밀도 손실 우려. 문자열로 전달하세요.");
                cell.Add(new XElement(S + "v", raw));
            }
        }

        // 기존 양식 조회는 원본을 읽기 전용으로 연다. 수식은 계산하지 않고 원문을 반환한다.
        internal static string[] SheetNames(string path)
        {
            using (var zip = ZipFile.OpenRead(path))
            {
                ValidatePackage(zip);
                return Read(zip, "xl/workbook.xml").Element(S + "sheets").Elements(S + "sheet")
                    .Select(s => (string)s.Attribute("name")).ToArray();
            }
        }

        internal static IDictionary<string, object> ReadValues(string source, string name, string[] addresses)
        {
            if (addresses == null || addresses.Length == 0)
                throw new ArgumentException("조회할 주소가 필요합니다.");
            var result = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            foreach (string address in addresses)
                result[Parse(address, out _, out _)] = null;
            using (var zip = ZipFile.OpenRead(source))
            {
                ValidatePackage(zip);
                var sheet = Read(zip, "xl/workbook.xml").Element(S + "sheets").Elements(S + "sheet")
                    .Single(x => String.Equals((string)x.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));
                var rel = Read(zip, "xl/_rels/workbook.xml.rels").Elements()
                    .Single(x => (string)x.Attribute("Id") == (string)sheet.Attribute(R + "id"));
                string part = new Uri(new Uri("https://local.invalid/xl/workbook.xml"), (string)rel.Attribute("Target")).AbsolutePath.TrimStart('/');
                string[] shared = null;
                foreach (var cell in Read(zip, part).Element(S + "sheetData").Descendants(S + "c"))
                {
                    string address = (string)cell.Attribute("r");
                    if (address == null || !result.ContainsKey(address))
                        continue;
                    string type = (string)cell.Attribute("t");
                    string raw = (string)cell.Element(S + "v");
                    if (cell.Element(S + "f") != null)
                        result[address] = "=" + cell.Element(S + "f").Value;
                    else if (type == "s")
                    {
                        if (shared == null)
                            shared = Read(zip, "xl/sharedStrings.xml").Elements(S + "si")
                            .Select(si => String.Concat(si.Descendants(S + "t").Select(t => t.Value))).ToArray();
                        result[address] = shared[int.Parse(raw, CultureInfo.InvariantCulture)];
                    }
                    else if (type == "inlineStr")
                        result[address] = String.Concat(cell.Descendants(S + "t").Select(t => t.Value));
                    else if (type == "b")
                        result[address] = raw == "1" || raw == "true";
                    else if ((type == null || type == "n") && raw != null)
                        result[address] = decimal.Parse(raw, NumberStyles.Float, CultureInfo.InvariantCulture);
                    else
                        result[address] = raw;
                }
            }
            return result;
        }

        // 신뢰할 수 있는 일반 XLSX를 새 경로로 복사한 뒤 지정한 셀만 변경한다. 원본을 수정하지 않는다.
        internal static void Patch(string source, string output, string sheetName, IDictionary<string, object> updates)
        {
            if (updates == null || updates.Count == 0 || String.IsNullOrWhiteSpace(sheetName))
                throw new ArgumentException("시트와 수정할 셀이 필요합니다.");
            if (!String.Equals(Path.GetExtension(source), ".xlsx", StringComparison.OrdinalIgnoreCase) ||
                !String.Equals(Path.GetExtension(output), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("일반 .xlsx 파일만 지원합니다.");
            output = Path.GetFullPath(output);
            if (File.Exists(output))
                throw new IOException("기존 파일을 보존합니다.");
            string dir = Path.GetDirectoryName(output);
            Directory.CreateDirectory(dir);
            string stage = Path.Combine(dir, "." + Guid.NewGuid().ToString("N") + ".xlsx");
            try
            {
                File.Copy(source, stage, false);
                File.SetAttributes(stage, FileAttributes.Normal);
                string path;
                var expected = new Dictionary<string, XElement>();
                using (var original = ZipFile.OpenRead(stage))
                    ValidatePackage(original);
                using (var zip = ZipFile.Open(stage, ZipArchiveMode.Update))
                {
                    var book = Read(zip, "xl/workbook.xml");
                    var sheet = book.Element(S + "sheets").Elements(S + "sheet").Single(x =>
                        String.Equals((string)x.Attribute("name"), sheetName, StringComparison.OrdinalIgnoreCase));
                    var rel = Read(zip, "xl/_rels/workbook.xml.rels").Elements().Single(x =>
                        (string)x.Attribute("Id") == (string)sheet.Attribute(R + "id"));
                    path = new Uri(new Uri("https://local.invalid/xl/workbook.xml"), (string)rel.Attribute("Target")).AbsolutePath.TrimStart('/');
                    if (!path.StartsWith("xl/worksheets/", StringComparison.Ordinal))
                        throw new InvalidDataException("워크시트 경로 오류");
                    var xml = Read(zip, path);
                    if (xml.Element(S + "sheetProtection") != null || book.Element(S + "workbookProtection") != null)
                        throw new InvalidOperationException("보호된 템플릿은 변경할 수 없습니다.");
                    var data = xml.Element(S + "sheetData") ?? throw new InvalidDataException("시트 데이터 없음");
                    string[] merges = xml.Descendants(S + "mergeCell").Select(x => (string)x.Attribute("ref")).ToArray();
                    string[] formulas = data.Descendants(S + "f").Attributes("ref").Select(x => x.Value).ToArray();
                    foreach (var edit in updates)
                    {
                        string address = Parse(edit.Key, out int row, out int col);
                        if (merges.Any(r => InRange(r, row, col, true)) || formulas.Any(r => InRange(r, row, col, false)))
                            throw new InvalidOperationException("병합 내부 또는 배열 수식 " + address);
                        var cell = GetCell(data, address, row, col);
                        SetValue(cell, edit.Value);
                        expected.Add(address, new XElement(cell));
                    }
                    xml.Element(S + "dimension")?.Remove();
                    Replace(zip, path, xml);
                    var calc = book.Element(S + "calcPr");
                    if (calc == null)
                    {
                        calc = new XElement(S + "calcPr");
                        var next = book.Elements().FirstOrDefault(e => new[] { "oleSize", "customWorkbookViews", "pivotCaches",
                            "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst" }.Contains(e.Name.LocalName));
                        if (next == null)
                            book.Add(calc);
                        else
                            next.AddBeforeSelf(calc);
                    }
                    calc.SetAttributeValue("fullCalcOnLoad", 1);
                    Replace(zip, "xl/workbook.xml", book);
                }
                using (var zip = ZipFile.OpenRead(stage))
                {
                    foreach (var cell in Read(zip, path).Descendants(S + "c"))
                    {
                        string address = (string)cell.Attribute("r");
                        if (!expected.TryGetValue(address, out var want))
                            continue;
                        if (!XNode.DeepEquals(want, cell))
                            throw new InvalidDataException("템플릿 저장 검증 실패 " + address);
                        expected.Remove(address);
                    }
                    if (expected.Count != 0)
                        throw new InvalidDataException("템플릿 변경 누락");
                }
                File.Move(stage, output);
            }
            finally { if (File.Exists(stage)) File.Delete(stage); }
        }
    }
}
