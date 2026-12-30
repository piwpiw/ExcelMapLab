using System;
using System.Collections.Generic;
using ClosedXML.Excel;

namespace MapLab
{
    // ClosedXML은 메모리에서 통합 문서를 구성한다. 반복되는 서식은 ID로 재사용한다.
    internal static class ClosedEngine
    {
        static XLColor Color(string rgb) => XLColor.FromHtml("#" + rgb);
        static void Format(IXLStyle x, Style f)
        {
            x.Font.FontName = f.Font;
            x.Font.FontSize = f.Size;
            x.Font.FontColor = Color(f.Ink);
            x.Font.Bold = f.Bold;
            x.Font.Italic = f.Italic;
            x.Font.Underline = f.Underline ? XLFontUnderlineValues.Single : XLFontUnderlineValues.None;
            if (f.Fill != null)
                x.Fill.BackgroundColor = Color(f.Fill);
            if (f.Border != Line.None)
            {
                x.Border.OutsideBorder = (XLBorderStyleValues)Enum.Parse(typeof(XLBorderStyleValues), f.Border.ToString());
                x.Border.OutsideBorderColor = Color(f.Edge);
            }
            x.Alignment.Horizontal = (XLAlignmentHorizontalValues)Enum.Parse(typeof(XLAlignmentHorizontalValues), f.H.ToString());
            x.Alignment.Vertical = (XLAlignmentVerticalValues)Enum.Parse(typeof(XLAlignmentVerticalValues), f.V.ToString());
            x.Alignment.WrapText = f.Wrap;
            x.Alignment.TextRotation = f.Rotation;
            x.NumberFormat.Format = f.Format;
        }
        internal static void Write(MapBook book, string path, Action<string> log)
        {
            using (var wb = new XLWorkbook())
            {
                var cache = new Dictionary<int, IXLStyle>();
                foreach (var s in book.Sheets)
                {
                    log("ClosedXML / " + s.Name);
                    var sheet = wb.AddWorksheet(s.Name);
                    foreach (var kv in s.Width)
                        sheet.Column(kv.Key).Width = kv.Value;
                    foreach (var kv in s.Height)
                        sheet.Row(kv.Key).Height = kv.Value;
                    sheet.ShowGridLines = s.Grid;
                    if (s.FreezeR + s.FreezeC > 0)
                        sheet.SheetView.Freeze(s.FreezeR, s.FreezeC);
                    foreach (var m in s.Merges)
                        sheet.Range(m.Address).Merge();
                    foreach (var row in s.Rows)
                        foreach (var kv in row.Value)
                        {
                            var a = kv.Value;
                            var dst = sheet.Cell(row.Key, kv.Key);
                            switch (a.Type)
                            {
                                case Kind.Text:
                                    dst.Value = a.Value;
                                    break;
                                case Kind.Boolean:
                                    dst.Value = a.Value == "1";
                                    break;
                                case Kind.Formula:
                                    dst.FormulaA1 = a.Value;
                                    break;
                                default:
                                    dst.Value = double.Parse(a.Value, Sheet.Inv);
                                    break;
                            }
                            if (cache.TryGetValue(a.Id, out var style))
                                dst.Style = style;
                            else
                            {
                                Format(dst.Style, a.Style);
                                cache.Add(a.Id, dst.Style);
                            }
                        }
                }
                wb.SaveAs(path, new SaveOptions { EvaluateFormulasBeforeSaving = false, GenerateCalculationChain = false });
            }
        }
    }
}
