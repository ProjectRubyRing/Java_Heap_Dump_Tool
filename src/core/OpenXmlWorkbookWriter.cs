using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Writer for .xlsx files in C# 5.0, without Excel and without other libraries.
    // Shapes and charts: OpenXmlDrawing.cs. Cell styles: ReportDesign.cs.
    // =========================================================================

    internal struct XlsxCellEntry : IComparable<XlsxCellEntry>
    {
        public long Key;      // row and column
        public int Sequence;  // of several writes to one cell the last one counts
        public object Value;
        public string Formula;
        public XlsxCellStyle Style;

        public int Row { get { return (int)(Key >> 20); } }
        public int Col { get { return (int)(Key & 0xFFFFF); } }

        public static long KeyOf(int row, int col)
        {
            return (long)row << 20 | (long)col;
        }

        public int CompareTo(XlsxCellEntry other)
        {
            return Key != other.Key ? Key.CompareTo(other.Key) : Sequence.CompareTo(other.Sequence);
        }
    }

    public class XlsxSheet
    {
        public string Name;
        public string TabColorHex;
        public int FreezeRow;                                  // also repeated on every printed page
        public int FreezeCol;
        public string AutoFilterRange;                         // e.g. "A4:R104"
        // Figure sheets have square cells of GridPx pixels and are printed upright.
        public int GridPx;
        public readonly Dictionary<int, double> ColumnWidths = new Dictionary<int, double>();
        public readonly Dictionary<int, double> RowHeights = new Dictionary<int, double>();
        public readonly List<XlsxChartSpec> Charts = new List<XlsxChartSpec>();
        public readonly List<XlsxFigure> Figures = new List<XlsxFigure>();
        public readonly List<int> PageBreaks = new List<int>(); // the last row of a printed page
        public readonly Dictionary<string, string> Links = new Dictionary<string, string>(); // cell -> location in this workbook
        internal readonly List<string> DataBars = new List<string>();
        internal readonly List<string> MergedRanges = new List<string>();
        private readonly Dictionary<long, int> _mergedUpTo = new Dictionary<long, int>(); // first cell -> last column
        private readonly Dictionary<int, double> _fitted = new Dictionary<int, double>(); // row -> least height
        private readonly List<KeyValuePair<int, int>> _blocks = new List<KeyValuePair<int, int>>(); // first and last row
        private readonly List<XlsxCellEntry> _cells = new List<XlsxCellEntry>(256);
        private int _sequence;
        private bool _sorted = true;

        public XlsxSheet(string name, string tabColorHex)
        {
            Name = SanitizeSheetName(name);
            TabColorHex = tabColorHex;
        }

        internal bool HasDrawing { get { return Charts.Count > 0 || Figures.Count > 0; } }

        internal static string SanitizeSheetName(string name)
        {
            string s = OpenXmlWorkbookWriter.CleanXmlString(name ?? "", 0)
                .Replace(":", "_").Replace("\\", "_").Replace("/", "_")
                .Replace("?", "_").Replace("*", "_").Replace("[", "(").Replace("]", ")")
                .Trim('\'').Trim();
            if (s.Length == 0 || string.Equals(s, "History", StringComparison.OrdinalIgnoreCase)) s = "Sheet";
            if (s.Length > 31)
            {
                int cut = 31;
                if (s[cut - 1] >= 0xD800 && s[cut - 1] <= 0xDBFF) cut--;
                s = s.Substring(0, cut).TrimEnd('\'');
            }
            return s.Length == 0 ? "Sheet" : s;
        }

        // =====================================================================
        // Cells
        // =====================================================================

        public void SetCell(int row, int col, object value, XlsxCellStyle style)
        {
            Add(row, col, value, null, style);
        }

        // The value is the result of the formula, for programs that show the file without calculating.
        public void SetFormula(int row, int col, string formula, object value, XlsxCellStyle style)
        {
            Add(row, col, value, formula, style);
        }

        private void Add(int row, int col, object value, string formula, XlsxCellStyle style)
        {
            if (row < 1 || row > 1048576) throw new ArgumentOutOfRangeException("row");
            if (col < 1 || col > 16384) throw new ArgumentOutOfRangeException("col");
            if (style < 0 || (int)style >= XlsxStyle.All.Length) style = XlsxCellStyle.Normal;
            XlsxCellEntry cell = new XlsxCellEntry { Key = XlsxCellEntry.KeyOf(row, col), Sequence = _sequence++, Value = value, Formula = formula, Style = style };
            int last = _cells.Count - 1;
            if (last >= 0 && _cells[last].Key == cell.Key)
            {
                _cells[last] = cell;
                return;
            }
            if (last >= 0 && _cells[last].Key > cell.Key) _sorted = false;
            _cells.Add(cell);
        }

        internal List<XlsxCellEntry> SortedCells()
        {
            if (_sorted) return _cells;
            _cells.Sort();
            int kept = 0;
            for (int i = 0; i < _cells.Count; i++)
                if (i + 1 == _cells.Count || _cells[i].Key != _cells[i + 1].Key) _cells[kept++] = _cells[i];
            _cells.RemoveRange(kept, _cells.Count - kept);
            _sorted = true;
            return _cells;
        }

        // The last row and column that hold a cell or a part of a drawing.
        internal void GetExtent(out int rows, out int columns)
        {
            rows = columns = 1;
            foreach (XlsxCellEntry cell in _cells)
            {
                rows = Math.Max(rows, cell.Row);
                columns = Math.Max(columns, cell.Col);
            }
            foreach (XlsxChartSpec chart in Charts)
            {
                rows = Math.Max(rows, chart.ToRow);
                columns = Math.Max(columns, chart.ToCol);
            }
            if (GridPx > 0)
                foreach (XlsxFigure f in Figures)
                {
                    rows = Math.Max(rows, (int)Math.Ceiling((f.Y + f.Height) / GridPx));
                    columns = Math.Max(columns, (int)Math.Ceiling((f.X + f.Width) / GridPx));
                }
        }

        internal object ValueAt(int row, int col)
        {
            XlsxCellEntry wanted = new XlsxCellEntry { Key = XlsxCellEntry.KeyOf(row, col), Sequence = -1 };
            int i = ~SortedCells().BinarySearch(wanted);
            return i < _cells.Count && _cells[i].Key == wanted.Key ? _cells[i].Value : null;
        }

        public void MergeCells(int r1, int c1, int r2, int c2)
        {
            MergedRanges.Add(OpenXmlWorkbookWriter.ToCellRef(r1, c1) + ":" + OpenXmlWorkbookWriter.ToCellRef(r2, c2));
            _mergedUpTo[XlsxCellEntry.KeyOf(r1, c1)] = c2;
        }

        // Bars behind the numbers of a column.
        public void AddDataBars(int col, int firstRow, int lastRow)
        {
            if (lastRow > firstRow) DataBars.Add(OpenXmlWorkbookWriter.ToCellRef(firstRow, col) + ":" + OpenXmlWorkbookWriter.ToCellRef(lastRow, col));
        }

        // =====================================================================
        // Sizes
        // =====================================================================

        public void SetColumnWidth(int col, double width)
        {
            ColumnWidths[col] = width;
        }

        public void SetRowHeight(int row, double height)
        {
            RowHeights[row] = height;
        }

        // Makes the row as high as its wrapped text needs. Excel does not do that for merged cells,
        // and other programs do it for no cell.
        public void FitRow(int row, double minimum)
        {
            _fitted[row] = minimum;
        }

        // Pixels. A digit of the standard font of the reports takes 8 of them.
        internal double ColumnPx(int col)
        {
            double width;
            return GridPx > 0 ? GridPx : (ColumnWidths.TryGetValue(col, out width) ? width : 8.5) * 8;
        }

        internal void ApplyFittedHeights()
        {
            foreach (KeyValuePair<int, double> row in _fitted) RowHeights[row.Key] = row.Value;
            if (_fitted.Count == 0) return;
            foreach (XlsxCellEntry cell in SortedCells())
            {
                string text = cell.Value as string;
                XlsxStyle style = XlsxStyle.All[(int)cell.Style];
                if (text == null || !style.Wrap || !_fitted.ContainsKey(cell.Row)) continue;
                int last;
                if (!_mergedUpTo.TryGetValue(cell.Key, out last)) last = cell.Col;
                double width = -10;
                for (int c = cell.Col; c <= last; c++) width += ColumnPx(c);
                // Excel allows 409 pt at most.
                double height = Math.Min(409, FigureText.Lines(text, width, style.Size, style.Bold) * style.Size * 1.42 + 5);
                if (height > RowHeights[cell.Row]) RowHeights[cell.Row] = height;
            }
        }

        // =====================================================================
        // Printed pages
        // =====================================================================

        // Prints the rows on one page if a page has room for them. Parts that overlap stay together:
        // a heading with the row below it, and that row with the chart it belongs to.
        public void KeepTogether(int firstRow, int lastRow)
        {
            _blocks.Add(new KeyValuePair<int, int>(firstRow, lastRow));
        }

        internal double DefaultRowHeight { get { return GridPx > 0 ? GridPx * 0.75 : 15; } }

        private double HeightOf(int firstRow, int lastRow)
        {
            double sum = 0, height;
            for (int row = firstRow; row <= lastRow; row++) sum += RowHeights.TryGetValue(row, out height) ? height : DefaultRowHeight;
            return sum;
        }

        // Excel cuts a chart or a figure where a page is full, unless a page break is set before it.
        // Sheets of plain tables have no such parts, and a filter would leave pages with a few rows.
        internal void AddPageBreaks(int rows, int columns)
        {
            if (!HasDrawing) return;
            double width = 0, chars;
            for (int c = 1; c <= columns; c++) width += (ColumnWidths.TryGetValue(c, out chars) ? chars : 8.5) * 6;
            // A4 without the margins, in points of the sheet. In print the columns are a little narrower
            // than on the screen and Excel shrinks them less, so that a page holds 6 % less.
            double pageWidth = ((GridPx > 0 ? 8.27 : 11.69) - 0.8) * 72, pageHeight = ((GridPx > 0 ? 11.69 : 8.27) - 1.0) * 72;
            double page = 0.94 * pageHeight * Math.Max(1, width / pageWidth);
            _blocks.Sort(delegate(KeyValuePair<int, int> x, KeyValuePair<int, int> y) { return x.Key.CompareTo(y.Key); });
            double used = 0;
            for (int row = 1, next = 0; row <= rows; row++)
            {
                if (PageBreaks.Contains(row - 1)) used = 0;
                double needed = HeightOf(row, row);
                for (int last = row; next < _blocks.Count && _blocks[next].Key <= last; next++)
                {
                    double height = HeightOf(row, _blocks[next].Value);
                    if (height > page) continue;
                    needed = Math.Max(needed, height);
                    last = Math.Max(last, _blocks[next].Value);
                }
                if (used > 0 && used + needed > page)
                {
                    PageBreaks.Add(row - 1);
                    used = 0;
                }
                used += HeightOf(row, row);
            }
            PageBreaks.Sort();
        }
    }

    public sealed class OpenXmlWorkbookWriter
    {
        private const string XmlHeader = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";
        private const string OfficeRelation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private readonly List<XlsxSheet> _sheets = new List<XlsxSheet>();
        private readonly string _fontName;

        public OpenXmlWorkbookWriter(string fontName)
        {
            _fontName = string.IsNullOrEmpty(fontName) ? "Meiryo UI" : fontName;
        }

        internal XlsxSheet AddSheet(ReportSheet kind)
        {
            return AddSheet(kind.Name, kind.TabColorHex);
        }

        public XlsxSheet AddSheet(string name, string tabColorHex)
        {
            XlsxSheet s = new XlsxSheet(name, tabColorHex);
            string baseName = s.Name;
            int suffix = 2;
            while (FindSheet(s.Name) != null)
            {
                string tag = "_" + suffix.ToString(CultureInfo.InvariantCulture);
                int maxBase = 31 - tag.Length;
                string prefix = baseName.Length > maxBase ? baseName.Substring(0, maxBase) : baseName;
                if (prefix.Length > 0 && prefix[prefix.Length - 1] >= 0xD800 && prefix[prefix.Length - 1] <= 0xDBFF)
                    prefix = prefix.Substring(0, prefix.Length - 1);
                s.Name = prefix.TrimEnd('\'') + tag;
                suffix++;
            }
            _sheets.Add(s);
            return s;
        }

        private XlsxSheet FindSheet(string name)
        {
            return _sheets.Find(delegate(XlsxSheet s) { return string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase); });
        }

        // =====================================================================
        // References
        // =====================================================================

        private static readonly string[] ColumnLetters = CreateColumnLetters();
        private static readonly Regex RangeFormulaRegex = new Regex(@"^'?(.+?)'?!\$([A-Z]+)\$(\d+):\$\2\$(\d+)$", RegexOptions.Compiled);
        private static readonly Regex RgbHexRegex = new Regex("^#?([0-9A-Fa-f]{2})?[0-9A-Fa-f]{6}$", RegexOptions.Compiled);

        private static string[] CreateColumnLetters()
        {
            string[] arr = new string[257];
            for (int col = 1; col < arr.Length; col++)
            {
                string letters = "";
                for (int c = col; c > 0; c = (c - 1) / 26) letters = (char)('A' + (c - 1) % 26) + letters;
                arr[col] = letters;
            }
            return arr;
        }

        public static string ToColLetter(int col)
        {
            if (col <= 0) throw new ArgumentOutOfRangeException("col");
            if (col < ColumnLetters.Length) return ColumnLetters[col];
            string letters = "";
            for (int c = col; c > 0; c = (c - 1) / 26) letters = (char)('A' + (c - 1) % 26) + letters;
            return letters;
        }

        public static string ToCellRef(int row, int col)
        {
            return ToColLetter(col) + row.ToString(CultureInfo.InvariantCulture);
        }

        // The cells of a chart range such as 'Sheet'!$A$5:$A$9, so that the chart can store their values.
        internal object[] ReadRange(string formula)
        {
            Match m = RangeFormulaRegex.Match(formula ?? "");
            XlsxSheet sheet = m.Success ? FindSheet(m.Groups[1].Value.Replace("''", "'")) : null;
            if (sheet == null) return new object[0];
            int col = 0, first = int.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture), last = int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture);
            foreach (char c in m.Groups[2].Value) col = col * 26 + c - 'A' + 1;
            object[] values = new object[Math.Max(0, last - first + 1)];
            for (int i = 0; i < values.Length; i++) values[i] = sheet.ValueAt(first + i, col);
            return values;
        }

        // =====================================================================
        // Text
        // =====================================================================

        internal static string CleanXmlString(string s)
        {
            return CleanXmlString(s, 32000);
        }

        internal static string CleanXmlString(string s, int maxLen)
        {
            if (string.IsNullOrEmpty(s)) return "";
            if (maxLen <= 0 || s.Length <= maxLen)
            {
                // Fast path: nearly every value is already valid XML text and needs no copy.
                bool clean = true;
                for (int i = 0; i < s.Length; i++)
                {
                    char ch = s[i];
                    if (ch < 0x20 ? (ch != 0x9 && ch != 0xA && ch != 0xD) : (ch >= 0xD800 && ch <= 0xDFFF) || ch > 0xFFFD)
                    {
                        clean = false;
                        break;
                    }
                }
                if (clean) return s;
            }
            StringBuilder sb = new StringBuilder(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                char ch = s[i];
                if (ch == 0x9 || ch == 0xA || ch == 0xD || (ch >= 0x20 && ch <= 0xD7FF) || (ch >= 0xE000 && ch <= 0xFFFD))
                {
                    sb.Append(ch);
                }
                else if (ch >= 0xD800 && ch <= 0xDBFF && i + 1 < s.Length && s[i + 1] >= 0xDC00 && s[i + 1] <= 0xDFFF)
                {
                    sb.Append(ch);
                    sb.Append(s[i + 1]);
                    i++;
                }
            }
            string cleaned = sb.ToString();
            if (maxLen > 0 && cleaned.Length > maxLen)
            {
                int cut = maxLen;
                if (cleaned[cut - 1] >= 0xD800 && cleaned[cut - 1] <= 0xDBFF) cut--;
                cleaned = cleaned.Substring(0, cut) + "...";
            }
            return cleaned;
        }

        private static readonly char[] XmlSpecialChars = { '&', '<', '>' };

        internal static string EscapeXmlText(string s)
        {
            return EscapeCleanXmlText(CleanXmlString(s, 0));
        }

        private static string EscapeCleanXmlText(string s)
        {
            // Most cell values contain none of these characters; skip the three Replace copies then.
            if (s.IndexOfAny(XmlSpecialChars) < 0) return s;
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");
        }

        internal static string EscapeXmlAttr(string s)
        {
            return EscapeXmlText(s).Replace("\"", "&quot;").Replace("'", "&apos;");
        }

        // =====================================================================
        // Package
        // =====================================================================

        public void Save(string outputPath)
        {
            string dir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            string temporary = outputPath + "." + Guid.NewGuid().ToString("N").Substring(0, 8) + ".tmp";
            try
            {
                using (FileStream file = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write))
                using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Create))
                    WriteParts(zip);
                if (File.Exists(outputPath)) File.Replace(temporary, outputPath, null);
                else File.Move(temporary, outputPath);
            }
            finally
            {
                // Nothing is left to delete when the workbook has been published.
                try { File.Delete(temporary); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }

        private void WriteParts(ZipArchive zip)
        {
            WriteEntry(zip, "[Content_Types].xml", BuildContentTypesXml());
            WriteEntry(zip, "_rels/.rels", BuildRelations("officeDocument", "xl/workbook.xml"));
            WriteEntry(zip, "xl/workbook.xml", BuildWorkbookXml());
            List<string> parts = new List<string>();
            for (int i = 1; i <= _sheets.Count; i++) parts.AddRange(new string[] { "worksheet", "worksheets/sheet" + i + ".xml" });
            parts.AddRange(new string[] { "styles", "styles.xml" });
            WriteEntry(zip, "xl/_rels/workbook.xml.rels", BuildRelations(parts.ToArray()));
            WriteEntry(zip, "xl/styles.xml", BuildStylesXml());

            int chart = 0, drawing = 0;
            for (int i = 0; i < _sheets.Count; i++)
            {
                XlsxSheet sheet = _sheets[i];
                // Written straight into the ZIP entry: a sheet with many long GC Root paths would
                // otherwise exist twice more in memory while its cells are still held.
                ZipArchiveEntry entry = zip.CreateEntry("xl/worksheets/sheet" + (i + 1) + ".xml", CompressionLevel.Optimal);
                using (StreamWriter w = new StreamWriter(entry.Open(), new UTF8Encoding(false), 65536))
                    WriteWorksheetXml(w, sheet, i + 1);
                if (!sheet.HasDrawing) continue;

                drawing++;
                WriteEntry(zip, "xl/worksheets/_rels/sheet" + (i + 1) + ".xml.rels", BuildRelations("drawing", "../drawings/drawing" + drawing + ".xml"));
                List<string> charts = new List<string>();
                foreach (XlsxChartSpec spec in sheet.Charts)
                {
                    chart++;
                    charts.AddRange(new string[] { "chart", "../charts/chart" + chart + ".xml" });
                    WriteEntry(zip, "xl/charts/chart" + chart + ".xml", OpenXmlDrawingWriter.BuildChartXml(spec, sheet, _fontName, ReadRange));
                }
                WriteEntry(zip, "xl/drawings/drawing" + drawing + ".xml", OpenXmlDrawingWriter.BuildDrawingXml(sheet, _fontName));
                WriteEntry(zip, "xl/drawings/_rels/drawing" + drawing + ".xml.rels", BuildRelations(charts.ToArray()));
            }
        }

        private static void WriteEntry(ZipArchive zip, string path, string content)
        {
            using (StreamWriter w = new StreamWriter(zip.CreateEntry(path, CompressionLevel.Optimal).Open(), new UTF8Encoding(false)))
                w.Write(content);
        }

        // Pairs of type and target, numbered rId1, rId2, ...
        private static string BuildRelations(params string[] parts)
        {
            StringBuilder sb = new StringBuilder(XmlHeader + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for (int i = 0; i < parts.Length; i += 2)
                sb.Append("<Relationship Id=\"rId" + (i / 2 + 1) + "\" Type=\"" + OfficeRelation + "/" + parts[i] + "\" Target=\"" + parts[i + 1] + "\"/>");
            return sb.Append("</Relationships>").ToString();
        }

        private string BuildContentTypesXml()
        {
            const string type = "application/vnd.openxmlformats-officedocument.";
            StringBuilder sb = new StringBuilder(XmlHeader + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            sb.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            Action<string, string> part = delegate(string name, string content) { sb.Append("<Override PartName=\"/xl/" + name + ".xml\" ContentType=\"" + type + content + "+xml\"/>"); };
            part("workbook", "spreadsheetml.sheet.main");
            part("styles", "spreadsheetml.styles");
            int drawing = 0, chart = 0;
            for (int i = 0; i < _sheets.Count; i++)
            {
                part("worksheets/sheet" + (i + 1), "spreadsheetml.worksheet");
                if (_sheets[i].HasDrawing) part("drawings/drawing" + ++drawing, "drawing");
                for (int c = 0; c < _sheets[i].Charts.Count; c++) part("charts/chart" + ++chart, "drawingml.chart");
            }
            return sb.Append("</Types>").ToString();
        }

        private string BuildWorkbookXml()
        {
            StringBuilder sheets = new StringBuilder(), names = new StringBuilder();
            for (int i = 0; i < _sheets.Count; i++)
            {
                XlsxSheet s = _sheets[i];
                int rows, columns;
                s.GetExtent(out rows, out columns);
                sheets.AppendFormat("<sheet name=\"{0}\" sheetId=\"{1}\" r:id=\"rId{1}\"/>", EscapeXmlAttr(s.Name), i + 1);
                // A drawing that ends exactly at the edge of a column would otherwise add the next one to the page.
                string quoted = "'" + EscapeXmlText(s.Name.Replace("'", "''")) + "'!";
                names.AppendFormat("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"{0}\">{1}$A$1:${2}${3}</definedName>", i, quoted, ToColLetter(columns), rows);
                if (s.FreezeRow > 0) names.AppendFormat("<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"{0}\">{1}$1:${2}</definedName>", i, quoted, s.FreezeRow);
            }
            // Formula cells hold their results. A current calculation engine (calcId) then has nothing to
            // do, and Excel does not ask to save the workbook when it is closed.
            return XmlHeader + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"" + OfficeRelation + "\"><sheets>" + sheets + "</sheets>" +
                (names.Length == 0 ? "" : "<definedNames>" + names + "</definedNames>") + "<calcPr calcId=\"191029\"/></workbook>";
        }

        // =====================================================================
        // Styles
        // =====================================================================

        private static int IndexOf(List<string> list, string item)
        {
            int i = list.IndexOf(item);
            if (i >= 0) return i;
            list.Add(item);
            return list.Count - 1;
        }

        private static string Color(string element, string hex)
        {
            return "<" + element + " rgb=\"FF" + hex + "\"/>";
        }

        private static string List(string element, string item, List<string> list)
        {
            return "<" + element + " count=\"" + list.Count + "\"><" + item + ">" + string.Join("</" + item + "><" + item + ">", list.ToArray()) + "</" + item + "></" + element + ">";
        }

        private string BuildStylesXml()
        {
            List<string> formats = new List<string>(), fonts = new List<string>(), borders = new List<string>();
            List<string> fills = new List<string> { "<patternFill patternType=\"none\"/>", "<patternFill patternType=\"gray125\"/>" }; // Excel expects these two
            StringBuilder cells = new StringBuilder();
            foreach (XlsxStyle s in XlsxStyle.All)
            {
                string side = s.Border == null ? "/>" : " style=\"thin\">" + Color("color", s.Border) + "</";
                string border = "";
                foreach (string name in new string[] { "left", "right", "top", "bottom" }) border += "<" + name + side + (s.Border == null ? "" : name + ">");
                cells.AppendFormat("<xf numFmtId=\"{0}\" fontId=\"{1}\" fillId=\"{2}\" borderId=\"{3}\" xfId=\"0\" applyNumberFormat=\"1\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\">",
                    s.Format == null ? 0 : 164 + IndexOf(formats, s.Format),
                    IndexOf(fonts, (s.Bold ? "<b/>" : "") + (s.Underline ? "<u/>" : "") + "<sz val=\"" + s.Size.ToString(CultureInfo.InvariantCulture) + "\"/>" + Color("color", s.Color) + "<name val=\"" + EscapeXmlAttr(_fontName) + "\"/>"),
                    s.Fill == null ? 0 : IndexOf(fills, "<patternFill patternType=\"solid\">" + Color("fgColor", s.Fill) + "</patternFill>"),
                    IndexOf(borders, border + "<diagonal/>"));
                cells.Append("<alignment" + (s.Align == null ? "" : " horizontal=\"" + s.Align + "\"") + " vertical=\"center\"" + (s.Wrap ? " wrapText=\"1\"" : "") + "/></xf>");
            }
            StringBuilder numbers = new StringBuilder("<numFmts count=\"" + formats.Count + "\">");
            for (int i = 0; i < formats.Count; i++) numbers.Append("<numFmt numFmtId=\"" + (164 + i) + "\" formatCode=\"" + EscapeXmlAttr(formats[i]) + "\"/>");
            return XmlHeader + "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" + numbers + "</numFmts>" +
                List("fonts", "font", fonts) + List("fills", "fill", fills) + List("borders", "border", borders) +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                "<cellXfs count=\"" + XlsxStyle.All.Length + "\">" + cells + "</cellXfs>" +
                "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles><dxfs count=\"0\"/></styleSheet>";
        }

        // =====================================================================
        // Worksheet
        // =====================================================================

        private static void WriteWorksheetXml(TextWriter w, XlsxSheet sheet, int number)
        {
            int row = 0, lastRow, lastCol;
            sheet.GetExtent(out lastRow, out lastCol);
            sheet.ApplyFittedHeights();
            sheet.AddPageBreaks(lastRow, lastCol);
            w.Write(XmlHeader + "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"" + OfficeRelation + "\"><sheetPr>");
            if (IsRgbHex(sheet.TabColorHex)) w.Write(Color("tabColor", RgbHex(sheet.TabColorHex)));
            w.Write("<pageSetUpPr fitToPage=\"1\"/></sheetPr><sheetViews><sheetView showGridLines=\"0\" workbookViewId=\"0\">");
            if (sheet.FreezeRow > 0 || sheet.FreezeCol > 0)
            {
                string topLeft = ToCellRef(sheet.FreezeRow + 1, sheet.FreezeCol + 1);
                string pane = sheet.FreezeRow == 0 ? "topRight" : sheet.FreezeCol == 0 ? "bottomLeft" : "bottomRight";
                w.Write("<pane");
                if (sheet.FreezeCol > 0) w.Write(" xSplit=\"" + sheet.FreezeCol + "\"");
                if (sheet.FreezeRow > 0) w.Write(" ySplit=\"" + sheet.FreezeRow + "\"");
                w.Write(string.Format(" topLeftCell=\"{0}\" activePane=\"{1}\" state=\"frozen\"/><selection pane=\"{1}\" activeCell=\"{0}\" sqref=\"{0}\"/>", topLeft, pane));
            }
            w.Write(string.Format(CultureInfo.InvariantCulture, "</sheetView></sheetViews><sheetFormatPr defaultRowHeight=\"{0:0.##}\" customHeight=\"1\"/>", sheet.DefaultRowHeight));

            if (sheet.ColumnWidths.Count > 0)
            {
                w.Write("<cols>");
                List<int> columns = new List<int>(sheet.ColumnWidths.Keys);
                columns.Sort();
                foreach (int c in columns)
                    w.Write(string.Format(CultureInfo.InvariantCulture, "<col min=\"{0}\" max=\"{0}\" width=\"{1:0.##}\" customWidth=\"1\"/>", c, sheet.ColumnWidths[c]));
                w.Write("</cols>");
            }

            w.Write("<sheetData>");
            string rowText = "";
            foreach (XlsxCellEntry cell in sheet.SortedCells())
            {
                if (cell.Row != row)
                {
                    if (row > 0) w.Write("</row>");
                    row = cell.Row;
                    rowText = row.ToString(CultureInfo.InvariantCulture);
                    w.Write("<row r=\"" + rowText);
                    double height;
                    if (sheet.RowHeights.TryGetValue(row, out height)) w.Write("\" ht=\"" + height.ToString("0.##", CultureInfo.InvariantCulture) + "\" customHeight=\"1");
                    w.Write("\">");
                }
                w.Write("<c r=\"");
                w.Write(ToColLetter(cell.Col));
                w.Write(rowText);
                w.Write("\" s=\"");
                w.Write(((int)cell.Style).ToString(CultureInfo.InvariantCulture));
                WriteValue(w, cell);
            }
            if (row > 0) w.Write("</row>");
            w.Write("</sheetData>");

            if (!string.IsNullOrEmpty(sheet.AutoFilterRange)) w.Write("<autoFilter ref=\"" + sheet.AutoFilterRange + "\"/>");
            if (sheet.MergedRanges.Count > 0)
            {
                w.Write("<mergeCells count=\"" + sheet.MergedRanges.Count + "\">");
                foreach (string range in sheet.MergedRanges) w.Write("<mergeCell ref=\"" + range + "\"/>");
                w.Write("</mergeCells>");
            }
            for (int i = 0; i < sheet.DataBars.Count; i++)
                w.Write("<conditionalFormatting sqref=\"" + sheet.DataBars[i] + "\"><cfRule type=\"dataBar\" priority=\"" + (i + 1) + "\"><dataBar><cfvo type=\"min\"/><cfvo type=\"max\"/>" + Color("color", BarColor) +
                    "</dataBar><extLst><ext xmlns:x14=\"" + Office2010 + "\" uri=\"{B025F937-C7B1-47D3-B67F-A62EFF666E3E}\"><x14:id>" + BarId(number, i) + "</x14:id></ext></extLst></cfRule></conditionalFormatting>");
            if (sheet.Links.Count > 0)
            {
                w.Write("<hyperlinks>");
                foreach (KeyValuePair<string, string> link in sheet.Links) w.Write("<hyperlink ref=\"" + link.Key + "\" location=\"" + EscapeXmlAttr(link.Value) + "\"/>");
                w.Write("</hyperlinks>");
            }

            // A4, one page wide, with the name of the sheet and the page number below. AddPageBreaks counts on these margins.
            w.Write("<pageMargins left=\"0.4\" right=\"0.4\" top=\"0.4\" bottom=\"0.6\" header=\"0.2\" footer=\"0.3\"/><pageSetup paperSize=\"9\" orientation=\"" +
                (sheet.GridPx > 0 ? "portrait" : "landscape") + "\" fitToWidth=\"1\" fitToHeight=\"0\"/><headerFooter><oddFooter>&amp;L&amp;A&amp;R&amp;P / &amp;N</oddFooter></headerFooter>");
            if (sheet.PageBreaks.Count > 0)
            {
                w.Write(string.Format("<rowBreaks count=\"{0}\" manualBreakCount=\"{0}\">", sheet.PageBreaks.Count));
                foreach (int last in sheet.PageBreaks) w.Write("<brk id=\"" + last + "\" max=\"16383\" man=\"1\"/>");
                w.Write("</rowBreaks>");
            }
            // Numbers with a sign or unit are text on purpose and need no warning triangle.
            w.Write("<ignoredErrors><ignoredError sqref=\"A1:" + ToCellRef(lastRow, lastCol) + "\" numberStoredAsText=\"1\"/></ignoredErrors>");
            if (sheet.HasDrawing) w.Write("<drawing r:id=\"rId1\"/>");
            WriteDataBarExtension(w, sheet, number);
            w.Write("</worksheet>");
        }

        // The remaining attributes, the value and the end of a cell. Numbers stay numbers, all else is text.
        private static void WriteValue(TextWriter w, XlsxCellEntry cell)
        {
            object value = cell.Value;
            if (value is bool) value = (bool)value ? "YES" : "NO";
            TypeCode type = Type.GetTypeCode(value == null ? null : value.GetType());
            bool number = type >= TypeCode.SByte && type <= TypeCode.Decimal;
            if (type == TypeCode.Double || type == TypeCode.Single)
            {
                double d = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                if (double.IsNaN(d) || double.IsInfinity(d)) d = 0;
                value = d.ToString("R", CultureInfo.InvariantCulture);
            }
            if (value == null && cell.Formula == null)
            {
                w.Write("\"/>");
                return;
            }
            string text = Convert.ToString(value, CultureInfo.InvariantCulture);
            if (cell.Formula != null)
            {
                w.Write((number ? "\"><f>" : "\" t=\"str\"><f>") + EscapeXmlText(cell.Formula.TrimStart('=')) + "</f><v>" + EscapeXmlText(text) + "</v></c>");
                return;
            }
            w.Write(number ? "\"><v>" : "\" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
            w.Write(EscapeCleanXmlText(CleanXmlString(text)));
            w.Write(number ? "</v></c>" : "</t></is></c>");
        }

        private const string Office2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string BarColor = "C2C2C2";

        private static string BarId(int sheet, int bar)
        {
            // Not "{1:X6}}}": .NET Framework reads the closing braces as a part of the number format.
            return "{4A484454-0000-4000-8000-" + sheet.ToString("X6", CultureInfo.InvariantCulture) + bar.ToString("X6", CultureInfo.InvariantCulture) + "}";
        }

        // Plain bars that start at zero and point to the left for negative numbers need Excel 2010 or
        // later. Older versions show the simple form written before.
        private static void WriteDataBarExtension(TextWriter w, XlsxSheet sheet, int number)
        {
            if (sheet.DataBars.Count == 0) return;
            w.Write("<extLst><ext xmlns:x14=\"" + Office2010 + "\" uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\"><x14:conditionalFormattings>");
            for (int i = 0; i < sheet.DataBars.Count; i++)
                w.Write("<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:cfRule type=\"dataBar\" id=\"" + BarId(number, i) +
                    "\"><x14:dataBar minLength=\"0\" maxLength=\"100\" gradient=\"0\"><x14:cfvo type=\"autoMin\"/><x14:cfvo type=\"autoMax\"/>" + Color("x14:negativeFillColor", ReportColor.Grid) + Color("x14:axisColor", "8C8C8C") +
                    "</x14:dataBar></x14:cfRule><xm:sqref>" + sheet.DataBars[i] + "</xm:sqref></x14:conditionalFormatting>");
            w.Write("</x14:conditionalFormattings></ext></extLst>");
        }

        internal static bool IsRgbHex(string hex)
        {
            return hex != null && RgbHexRegex.IsMatch(hex);
        }

        // RRGGBB, without the # or the leading transparency of AARRGGBB.
        internal static string RgbHex(string hex)
        {
            return hex.Substring(hex.Length - 6).ToUpperInvariant();
        }
    }
}
