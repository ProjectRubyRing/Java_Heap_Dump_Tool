using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Pure .NET 4.5+ OpenXML (.xlsx) Writer (C# 5.0, Zero External Dependencies)
    // Used as -ExcelEngine OpenXml fallback & CI verification engine.
    // =========================================================================

    public enum XlsxCellStyle
    {
        Normal = 0,
        Title = 1,
        Subtitle = 2,
        SectionHeader = 3,
        TableHeader = 4,
        DataText = 5,
        DataTextWrap = 6,
        DataInt = 7,
        DataDecimal = 8,
        DataDeltaDecimal = 9,
        DataPercent = 10,
        DataCenter = 11,
        ZebraText = 12,
        ZebraTextWrap = 13,
        ZebraInt = 14,
        ZebraDecimal = 15,
        ZebraDeltaDecimal = 16,
        ZebraPercent = 17,
        ZebraCenter = 18,
        BadgeCritical = 19,
        BadgeHigh = 20,
        BadgeMedium = 21,
        BadgeLow = 22,
        BadgeInfo = 23,
        KpiLabel = 24,
        KpiValue = 25,
        KpiValueCritical = 26,
        KpiValueHigh = 27,
        KpiValueLow = 28,
        WarHighlight = 29,
        BoldLabel = 30,
        // Figure sheets
        Headline = 31,
        NoteText = 32,
        FigureTitle = 33,
        SameText = 34,
        ChangedText = 35,
        MissingText = 36,
        LinkText = 37,
        DataMb = 38,
        ChangedLabel = 39
    }

    public class XlsxCell
    {
        public int Row;
        public int Col;
        public object Value;
        public string Formula;
        public XlsxCellStyle Style;
    }

    public class XlsxChartSpec
    {
        public string Title;
        public string ChartType; // "line" or "bar"
        public int FromCol; // 0-based
        public int FromRow; // 0-based
        public int ToCol;
        public int ToRow;
        public string CategoryRangeFormula; // e.g. "'01_エグゼクティブサマリー'!$A$22:$A$25"
        public List<string> SeriesNames;
        public List<string> SeriesValueFormulas;
        public List<string> SeriesColorsHex;

        public XlsxChartSpec()
        {
            SeriesNames = new List<string>();
            SeriesValueFormulas = new List<string>();
            SeriesColorsHex = new List<string>();
        }
    }

    internal struct XlsxCellEntry
    {
        public long Key;
        public int Seq;
        public int Row;
        public int Col;
        public object Value;
        public string Formula;
        public XlsxCellStyle Style;
    }

    public class XlsxSheet
    {
        public string Name;
        public string TabColorHex;
        public int FreezeRow;
        public int FreezeCol;
        public string AutoFilterRange; // e.g. "A4:R104"
        public Dictionary<int, double> ColumnWidths;
        public Dictionary<int, double> RowHeights;
        public List<string> MergedRanges;
        public List<XlsxChartSpec> Charts;
        // Figure sheets have square cells of GridPx pixels and no gridlines.
        public int GridPx;
        public List<XlsxFigure> Figures;
        public List<int> PageBreaks;             // the last row of a printed page
        public Dictionary<string, string> Links; // cell -> location in this workbook
        internal bool HasDrawing { get { return Charts.Count > 0 || Figures.Count > 0; } }
        internal List<XlsxCellEntry> CellList;
        internal const XlsxCellStyle LastStyle = XlsxCellStyle.ChangedLabel;
        private long _lastCellKey;
        private bool _cellsSorted;
        private bool _hasDuplicates;

        public XlsxSheet(string name, string tabColorHex)
        {
            Name = SanitizeSheetName(name);
            TabColorHex = tabColorHex;
            ColumnWidths = new Dictionary<int, double>();
            RowHeights = new Dictionary<int, double>();
            MergedRanges = new List<string>();
            Charts = new List<XlsxChartSpec>();
            Figures = new List<XlsxFigure>();
            PageBreaks = new List<int>();
            Links = new Dictionary<string, string>();
            CellList = new List<XlsxCellEntry>(256);
            _lastCellKey = -1;
            _cellsSorted = true;
            _hasDuplicates = false;
        }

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

        private void AddEntry(int row, int col, object value, string formula, XlsxCellStyle style)
        {
            long key = ((long)row << 20) | (uint)col;
            int count = CellList.Count;
            if (count > 0)
            {
                if (key == _lastCellKey)
                {
                    XlsxCellEntry updated = CellList[count - 1];
                    updated.Value = value;
                    updated.Formula = formula;
                    updated.Style = style;
                    CellList[count - 1] = updated;
                    return;
                }
                if (key < _lastCellKey)
                {
                    _cellsSorted = false;
                    _hasDuplicates = true;
                }
            }
            CellList.Add(new XlsxCellEntry
            {
                Key = key,
                Seq = count,
                Row = row,
                Col = col,
                Value = value,
                Formula = formula,
                Style = style
            });
            if (_cellsSorted) _lastCellKey = key;
        }

        internal List<XlsxCellEntry> PrepareSortedCells()
        {
            if (_cellsSorted && !_hasDuplicates) return CellList;
            CellList.Sort(delegate(XlsxCellEntry a, XlsxCellEntry b)
            {
                int c = a.Key.CompareTo(b.Key);
                return c != 0 ? c : a.Seq.CompareTo(b.Seq);
            });
            int write = 0;
            int n = CellList.Count;
            for (int i = 0; i < n; i++)
            {
                if (i + 1 < n && CellList[i].Key == CellList[i + 1].Key) continue; // Keep last write
                CellList[write++] = CellList[i];
            }
            if (write < n) CellList.RemoveRange(write, n - write);
            _cellsSorted = true;
            _hasDuplicates = false;
            _lastCellKey = write > 0 ? CellList[write - 1].Key : -1;
            return CellList;
        }

        public void SetCell(int row, int col, object value, XlsxCellStyle style)
        {
            if (row < 1 || row > 1048576) throw new ArgumentOutOfRangeException("row");
            if (col < 1 || col > 16384) throw new ArgumentOutOfRangeException("col");
            if ((int)style < 0 || (int)style > (int)LastStyle) style = XlsxCellStyle.Normal;
            AddEntry(row, col, value, null, style);
        }

        public void SetFormula(int row, int col, string formula, XlsxCellStyle style)
        {
            if (row < 1 || row > 1048576) throw new ArgumentOutOfRangeException("row");
            if (col < 1 || col > 16384) throw new ArgumentOutOfRangeException("col");
            if ((int)style < 0 || (int)style > (int)LastStyle) style = XlsxCellStyle.Normal;
            AddEntry(row, col, null, formula, style);
        }

        public void SetColumnWidth(int col, double width)
        {
            ColumnWidths[col] = width;
        }

        public void SetRowHeight(int row, double height)
        {
            RowHeights[row] = height;
        }

        public void MergeCells(int r1, int c1, int r2, int c2)
        {
            MergedRanges.Add(OpenXmlWorkbookWriter.ToCellRef(r1, c1) + ":" + OpenXmlWorkbookWriter.ToCellRef(r2, c2));
        }
    }

    public sealed class OpenXmlWorkbookWriter
    {
        // Six fractional MB digits distinguish a one-byte change from zero in both Excel engines.
        public const string SizeFormat = "#,##0.00####";
        public const string SizeDeltaFormat = "+#,##0.00####;-#,##0.00####;0.00";
        private readonly List<XlsxSheet> _sheets = new List<XlsxSheet>();
        private readonly string _fontName;

        public OpenXmlWorkbookWriter(string fontName)
        {
            _fontName = string.IsNullOrEmpty(fontName) ? "Meiryo UI" : fontName;
        }

        public XlsxSheet AddSheet(string name, string tabColorHex)
        {
            XlsxSheet s = new XlsxSheet(name, tabColorHex);
            string baseName = s.Name;
            int suffix = 2;
            while (SheetNameExists(s.Name))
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

        private bool SheetNameExists(string name)
        {
            for (int i = 0; i < _sheets.Count; i++)
                if (string.Equals(_sheets[i].Name, name, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static readonly string[] ColLetterCache = BuildColLetterCache();
        private static readonly string[] StyleIdStrings = BuildStyleIdStrings();

        private static string[] BuildColLetterCache()
        {
            string[] arr = new string[257];
            char[] buf = new char[4];
            for (int col = 1; col <= 256; col++)
            {
                int c = col;
                int pos = 4;
                while (c > 0)
                {
                    int rem = (c - 1) % 26;
                    buf[--pos] = (char)('A' + rem);
                    c = (c - 1) / 26;
                }
                arr[col] = new string(buf, pos, 4 - pos);
            }
            return arr;
        }

        private static string[] BuildStyleIdStrings()
        {
            int count = (int)XlsxSheet.LastStyle + 1;
            string[] arr = new string[count];
            for (int i = 0; i < count; i++) arr[i] = i.ToString(CultureInfo.InvariantCulture);
            return arr;
        }

        public static string ToColLetter(int col)
        {
            if (col >= 1 && col <= 256) return ColLetterCache[col];
            StringBuilder sb = new StringBuilder();
            int c = col;
            while (c > 0)
            {
                int rem = (c - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                c = (c - 1) / 26;
            }
            return sb.ToString();
        }

        public static string ToCellRef(int row, int col)
        {
            return ToColLetter(col) + row.ToString(CultureInfo.InvariantCulture);
        }

        // Fast native normalization for Excel COM Value2 bulk writes (avoids PowerShell loop overhead).
        public static object[,] NormalizeComMatrix(object[,] matrix)
        {
            if (matrix == null) return null;
            int rows = matrix.GetLength(0);
            int cols = matrix.GetLength(1);
            object[,] clean = new object[rows, cols];
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    object v = matrix[r, c];
                    if (v == null) continue;
                    if (v is string || v is double || v is int || v is bool)
                    {
                        clean[r, c] = v;
                        continue;
                    }
                    if (v is long) { clean[r, c] = (double)(long)v; continue; }
                    if (v is float) { clean[r, c] = (double)(float)v; continue; }
                    if (v is decimal) { clean[r, c] = (double)(decimal)v; continue; }
                    if (v is ulong) { clean[r, c] = (double)(ulong)v; continue; }
                    if (v is uint) { clean[r, c] = (double)(uint)v; continue; }
                    if (v is short) { clean[r, c] = (int)(short)v; continue; }
                    if (v is ushort) { clean[r, c] = (int)(ushort)v; continue; }
                    if (v is byte) { clean[r, c] = (int)(byte)v; continue; }
                    if (v is sbyte) { clean[r, c] = (int)(sbyte)v; continue; }
                    if (v.GetType().FullName == "System.Management.Automation.PSObject")
                    {
                        System.Reflection.PropertyInfo pi = v.GetType().GetProperty("BaseObject");
                        if (pi != null) v = pi.GetValue(v, null);
                        if (v is long) v = (double)(long)v;
                        else if (v is ulong) v = (double)(ulong)v;
                        else if (v is float) v = (double)(float)v;
                        else if (v is decimal) v = (double)(decimal)v;
                        else if (v is uint) v = (double)(uint)v;
                        else if (v is short) v = (int)(short)v;
                        else if (v is ushort) v = (int)(ushort)v;
                        else if (v is byte) v = (int)(byte)v;
                        else if (v is sbyte) v = (int)(sbyte)v;
                    }
                    clean[r, c] = v;
                }
            }
            return clean;
        }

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

        public void Save(string outputPath)
        {
            string dir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            string tmpPath = outputPath + "." + Guid.NewGuid().ToString("N").Substring(0, 8) + ".tmp";
            bool moved = false;
            try
            {
                using (FileStream fs = new FileStream(tmpPath, FileMode.Create, FileAccess.Write))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteEntry(zip, "[Content_Types].xml", BuildContentTypesXml());
                WriteEntry(zip, "_rels/.rels", BuildRootRelsXml());
                WriteEntry(zip, "xl/workbook.xml", BuildWorkbookXml());
                WriteEntry(zip, "xl/_rels/workbook.xml.rels", BuildWorkbookRelsXml());
                WriteEntry(zip, "xl/styles.xml", BuildStylesXml());

                int chartCounter = 0;
                int drawingCounter = 0;
                for (int i = 0; i < _sheets.Count; i++)
                {
                    XlsxSheet sheet = _sheets[i];
                    int sheetNum = i + 1;
                    bool hasDrawing = sheet.HasDrawing;
                    int thisDrawingId = hasDrawing ? (++drawingCounter) : 0;

                    // The worksheet is written straight into its ZIP entry: a sheet with many
                    // long GC Root paths would otherwise exist twice more as a StringBuilder
                    // buffer and its finished string while the cells are still held.
                    ZipArchiveEntry sheetEntry = zip.CreateEntry(string.Format("xl/worksheets/sheet{0}.xml", sheetNum), CompressionLevel.Optimal);
                    using (StreamWriter sw = new StreamWriter(sheetEntry.Open(), new UTF8Encoding(false), 65536))
                    {
                        WriteWorksheetXml(sw, sheet, hasDrawing);
                    }

                    if (hasDrawing)
                    {
                        WriteEntry(zip, string.Format("xl/worksheets/_rels/sheet{0}.xml.rels", sheetNum),
                            BuildSheetRelsXml(thisDrawingId));

                        List<int> sheetChartIds = new List<int>();
                        for (int c = 0; c < sheet.Charts.Count; c++)
                        {
                            chartCounter++;
                            sheetChartIds.Add(chartCounter);
                            XlsxFigureChart figureChart = sheet.Charts[c] as XlsxFigureChart;
                            WriteEntry(zip, string.Format("xl/charts/chart{0}.xml", chartCounter),
                                figureChart != null ? OpenXmlDrawingWriter.BuildChartXml(figureChart, _fontName) : BuildChartXml(sheet.Charts[c]));
                        }
                        WriteEntry(zip, string.Format("xl/drawings/drawing{0}.xml", thisDrawingId),
                            BuildDrawingXml(sheet, _fontName));
                        WriteEntry(zip, string.Format("xl/drawings/_rels/drawing{0}.xml.rels", thisDrawingId),
                            BuildDrawingRelsXml(sheetChartIds));
                    }
                }
            }
                if (File.Exists(outputPath))
                    File.Replace(tmpPath, outputPath, null);
                else
                    File.Move(tmpPath, outputPath);
                moved = true;
            }
            finally
            {
                if (!moved && File.Exists(tmpPath))
                {
                    try { File.Delete(tmpPath); } catch { }
                }
            }
        }

        private static void WriteEntry(ZipArchive zip, string path, string content)
        {
            ZipArchiveEntry entry = zip.CreateEntry(path, CompressionLevel.Optimal);
            using (StreamWriter sw = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
            {
                sw.Write(content);
            }
        }

        private string BuildContentTypesXml()
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            sb.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
            sb.Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            sb.Append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
            sb.Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            int drawId = 0;
            int chartId = 0;
            for (int i = 0; i < _sheets.Count; i++)
            {
                sb.AppendFormat("<Override PartName=\"/xl/worksheets/sheet{0}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>", i + 1);
                if (_sheets[i].HasDrawing)
                {
                    drawId++;
                    sb.AppendFormat("<Override PartName=\"/xl/drawings/drawing{0}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>", drawId);
                    for (int c = 0; c < _sheets[i].Charts.Count; c++)
                    {
                        chartId++;
                        sb.AppendFormat("<Override PartName=\"/xl/charts/chart{0}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>", chartId);
                    }
                }
            }
            sb.Append("</Types>");
            return sb.ToString();
        }

        private static string BuildRootRelsXml()
        {
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                   "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                   "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                   "</Relationships>";
        }

        private string BuildWorkbookXml()
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            sb.Append("<sheets>");
            for (int i = 0; i < _sheets.Count; i++)
            {
                sb.AppendFormat("<sheet name=\"{0}\" sheetId=\"{1}\" r:id=\"rId{1}\"/>",
                    EscapeXmlAttr(_sheets[i].Name), i + 1);
            }
            sb.Append("</sheets><calcPr calcId=\"171027\" fullCalcOnLoad=\"1\"/></workbook>");
            return sb.ToString();
        }

        private string BuildWorkbookRelsXml()
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for (int i = 0; i < _sheets.Count; i++)
            {
                sb.AppendFormat("<Relationship Id=\"rId{0}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{0}.xml\"/>", i + 1);
            }
            sb.AppendFormat("<Relationship Id=\"rId{0}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>", _sheets.Count + 1);
            sb.Append("</Relationships>");
            return sb.ToString();
        }

        private string BuildStylesXml()
        {
            string f = EscapeXmlAttr(_fontName);
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");

            // Custom Number Formats
            sb.Append("<numFmts count=\"4\">");
            sb.Append("<numFmt numFmtId=\"164\" formatCode=\"#,##0\"/>");
            sb.Append("<numFmt numFmtId=\"165\" formatCode=\"" + SizeFormat + "\"/>");
            sb.Append("<numFmt numFmtId=\"166\" formatCode=\"" + SizeDeltaFormat + "\"/>");
            sb.Append("<numFmt numFmtId=\"167\" formatCode=\"0.0%\"/>");
            sb.Append("</numFmts>");

            // Fonts (0..14) - Monotone Palette
            sb.Append("<fonts count=\"15\">");
            sb.AppendFormat("<font><sz val=\"9.5\"/><color rgb=\"FF1F1F1F\"/><name val=\"{0}\"/></font>", f); // 0 Normal Charcoal
            sb.AppendFormat("<font><b/><sz val=\"15\"/><color rgb=\"FFFFFFFF\"/><name val=\"{0}\"/></font>", f); // 1 Title White
            sb.AppendFormat("<font><sz val=\"9.5\"/><color rgb=\"FFD4D4D4\"/><name val=\"{0}\"/></font>", f); // 2 Subtitle Silver
            sb.AppendFormat("<font><b/><sz val=\"11\"/><color rgb=\"FF171717\"/><name val=\"{0}\"/></font>", f); // 3 Section Dark Charcoal
            sb.AppendFormat("<font><b/><sz val=\"9.5\"/><color rgb=\"FFFFFFFF\"/><name val=\"{0}\"/></font>", f); // 4 Table Header White
            sb.AppendFormat("<font><b/><sz val=\"9.5\"/><color rgb=\"FFFFFFFF\"/><name val=\"{0}\"/></font>", f); // 5 Critical White (on #262626)
            sb.AppendFormat("<font><b/><sz val=\"9.5\"/><color rgb=\"FFFFFFFF\"/><name val=\"{0}\"/></font>", f); // 6 High White (on #595959)
            sb.AppendFormat("<font><b/><sz val=\"9.5\"/><color rgb=\"FF1F1F1F\"/><name val=\"{0}\"/></font>", f); // 7 Medium Charcoal (on #D4D4D4)
            sb.AppendFormat("<font><b/><sz val=\"9.5\"/><color rgb=\"FF404040\"/><name val=\"{0}\"/></font>", f); // 8 Low Dark Gray (on #EDEDED)
            sb.AppendFormat("<font><b/><sz val=\"14\"/><color rgb=\"FF171717\"/><name val=\"{0}\"/></font>", f); // 9 KPI Value Near-Black
            sb.AppendFormat("<font><b/><sz val=\"9.5\"/><color rgb=\"FF1F1F1F\"/><name val=\"{0}\"/></font>", f); // 10 Bold Label Charcoal
            sb.AppendFormat("<font><b/><sz val=\"12\"/><color rgb=\"FF191919\"/><name val=\"{0}\"/></font>", f); // 11 Headline
            sb.AppendFormat("<font><sz val=\"9.5\"/><color rgb=\"FF595959\"/><name val=\"{0}\"/></font>", f); // 12 Note Gray
            sb.AppendFormat("<font><sz val=\"9.5\"/><color rgb=\"FF737373\"/><name val=\"{0}\"/></font>", f); // 13 Unchanged Gray
            sb.AppendFormat("<font><u/><sz val=\"9.5\"/><color rgb=\"FF1F74D6\"/><name val=\"{0}\"/></font>", f); // 14 Link
            sb.Append("</fonts>");

            // Fills (0..12) - Monotone Palette, and one accent for changed values
            sb.Append("<fills count=\"13\">");
            sb.Append("<fill><patternFill patternType=\"none\"/></fill>"); // 0
            sb.Append("<fill><patternFill patternType=\"gray125\"/></fill>"); // 1
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1F1F1F\"/></patternFill></fill>"); // 2 Deep Charcoal Header
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFE5E5E5\"/></patternFill></fill>"); // 3 Neutral Light Gray Section
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFF7F7F7\"/></patternFill></fill>"); // 4 Zebra Off-White
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF262626\"/></patternFill></fill>"); // 5 Critical Inverted Charcoal
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF595959\"/></patternFill></fill>"); // 6 High Dark Slate Gray
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFD4D4D4\"/></patternFill></fill>"); // 7 Medium Neutral Gray
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFEDEDED\"/></patternFill></fill>"); // 8 Low Soft Gray
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFF5F5F5\"/></patternFill></fill>"); // 9 Info Subtle Gray
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFF5F5F5\"/></patternFill></fill>"); // 10 KPI Bg
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFEBEBEB\"/></patternFill></fill>"); // 11 WAR Highlight Gray
            sb.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFFDE6DA\"/></patternFill></fill>"); // 12 Changed value
            sb.Append("</fills>");

            // Borders (0..2) - Monotone Palette
            sb.Append("<borders count=\"3\">");
            sb.Append("<border><left/><right/><top/><bottom/><diagonal/></border>"); // 0 None
            sb.Append("<border><left style=\"thin\"><color rgb=\"FFD4D4D4\"/></left><right style=\"thin\"><color rgb=\"FFD4D4D4\"/></right><top style=\"thin\"><color rgb=\"FFD4D4D4\"/></top><bottom style=\"thin\"><color rgb=\"FFD4D4D4\"/></bottom><diagonal/></border>"); // 1 Thin Grid
            sb.Append("<border><left style=\"medium\"><color rgb=\"FF404040\"/></left><right style=\"medium\"><color rgb=\"FF404040\"/></right><top style=\"medium\"><color rgb=\"FF404040\"/></top><bottom style=\"medium\"><color rgb=\"FF404040\"/></bottom><diagonal/></border>"); // 2 KPI Box
            sb.Append("</borders>");

            sb.Append("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>");

            // CellXfs matching XlsxCellStyle enum 0..39
            sb.Append("<cellXfs count=\"40\">");
            sb.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"); // 0 Normal
            sb.Append("<xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>"); // 1 Title
            sb.Append("<xf numFmtId=\"0\" fontId=\"2\" fillId=\"2\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>"); // 2 Subtitle
            sb.Append("<xf numFmtId=\"0\" fontId=\"3\" fillId=\"3\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>"); // 3 SectionHeader
            sb.Append("<xf numFmtId=\"0\" fontId=\"4\" fillId=\"2\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 4 TableHeader
            sb.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>"); // 5 DataText
            sb.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 6 DataTextWrap
            sb.Append("<xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\" vertical=\"center\"/></xf>"); // 7 DataInt
            sb.Append("<xf numFmtId=\"165\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\" vertical=\"center\"/></xf>"); // 8 DataDecimal
            sb.Append("<xf numFmtId=\"166\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\" vertical=\"center\"/></xf>"); // 9 DataDeltaDecimal
            sb.Append("<xf numFmtId=\"167\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\" vertical=\"center\"/></xf>"); // 10 DataPercent
            sb.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"); // 11 DataCenter
            sb.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"4\" borderId=\"1\" xfId=\"0\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>"); // 12 ZebraText
            sb.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"4\" borderId=\"1\" xfId=\"0\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 13 ZebraTextWrap
            sb.Append("<xf numFmtId=\"164\" fontId=\"0\" fillId=\"4\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\" vertical=\"center\"/></xf>"); // 14 ZebraInt
            sb.Append("<xf numFmtId=\"165\" fontId=\"0\" fillId=\"4\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\" vertical=\"center\"/></xf>"); // 15 ZebraDecimal
            sb.Append("<xf numFmtId=\"166\" fontId=\"0\" fillId=\"4\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\" vertical=\"center\"/></xf>"); // 16 ZebraDeltaDecimal
            sb.Append("<xf numFmtId=\"167\" fontId=\"0\" fillId=\"4\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\" vertical=\"center\"/></xf>"); // 17 ZebraPercent
            sb.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"4\" borderId=\"1\" xfId=\"0\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"); // 18 ZebraCenter
            sb.Append("<xf numFmtId=\"0\" fontId=\"5\" fillId=\"5\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"); // 19 BadgeCritical
            sb.Append("<xf numFmtId=\"0\" fontId=\"6\" fillId=\"6\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"); // 20 BadgeHigh
            sb.Append("<xf numFmtId=\"0\" fontId=\"7\" fillId=\"7\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"); // 21 BadgeMedium
            sb.Append("<xf numFmtId=\"0\" fontId=\"8\" fillId=\"8\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"); // 22 BadgeLow
            sb.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"9\" borderId=\"1\" xfId=\"0\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"); // 23 BadgeInfo
            sb.Append("<xf numFmtId=\"0\" fontId=\"10\" fillId=\"3\" borderId=\"2\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"); // 24 KpiLabel
            sb.Append("<xf numFmtId=\"0\" fontId=\"9\" fillId=\"10\" borderId=\"2\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 25 KpiValue
            sb.Append("<xf numFmtId=\"0\" fontId=\"5\" fillId=\"5\" borderId=\"2\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 26 KpiValueCritical
            sb.Append("<xf numFmtId=\"0\" fontId=\"6\" fillId=\"6\" borderId=\"2\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 27 KpiValueHigh
            sb.Append("<xf numFmtId=\"0\" fontId=\"8\" fillId=\"8\" borderId=\"2\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 28 KpiValueLow
            sb.Append("<xf numFmtId=\"0\" fontId=\"10\" fillId=\"11\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>"); // 29 WarHighlight
            sb.Append("<xf numFmtId=\"0\" fontId=\"10\" fillId=\"4\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>"); // 30 BoldLabel
            sb.Append("<xf numFmtId=\"0\" fontId=\"11\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 31 Headline
            sb.Append("<xf numFmtId=\"0\" fontId=\"12\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 32 NoteText
            sb.Append("<xf numFmtId=\"0\" fontId=\"3\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>"); // 33 FigureTitle
            sb.Append("<xf numFmtId=\"0\" fontId=\"13\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 34 SameText
            sb.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"12\" borderId=\"1\" xfId=\"0\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 35 ChangedText
            sb.Append("<xf numFmtId=\"0\" fontId=\"13\" fillId=\"9\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 36 MissingText
            sb.Append("<xf numFmtId=\"0\" fontId=\"14\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\" wrapText=\"1\"/></xf>"); // 37 LinkText
            sb.Append("<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\" vertical=\"center\"/></xf>"); // 38 DataMb
            sb.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"12\" borderId=\"1\" xfId=\"0\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"); // 39 ChangedLabel
            sb.Append("</cellXfs>");
            sb.Append("<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>");
            sb.Append("<dxfs count=\"0\"/>");

            sb.Append("</styleSheet>");
            return sb.ToString();
        }

        // Emits exactly the characters the former StringBuilder version produced.
        private static void WriteWorksheetXml(TextWriter w, XlsxSheet sheet, bool hasDrawing)
        {
            w.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            w.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");

            if (!string.IsNullOrEmpty(sheet.TabColorHex))
            {
                string rgb = sheet.TabColorHex.TrimStart('#');
                if (rgb.Length == 6) rgb = "FF" + rgb;
                if (IsValidRgbHex(rgb))
                {
                    w.Write(string.Format("<sheetPr><tabColor rgb=\"{0}\"/><pageSetUpPr fitToPage=\"1\"/></sheetPr>", rgb));
                }
                else
                {
                    w.Write("<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>");
                }
            }
            else
            {
                w.Write("<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>");
            }

            w.Write(sheet.GridPx > 0 ? "<sheetViews><sheetView showGridLines=\"0\" workbookViewId=\"0\">" : "<sheetViews><sheetView workbookViewId=\"0\">");
            if (sheet.FreezeRow > 0 || sheet.FreezeCol > 0)
            {
                string topLeft = ToCellRef(sheet.FreezeRow + 1, sheet.FreezeCol + 1);
                string activePane = (sheet.FreezeRow > 0 && sheet.FreezeCol > 0) ? "bottomRight"
                                  : (sheet.FreezeCol > 0 ? "topRight" : "bottomLeft");
                w.Write("<pane");
                if (sheet.FreezeCol > 0) w.Write(string.Format(" xSplit=\"{0}\"", sheet.FreezeCol));
                if (sheet.FreezeRow > 0) w.Write(string.Format(" ySplit=\"{0}\"", sheet.FreezeRow));
                w.Write(string.Format(" topLeftCell=\"{0}\" activePane=\"{1}\" state=\"frozen\"/>", topLeft, activePane));
                w.Write(string.Format("<selection pane=\"{0}\" activeCell=\"{1}\" sqref=\"{1}\"/>", activePane, topLeft));
            }
            w.Write("</sheetView></sheetViews>");
            if (sheet.GridPx > 0)
                w.Write(string.Format(CultureInfo.InvariantCulture, "<sheetFormatPr defaultRowHeight=\"{0:0.##}\" customHeight=\"1\"/>", sheet.GridPx * 0.75));

            if (sheet.ColumnWidths.Count > 0)
            {
                w.Write("<cols>");
                List<int> colKeys = new List<int>(sheet.ColumnWidths.Keys);
                colKeys.Sort();
                for (int i = 0; i < colKeys.Count; i++)
                {
                    int c = colKeys[i];
                    w.Write(string.Format(CultureInfo.InvariantCulture,
                        "<col min=\"{0}\" max=\"{0}\" width=\"{1:0.##}\" customWidth=\"1\"/>", c, sheet.ColumnWidths[c]));
                }
                w.Write("</cols>");
            }

            w.Write("<sheetData>");
            List<XlsxCellEntry> cells = sheet.PrepareSortedCells();
            int cellCount = cells.Count;
            int currentRow = -1;
            string currentRowStr = "";
            for (int i = 0; i < cellCount; i++)
            {
                XlsxCellEntry cell = cells[i];
                if (cell.Row != currentRow)
                {
                    if (currentRow != -1) w.Write("</row>");
                    currentRow = cell.Row;
                    currentRowStr = currentRow.ToString(CultureInfo.InvariantCulture);
                    double rh;
                    if (sheet.RowHeights.TryGetValue(currentRow, out rh))
                    {
                        w.Write("<row r=\"");
                        w.Write(currentRowStr);
                        w.Write("\" ht=\"");
                        w.Write(rh.ToString("0.##", CultureInfo.InvariantCulture));
                        w.Write("\" customHeight=\"1\">");
                    }
                    else
                    {
                        w.Write("<row r=\"");
                        w.Write(currentRowStr);
                        w.Write("\">");
                    }
                }

                int styleId = (int)cell.Style;
                string styleStr = (styleId >= 0 && styleId < StyleIdStrings.Length)
                    ? StyleIdStrings[styleId]
                    : styleId.ToString(CultureInfo.InvariantCulture);

                w.Write("<c r=\"");
                w.Write(ToColLetter(cell.Col));
                w.Write(currentRowStr);
                w.Write("\" s=\"");
                w.Write(styleStr);

                if (!string.IsNullOrEmpty(cell.Formula))
                {
                    w.Write("\"><f>");
                    w.Write(EscapeXmlText(cell.Formula.TrimStart('=')));
                    w.Write("</f></c>");
                }
                else if (cell.Value == null)
                {
                    w.Write("\"/>");
                }
                else
                {
                    object val = cell.Value;
                    string strVal = val as string;
                    if (strVal != null)
                    {
                        string txt = CleanXmlString(strVal);
                        w.Write("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
                        w.Write(EscapeCleanXmlText(txt));
                        w.Write("</t></is></c>");
                    }
                    else if (val is double)
                    {
                        double dv = (double)val;
                        if (double.IsNaN(dv) || double.IsInfinity(dv)) dv = 0.0;
                        w.Write("\"><v>");
                        w.Write(dv.ToString(CultureInfo.InvariantCulture));
                        w.Write("</v></c>");
                    }
                    else if (val is long)
                    {
                        w.Write("\"><v>");
                        w.Write(((long)val).ToString(CultureInfo.InvariantCulture));
                        w.Write("</v></c>");
                    }
                    else if (val is int)
                    {
                        w.Write("\"><v>");
                        w.Write(((int)val).ToString(CultureInfo.InvariantCulture));
                        w.Write("</v></c>");
                    }
                    else if (val is float)
                    {
                        double dv = (float)val;
                        if (double.IsNaN(dv) || double.IsInfinity(dv)) dv = 0.0;
                        w.Write("\"><v>");
                        w.Write(dv.ToString(CultureInfo.InvariantCulture));
                        w.Write("</v></c>");
                    }
                    else if (val is short || val is ushort || val is uint || val is ulong || val is byte || val is sbyte || val is decimal)
                    {
                        w.Write("\"><v>");
                        w.Write(Convert.ToString(val, CultureInfo.InvariantCulture));
                        w.Write("</v></c>");
                    }
                    else if (val is bool)
                    {
                        w.Write("\" t=\"inlineStr\"><is><t>");
                        w.Write(((bool)val) ? "YES" : "NO");
                        w.Write("</t></is></c>");
                    }
                    else
                    {
                        string txt = CleanXmlString(Convert.ToString(val, CultureInfo.InvariantCulture));
                        w.Write("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
                        w.Write(EscapeCleanXmlText(txt));
                        w.Write("</t></is></c>");
                    }
                }
            }
            if (currentRow != -1) w.Write("</row>");
            w.Write("</sheetData>");

            if (!string.IsNullOrEmpty(sheet.AutoFilterRange))
                w.Write(string.Format("<autoFilter ref=\"{0}\"/>", sheet.AutoFilterRange));

            if (sheet.MergedRanges.Count > 0)
            {
                w.Write(string.Format("<mergeCells count=\"{0}\">", sheet.MergedRanges.Count));
                for (int i = 0; i < sheet.MergedRanges.Count; i++)
                    w.Write(string.Format("<mergeCell ref=\"{0}\"/>", sheet.MergedRanges[i]));
                w.Write("</mergeCells>");
            }

            if (sheet.Links.Count > 0)
            {
                w.Write("<hyperlinks>");
                foreach (KeyValuePair<string, string> link in sheet.Links)
                    w.Write(string.Format("<hyperlink ref=\"{0}\" location=\"{1}\"/>", link.Key, EscapeXmlAttr(link.Value)));
                w.Write("</hyperlinks>");
            }

            if (sheet.GridPx > 0)
                w.Write("<pageMargins left=\"0.4\" right=\"0.4\" top=\"0.4\" bottom=\"0.4\" header=\"0.2\" footer=\"0.2\"/><pageSetup paperSize=\"9\" orientation=\"portrait\" fitToWidth=\"1\" fitToHeight=\"0\"/>");
            else
                w.Write("<pageSetup orientation=\"landscape\" fitToWidth=\"1\" fitToHeight=\"0\"/>");

            if (sheet.PageBreaks.Count > 0)
            {
                w.Write(string.Format("<rowBreaks count=\"{0}\" manualBreakCount=\"{0}\">", sheet.PageBreaks.Count));
                foreach (int row in sheet.PageBreaks) w.Write(string.Format("<brk id=\"{0}\" max=\"16383\" man=\"1\"/>", row));
                w.Write("</rowBreaks>");
            }

            if (hasDrawing)
                w.Write("<drawing r:id=\"rId1\"/>");

            w.Write("</worksheet>");
        }

        private static string BuildSheetRelsXml(int drawingId)
        {
            return string.Format(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing{0}.xml\"/>" +
                "</Relationships>", drawingId);
        }

        private static string BuildDrawingXml(XlsxSheet sheet, string font)
        {
            List<XlsxChartSpec> charts = sheet.Charts;
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">");
            for (int i = 0; i < charts.Count; i++)
            {
                XlsxChartSpec ch = charts[i];
                sb.Append("<xdr:twoCellAnchor>");
                sb.AppendFormat("<xdr:from><xdr:col>{0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>", ch.FromCol, ch.FromRow);
                sb.AppendFormat("<xdr:to><xdr:col>{0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>", ch.ToCol, ch.ToRow);
                sb.Append("<xdr:graphicFrame macro=\"\">");
                XlsxFigureChart figureChart = ch as XlsxFigureChart;
                sb.AppendFormat("<xdr:nvGraphicFramePr><xdr:cNvPr id=\"{0}\" name=\"Chart {0}\"{1}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>", i + 2,
                    figureChart == null ? "" : " descr=\"" + EscapeXmlAttr(figureChart.Description) + "\"");
                sb.Append("<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>");
                sb.Append("<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">");
                sb.AppendFormat("<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId{0}\"/>", i + 1);
                sb.Append("</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>");
            }
            int id = charts.Count + 2;
            foreach (XlsxFigure figure in sheet.Figures) OpenXmlDrawingWriter.AppendFigure(sb, figure, sheet.GridPx, font, ref id);
            sb.Append("</xdr:wsDr>");
            return sb.ToString();
        }

        private static string BuildDrawingRelsXml(List<int> chartIds)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for (int i = 0; i < chartIds.Count; i++)
            {
                sb.AppendFormat("<Relationship Id=\"rId{0}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart{1}.xml\"/>", i + 1, chartIds[i]);
            }
            sb.Append("</Relationships>");
            return sb.ToString();
        }

        private static string BuildChartXml(XlsxChartSpec spec)
        {
            string[] defaultPalette = new string[] { "1F1F1F", "666666", "A3A3A3", "404040", "8C8C8C" };
            bool isBar = string.Equals(spec.ChartType, "bar", StringComparison.OrdinalIgnoreCase);

            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">");
            sb.Append("<c:chart>");
            sb.Append("<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"ja-JP\" sz=\"1100\" b=\"1\"/><a:t>");
            sb.Append(EscapeXmlText(spec.Title ?? "Chart"));
            sb.Append("</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>");
            sb.Append("<c:plotArea><c:layout/>");

            if (isBar)
            {
                sb.Append("<c:barChart><c:barDir val=\"bar\"/><c:grouping val=\"clustered\"/>");
            }
            else
            {
                sb.Append("<c:lineChart><c:grouping val=\"standard\"/>");
            }

            for (int s = 0; s < spec.SeriesValueFormulas.Count; s++)
            {
                string color = (spec.SeriesColorsHex != null && s < spec.SeriesColorsHex.Count && !string.IsNullOrEmpty(spec.SeriesColorsHex[s]))
                    ? spec.SeriesColorsHex[s].TrimStart('#')
                    : defaultPalette[s % defaultPalette.Length];
                if (!IsValidRgbHex(color)) color = defaultPalette[s % defaultPalette.Length];
                else if (color.Length == 8) color = color.Substring(2); // DrawingML srgbClr is RRGGBB, not ARGB.
                string sName = (spec.SeriesNames != null && s < spec.SeriesNames.Count) ? spec.SeriesNames[s] : ("Series " + (s + 1));

                sb.AppendFormat("<c:ser><c:idx val=\"{0}\"/><c:order val=\"{0}\"/>", s);
                sb.AppendFormat("<c:tx><c:v>{0}</c:v></c:tx>", EscapeXmlText(sName));
                if (isBar)
                    sb.AppendFormat("<c:spPr><a:solidFill><a:srgbClr val=\"{0}\"/></a:solidFill></c:spPr>", color);
                else
                    sb.AppendFormat("<c:spPr><a:ln w=\"25400\"><a:solidFill><a:srgbClr val=\"{0}\"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val=\"circle\"/><c:size val=\"6\"/></c:marker>", color);

                sb.AppendFormat("<c:cat><c:strRef><c:f>{0}</c:f></c:strRef></c:cat>", EscapeXmlText(spec.CategoryRangeFormula));
                sb.AppendFormat("<c:val><c:numRef><c:f>{0}</c:f></c:numRef></c:val>", EscapeXmlText(spec.SeriesValueFormulas[s]));
                sb.Append("</c:ser>");
            }

            sb.Append("<c:axId val=\"1001\"/><c:axId val=\"1002\"/>");
            sb.Append(isBar ? "</c:barChart>" : "</c:lineChart>");

            sb.Append("<c:catAx><c:axId val=\"1001\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/>");
            sb.AppendFormat("<c:axPos val=\"{0}\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"1002\"/><c:crosses val=\"autoZero\"/></c:catAx>", isBar ? "l" : "b");
            sb.Append("<c:valAx><c:axId val=\"1002\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/>");
            sb.AppendFormat("<c:axPos val=\"{0}\"/><c:majorGridlines/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"1001\"/><c:crosses val=\"autoZero\"/></c:valAx>", isBar ? "b" : "l");

            sb.Append("</c:plotArea>");
            sb.Append("<c:legend><c:legendPos val=\"b\"/><c:overlay val=\"0\"/></c:legend>");
            sb.Append("<c:plotVisOnly val=\"1\"/></c:chart></c:chartSpace>");
            return sb.ToString();
        }

        private static bool IsValidRgbHex(string rgb)
        {
            if (string.IsNullOrEmpty(rgb)) return false;
            if (rgb.Length != 6 && rgb.Length != 8) return false;
            for (int k = 0; k < rgb.Length; k++)
            {
                char ch = rgb[k];
                bool hex = (ch >= '0' && ch <= '9') || (ch >= 'a' && ch <= 'f') || (ch >= 'A' && ch <= 'F');
                if (!hex) return false;
            }
            return true;
        }

        internal static string EscapeXmlText(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return EscapeCleanXmlText(CleanXmlString(s, 0));
        }

        private static string EscapeCleanXmlText(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            // Most cell values contain none of these characters; skip the three Replace copies then.
            if (s.IndexOfAny(XmlSpecialChars) < 0) return s;
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");
        }

        private static readonly char[] XmlSpecialChars = { '&', '<', '>' };

        internal static string EscapeXmlAttr(string s)
        {
            return EscapeXmlText(s).Replace("\"", "&quot;").Replace("'", "&apos;");
        }
    }
}
