using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Layout of the figure sheets: square cells of 20 px, tables in merged cells,
    // and figures and charts between them.
    // =========================================================================

    internal static class FigureColor
    {
        public const string Ink = "191919";
        public const string Muted = "666666";
        public const string White = "FFFFFF";
        public const string Soft = "F5F5F5";
        public const string Line = "C2C2C2";
        public const string Released = "D4D4D4";
        // Growth, new data and changed values. Always written out in words as well.
        public const string Accent = "F47230";
        public const string AccentSoft = "FDE6DA";
        // One hue from light to dark for the order of the dumps.
        public static readonly string[] Phase = { "84B9F3", "1F74D6", "0E3D7E" };
        public static readonly string[] PhaseText = { Ink, White, White };
    }

    // Meiryo UI has the Latin letters of Verdana. Japanese letters are at most as wide as assumed here.
    internal static class FigureText
    {
        // 1/1000 of the font size, 'A' to 'Z' and 'a' to 'z'.
        private static readonly int[] Upper = { 684, 686, 698, 771, 632, 575, 775, 751, 421, 455, 693, 557, 843, 748, 787, 603, 787, 695, 684, 616, 732, 684, 989, 685, 615, 685 };
        private static readonly int[] Lower = { 601, 623, 521, 623, 596, 352, 623, 633, 274, 344, 592, 274, 973, 633, 607, 623, 623, 427, 521, 394, 633, 592, 818, 592, 592, 525 };

        private static int Letter(char c)
        {
            if (c >= 'a' && c <= 'z') return Lower[c - 'a'];
            if (c >= 'A' && c <= 'Z') return Upper[c - 'A'];
            if (c >= '\u2000') return c >= '\uFF61' && c <= '\uFF9F' ? 600 : 1000;
            if (" .,".IndexOf(c) >= 0) return 364;
            if (":;()[]-/|\"'!".IndexOf(c) >= 0) return 459;
            return "=+<>#~&^%@×±".IndexOf(c) >= 0 ? 1000 : 636;
        }

        public static double Width(string text, double size, bool bold)
        {
            int sum = 0;
            foreach (char c in text ?? "") sum += Letter(c);
            return sum * size / 750 * (bold ? 1.12 : 1.0);
        }

        // Cut the text so that it fits into the given number of pixels.
        public static string Fit(string text, double width, double size, bool bold)
        {
            if (string.IsNullOrEmpty(text) || Width(text, size, bold) <= width) return text ?? "";
            double rest = width - Width("…", size, bold);
            int keep = 0;
            while (keep < text.Length && (rest -= Width(text.Substring(keep, 1), size, bold)) >= 0) keep++;
            if (keep > 0 && char.IsHighSurrogate(text[keep - 1])) keep--;
            return text.Substring(0, keep) + "…";
        }

        // A nested class keeps its own name, which says more than that of the enclosing class.
        public static string FitClass(string name, double width, double size, bool bold)
        {
            int nested = (name ?? "").LastIndexOf('$');
            return nested > 0 && Width(name, size, bold) > width ? Fit("…" + name.Substring(nested), width, size, bold) : Fit(name, width, size, bold);
        }

        // A cut number would be a wrong number: 1,234,567 becomes 123.5万.
        public static string Count(long value, double width, double size, bool bold)
        {
            string text = SuspectDeepDiveResult.Number(value);
            if (Width(text, size, bold) <= width || Math.Abs(value) < 10000) return text;
            return Math.Abs(value) >= 100000000 ? (value / 1e8).ToString("#,##0.0", CultureInfo.InvariantCulture) + "億"
                : (value / 1e4).ToString("#,##0.0", CultureInfo.InvariantCulture) + "万";
        }

        public static int Lines(string text, double width, double size, bool bold)
        {
            int lines = 0;
            foreach (string line in (text ?? "").Split('\n')) lines += Math.Max(1, (int)Math.Ceiling(Width(line, size, bold) / width));
            return lines;
        }
    }

    internal sealed class FigureColumn
    {
        public readonly string Header;
        public readonly int Span;
        public readonly XlsxCellStyle Style;

        public FigureColumn(string header, int span, XlsxCellStyle style)
        {
            Header = header;
            Span = span;
            Style = style;
        }
    }

    internal sealed class FigureSheet
    {
        public const int Grid = 20;
        public const int Columns = 56;                 // the first column is the margin
        public const double Left = Grid;
        public const double Width = (Columns - 1) * Grid;
        public readonly XlsxSheet Sheet;
        public int Row;                                // the next free row

        public FigureSheet(OpenXmlWorkbookWriter wb, string name, string title, string subtitle)
        {
            Sheet = wb.AddSheet(name, FigureColor.Phase[1]);
            Sheet.GridPx = Grid;
            // Counted in digits of the standard font: 21 px with Meiryo UI or Yu Gothic, 19 px with Calibri.
            for (int c = 1; c <= Columns; c++) Sheet.SetColumnWidth(c, 2.65);
            Cell(1, 1, Columns, title, XlsxCellStyle.Title);
            Sheet.SetRowHeight(1, 28);
            Cell(2, 1, Columns, subtitle, XlsxCellStyle.Subtitle);
            Sheet.SetRowHeight(2, 19);
            Row = 4;
        }

        public string Reference { get { return "'" + Sheet.Name.Replace("'", "''") + "'!"; } }

        // =====================================================================
        // Cells
        // =====================================================================

        public void Cell(int row, int col, int span, object value, XlsxCellStyle style)
        {
            Sheet.SetCell(row, col, value, style);
            for (int c = col + 1; c < col + span; c++) Sheet.SetCell(row, c, null, style);
            if (span > 1) Sheet.MergeCells(row, col, row, col + span - 1);
        }

        public void Section(string text)
        {
            Cell(Row, 1, Columns, text, XlsxCellStyle.SectionHeader);
            Sheet.SetRowHeight(Row++, 22);
        }

        public void Title(int col, int span, string text)
        {
            Cell(Row, col, span, text, XlsxCellStyle.FigureTitle);
            Sheet.SetRowHeight(Row, 20);
        }

        // A paragraph over the full width.
        public void Paragraph(string text, XlsxCellStyle style)
        {
            if (string.IsNullOrEmpty(text)) return;
            double size = style == XlsxCellStyle.Headline ? 12 : 9.5;
            Cell(Row, 2, Columns - 1, text, style);
            Sheet.SetRowHeight(Row++, FigureText.Lines(text, Width - 20, size, size > 10) * (size + 5) + 4);
        }

        public void TableHeader(int col, FigureColumn[] columns)
        {
            int lines = 1;
            foreach (FigureColumn c in columns)
            {
                Cell(Row, col, c.Span, c.Header, XlsxCellStyle.TableHeader);
                lines = Math.Max(lines, FigureText.Lines(c.Header, c.Span * Grid - 6, 9.5, true));
                col += c.Span;
            }
            Sheet.SetRowHeight(Row, lines == 1 ? 20 : lines * 13.5 + 5);
        }

        // Writes the row at Row. A style of null stands for the style of the column.
        // With grow the row becomes as high as its text; otherwise long text is cut.
        public void TableRow(int col, FigureColumn[] columns, object[] values, XlsxCellStyle?[] styles, bool grow)
        {
            int lines = 1;
            for (int i = 0; i < columns.Length; i++)
            {
                object value = values[i];
                string text = value as string;
                double width = columns[i].Span * Grid - 12;
                XlsxCellStyle style = styles != null && styles[i].HasValue ? styles[i].Value : columns[i].Style;
                if (text != null && grow) lines = Math.Max(lines, FigureText.Lines(text, width, 9.5, false));
                else if (text != null) value = FigureText.Fit(text, width, 9.5, false);
                Cell(Row, col, columns[i].Span, value, style);
                col += columns[i].Span;
            }
            if (grow) Sheet.SetRowHeight(Row, lines * 13.5 + 5);
        }

        // Rows of names with one value for each dump; null = not known. Returns the first of these rows.
        public int PhaseTable(int col, int width, string title, string header, string[] names, List<int> phases, long?[][] values, double divisor)
        {
            Title(col, width, title);
            Row++;
            int span = phases.Count == 3 ? 4 : phases.Count == 2 ? 5 : 7;
            FigureColumn[] columns = new FigureColumn[1 + phases.Count];
            columns[0] = new FigureColumn(header, width - span * phases.Count, XlsxCellStyle.DataText);
            for (int k = 0; k < phases.Count; k++)
                columns[1 + k] = new FigureColumn(SuspectDeepDiveResult.PhaseNames[phases[k]], span, divisor == 1 ? XlsxCellStyle.DataInt : XlsxCellStyle.DataMb);
            TableHeader(col, columns);
            int first = ++Row;
            for (int i = 0; i < names.Length; i++)
            {
                object[] cells = new object[columns.Length];
                XlsxCellStyle?[] styles = new XlsxCellStyle?[columns.Length];
                cells[0] = names[i];
                for (int k = 0; k < phases.Count; k++)
                {
                    long? value = values[i][phases[k]];
                    if (!value.HasValue) { cells[1 + k] = "N/A"; styles[1 + k] = XlsxCellStyle.DataCenter; }
                    else cells[1 + k] = divisor == 1 ? (object)value.Value : value.Value / divisor;
                }
                TableRow(col, columns, cells, styles, false);
                Row++;
            }
            return first;
        }

        // The rows of a phase table as bars, one colour for each dump.
        public XlsxFigureChart PhaseChart(int col, int width, int firstRow, string[] names, List<int> phases, long?[][] values, double divisor, bool labeled)
        {
            int span = phases.Count == 3 ? 4 : phases.Count == 2 ? 5 : 7;
            XlsxFigureChart chart = new XlsxFigureChart {
                Categories = names, CategoryRangeFormula = Range(col, firstRow, firstRow + names.Length - 1),
                NumberFormat = divisor == 1 ? "#,##0" : "#,##0.0", AxisFormat = divisor == 1 ? "#,##0" : "General"
            };
            for (int k = 0; k < phases.Count; k++)
            {
                double?[] numbers = new double?[names.Length];
                for (int i = 0; i < names.Length; i++) if (values[i][phases[k]].HasValue) numbers[i] = values[i][phases[k]].Value / divisor;
                AddSeries(chart, SuspectDeepDiveResult.PhaseNames[phases[k]], FigureColor.Phase[phases[k]],
                    col + width - span * (phases.Count - k), firstRow, numbers, labeled);
            }
            return chart;
        }

        public void AddSeries(XlsxFigureChart chart, string name, string color, int col, int firstRow, double?[] values, bool labeled)
        {
            chart.SeriesNames.Add(name);
            chart.SeriesColorsHex.Add(color);
            chart.SeriesValueFormulas.Add(Range(col, firstRow, firstRow + values.Length - 1));
            chart.Values.Add(values);
            chart.Labeled.Add(labeled);
        }

        public string Range(int col, int firstRow, int lastRow)
        {
            string letter = "$" + OpenXmlWorkbookWriter.ToColLetter(col) + "$";
            return Reference + letter + firstRow.ToString(CultureInfo.InvariantCulture) + ":" + letter + lastRow.ToString(CultureInfo.InvariantCulture);
        }

        // =====================================================================
        // Figures
        // =====================================================================

        // Shapes are added relative to the left margin and the next free row; Place reserves the rows.
        public XlsxFigure Figure(string name)
        {
            return new XlsxFigure { Name = name, X = Left, Y = (Row - 1) * Grid, Width = Width };
        }

        public void Place(XlsxFigure figure, double height, string description)
        {
            int rows = (int)Math.Ceiling(height / Grid);
            figure.Height = rows * Grid;
            figure.Description = description;
            Sheet.Figures.Add(figure);
            Row += rows;
        }

        public void Chart(XlsxFigureChart chart, int col, int span, int rows)
        {
            chart.FromCol = col - 1;
            chart.ToCol = col - 1 + span;
            chart.FromRow = Row - 1;
            chart.ToRow = Row - 1 + rows;
            Sheet.Charts.Add(chart);
        }
    }

    internal static class Draw
    {
        public static XlsxShape Box(XlsxFigure f, double x, double y, double width, double height, string fill, string line)
        {
            XlsxShape s = new XlsxShape { X = x, Y = y, Width = width, Height = height, FillHex = fill, LineHex = line };
            f.Shapes.Add(s);
            return s;
        }

        public static XlsxShape Text(XlsxFigure f, double x, double y, double width, double height, string align, params XlsxTextRun[] runs)
        {
            XlsxShape s = new XlsxShape { X = x, Y = y, Width = width, Height = height, Align = align, PaddingX = 0 };
            s.Lines.Add(runs);
            f.Shapes.Add(s);
            return s;
        }

        public static XlsxTextRun Run(string text, double size, bool bold, string color)
        {
            return new XlsxTextRun(text, size, bold, color);
        }

        public static void Line(XlsxFigure f, double x1, double y1, double x2, double y2, string color, double width, bool arrow)
        {
            f.Shapes.Add(new XlsxShape { Geometry = "line", X = x1, Y = y1, Width = x2 - x1, Height = y2 - y1, LineHex = color, LineWidth = width, Arrow = arrow });
        }

        // A name in secondary ink and its value in primary ink, cut to one line.
        public static void Pair(XlsxFigure f, double x, double y, double width, double height, string name, string value, double size, bool bold)
        {
            string left = FigureText.Fit(name, width * 0.5, size, false);
            string right = FigureText.Fit(value, width - FigureText.Width(left, size, false), size, bold);
            Text(f, x, y, width, height, "l", Run(left, size, false, FigureColor.Muted), Run(right, size, bold, FigureColor.Ink));
        }

        // Label, large value and the way it changed.
        public static void Tile(XlsxFigure f, double x, double y, double width, string label, string value, string note)
        {
            Box(f, x, y, width, 84, FigureColor.White, FigureColor.Line);
            Text(f, x + 14, y + 8, width - 28, 18, "l", Run(FigureText.Fit(label, width - 28, 9, false), 9, false, FigureColor.Muted));
            Text(f, x + 14, y + 26, width - 28, 30, "l", Run(FigureText.Fit(value, width - 28, 18, true), 18, true, FigureColor.Ink));
            Text(f, x + 14, y + 58, width - 28, 18, "l", Run(FigureText.Fit(note, width - 28, 9, false), 9, false, FigureColor.Muted));
        }
    }
}
