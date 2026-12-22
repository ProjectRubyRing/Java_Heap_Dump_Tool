using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Figures of the report: shapes that form one picture, and charts with their values.
    // =========================================================================

    public sealed class XlsxTextRun
    {
        public string Text;
        public double Size;      // pt
        public bool Bold;
        public string ColorHex;

        public XlsxTextRun(string text, double size, bool bold, string colorHex)
        {
            Text = text;
            Size = size;
            Bold = bold;
            ColorHex = colorHex;
        }
    }

    public sealed class XlsxShape
    {
        public string Geometry = "rect";         // "rect", "roundRect" or "line"
        public double X, Y, Width, Height;       // px inside the figure; a line may run backwards
        public string FillHex;                   // null = not filled
        public string LineHex;                   // null = no outline
        public double LineWidth = 1;             // px
        public bool Dashed;
        public bool Arrow;                       // arrow head at the end of a line
        public string Align = "l";               // "l", "ctr", "r"
        public string Anchor = "ctr";            // "t", "ctr", "b"
        public double LineHeight;                // px; 0 = chosen by the font
        public double PaddingX = 8, PaddingY = 0;
        public readonly List<XlsxTextRun[]> Lines = new List<XlsxTextRun[]>();
    }

    // Written as one group, so that the picture is selected, moved and copied as a whole.
    public sealed class XlsxFigure
    {
        public string Name;
        public string Description;               // read by screen readers
        public double X, Y, Width, Height;       // px on the sheet
        public readonly List<XlsxShape> Shapes = new List<XlsxShape>();
    }

    // The chart refers to cells of the workbook. Their values are stored in the chart as well.
    public class XlsxChartSpec
    {
        public string Title;                     // null = the sheet has a title above the chart
        public string Description;               // read by screen readers; null = the title
        public string ChartType = "bar";         // "bar" (horizontal) or "line"
        public int FromCol, FromRow, ToCol, ToRow; // cells, counted from 0
        public string CategoryRangeFormula;      // e.g. "'Sheet'!$A$22:$A$25"
        public readonly List<string> SeriesNames = new List<string>();
        public readonly List<string> SeriesValueFormulas = new List<string>();
        public readonly List<string> SeriesColorsHex = new List<string>();
        public readonly List<bool> Labeled = new List<bool>(); // series that show their values
        public bool Stacked;
        public string NumberFormat = "#,##0";    // of the value labels
        public string AxisFormat = "#,##0";
        public string AxisTitle;
        public int GapWidth = 60;
    }

    internal static class OpenXmlDrawingWriter
    {
        private const int EmuPerPx = 9525;

        private static string Emu(double px)
        {
            return ((long)Math.Round(px * EmuPerPx)).ToString(CultureInfo.InvariantCulture);
        }

        private static string FontXml(string font)
        {
            string name = OpenXmlWorkbookWriter.EscapeXmlAttr(font);
            return "<a:latin typeface=\"" + name + "\"/><a:ea typeface=\"" + name + "\"/>";
        }

        private static string Solid(string hex)
        {
            return "<a:solidFill><a:srgbClr val=\"" + hex.TrimStart('#').ToUpperInvariant() + "\"/></a:solidFill>";
        }

        // Position on a sheet whose columns and rows all have the size gridPx.
        private static void AppendMarker(StringBuilder sb, string element, double x, double y, double gridPx)
        {
            int col = (int)Math.Floor(x / gridPx), row = (int)Math.Floor(y / gridPx);
            sb.AppendFormat(CultureInfo.InvariantCulture,
                "<xdr:{0}><xdr:col>{1}</xdr:col><xdr:colOff>{2}</xdr:colOff><xdr:row>{3}</xdr:row><xdr:rowOff>{4}</xdr:rowOff></xdr:{0}>",
                element, col, Emu(x - col * gridPx), row, Emu(y - row * gridPx));
        }

        // The id numbers must be unique within a drawing.
        internal static void AppendFigure(StringBuilder sb, XlsxFigure figure, double gridPx, string font, ref int id)
        {
            sb.Append("<xdr:twoCellAnchor>");
            AppendMarker(sb, "from", figure.X, figure.Y, gridPx);
            AppendMarker(sb, "to", figure.X + figure.Width, figure.Y + figure.Height, gridPx);
            sb.AppendFormat("<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"{0}\" name=\"{1}\" descr=\"{2}\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>",
                id++, OpenXmlWorkbookWriter.EscapeXmlAttr(figure.Name), OpenXmlWorkbookWriter.EscapeXmlAttr(figure.Description));
            string x = Emu(figure.X), y = Emu(figure.Y), w = Emu(figure.Width), h = Emu(figure.Height);
            sb.AppendFormat("<xdr:grpSpPr><a:xfrm><a:off x=\"{0}\" y=\"{1}\"/><a:ext cx=\"{2}\" cy=\"{3}\"/><a:chOff x=\"{0}\" y=\"{1}\"/><a:chExt cx=\"{2}\" cy=\"{3}\"/></a:xfrm></xdr:grpSpPr>", x, y, w, h);
            // An invisible frame keeps the group as large as its anchor.
            AppendShape(sb, new XlsxShape { Width = figure.Width, Height = figure.Height }, figure, font, ref id);
            foreach (XlsxShape shape in figure.Shapes) AppendShape(sb, shape, figure, font, ref id);
            sb.Append("</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor>");
        }

        private static void AppendShape(StringBuilder sb, XlsxShape s, XlsxFigure figure, string font, ref int id)
        {
            bool line = s.Geometry == "line";
            string number = (id++).ToString(CultureInfo.InvariantCulture);
            if (line) sb.Append("<xdr:cxnSp macro=\"\"><xdr:nvCxnSpPr><xdr:cNvPr id=\"" + number + "\" name=\"Line " + number + "\"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>");
            else sb.Append("<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"" + number + "\" name=\"Shape " + number + "\"/><xdr:cNvSpPr/></xdr:nvSpPr>");

            sb.Append("<xdr:spPr><a:xfrm");
            if (s.Width < 0) sb.Append(" flipH=\"1\"");
            if (s.Height < 0) sb.Append(" flipV=\"1\"");
            sb.AppendFormat("><a:off x=\"{0}\" y=\"{1}\"/><a:ext cx=\"{2}\" cy=\"{3}\"/></a:xfrm>",
                Emu(figure.X + Math.Min(s.X, s.X + s.Width)), Emu(figure.Y + Math.Min(s.Y, s.Y + s.Height)), Emu(Math.Abs(s.Width)), Emu(Math.Abs(s.Height)));
            sb.Append("<a:prstGeom prst=\"" + (line ? "straightConnector1" : s.Geometry) + "\"><a:avLst>");
            // The same small corner radius for every size.
            if (s.Geometry == "roundRect")
                sb.AppendFormat(CultureInfo.InvariantCulture, "<a:gd name=\"adj\" fmla=\"val {0}\"/>",
                    (int)Math.Min(50000, 100000 * 4 / Math.Max(1, Math.Min(s.Width, s.Height))));
            sb.Append("</a:avLst></a:prstGeom>");
            if (!line) sb.Append(s.FillHex == null ? "<a:noFill/>" : Solid(s.FillHex));
            if (s.LineHex == null) sb.Append("<a:ln><a:noFill/></a:ln>");
            else
            {
                sb.Append("<a:ln w=\"" + Emu(s.LineWidth) + "\">" + Solid(s.LineHex) + (s.Dashed ? "<a:prstDash val=\"dash\"/>" : ""));
                if (s.Arrow) sb.Append("<a:tailEnd type=\"triangle\" w=\"med\" len=\"med\"/>");
                sb.Append("</a:ln>");
            }
            sb.Append("</xdr:spPr>");
            if (line)
            {
                sb.Append("</xdr:cxnSp>");
                return;
            }

            if (s.Lines.Count > 0)
            {
                sb.AppendFormat("<xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" wrap=\"square\" lIns=\"{0}\" tIns=\"{1}\" rIns=\"{0}\" bIns=\"{1}\" rtlCol=\"0\" anchor=\"{2}\"><a:noAutofit/></a:bodyPr><a:lstStyle/>",
                    Emu(s.PaddingX), Emu(s.PaddingY), s.Anchor);
                foreach (XlsxTextRun[] runs in s.Lines)
                {
                    sb.Append("<a:p><a:pPr algn=\"" + s.Align + "\">");
                    if (s.LineHeight > 0)
                        sb.AppendFormat(CultureInfo.InvariantCulture, "<a:lnSpc><a:spcPts val=\"{0}\"/></a:lnSpc>", (int)Math.Round(s.LineHeight * 75));
                    sb.Append("</a:pPr>");
                    foreach (XlsxTextRun run in runs)
                    {
                        if (string.IsNullOrEmpty(run.Text)) continue;
                        sb.AppendFormat(CultureInfo.InvariantCulture, "<a:r><a:rPr lang=\"ja-JP\" altLang=\"en-US\" sz=\"{0}\" b=\"{1}\">", (int)Math.Round(run.Size * 100), run.Bold ? 1 : 0);
                        sb.Append(Solid(run.ColorHex) + FontXml(font) + "</a:rPr><a:t>" + OpenXmlWorkbookWriter.EscapeXmlText(run.Text) + "</a:t></a:r>");
                    }
                    sb.Append("</a:p>");
                }
                sb.Append("</xdr:txBody>");
            }
            sb.Append("</xdr:sp>");
        }

        internal static string BuildDrawingXml(XlsxSheet sheet, string font)
        {
            StringBuilder sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">");
            int id = 2;
            for (int i = 0; i < sheet.Charts.Count; i++, id++)
            {
                XlsxChartSpec chart = sheet.Charts[i];
                sb.Append("<xdr:twoCellAnchor>");
                AppendMarker(sb, "from", chart.FromCol, chart.FromRow, 1);
                AppendMarker(sb, "to", chart.ToCol, chart.ToRow, 1);
                sb.AppendFormat("<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{0}\" name=\"Chart {0}\" descr=\"{1}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>",
                    id, OpenXmlWorkbookWriter.EscapeXmlAttr(chart.Description ?? chart.Title));
                sb.Append("<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"" + ChartNamespace + "\">");
                sb.Append("<c:chart xmlns:c=\"" + ChartNamespace + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId" + (i + 1) + "\"/>");
                sb.Append("</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>");
            }
            foreach (XlsxFigure figure in sheet.Figures) AppendFigure(sb, figure, sheet.GridPx, font, ref id);
            return sb.Append("</xdr:wsDr>").ToString();
        }

        // =====================================================================
        // Charts
        // =====================================================================

        private const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        // Lines are told apart by their markers as well as by their shade.
        private static readonly string[] Markers = { "circle", "square", "triangle", "diamond" };
        private static readonly string[] Shades = { ReportColor.Phase[2], ReportColor.Phase[1], ReportColor.Phase[0] };

        private static string TextProperties(string font, int size, string colorHex, bool bold)
        {
            return string.Format(CultureInfo.InvariantCulture, "<a:defRPr sz=\"{0}\" b=\"{1}\">{2}{3}</a:defRPr>", size, bold ? 1 : 0, Solid(colorHex), FontXml(font));
        }

        private static string TextBlock(string font, string colorHex)
        {
            return "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>" + TextProperties(font, 900, colorHex, false) + "</a:pPr><a:endParaRPr lang=\"ja-JP\"/></a:p></c:txPr>";
        }

        private static string TitleBlock(string text, string font, int size, string colorHex, bool bold)
        {
            return "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr>" + TextProperties(font, size, colorHex, bold) + "</a:pPr><a:r><a:rPr lang=\"ja-JP\" sz=\"" + size + "\" b=\"" + (bold ? 1 : 0) + "\">" +
                Solid(colorHex) + FontXml(font) + "</a:rPr><a:t>" + OpenXmlWorkbookWriter.EscapeXmlText(text) + "</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>";
        }

        private static string Outline(string colorHex, int width)
        {
            return colorHex == null ? "<a:ln><a:noFill/></a:ln>" : "<a:ln w=\"" + width + "\">" + Solid(colorHex) + "</a:ln>";
        }

        private static double? NumberOf(object value)
        {
            return value is double || value is long || value is int ? (double?)Convert.ToDouble(value, CultureInfo.InvariantCulture) : null;
        }

        // Reads the cells of the chart through the given function.
        internal static string BuildChartXml(XlsxChartSpec spec, XlsxSheet sheet, string font, Func<string, object[]> read)
        {
            bool line = string.Equals(spec.ChartType, "line", StringComparison.OrdinalIgnoreCase);
            object[] categories = read(spec.CategoryRangeFormula);
            List<object[]> values = new List<object[]>();
            foreach (string range in spec.SeriesValueFormulas) values.Add(read(range));
            double least = 0, largest = 0;
            for (int i = 0; i < categories.Length; i++)
            {
                double sum = 0;
                foreach (object[] series in values)
                {
                    double number = i < series.Length ? NumberOf(series[i]) ?? 0 : 0;
                    sum += number;
                    least = Math.Min(least, number);
                }
                largest = Math.Max(largest, sum);
            }
            double width = 0;
            for (int c = spec.FromCol; c < spec.ToCol; c++) width += sheet.ColumnPx(c + 1);

            StringBuilder sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<c:chartSpace xmlns:c=\"" + ChartNamespace + "\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><c:roundedCorners val=\"0\"/><c:chart>");
            bool titled = !string.IsNullOrEmpty(spec.Title);
            sb.Append((titled ? TitleBlock(spec.Title, font, 1100, ReportColor.Ink, true) : "") + "<c:autoTitleDeleted val=\"" + (titled ? 0 : 1) + "\"/><c:plotArea><c:layout/>");
            sb.Append(line ? "<c:lineChart><c:grouping val=\"standard\"/>" : "<c:barChart><c:barDir val=\"bar\"/><c:grouping val=\"" + (spec.Stacked ? "stacked" : "clustered") + "\"/>");
            sb.Append("<c:varyColors val=\"0\"/>");
            for (int s = 0; s < values.Count; s++)
            {
                string color = s < spec.SeriesColorsHex.Count && OpenXmlWorkbookWriter.IsRgbHex(spec.SeriesColorsHex[s]) ? OpenXmlWorkbookWriter.RgbHex(spec.SeriesColorsHex[s]) : Shades[s % Shades.Length];
                sb.AppendFormat("<c:ser><c:idx val=\"{0}\"/><c:order val=\"{0}\"/><c:tx><c:v>{1}</c:v></c:tx>", s, OpenXmlWorkbookWriter.EscapeXmlText(s < spec.SeriesNames.Count ? spec.SeriesNames[s] : "系列 " + (s + 1)));
                if (line)
                    sb.Append("<c:spPr><a:ln w=\"25400\" cap=\"rnd\">" + Solid(color) + "<a:round/></a:ln></c:spPr><c:marker><c:symbol val=\"" + Markers[s % Markers.Length] + "\"/><c:size val=\"9\"/><c:spPr>" + Solid(color) + Outline(ReportColor.White, 12700) + "</c:spPr></c:marker>");
                else
                    // A white outline separates the touching parts of a stacked bar. A white part needs a gray one.
                    sb.Append("<c:spPr>" + Solid(color) + (color == ReportColor.White ? Outline(ReportColor.Phase[1], 9525) : Outline(spec.Stacked ? ReportColor.White : null, 19050)) + "</c:spPr><c:invertIfNegative val=\"0\"/>");
                if (s < spec.Labeled.Count && spec.Labeled[s]) AppendLabels(sb, spec, font, color, values[s], largest <= 0 ? 0 : width * 0.6 / largest, line);

                sb.Append("<c:cat><c:strRef><c:f>" + OpenXmlWorkbookWriter.EscapeXmlText(spec.CategoryRangeFormula) + "</c:f><c:strCache><c:ptCount val=\"" + categories.Length + "\"/>");
                for (int i = 0; i < categories.Length; i++)
                    sb.Append("<c:pt idx=\"" + i + "\"><c:v>" + OpenXmlWorkbookWriter.EscapeXmlText(Convert.ToString(categories[i], CultureInfo.InvariantCulture)) + "</c:v></c:pt>");
                sb.Append("</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>" + OpenXmlWorkbookWriter.EscapeXmlText(spec.SeriesValueFormulas[s]) + "</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"" + values[s].Length + "\"/>");
                for (int i = 0; i < values[s].Length; i++)
                    if (NumberOf(values[s][i]).HasValue)
                        sb.Append("<c:pt idx=\"" + i + "\"><c:v>" + NumberOf(values[s][i]).Value.ToString("R", CultureInfo.InvariantCulture) + "</c:v></c:pt>");
                sb.Append("</c:numCache></c:numRef></c:val>" + (line ? "<c:smooth val=\"0\"/>" : "") + "</c:ser>");
            }
            sb.Append(line ? "<c:marker val=\"1\"/>" : "<c:gapWidth val=\"" + spec.GapWidth + "\"/><c:overlap val=\"" + (spec.Stacked ? 100 : -12) + "\"/>");
            sb.Append("<c:axId val=\"1001\"/><c:axId val=\"1002\"/>" + (line ? "</c:lineChart>" : "</c:barChart>"));

            // The first row of the table is the top bar.
            sb.Append("<c:catAx><c:axId val=\"1001\"/><c:scaling><c:orientation val=\"" + (line ? "minMax" : "maxMin") + "\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"" + (line ? "b" : "l") + "\"/>");
            sb.Append("<c:numFmt formatCode=\"General\" sourceLinked=\"0\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"low\"/>");
            sb.Append("<c:spPr>" + Outline(ReportColor.Line, 9525) + "</c:spPr>" + TextBlock(font, ReportColor.Ink));
            sb.Append("<c:crossAx val=\"1002\"/><c:crosses val=\"autoZero\"/><c:auto val=\"0\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"1\"/></c:catAx>");
            sb.Append("<c:valAx><c:axId val=\"1002\"/><c:scaling><c:orientation val=\"minMax\"/>" + (!line && least >= 0 ? "<c:min val=\"0\"/>" : "") + "</c:scaling><c:delete val=\"0\"/><c:axPos val=\"" + (line ? "l" : "b") + "\"/>");
            sb.Append("<c:majorGridlines><c:spPr>" + Outline(ReportColor.Grid, 9525) + "</c:spPr></c:majorGridlines>");
            if (!string.IsNullOrEmpty(spec.AxisTitle)) sb.Append(TitleBlock(spec.AxisTitle, font, 900, ReportColor.Muted, false));
            sb.Append("<c:numFmt formatCode=\"" + OpenXmlWorkbookWriter.EscapeXmlAttr(spec.AxisFormat) + "\" sourceLinked=\"0\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/>");
            sb.Append("<c:spPr>" + Outline(null, 0) + "</c:spPr>" + TextBlock(font, ReportColor.Muted));
            sb.Append("<c:crossAx val=\"1001\"/><c:crosses val=\"" + (line ? "autoZero" : "max") + "\"/><c:crossBetween val=\"between\"/></c:valAx>");
            sb.Append("<c:spPr><a:noFill/></c:spPr></c:plotArea>");
            if (values.Count > 1) sb.Append("<c:legend><c:legendPos val=\"t\"/><c:overlay val=\"0\"/>" + TextBlock(font, ReportColor.Ink) + "</c:legend>");
            sb.Append("<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart>");
            sb.Append("<c:spPr>" + Solid(ReportColor.White) + Outline(ReportColor.Border, 9525) + "</c:spPr></c:chartSpace>");
            return sb.ToString();
        }

        // pxPerUnit: the approximate length of the value 1, to leave out labels that do not fit into their part of a stacked bar.
        private static void AppendLabels(StringBuilder sb, XlsxChartSpec spec, string font, string color, object[] values, double pxPerUnit, bool line)
        {
            sb.Append("<c:dLbls>");
            for (int i = 0; i < values.Length && spec.Stacked; i++)
            {
                double value = NumberOf(values[i]) ?? 0;
                if (value * pxPerUnit < FigureText.Width(value.ToString("#,##0", CultureInfo.InvariantCulture), 9, false) + 8)
                    sb.Append("<c:dLbl><c:idx val=\"" + i + "\"/><c:delete val=\"1\"/></c:dLbl>");
            }
            sb.Append("<c:numFmt formatCode=\"" + OpenXmlWorkbookWriter.EscapeXmlAttr(spec.NumberFormat) + "\" sourceLinked=\"0\"/><c:spPr><a:noFill/>" + Outline(null, 0) + "</c:spPr>" +
                TextBlock(font, spec.Stacked ? ReportColor.TextOn(color) : ReportColor.Ink) + "<c:dLblPos val=\"" + (line ? "t" : spec.Stacked ? "ctr" : "outEnd") + "\"/>" +
                "<c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>");
        }
    }
}
