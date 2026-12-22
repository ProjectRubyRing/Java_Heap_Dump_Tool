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

    // A horizontal bar chart with the values stored next to the cell references.
    public sealed class XlsxFigureChart : XlsxChartSpec
    {
        public string Description;
        public string[] Categories;
        public readonly List<double?[]> Values = new List<double?[]>();
        public readonly List<bool> Labeled = new List<bool>(); // series that show their value
        public bool Stacked;
        public string NumberFormat = "#,##0";    // of the value labels
        public string AxisFormat = "#,##0";
        public string AxisTitle;
        public int GapWidth = 60;

        public XlsxFigureChart()
        {
            ChartType = "bar";
        }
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

        // =====================================================================
        // Charts
        // =====================================================================

        private static string TextProperties(string font, int size, string colorHex, bool bold)
        {
            return string.Format(CultureInfo.InvariantCulture, "<a:defRPr sz=\"{0}\" b=\"{1}\">{2}{3}</a:defRPr>", size, bold ? 1 : 0, Solid(colorHex), FontXml(font));
        }

        private static string TextBlock(string font, int size, string colorHex)
        {
            return "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>" + TextProperties(font, size, colorHex, false) + "</a:pPr><a:endParaRPr lang=\"ja-JP\"/></a:p></c:txPr>";
        }

        internal static string BuildChartXml(XlsxFigureChart spec, string font)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">");
            sb.Append("<c:roundedCorners val=\"0\"/><c:chart><c:autoTitleDeleted val=\"1\"/><c:plotArea><c:layout/>");
            sb.Append("<c:barChart><c:barDir val=\"bar\"/><c:grouping val=\"" + (spec.Stacked ? "stacked" : "clustered") + "\"/><c:varyColors val=\"0\"/>");
            string format = OpenXmlWorkbookWriter.EscapeXmlAttr(spec.NumberFormat);
            for (int s = 0; s < spec.Values.Count; s++)
            {
                sb.AppendFormat("<c:ser><c:idx val=\"{0}\"/><c:order val=\"{0}\"/><c:tx><c:v>{1}</c:v></c:tx>", s, OpenXmlWorkbookWriter.EscapeXmlText(spec.SeriesNames[s]));
                // A white outline separates the touching segments of a stacked bar.
                sb.Append("<c:spPr>" + Solid(spec.SeriesColorsHex[s]) + (spec.Stacked ? "<a:ln w=\"19050\">" + Solid("FFFFFF") + "</a:ln>" : "<a:ln><a:noFill/></a:ln>") + "</c:spPr>");
                sb.Append("<c:invertIfNegative val=\"0\"/>");
                if (spec.Labeled.Count > s && spec.Labeled[s])
                    sb.Append("<c:dLbls><c:numFmt formatCode=\"" + format + "\" sourceLinked=\"0\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>" +
                        TextBlock(font, 900, "191919") + "<c:dLblPos val=\"" + (spec.Stacked ? "ctr" : "outEnd") + "\"/>" +
                        "<c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>");
                sb.Append("<c:cat><c:strRef><c:f>" + OpenXmlWorkbookWriter.EscapeXmlText(spec.CategoryRangeFormula) + "</c:f><c:strCache><c:ptCount val=\"" + spec.Categories.Length + "\"/>");
                for (int i = 0; i < spec.Categories.Length; i++)
                    sb.AppendFormat("<c:pt idx=\"{0}\"><c:v>{1}</c:v></c:pt>", i, OpenXmlWorkbookWriter.EscapeXmlText(spec.Categories[i]));
                sb.Append("</c:strCache></c:strRef></c:cat>");
                sb.Append("<c:val><c:numRef><c:f>" + OpenXmlWorkbookWriter.EscapeXmlText(spec.SeriesValueFormulas[s]) + "</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"" + spec.Values[s].Length + "\"/>");
                for (int i = 0; i < spec.Values[s].Length; i++)
                    if (spec.Values[s][i].HasValue)
                        sb.AppendFormat("<c:pt idx=\"{0}\"><c:v>{1}</c:v></c:pt>", i, spec.Values[s][i].Value.ToString("R", CultureInfo.InvariantCulture));
                sb.Append("</c:numCache></c:numRef></c:val></c:ser>");
            }
            sb.AppendFormat(CultureInfo.InvariantCulture, "<c:gapWidth val=\"{0}\"/><c:overlap val=\"{1}\"/>", spec.GapWidth, spec.Stacked ? 100 : -12);
            sb.Append("<c:axId val=\"1001\"/><c:axId val=\"1002\"/></c:barChart>");

            // The first row of the table is the top bar.
            sb.Append("<c:catAx><c:axId val=\"1001\"/><c:scaling><c:orientation val=\"maxMin\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"l\"/>");
            sb.Append("<c:numFmt formatCode=\"General\" sourceLinked=\"0\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"low\"/>");
            sb.Append("<c:spPr><a:ln w=\"9525\">" + Solid("C2C2C2") + "</a:ln></c:spPr>" + TextBlock(font, 900, "191919"));
            sb.Append("<c:crossAx val=\"1002\"/><c:crosses val=\"autoZero\"/><c:auto val=\"0\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"1\"/></c:catAx>");
            sb.Append("<c:valAx><c:axId val=\"1002\"/><c:scaling><c:orientation val=\"minMax\"/><c:min val=\"0\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/>");
            sb.Append("<c:majorGridlines><c:spPr><a:ln w=\"9525\">" + Solid("E7E7E7") + "</a:ln></c:spPr></c:majorGridlines>");
            if (!string.IsNullOrEmpty(spec.AxisTitle))
                sb.Append("<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr>" + TextProperties(font, 900, "666666", false) + "</a:pPr><a:r><a:rPr lang=\"ja-JP\" sz=\"900\" b=\"0\">" +
                    Solid("666666") + FontXml(font) + "</a:rPr><a:t>" + OpenXmlWorkbookWriter.EscapeXmlText(spec.AxisTitle) + "</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>");
            sb.Append("<c:numFmt formatCode=\"" + OpenXmlWorkbookWriter.EscapeXmlAttr(spec.AxisFormat) + "\" sourceLinked=\"0\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/>");
            sb.Append("<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>" + TextBlock(font, 900, "666666"));
            sb.Append("<c:crossAx val=\"1001\"/><c:crosses val=\"max\"/><c:crossBetween val=\"between\"/></c:valAx>");
            sb.Append("<c:spPr><a:noFill/></c:spPr></c:plotArea>");
            if (spec.Values.Count > 1)
                sb.Append("<c:legend><c:legendPos val=\"t\"/><c:overlay val=\"0\"/>" + TextBlock(font, 900, "191919") + "</c:legend>");
            sb.Append("<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart>");
            sb.Append("<c:spPr>" + Solid("FFFFFF") + "<a:ln w=\"9525\">" + Solid("D4D4D4") + "</a:ln></c:spPr></c:chartSpace>");
            return sb.ToString();
        }
    }
}
