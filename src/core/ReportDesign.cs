using System;
using System.Globalization;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // What all sheets of the report have in common: names, gray scale and cell styles.
    // =========================================================================

    // Each kind of sheet has a number of its own. The numbers do not move up when an optional sheet
    // (Eclipse MAT, jhat) is missing, so that "シート 08" always means the same sheet.
    public sealed class ReportSheet
    {
        public static readonly ReportSheet Summary = new ReportSheet(1, "エグゼクティブサマリー");
        public static readonly ReportSheet Suspects = new ReportSheet(2, "リーク容疑ランキング");
        public static readonly ReportSheet Trend = new ReportSheet(3, "ヒストグラム時系列推移");
        public static readonly ReportSheet Dominators = new ReportSheet(4, "HPROF_Dominator分析");
        public static readonly ReportSheet ClassLoaders = new ReportSheet(5, "WAR_ClassLoader分析");
        public static readonly ReportSheet Holders = new ReportSheet(6, "Static保持_コレクション分析");
        public static readonly ReportSheet Container = new ReportSheet(7, "JBoss_WAR特化診断");
        public static readonly ReportSheet Inputs = new ReportSheet(8, "スナップショット比較一覧");
        public static readonly ReportSheet Guide = new ReportSheet(9, "分析ガイド・凡例");
        public static readonly ReportSheet Mat = new ReportSheet(10, "Eclipse_MAT分析結果");
        public static readonly ReportSheet Jhat = new ReportSheet(11, "Java8_jhat分析結果");
        public static readonly ReportSheet MatFigures = new ReportSheet(12, "Eclipse_MAT図解");
        public static readonly ReportSheet JhatFigures = new ReportSheet(13, "Java8_jhat図解");
        public static readonly ReportSheet SuspectFigures = new ReportSheet(14, "容疑対象_前後比較図");
        private const int Last = 14;

        public readonly int Number;
        public readonly string Name;
        public readonly string TabColorHex; // from near black to light gray in the order of the sheets

        private ReportSheet(int number, string title)
        {
            Number = number;
            Name = number.ToString("00", CultureInfo.InvariantCulture) + "_" + title;
            TabColorHex = ReportColor.Gray(0x1F + (number - 1) * (0xD4 - 0x1F) / (Last - 1));
        }
    }

    // Shades of gray only, so that the report reads the same on paper. No state is shown by its shade
    // alone: it is written out as well, or drawn with another outline, line or marker.
    internal static class ReportColor
    {
        public const string Ink = "1F1F1F";       // text, headings, and the data that matters most
        public const string Muted = "595959";     // secondary text
        public const string White = "FFFFFF";
        public const string Line = "C2C2C2";      // outlines in figures, axes
        public const string Border = "D4D4D4";    // cells
        public const string Grid = "E7E7E7";      // gridlines of charts
        public const string Rest = "D4D4D4";      // what remains beside the data that matters
        public const string Changed = "DEDEDE";   // new or changed values
        public const string App = "EBEBEB";       // classes and loaders of the application
        public const string Section = "E5E5E5";
        public const string Soft = "F5F5F5";
        public const string Zebra = "F7F7F7";
        // Before, During, After: light to dark, at least 2.4:1 on white and clearly apart from each other.
        public static readonly string[] Phase = { "A6A6A6", "6E6E6E", "1F1F1F" };

        public static string Gray(int level)
        {
            return string.Format(CultureInfo.InvariantCulture, "{0:X2}{0:X2}{0:X2}", level);
        }

        // Black or white text, whichever is easier to read on the given fill (RRGGBB).
        public static string TextOn(string fillHex)
        {
            int rgb = int.Parse(fillHex, NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            return ((rgb >> 16 & 255) * 299 + (rgb >> 8 & 255) * 587 + (rgb & 255) * 114) / 1000 > 128 ? Ink : White;
        }
    }

    // Every style has a shaded variant for the second, fourth, ... row of a table: XlsxStyle.Shaded.
    public enum XlsxCellStyle
    {
        Normal,
        Title, Subtitle, SectionHeader, TableHeader, NoteBar,
        KpiLabel, KpiValue, KpiCritical, KpiHigh, KpiMedium, KpiLow,
        BadgeCritical, BadgeHigh, BadgeMedium, BadgeLow, BadgeInfo,
        DataText,              // one line; what does not fit is cut off
        DataTextWrap, DataCenter, BoldLabel, AppText,
        DataInt, DataDeltaInt, DataSize, DataSmallSize, DataDeltaSize, DataSmallDeltaSize, DataPercent,
        // Figure sheets
        Headline, NoteText, FigureTitle, SameText, ChangedText, ChangedLabel, MissingText, LinkText
    }

    internal sealed class XlsxStyle
    {
        private const int Count = (int)XlsxCellStyle.LinkText + 1;
        public static readonly XlsxStyle[] All = Build();

        public double Size = 9.5;                  // pt
        public bool Bold, Underline, Wrap;
        public string Color = ReportColor.Ink;
        public string Fill;                        // null = none
        public string Border = ReportColor.Border; // null = none
        public string Format;                      // null = General
        public string Align = "left";              // null = numbers right, text left

        public static XlsxCellStyle Shaded(XlsxCellStyle style)
        {
            return style + Count;
        }

        // A change of a single byte must not look like zero: below 1 MB up to six decimal places are shown.
        public static XlsxCellStyle ForMb(double mb, bool change)
        {
            bool small = mb != 0 && Math.Abs(mb) < 1;
            return change ? small ? XlsxCellStyle.DataSmallDeltaSize : XlsxCellStyle.DataDeltaSize
                : small ? XlsxCellStyle.DataSmallSize : XlsxCellStyle.DataSize;
        }

        private static XlsxStyle[] Build()
        {
            XlsxStyle[] all = new XlsxStyle[2 * Count];
            for (int i = 0; i < Count; i++)
            {
                all[i] = Define((XlsxCellStyle)i);
                XlsxStyle shaded = (XlsxStyle)all[i].MemberwiseClone();
                if (shaded.Fill == null) shaded.Fill = ReportColor.Zebra;
                all[Count + i] = shaded;
            }
            return all;
        }

        private static XlsxStyle Badge(string fill, string color, bool bold)
        {
            return new XlsxStyle { Fill = fill, Color = color, Bold = bold, Align = "center" };
        }

        private static XlsxStyle Kpi(string fill, string color)
        {
            return new XlsxStyle { Size = 12, Bold = true, Wrap = true, Fill = fill, Color = color, Align = "center", Border = ReportColor.Line };
        }

        private static XlsxStyle Number(string format)
        {
            return new XlsxStyle { Format = format, Align = "right" };
        }

        private static XlsxStyle Define(XlsxCellStyle style)
        {
            const string critical = ReportColor.Ink, high = "595959", medium = "D4D4D4", low = "EDEDED", lowText = "404040";
            switch (style)
            {
                case XlsxCellStyle.Title: return new XlsxStyle { Size = 15, Bold = true, Color = ReportColor.White, Fill = ReportColor.Ink, Border = null };
                case XlsxCellStyle.Subtitle: return new XlsxStyle { Color = "D4D4D4", Fill = ReportColor.Ink, Border = null, Wrap = true };
                case XlsxCellStyle.SectionHeader: return new XlsxStyle { Size = 11, Bold = true, Fill = ReportColor.Section };
                case XlsxCellStyle.TableHeader: return new XlsxStyle { Bold = true, Wrap = true, Color = ReportColor.White, Fill = "404040", Align = "center" };
                case XlsxCellStyle.NoteBar: return new XlsxStyle { Wrap = true, Fill = ReportColor.Soft };
                case XlsxCellStyle.KpiLabel: return new XlsxStyle { Bold = true, Fill = ReportColor.Section, Align = "center", Border = ReportColor.Line };
                case XlsxCellStyle.KpiValue: return Kpi(ReportColor.White, ReportColor.Ink);
                case XlsxCellStyle.KpiCritical: return Kpi(critical, ReportColor.White);
                case XlsxCellStyle.KpiHigh: return Kpi(high, ReportColor.White);
                case XlsxCellStyle.KpiMedium: return Kpi(medium, ReportColor.Ink);
                case XlsxCellStyle.KpiLow: return Kpi(low, lowText);
                case XlsxCellStyle.BadgeCritical: return Badge(critical, ReportColor.White, true);
                case XlsxCellStyle.BadgeHigh: return Badge(high, ReportColor.White, true);
                case XlsxCellStyle.BadgeMedium: return Badge(medium, ReportColor.Ink, true);
                case XlsxCellStyle.BadgeLow: return Badge(low, lowText, true);
                case XlsxCellStyle.BadgeInfo: return Badge(ReportColor.Soft, ReportColor.Ink, false);
                case XlsxCellStyle.DataText: return new XlsxStyle();
                case XlsxCellStyle.DataTextWrap: return new XlsxStyle { Wrap = true };
                case XlsxCellStyle.DataCenter: return new XlsxStyle { Wrap = true, Align = "center" };
                case XlsxCellStyle.BoldLabel: return new XlsxStyle { Bold = true, Wrap = true, Fill = ReportColor.Soft };
                case XlsxCellStyle.AppText: return new XlsxStyle { Bold = true, Wrap = true, Fill = ReportColor.App };
                case XlsxCellStyle.DataInt: return Number("#,##0");
                case XlsxCellStyle.DataDeltaInt: return Number("+#,##0;-#,##0;0");
                case XlsxCellStyle.DataSize: return Number("#,##0.00");
                case XlsxCellStyle.DataSmallSize: return Number("#,##0.00####");
                case XlsxCellStyle.DataDeltaSize: return Number("+#,##0.00;-#,##0.00;0.00");
                case XlsxCellStyle.DataSmallDeltaSize: return Number("+#,##0.00####;-#,##0.00####;0.00");
                case XlsxCellStyle.DataPercent: return Number("#,##0.0%");
                case XlsxCellStyle.Headline: return new XlsxStyle { Size = 12, Bold = true, Wrap = true, Border = null };
                case XlsxCellStyle.NoteText: return new XlsxStyle { Color = ReportColor.Muted, Wrap = true, Border = null };
                case XlsxCellStyle.FigureTitle: return new XlsxStyle { Size = 11, Bold = true, Border = null };
                case XlsxCellStyle.SameText: return new XlsxStyle { Color = "737373", Wrap = true };
                case XlsxCellStyle.ChangedText: return new XlsxStyle { Bold = true, Fill = ReportColor.Changed, Wrap = true };
                case XlsxCellStyle.ChangedLabel: return Badge(ReportColor.Changed, ReportColor.Ink, true);
                case XlsxCellStyle.MissingText: return new XlsxStyle { Color = "737373", Fill = ReportColor.Soft, Wrap = true };
                case XlsxCellStyle.LinkText: return new XlsxStyle { Underline = true, Wrap = true };
                default: return new XlsxStyle { Border = null, Align = null };
            }
        }
    }
}
