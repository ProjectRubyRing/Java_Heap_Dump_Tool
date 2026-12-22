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
    // Eclipse MAT (Memory Analyzer Tool) Report Models & HTML/ZIP Parser
    // C# 5.0 / .NET Framework 4.x compatible (zero external dependencies).
    // =========================================================================

    public class EclipseMatSnapshotOverview
    {
        public string Phase { get; set; }
        public string HprofFileName { get; set; }
        public long UsedHeapBytes { get; set; }
        public bool HasUsedHeapBytes { get; set; }
        public long NumberOfObjects { get; set; }
        public bool HasNumberOfObjects { get; set; }
        public long NumberOfClasses { get; set; }
        public bool HasNumberOfClasses { get; set; }
        public long NumberOfClassLoaders { get; set; }
        public bool HasNumberOfClassLoaders { get; set; }
        public long NumberOfGcRoots { get; set; }
        public bool HasNumberOfGcRoots { get; set; }
        public long UnreachableObjectsCount { get; set; }
        public long UnreachableObjectsBytes { get; set; }
        public bool HasUnreachableObjects { get; set; }
        public string JvmFormat { get; set; }
        public string TimestampText { get; set; }
        public List<string> ParsedReports { get; set; }

        public EclipseMatSnapshotOverview()
        {
            Phase = "";
            HprofFileName = "";
            JvmFormat = "";
            TimestampText = "";
            ParsedReports = new List<string>();
        }
    }

    public class EclipseMatMetricDelta
    {
        public string MetricName { get; set; }
        public string Unit { get; set; }
        public string BeforeDisplay { get; set; }
        public string AfterDisplay { get; set; }
        public string DuringDisplay { get; set; }
        public string FirstDeltaDisplay { get; set; }
        public string SecondDeltaDisplay { get; set; }
        public string FirstRateDisplay { get; set; }
        public string SecondRateDisplay { get; set; }
        public string DeltaDisplay { get; set; }
        public string ChangePercentDisplay { get; set; }
        public string Assessment { get; set; }
    }

    public class EclipseMatSuspectItem
    {
        public string SourceReport { get; set; } // "前後差分 (suspects2)", "試験後 (After)", "試験前 (Before)"
        public int SuspectIndex { get; set; }
        public string Severity { get; set; }     // "CRITICAL", "HIGH", "MEDIUM", "LOW", "INFO"
        public string Title { get; set; }
        public double OccupiedPercent { get; set; }
        public bool HasOccupiedPercent { get; set; }
        public long OccupiedBytes { get; set; }
        public bool HasOccupiedBytes { get; set; }
        public string Description { get; set; }
        public string Keywords { get; set; }
    }

    public class EclipseMatComponentItem
    {
        public int Rank { get; set; }
        public string Category { get; set; }      // "Top Component", "Top Consumer", "Compare Table"
        public string ComponentName { get; set; }
        public long BeforeBytes { get; set; }
        public bool HasBefore { get; set; }
        public long? DuringBytes { get; set; }
        public long? DeltaBeforeToDuringBytes { get; set; }
        public long? DeltaDuringToAfterBytes { get; set; }
        public long AfterBytes { get; set; }
        public bool HasAfter { get; set; }
        public long DeltaBytes { get; set; }
        public bool HasDelta { get; set; }
        public double AfterSharePercent { get; set; }
        public bool HasAfterShare { get; set; }
        public string Status { get; set; }        // "新規出現", "大幅増加", "増加", "変化小", "減少", "解消", "単一時点"
        public string DetailNote { get; set; }
        public string Kind { get; set; }          // "オブジェクト", "クラス", "ClassLoader", "パッケージ" or ""
    }

    public class EclipseMatComparisonResult
    {
        public string Status { get; set; } // "Success", "PartialSuccess", "FallbackUnavailable", "FallbackError", "NotConfigured"
        public bool HasData { get; set; }
        public string MatInstallPath { get; set; }
        public string LauncherUsed { get; set; }
        public string BeforeHprofFile { get; set; }
        public string AfterHprofFile { get; set; }
        public string DuringHprofFile { get; set; }
        public EclipseMatSnapshotOverview DuringOverview { get; set; }
        public string IntervalStatus
        {
            get { return "suspects2 前半 (Before→During) " + (HasFirstSuspects2 ? "取得済" : "未取得") +
                    " / 後半 (During→After) " + (HasSecondSuspects2 ? "取得済" : "未取得"); }
        }
        public bool HasFirstSuspects2 { get; set; }
        public bool HasSecondSuspects2 { get; set; }
        public bool IsSeries { get { return !string.IsNullOrEmpty(DuringHprofFile); } }
        public double ExecutionSeconds { get; set; }
        public bool HasSuspects2Comparison { get; set; }
        public bool HasCompareReport { get; set; }
        public string WarningMessage { get; set; }
        public List<string> Notes { get; set; }
        public EclipseMatSnapshotOverview BeforeOverview { get; set; }
        public EclipseMatSnapshotOverview AfterOverview { get; set; }
        public List<EclipseMatMetricDelta> OverviewDeltas { get; set; }
        public List<EclipseMatSuspectItem> Suspects { get; set; }
        public List<EclipseMatComponentItem> Components { get; set; }
        public List<EclipseMatSuspectDetail> SuspectDetails { get; set; }
        public List<EclipseMatHolderSize> HolderSizes { get; set; }

        // Both Excel writers use the same column order and N/A rules for three measurements.
        public const string SeriesTitle = "Eclipse MAT  |  3時点比較（前半 Before→During、後半 During→After）";
        public const string SeriesOverviewTitle = "1. Eclipse MAT システム概要";
        public const string SeriesComponentsTitle = "3. 上位コンポーネント / Top Consumers（前半・後半の差分の絶対値の大きい順）";
        public static readonly string[] SeriesOverviewHeaders = { "指標名 (Eclipse MAT)", "Before", "During", "After", "前半差分", "後半差分", "前半増減率", "後半増減率" };
        public static readonly string[] SeriesComponentHeaders = { "順位", "分類", "コンポーネント / クラス名", "Before (MB)", "During (MB)", "After (MB)", "前半差分 (MB)", "後半差分 (MB)" };
        public string SeriesSubtitle
        {
            get
            {
                string launcher = string.IsNullOrEmpty(LauncherUsed) ? "Batch" : LauncherUsed;
                return string.Format(CultureInfo.InvariantCulture,
                    "実行エンジン: Eclipse MAT ({0})  |  Before  {1}  |  During  {2}  |  After  {3}  |  所要時間: {4:0.0}秒",
                    launcher, BeforeHprofFile, DuringHprofFile, AfterHprofFile, ExecutionSeconds);
            }
        }

        public string[] SeriesOverviewRow(int index)
        {
            EclipseMatMetricDelta d = OverviewDeltas[index];
            return new[] { d.MetricName, d.BeforeDisplay, d.DuringDisplay, d.AfterDisplay, d.FirstDeltaDisplay,
                d.SecondDeltaDisplay, d.FirstRateDisplay, d.SecondRateDisplay };
        }

        private static object Megabytes(long? bytes)
        {
            return bytes.HasValue ? (object)(bytes.Value / 1048576.0) : "N/A";
        }

        public object[] SeriesComponentRow(int index)
        {
            EclipseMatComponentItem item = Components[index];
            return new object[] { (double)item.Rank, item.Category + "\n" + item.DetailNote, item.ComponentName,
                Megabytes(item.HasBefore ? (long?)item.BeforeBytes : null), Megabytes(item.DuringBytes),
                Megabytes(item.HasAfter ? (long?)item.AfterBytes : null),
                Megabytes(item.DeltaBeforeToDuringBytes), Megabytes(item.DeltaDuringToAfterBytes) };
        }

        public EclipseMatComparisonResult()
        {
            Status = "NotConfigured";
            MatInstallPath = "";
            LauncherUsed = "";
            BeforeHprofFile = "";
            AfterHprofFile = "";
            WarningMessage = "";
            Notes = new List<string>();
            OverviewDeltas = new List<EclipseMatMetricDelta>();
            Suspects = new List<EclipseMatSuspectItem>();
            Components = new List<EclipseMatComponentItem>();
            SuspectDetails = new List<EclipseMatSuspectDetail>();
            HolderSizes = new List<EclipseMatHolderSize>();
        }
    }

    internal class ParsedComponentEntry
    {
        public string Category;
        public string Name;
        public long Bytes;
        public double SharePercent;
        public bool HasShare;
        public string Note;
        public string Kind;
    }

    public enum MatInterval { BeforeAfter, BeforeDuring, DuringAfter }

    public static class EclipseMatReportParser
    {
        private const double MB = 1024.0 * 1024.0;

        private static readonly Regex TagRegex = new Regex(@"<[^>]+>", RegexOptions.Compiled | RegexOptions.Singleline);
        private static readonly Regex ScriptStyleRegex = new Regex(@"<(script|style)\b[^>]*>.*?</\1>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex WhitespaceRegex = new Regex(@"\s+", RegexOptions.Compiled);
        private static readonly Regex TrRegex = new Regex(@"<tr\b[^>]*>(.*?)</tr>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex TdThRegex = new Regex(@"<(td|th)\b[^>]*>(.*?)</\1>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex SuspectHeadingRegex = new Regex(
            @"<h[1-5]\b[^>]*>([^<]*Problem\s+Suspect\s+(\d+)[^<]*)</h[1-5]>",
            RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex SuspectTextBlockRegex = new Regex(
            @"Problem\s+Suspect\s+(\d+)\b",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex PercentRegex = new Regex(
            @"(\d{1,3}(?:\.\d+)?)\s*%",
            RegexOptions.Compiled);
        private static readonly Regex ByteWithUnitRegex = new Regex(
            @"([\d,]+(?:\.\d+)?)\s*(bytes?|B|KB|KiB|MB|MiB|GB|GiB)\b",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex KeywordsRegex = new Regex(
            @"Keywords\s*[:\r\n]+([^\r\n]+)",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex NumericEntityRegex = new Regex(@"&#(\d+);", RegexOptions.Compiled);
        private static readonly Regex HexEntityRegex = new Regex(@"&#x([0-9a-fA-F]+);", RegexOptions.Compiled);
        private static readonly Regex MatClassicBytesRegex = new Regex(@"([\d,]+)\s*\(\d{1,3}(?:\.\d+)?%\)\s*bytes?", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex BlockTagBreakRegex = new Regex(@"</?(p|div|br|li|tr|h[1-6])\b[^>]*>", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex MatAddressSuffixRegex = new Regex(@"\s*@\s*0x[0-9a-fA-F]+\b", RegexOptions.Compiled);
        private static readonly Regex LastHeadingRegex = new Regex(@"<h[1-6]\b[^>]*>(.*?)</h[1-6]>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.RightToLeft);
        private static readonly Regex LeadingIntRegex = new Regex(@"^[\+\-]?[\d,]+", RegexOptions.Compiled);

        public static EclipseMatComparisonResult BuildComparison(
            string matInstallPath,
            string launcherUsed,
            string beforeHprofFile,
            string afterHprofFile,
            string beforeOverviewZip,
            string beforeSuspectsZip,
            string beforeTopComponentsZip,
            string afterOverviewZip,
            string afterSuspectsZip,
            string afterTopComponentsZip,
            string suspects2Zip,
            string compareZip,
            double executionSeconds)
        {
            return BuildInterval(matInstallPath, launcherUsed, beforeHprofFile, afterHprofFile,
                beforeOverviewZip, beforeSuspectsZip, beforeTopComponentsZip, afterOverviewZip,
                afterSuspectsZip, afterTopComponentsZip, suspects2Zip, compareZip, executionSeconds, MatInterval.BeforeAfter);
        }

        public static EclipseMatComparisonResult BuildInterval(string matInstallPath, string launcherUsed,
            string beforeHprofFile, string afterHprofFile, string beforeOverviewZip, string beforeSuspectsZip,
            string beforeTopComponentsZip, string afterOverviewZip, string afterSuspectsZip,
            string afterTopComponentsZip, string suspects2Zip, string compareZip, double executionSeconds, MatInterval interval)
        {
            bool early = interval == MatInterval.BeforeDuring, late = interval == MatInterval.DuringAfter;
            EclipseMatComparisonResult res = new EclipseMatComparisonResult();
            res.MatInstallPath = matInstallPath ?? "";
            res.LauncherUsed = launcherUsed ?? "";
            res.BeforeHprofFile = beforeHprofFile ?? "";
            res.AfterHprofFile = afterHprofFile ?? "";
            res.ExecutionSeconds = executionSeconds;

            List<ParsedComponentEntry> beforeComps = new List<ParsedComponentEntry>();
            List<ParsedComponentEntry> afterComps = new List<ParsedComponentEntry>();
            List<EclipseMatSuspectItem> diffSuspects = new List<EclipseMatSuspectItem>();
            List<EclipseMatSuspectItem> afterSuspects = new List<EclipseMatSuspectItem>();
            List<EclipseMatSuspectItem> beforeSuspects = new List<EclipseMatSuspectItem>();

            Dictionary<string, EclipseMatHolderSize> holderSizes = new Dictionary<string, EclipseMatHolderSize>(StringComparer.Ordinal);
            int fromPhase = late ? 1 : 0, toPhase = early ? 1 : 2;

            // 1. Parse Before snapshot reports
            string beforePhase = late ? "During" : "Before";
            if (!string.IsNullOrEmpty(beforeOverviewZip) && File.Exists(beforeOverviewZip))
            {
                Dictionary<string, string> pages = ReadHtmlPagesFromZip(beforeOverviewZip);
                res.BeforeOverview = ParseSystemOverviewPages(pages, beforePhase, beforeHprofFile, beforeComps);
                EclipseMatDetailParser.ReadBiggestObjects(pages, fromPhase, holderSizes);
            }
            if (!string.IsNullOrEmpty(beforeSuspectsZip) && File.Exists(beforeSuspectsZip))
            {
                Dictionary<string, string> pages = ReadHtmlPagesFromZip(beforeSuspectsZip);
                beforeSuspects.AddRange(ParseLeakSuspectsPages(pages, "試験前 (Before)"));
                EclipseMatDetailParser.ReadBiggestObjects(pages, fromPhase, holderSizes);
                // The second baseline is already described once as the first interval's During.
                if (!late) res.SuspectDetails.AddRange(EclipseMatDetailParser.ParseSuspects(pages, beforePhase, beforeSuspects));
                EnsureOverview(ref res, true, beforePhase, beforeHprofFile).ParsedReports.Add("Leak_Suspects");
            }
            if (!string.IsNullOrEmpty(beforeTopComponentsZip) && File.Exists(beforeTopComponentsZip))
            {
                beforeComps.AddRange(ParseTopComponentsZip(beforeTopComponentsZip, "Top Component"));
                EnsureOverview(ref res, true, beforePhase, beforeHprofFile).ParsedReports.Add("Top_Components");
            }

            // 2. Parse After snapshot reports
            string afterPhase = early ? "During" : "After";
            if (!string.IsNullOrEmpty(afterOverviewZip) && File.Exists(afterOverviewZip))
            {
                Dictionary<string, string> pages = ReadHtmlPagesFromZip(afterOverviewZip);
                res.AfterOverview = ParseSystemOverviewPages(pages, afterPhase, afterHprofFile, afterComps);
                EclipseMatDetailParser.ReadBiggestObjects(pages, toPhase, holderSizes);
            }
            if (!string.IsNullOrEmpty(afterSuspectsZip) && File.Exists(afterSuspectsZip))
            {
                Dictionary<string, string> pages = ReadHtmlPagesFromZip(afterSuspectsZip);
                afterSuspects.AddRange(ParseLeakSuspectsPages(pages, early ? "中間 (During)" : "試験後 (After)"));
                EclipseMatDetailParser.ReadBiggestObjects(pages, toPhase, holderSizes);
                res.SuspectDetails.AddRange(EclipseMatDetailParser.ParseSuspects(pages, afterPhase, afterSuspects));
                EnsureOverview(ref res, false, afterPhase, afterHprofFile).ParsedReports.Add("Leak_Suspects");
            }
            if (!string.IsNullOrEmpty(afterTopComponentsZip) && File.Exists(afterTopComponentsZip))
            {
                afterComps.AddRange(ParseTopComponentsZip(afterTopComponentsZip, "Top Component"));
                EnsureOverview(ref res, false, afterPhase, afterHprofFile).ParsedReports.Add("Top_Components");
            }

            // 3. Parse two-snapshot comparison reports (suspects2 / compare)
            if (!string.IsNullOrEmpty(suspects2Zip) && File.Exists(suspects2Zip))
            {
                Dictionary<string, string> pages = ReadHtmlPagesFromZip(suspects2Zip);
                List<EclipseMatSuspectItem> s2 = ParseLeakSuspectsPages(pages,
                    early ? "前半差分 (suspects2)" : late ? "後半差分 (suspects2)" : "前後差分 (suspects2)");
                EclipseMatDetailParser.ReadComparedTrees(pages, fromPhase, toPhase, holderSizes);
                res.SuspectDetails.AddRange(EclipseMatDetailParser.ParseSuspects(pages,
                    early ? "Before→During" : late ? "During→After" : "Before→After", s2));
                if (s2.Count > 0)
                {
                    res.HasSuspects2Comparison = true;
                    diffSuspects.AddRange(s2);
                }
                else if (HasNoSuspectMessage(pages))
                {
                    // MAT ran the comparison and says so itself. This is a result, not a missing report.
                    res.HasSuspects2Comparison = true;
                    res.Notes.Add("Eclipse MAT suspects2: 増加した容疑はありません (No leak suspect was found)。");
                }
                else
                {
                    res.Notes.Add("Eclipse MAT suspects2 の ZIP から容疑一覧を抽出できませんでした。容疑なしとは判断しません。");
                }
            }

            List<EclipseMatComponentItem> compareTableItems = new List<EclipseMatComponentItem>();
            if (!string.IsNullOrEmpty(compareZip) && File.Exists(compareZip))
            {
                compareTableItems = ParseCompareZip(compareZip);
                res.HasCompareReport = compareTableItems.Count > 0;
            }

            // 4. Build Overview Before vs. After Deltas
            BuildOverviewDeltas(res);

            // 5. Merge Suspects in priority order: suspects2 -> After -> Before
            HashSet<string> beforeTitles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < beforeSuspects.Count; i++)
            {
                if (!string.IsNullOrEmpty(beforeSuspects[i].Keywords))
                    beforeTitles.Add(beforeSuspects[i].Keywords.Trim());
            }
            for (int i = 0; i < diffSuspects.Count; i++) res.Suspects.Add(diffSuspects[i]);
            for (int i = 0; i < afterSuspects.Count; i++)
            {
                EclipseMatSuspectItem item = afterSuspects[i];
                if (beforeSuspects.Count > 0 && !string.IsNullOrEmpty(item.Keywords) && !beforeTitles.Contains(item.Keywords.Trim()))
                {
                    item.Title = (late ? "[Duringの出力に記載なし] " : "[Beforeの出力に記載なし] ") + item.Title;
                }
                res.Suspects.Add(item);
            }
            // The second baseline is already listed once as the first interval's During.
            if (!late) res.Suspects.AddRange(beforeSuspects);

            // 6. Merge Components (Before vs. After) + Compare table items
            MergeComponents(res, beforeComps, afterComps, compareTableItems, early || late);
            res.HolderSizes = EclipseMatDetailParser.Sorted(holderSizes);

            res.HasData = (res.OverviewDeltas.Count > 0) || (res.Suspects.Count > 0) || (res.Components.Count > 0) || res.HasSuspects2Comparison;
            if (res.HasData)
            {
                res.Status = (res.BeforeOverview != null && res.AfterOverview != null) ? "Success" : "PartialSuccess";
            }
            else
            {
                res.Status = "FallbackError";
                res.WarningMessage = "Eclipse MAT の出力 ZIP から解析結果を抽出できませんでした。通常の解析結果のみを出力します。";
            }

            return res;
        }

        // Each interval uses MAT's own baseline. Merge by metric and measurement kind,
        // keeping absent components unknown even when they appear in the other interval.
        public static EclipseMatComparisonResult MergeSeries(EclipseMatComparisonResult first, EclipseMatComparisonResult second)
        {
            if (string.IsNullOrEmpty(first.AfterHprofFile) || first.AfterHprofFile != second.BeforeHprofFile)
                throw new ArgumentException("MAT の前半と後半で中間ファイルが一致しません。");

            EclipseMatComparisonResult result = new EclipseMatComparisonResult {
                MatInstallPath = first.MatInstallPath, LauncherUsed = first.LauncherUsed,
                BeforeHprofFile = first.BeforeHprofFile, DuringHprofFile = first.AfterHprofFile, AfterHprofFile = second.AfterHprofFile,
                BeforeOverview = first.BeforeOverview, DuringOverview = first.AfterOverview, AfterOverview = second.AfterOverview,
                ExecutionSeconds = first.ExecutionSeconds + second.ExecutionSeconds,
                HasFirstSuspects2 = first.HasSuspects2Comparison, HasSecondSuspects2 = second.HasSuspects2Comparison,
                HasSuspects2Comparison = first.HasSuspects2Comparison && second.HasSuspects2Comparison,
                HasData = first.HasData || second.HasData
            };
            if (result.DuringOverview != null) result.DuringOverview.Phase = "During";
            if (!result.HasData)
            {
                result.Status = "FallbackError";
                result.WarningMessage = "Eclipse MAT の両区間で解析結果を取得できませんでした。通常分析のみを出力します。";
                return result;
            }

            result.Status = first.Status == "Success" && second.Status == "Success" && result.HasSuspects2Comparison
                ? "Success" : "PartialSuccess";
            result.Notes.Add(result.IntervalStatus);
            if (result.Status == "PartialSuccess")
                result.WarningMessage = "Eclipse MAT の一部の結果が未取得です。未計測の差分は N/A と表示します。";

            result.SuspectDetails.AddRange(first.SuspectDetails);
            result.SuspectDetails.AddRange(second.SuspectDetails);
            Dictionary<string, EclipseMatHolderSize> holderSizes = new Dictionary<string, EclipseMatHolderSize>(StringComparer.Ordinal);
            EclipseMatDetailParser.Merge(holderSizes, first.HolderSizes);
            EclipseMatDetailParser.Merge(holderSizes, second.HolderSizes);
            result.HolderSizes = EclipseMatDetailParser.Sorted(holderSizes);

            Dictionary<string, EclipseMatMetricDelta> metrics = new Dictionary<string, EclipseMatMetricDelta>(StringComparer.Ordinal);
            Dictionary<string, EclipseMatComponentItem> components = new Dictionary<string, EclipseMatComponentItem>(StringComparer.Ordinal);
            foreach (EclipseMatComparisonResult interval in new[] { first, second })
            {
                bool early = interval == first;
                string label = early ? "前半" : "後半";
                foreach (string note in interval.Notes) result.Notes.Add(label + " " + note);
                result.Suspects.AddRange(interval.Suspects);
                foreach (EclipseMatMetricDelta d in interval.OverviewDeltas)
                {
                    EclipseMatMetricDelta row;
                    if (!metrics.TryGetValue(d.MetricName, out row))
                    {
                        row = new EclipseMatMetricDelta { MetricName = d.MetricName, Unit = d.Unit,
                            BeforeDisplay = "N/A", DuringDisplay = "N/A", AfterDisplay = "N/A",
                            FirstDeltaDisplay = "N/A", SecondDeltaDisplay = "N/A", FirstRateDisplay = "N/A", SecondRateDisplay = "N/A" };
                        metrics.Add(d.MetricName, row);
                        result.OverviewDeltas.Add(row);
                    }
                    if (early)
                    {
                        row.BeforeDisplay = d.BeforeDisplay;
                        row.DuringDisplay = d.AfterDisplay;
                        row.FirstDeltaDisplay = d.DeltaDisplay;
                        row.FirstRateDisplay = d.ChangePercentDisplay;
                    }
                    else
                    {
                        if (d.BeforeDisplay != "N/A" || row.DuringDisplay == "N/A")
                            row.DuringDisplay = d.BeforeDisplay;
                        row.AfterDisplay = d.AfterDisplay;
                        row.SecondDeltaDisplay = d.DeltaDisplay;
                        row.SecondRateDisplay = d.ChangePercentDisplay;
                    }
                }
                foreach (EclipseMatComponentItem item in interval.Components)
                {
                    string key = item.Category + "\u001f" + item.DetailNote + "\u001f" + item.ComponentName;
                    EclipseMatComponentItem row;
                    if (!components.TryGetValue(key, out row))
                    {
                        row = new EclipseMatComponentItem { Category = item.Category, DetailNote = item.DetailNote, ComponentName = item.ComponentName, Kind = item.Kind };
                        components.Add(key, row);
                    }
                    if (early)
                    {
                        row.HasBefore = item.HasBefore;
                        row.BeforeBytes = item.BeforeBytes;
                        if (item.HasAfter) row.DuringBytes = item.AfterBytes;
                        if (item.HasDelta) row.DeltaBeforeToDuringBytes = item.DeltaBytes;
                    }
                    else
                    {
                        if (item.HasBefore) row.DuringBytes = item.BeforeBytes;
                        row.HasAfter = item.HasAfter;
                        row.AfterBytes = item.AfterBytes;
                        if (item.HasDelta) row.DeltaDuringToAfterBytes = item.DeltaBytes;
                    }
                }
            }
            List<EclipseMatComponentItem> ranked = new List<EclipseMatComponentItem>(components.Values);
            ranked.Sort(delegate(EclipseMatComponentItem x, EclipseMatComponentItem y) {
                int cmp = LargestChange(y).CompareTo(LargestChange(x));
                return cmp != 0 ? cmp : StringComparer.Ordinal.Compare(x.ComponentName, y.ComponentName);
            });
            RemoveRepeated(ranked);
            for (int i = 0; i < Math.Min(40, ranked.Count); i++)
            {
                ranked[i].Rank = i + 1;
                result.Components.Add(ranked[i]);
            }
            return result;
        }

        private static long LargestChange(EclipseMatComponentItem item)
        {
            if (!item.DeltaBeforeToDuringBytes.HasValue && !item.DeltaDuringToAfterBytes.HasValue) return -1;
            return Math.Max(Math.Abs(item.DeltaBeforeToDuringBytes ?? 0), Math.Abs(item.DeltaDuringToAfterBytes ?? 0));
        }

        private static EclipseMatSnapshotOverview EnsureOverview(ref EclipseMatComparisonResult res, bool isBefore, string phase, string hprofFile)
        {
            if (isBefore)
            {
                if (res.BeforeOverview == null)
                {
                    res.BeforeOverview = new EclipseMatSnapshotOverview { Phase = phase, HprofFileName = hprofFile ?? "" };
                }
                return res.BeforeOverview;
            }
            if (res.AfterOverview == null)
            {
                res.AfterOverview = new EclipseMatSnapshotOverview { Phase = phase, HprofFileName = hprofFile ?? "" };
            }
            return res.AfterOverview;
        }

        private static EclipseMatSnapshotOverview ParseSystemOverviewPages(Dictionary<string, string> htmlPages, string phase, string hprofFile, List<ParsedComponentEntry> outConsumers)
        {
            EclipseMatSnapshotOverview ov = new EclipseMatSnapshotOverview();
            ov.Phase = phase;
            ov.HprofFileName = hprofFile ?? "";
            ov.ParsedReports.Add("System_Overview");

            foreach (KeyValuePair<string, string> kv in htmlPages)
            {
                string pageName = kv.Key;
                string html = kv.Value;

                // Parse key-value tables for overview stats
                MatchCollection trs = TrRegex.Matches(html);
                for (int i = 0; i < trs.Count; i++)
                {
                    List<string> cells = ExtractCells(trs[i].Groups[1].Value);
                    if (cells.Count < 2) continue;

                    string k = cells[0].Trim();
                    string v = cells[1].Trim();
                    string kLower = k.ToLowerInvariant();

                    if (!ov.HasUsedHeapBytes && (kLower == "size" || kLower.Contains("used heap") || kLower == "heap size"))
                    {
                        long b;
                        if (TryParseByteSize(v, out b))
                        {
                            ov.UsedHeapBytes = b;
                            ov.HasUsedHeapBytes = true;
                        }
                    }
                    else if (!ov.HasNumberOfObjects && (kLower == "objects" || kLower == "number of objects"))
                    {
                        long n;
                        if (TryParseLongCount(v, out n))
                        {
                            ov.NumberOfObjects = n;
                            ov.HasNumberOfObjects = true;
                        }
                    }
                    else if (!ov.HasNumberOfClasses && (kLower == "classes" || kLower == "number of classes"))
                    {
                        long n;
                        if (TryParseLongCount(v, out n))
                        {
                            ov.NumberOfClasses = n;
                            ov.HasNumberOfClasses = true;
                        }
                    }
                    else if (!ov.HasNumberOfClassLoaders && (kLower == "class loader" || kLower == "class loaders" || kLower == "number of class loaders"))
                    {
                        long n;
                        if (TryParseLongCount(v, out n))
                        {
                            ov.NumberOfClassLoaders = n;
                            ov.HasNumberOfClassLoaders = true;
                        }
                    }
                    else if (!ov.HasNumberOfGcRoots && (kLower == "gc roots" || kLower == "number of gc roots"))
                    {
                        long n;
                        if (TryParseLongCount(v, out n))
                        {
                            ov.NumberOfGcRoots = n;
                            ov.HasNumberOfGcRoots = true;
                        }
                    }
                    else if (kLower == "format" && string.IsNullOrEmpty(ov.JvmFormat))
                    {
                        ov.JvmFormat = v;
                    }
                    else if ((kLower == "time" || kLower == "date") && !string.IsNullOrEmpty(v))
                    {
                        ov.TimestampText = string.IsNullOrEmpty(ov.TimestampText) ? v : (ov.TimestampText + " " + v);
                    }
                    else if (kLower.Contains("unreachable"))
                    {
                        long b;
                        if (TryParseByteSize(v, out b))
                        {
                            ov.UnreachableObjectsBytes = b;
                            ov.HasUnreachableObjects = true;
                        }
                        if (cells.Count >= 3)
                        {
                            long cnt;
                            if (TryParseLongCount(cells[2], out cnt))
                            {
                                ov.UnreachableObjectsCount = cnt;
                                ov.HasUnreachableObjects = true;
                            }
                        }
                    }
                }

                // Also extract Top Consumers from System_Overview if present
                if (pageName.IndexOf("Top_Consumers", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    pageName.IndexOf("Biggest", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    html.IndexOf("Biggest Top-Level Dominator", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    ExtractComponentRowsFromHtml(html, "Top Consumer", outConsumers);
                }
            }

            return ov;
        }

        private static bool HasNoSuspectMessage(Dictionary<string, string> htmlPages)
        {
            foreach (string html in htmlPages.Values)
                if (html.IndexOf("No leak suspect was found", StringComparison.OrdinalIgnoreCase) >= 0) return true;
            return false;
        }

        private static List<EclipseMatSuspectItem> ParseLeakSuspectsPages(Dictionary<string, string> htmlPages, string sourceLabel)
        {
            List<EclipseMatSuspectItem> items = new List<EclipseMatSuspectItem>();

            // Prefer index.html first, then pages containing Leak_Suspects / Problem_Suspect
            List<string> orderedKeys = new List<string>(htmlPages.Keys);
            orderedKeys.Sort(delegate(string a, string b)
            {
                bool aIdx = a.EndsWith("index.html", StringComparison.OrdinalIgnoreCase);
                bool bIdx = b.EndsWith("index.html", StringComparison.OrdinalIgnoreCase);
                if (aIdx != bIdx) return aIdx ? -1 : 1;
                return string.Compare(a, b, StringComparison.OrdinalIgnoreCase);
            });

            HashSet<int> seenIndices = new HashSet<int>();
            for (int k = 0; k < orderedKeys.Count; k++)
            {
                string key = orderedKeys[k];
                string html = htmlPages[key];
                if (html.IndexOf("Problem Suspect", StringComparison.OrdinalIgnoreCase) < 0) continue;

                MatchCollection headingMatches = SuspectHeadingRegex.Matches(html);
                if (headingMatches.Count > 0)
                {
                    for (int i = 0; i < headingMatches.Count; i++)
                    {
                        Match m = headingMatches[i];
                        int idx;
                        if (!int.TryParse(m.Groups[2].Value, out idx)) idx = items.Count + 1;
                        if (seenIndices.Contains(idx)) continue;
                        seenIndices.Add(idx);

                        int startPos = m.Index + m.Length;
                        int endPos = (i + 1 < headingMatches.Count) ? headingMatches[i + 1].Index : Math.Min(html.Length, startPos + 4000);
                        string sectionHtml = html.Substring(startPos, Math.Max(0, endPos - startPos));

                        EclipseMatSuspectItem item = BuildSuspectItemFromSection(sourceLabel, idx, StripHtml(m.Groups[1].Value), sectionHtml);
                        items.Add(item);
                    }
                }
                else
                {
                    // Fallback: split plain text by "Problem Suspect N"
                    string plain = StripHtmlPreserveNewlines(html);
                    MatchCollection textMatches = SuspectTextBlockRegex.Matches(plain);
                    for (int i = 0; i < textMatches.Count; i++)
                    {
                        Match m = textMatches[i];
                        int idx;
                        if (!int.TryParse(m.Groups[1].Value, out idx)) idx = items.Count + 1;
                        if (seenIndices.Contains(idx)) continue;
                        seenIndices.Add(idx);

                        int startPos = m.Index + m.Length;
                        int endPos = (i + 1 < textMatches.Count) ? textMatches[i + 1].Index : Math.Min(plain.Length, startPos + 1500);
                        string body = plain.Substring(startPos, Math.Max(0, endPos - startPos)).Trim();
                        if (body.Length < 10) continue;

                        EclipseMatSuspectItem item = BuildSuspectItemFromPlain(sourceLabel, idx, "Problem Suspect " + idx, body);
                        items.Add(item);
                    }
                }
            }

            return items;
        }

        private static EclipseMatSuspectItem BuildSuspectItemFromSection(string sourceLabel, int idx, string title, string sectionHtml)
        {
            string plain = StripHtmlPreserveNewlines(sectionHtml);
            return BuildSuspectItemFromPlain(sourceLabel, idx, title, plain);
        }

        private static EclipseMatSuspectItem BuildSuspectItemFromPlain(string sourceLabel, int idx, string title, string plain)
        {
            EclipseMatSuspectItem item = new EclipseMatSuspectItem();
            item.SourceReport = sourceLabel;
            item.SuspectIndex = idx;
            item.Title = string.IsNullOrEmpty(title) ? ("Problem Suspect " + idx) : title.Trim();

            string keywords = "";
            Match kwm = KeywordsRegex.Match(plain);
            if (kwm.Success)
            {
                keywords = NormalizeSpace(kwm.Groups[1].Value);
                if (keywords.Length > 240) keywords = keywords.Substring(0, 240) + "...";
            }
            item.Keywords = keywords;

            string desc = NormalizeSpace(plain);
            // Trim trailing "Keywords" or "Details »" from description
            int kwPos = desc.IndexOf("Keywords", StringComparison.OrdinalIgnoreCase);
            if (kwPos > 30) desc = desc.Substring(0, kwPos).Trim();
            int detIdx = desc.IndexOf("Details", StringComparison.OrdinalIgnoreCase);
            if (detIdx > 30) desc = desc.Substring(0, detIdx).Trim();
            if (desc.Length > 420) desc = desc.Substring(0, 420) + "...";
            item.Description = desc;

            Match pm = PercentRegex.Match(desc);
            if (pm.Success)
            {
                double pct;
                if (double.TryParse(pm.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out pct))
                {
                    item.OccupiedPercent = pct;
                    item.HasOccupiedPercent = true;
                }
            }

            Match bm = ByteWithUnitRegex.Match(desc);
            if (bm.Success)
            {
                long b;
                if (TryParseByteSize(bm.Value, out b))
                {
                    item.OccupiedBytes = b;
                    item.HasOccupiedBytes = true;
                }
            }
            if (!item.HasOccupiedBytes)
            {
                // Eclipse MAT classic format: "occupies 300,312,166 (59.03%) bytes"
                Match matBytes = MatClassicBytesRegex.Match(desc);
                if (matBytes.Success)
                {
                    long b;
                    if (TryParseLongCount(matBytes.Groups[1].Value, out b) && b > 0)
                    {
                        item.OccupiedBytes = b;
                        item.HasOccupiedBytes = true;
                    }
                }
            }

            // Severity classification
            bool isDiff = sourceLabel.IndexOf("suspects2", StringComparison.OrdinalIgnoreCase) >= 0;
            if (item.HasOccupiedPercent)
            {
                if (item.OccupiedPercent >= 30.0 || (isDiff && item.OccupiedPercent >= 20.0))
                    item.Severity = "CRITICAL";
                else if (item.OccupiedPercent >= 15.0 || (isDiff && item.OccupiedPercent >= 10.0))
                    item.Severity = "HIGH";
                else if (item.OccupiedPercent >= 5.0)
                    item.Severity = "MEDIUM";
                else
                    item.Severity = "LOW";
            }
            else if (item.HasOccupiedBytes)
            {
                if (item.OccupiedBytes >= 200L * 1024 * 1024) item.Severity = "CRITICAL";
                else if (item.OccupiedBytes >= 50L * 1024 * 1024) item.Severity = "HIGH";
                else if (item.OccupiedBytes >= 10L * 1024 * 1024) item.Severity = "MEDIUM";
                else item.Severity = "LOW";
            }
            else
            {
                item.Severity = isDiff ? "HIGH" : "MEDIUM";
            }

            return item;
        }

        private static List<ParsedComponentEntry> ParseTopComponentsZip(string zipPath, string category)
        {
            List<ParsedComponentEntry> list = new List<ParsedComponentEntry>();
            Dictionary<string, string> htmlPages = ReadHtmlPagesFromZip(zipPath);
            foreach (KeyValuePair<string, string> kv in htmlPages)
            {
                ExtractComponentRowsFromHtml(kv.Value, category, list);
            }
            return list;
        }

        // "# Objects" and "Number of Objects" are counts, not the name of a row.
        private static bool IsNameHeader(string header)
        {
            if (header.StartsWith("#", StringComparison.Ordinal) || header.StartsWith("number", StringComparison.Ordinal) || header == "objects") return false;
            return header.Contains("class") || header.Contains("component") || header.Contains("package") || header.Contains("object") || header.Contains("label");
        }

        private static string KindOf(string html, int position)
        {
            Match heading = LastHeadingRegex.Match(html, position);
            string text = heading.Success ? StripHtml(heading.Groups[1].Value) : "";
            if (text.IndexOf("Class Loaders", StringComparison.OrdinalIgnoreCase) >= 0) return "ClassLoader";
            if (text.IndexOf("Packages", StringComparison.OrdinalIgnoreCase) >= 0) return "パッケージ";
            if (text.IndexOf("Dominator Classes", StringComparison.OrdinalIgnoreCase) >= 0) return "クラス";
            return text.IndexOf("Biggest Objects", StringComparison.OrdinalIgnoreCase) >= 0 ? "オブジェクト" : "";
        }

        private static void ExtractComponentRowsFromHtml(string html, string category, List<ParsedComponentEntry> target)
        {
            MatchCollection trs = TrRegex.Matches(html);
            int nameCol = -1;
            int retainedCol = -1;
            int shallowCol = -1;
            int percentCol = -1;
            string kind = "";
            List<string> packagePath = new List<string>();

            for (int i = 0; i < trs.Count; i++)
            {
                string trHtml = trs[i].Groups[1].Value;
                List<string> cells = ExtractCells(trHtml);
                if (cells.Count < 2) continue;

                // Detect table header row
                bool isHeader = trHtml.IndexOf("<th", StringComparison.OrdinalIgnoreCase) >= 0;
                if (isHeader)
                {
                    nameCol = -1; retainedCol = -1; shallowCol = -1; percentCol = -1;
                    kind = KindOf(html, trs[i].Index);
                    packagePath.Clear();
                    for (int c = 0; c < cells.Count; c++)
                    {
                        string h = cells[c].ToLowerInvariant();
                        if (nameCol < 0 && IsNameHeader(h))
                            nameCol = c;
                        // "Retained Heap, %" is a share. Taking it as the size turned 43.15 % into 43 bytes.
                        else if (h.Contains("%") || h.Contains("percent"))
                            percentCol = c;
                        else if (h.StartsWith("avg", StringComparison.Ordinal))
                            continue;
                        else if (h.Contains("retained"))
                            retainedCol = c;
                        else if (h.Contains("shallow") || h == "used heap size")
                            shallowCol = c;
                    }
                    continue;
                }

                if (nameCol < 0 || (retainedCol < 0 && shallowCol < 0)) continue;
                int sizeCol = (retainedCol >= 0) ? retainedCol : shallowCol;
                if (nameCol >= cells.Count || sizeCol >= cells.Count) continue;

                MatNameCell cell = MatNameCell.Parse(TdThRegex.Matches(trHtml)[nameCol].Groups[2].Value);
                string name = CleanMatObjectName(cell.Text);
                if (string.IsNullOrEmpty(name)) continue;
                if (kind == "パッケージ")
                {
                    // The package table is a tree of single name parts below <all>.
                    while (packagePath.Count > cell.Depth) packagePath.RemoveAt(packagePath.Count - 1);
                    packagePath.Add(name);
                    if (cell.Depth > 0) name = string.Join(".", packagePath.ToArray(), 1, packagePath.Count - 1);
                }
                string nameLower = name.ToLowerInvariant();
                if (nameLower == "total" || nameLower.StartsWith("total:") || nameLower == "totals" || nameLower.StartsWith("...")) continue;

                long bytes;
                if (!TryParseByteSize(cells[sizeCol], out bytes))
                {
                    if (!TryParseLongCount(cells[sizeCol], out bytes)) continue;
                }
                if (bytes <= 0) continue;

                double pct = 0.0;
                bool hasPct = false;
                if (percentCol >= 0 && percentCol < cells.Count)
                {
                    Match pm = PercentRegex.Match(cells[percentCol]);
                    if (pm.Success && double.TryParse(pm.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out pct))
                    {
                        hasPct = true;
                    }
                }

                ParsedComponentEntry entry = new ParsedComponentEntry();
                entry.Category = category;
                entry.Name = name;
                entry.Bytes = bytes;
                entry.SharePercent = pct;
                entry.HasShare = hasPct;
                entry.Kind = kind;
                entry.Note = (retainedCol >= 0 ? "Retained Heap (MAT)" : "Shallow Heap (MAT)") + (kind.Length == 0 ? "" : " / " + kind);
                target.Add(entry);
            }
        }

        private static List<EclipseMatComponentItem> ParseCompareZip(string zipPath)
        {
            List<EclipseMatComponentItem> items = new List<EclipseMatComponentItem>();
            Dictionary<string, string> htmlPages = ReadHtmlPagesFromZip(zipPath);
            foreach (KeyValuePair<string, string> kv in htmlPages)
            {
                MatchCollection trs = TrRegex.Matches(kv.Value);
                int nameCol = -1;
                int deltaCol = -1;
                for (int i = 0; i < trs.Count; i++)
                {
                    string trHtml = trs[i].Groups[1].Value;
                    List<string> cells = ExtractCells(trHtml);
                    if (cells.Count < 2) continue;
                    if (trHtml.IndexOf("<th", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        nameCol = -1; deltaCol = -1;
                        for (int c = 0; c < cells.Count; c++)
                        {
                            string h = cells[c].ToLowerInvariant();
                            if (nameCol < 0 && (h.Contains("class") || h.Contains("label") || h.Contains("object"))) nameCol = c;
                            else if (h.Contains("shallow") || h.Contains("retained") || h.Contains("delta") || h.Contains("diff")) deltaCol = c;
                        }
                        continue;
                    }
                    if (nameCol < 0 || deltaCol < 0 || nameCol >= cells.Count || deltaCol >= cells.Count) continue;
                    string name = CleanMatObjectName(cells[nameCol].Trim());
                    if (string.IsNullOrEmpty(name) || name.StartsWith("Total", StringComparison.OrdinalIgnoreCase)) continue;
                    long deltaBytes;
                    if (!TryParseSignedByteSize(cells[deltaCol], out deltaBytes)) continue;
                    if (deltaBytes == 0) continue;

                    EclipseMatComponentItem ci = new EclipseMatComponentItem();
                    ci.Category = "Compare Table";
                    ci.ComponentName = name;
                    ci.DeltaBytes = deltaBytes;
                    ci.HasDelta = true;
                    ci.Status = deltaBytes > 0 ? "増加" : "減少";
                    ci.DetailNote = "MAT Compare レポート差分";
                    items.Add(ci);
                }
            }
            return items;
        }

        private static void BuildOverviewDeltas(EclipseMatComparisonResult res)
        {
            EclipseMatSnapshotOverview b = res.BeforeOverview;
            EclipseMatSnapshotOverview a = res.AfterOverview;
            if (b == null && a == null) return;

            AddByteMetricDelta(res.OverviewDeltas, "使用ヒープ総量 (MAT Used Heap)",
                b != null && b.HasUsedHeapBytes, b != null ? b.UsedHeapBytes : 0,
                a != null && a.HasUsedHeapBytes, a != null ? a.UsedHeapBytes : 0);

            AddCountMetricDelta(res.OverviewDeltas, "総オブジェクト数 (Objects)",
                b != null && b.HasNumberOfObjects, b != null ? b.NumberOfObjects : 0,
                a != null && a.HasNumberOfObjects, a != null ? a.NumberOfObjects : 0);

            AddCountMetricDelta(res.OverviewDeltas, "ロード済みクラス数 (Classes)",
                b != null && b.HasNumberOfClasses, b != null ? b.NumberOfClasses : 0,
                a != null && a.HasNumberOfClasses, a != null ? a.NumberOfClasses : 0);

            AddCountMetricDelta(res.OverviewDeltas, "ClassLoader 数 (Class Loaders)",
                b != null && b.HasNumberOfClassLoaders, b != null ? b.NumberOfClassLoaders : 0,
                a != null && a.HasNumberOfClassLoaders, a != null ? a.NumberOfClassLoaders : 0);

            AddCountMetricDelta(res.OverviewDeltas, "GC Root 数 (GC Roots)",
                b != null && b.HasNumberOfGcRoots, b != null ? b.NumberOfGcRoots : 0,
                a != null && a.HasNumberOfGcRoots, a != null ? a.NumberOfGcRoots : 0);

            if ((b != null && b.HasUnreachableObjects) || (a != null && a.HasUnreachableObjects))
            {
                AddByteMetricDelta(res.OverviewDeltas, "Unreachable オブジェクト容量",
                    b != null && b.HasUnreachableObjects, b != null ? b.UnreachableObjectsBytes : 0,
                    a != null && a.HasUnreachableObjects, a != null ? a.UnreachableObjectsBytes : 0);
            }
        }

        private static void AddByteMetricDelta(List<EclipseMatMetricDelta> list, string name, bool hasB, long valB, bool hasA, long valA)
        {
            if (!hasB && !hasA) return;
            EclipseMatMetricDelta d = new EclipseMatMetricDelta();
            d.MetricName = name;
            d.Unit = "MB";
            d.BeforeDisplay = hasB ? string.Format(CultureInfo.InvariantCulture, "{0:N2} MB", valB / MB) : "N/A";
            d.AfterDisplay = hasA ? string.Format(CultureInfo.InvariantCulture, "{0:N2} MB", valA / MB) : "N/A";
            if (hasB && hasA)
            {
                long diff = valA - valB;
                d.DeltaDisplay = string.Format(CultureInfo.InvariantCulture, "{0:+0.00;-0.00;0.00} MB", diff / MB);
                if (valB > 0)
                {
                    double pct = (100.0 * diff) / valB;
                    d.ChangePercentDisplay = string.Format(CultureInfo.InvariantCulture, "{0:+0.0;-0.0;0.0}%", pct);
                    if (pct >= 25.0) d.Assessment = "大幅増加 (要精査)";
                    else if (pct >= 10.0) d.Assessment = "増加傾向";
                    else if (pct <= -10.0) d.Assessment = "減少 (解放傾向)";
                    else d.Assessment = "横ばい";
                }
                else
                {
                    d.ChangePercentDisplay = "N/A";
                    d.Assessment = diff > 0 ? "増加" : "変化なし";
                }
            }
            else
            {
                d.DeltaDisplay = "N/A";
                d.ChangePercentDisplay = "N/A";
                d.Assessment = "単一時点のみ";
            }
            list.Add(d);
        }

        private static void AddCountMetricDelta(List<EclipseMatMetricDelta> list, string name, bool hasB, long valB, bool hasA, long valA)
        {
            if (!hasB && !hasA) return;
            EclipseMatMetricDelta d = new EclipseMatMetricDelta();
            d.MetricName = name;
            d.Unit = "件";
            d.BeforeDisplay = hasB ? valB.ToString("N0", CultureInfo.InvariantCulture) : "N/A";
            d.AfterDisplay = hasA ? valA.ToString("N0", CultureInfo.InvariantCulture) : "N/A";
            if (hasB && hasA)
            {
                long diff = valA - valB;
                d.DeltaDisplay = string.Format(CultureInfo.InvariantCulture, "{0:+#,##0;-#,##0;0}", diff);
                if (valB > 0)
                {
                    double pct = (100.0 * diff) / valB;
                    d.ChangePercentDisplay = string.Format(CultureInfo.InvariantCulture, "{0:+0.0;-0.0;0.0}%", pct);
                    if (pct >= 25.0) d.Assessment = "大幅増加 (要精査)";
                    else if (pct >= 10.0) d.Assessment = "増加傾向";
                    else if (pct <= -10.0) d.Assessment = "減少";
                    else d.Assessment = "横ばい";
                }
                else
                {
                    d.ChangePercentDisplay = "N/A";
                    d.Assessment = diff > 0 ? "増加" : "変化なし";
                }
            }
            else
            {
                d.DeltaDisplay = "N/A";
                d.ChangePercentDisplay = "N/A";
                d.Assessment = "単一時点のみ";
            }
            list.Add(d);
        }

        private static void MergeComponents(
            EclipseMatComparisonResult res,
            List<ParsedComponentEntry> beforeComps,
            List<ParsedComponentEntry> afterComps,
            List<EclipseMatComponentItem> compareTableItems, bool series)
        {
            Dictionary<string, EclipseMatComponentItem> merged = new Dictionary<string, EclipseMatComponentItem>(StringComparer.Ordinal);

            for (int i = 0; i < beforeComps.Count; i++)
            {
                ParsedComponentEntry e = beforeComps[i];
                EclipseMatComponentItem item;
                string key = e.Category + "\u001f" + e.Note + "\u001f" + e.Name;
                if (!merged.TryGetValue(key, out item))
                {
                    item = new EclipseMatComponentItem
                    {
                        Category = e.Category,
                        ComponentName = e.Name,
                        DetailNote = e.Note,
                        Kind = e.Kind
                    };
                    merged[key] = item;
                }
                if (!item.HasBefore || e.Bytes > item.BeforeBytes)
                {
                    item.BeforeBytes = e.Bytes;
                    item.HasBefore = true;
                }
            }

            for (int i = 0; i < afterComps.Count; i++)
            {
                ParsedComponentEntry e = afterComps[i];
                EclipseMatComponentItem item;
                string key = e.Category + "\u001f" + e.Note + "\u001f" + e.Name;
                if (!merged.TryGetValue(key, out item))
                {
                    item = new EclipseMatComponentItem
                    {
                        Category = e.Category,
                        ComponentName = e.Name,
                        DetailNote = e.Note,
                        Kind = e.Kind
                    };
                    merged[key] = item;
                }
                if (!item.HasAfter || e.Bytes > item.AfterBytes)
                {
                    item.AfterBytes = e.Bytes;
                    item.HasAfter = true;
                    if (e.HasShare)
                    {
                        item.AfterSharePercent = e.SharePercent;
                        item.HasAfterShare = true;
                    }
                }
            }

            List<EclipseMatComponentItem> list = new List<EclipseMatComponentItem>(merged.Values);
            for (int i = 0; i < list.Count; i++)
            {
                EclipseMatComponentItem it = list[i];
                it.HasDelta = it.HasBefore && it.HasAfter;
                if (!it.HasDelta)
                {
                    it.Status = it.HasAfter ? "Before未掲載" : "After未掲載";
                    continue;
                }
                it.DeltaBytes = it.AfterBytes - it.BeforeBytes;
                if (it.DeltaBytes > 0)
                {
                    double ratio = (it.BeforeBytes > 0) ? ((double)it.DeltaBytes / it.BeforeBytes) : 1.0;
                    it.Status = (ratio >= 0.30 || it.DeltaBytes >= 10L * 1024 * 1024) ? "大幅増加" : "増加";
                }
                else if (it.DeltaBytes < 0)
                {
                    it.Status = "減少";
                }
                else
                {
                    it.Status = "変化小";
                }
            }

            // Append Compare Table items if not already merged
            HashSet<string> mergedKeys = new HashSet<string>(StringComparer.Ordinal);
            for (int i = 0; i < list.Count; i++)
            {
                EclipseMatComponentItem existingItem = list[i];
                mergedKeys.Add(existingItem.Category + "\u001f" + existingItem.DetailNote + "\u001f" + existingItem.ComponentName);
            }
            for (int i = 0; i < compareTableItems.Count; i++)
            {
                EclipseMatComponentItem ci = compareTableItems[i];
                string key = ci.Category + "\u001f" + ci.DetailNote + "\u001f" + ci.ComponentName;
                if (mergedKeys.Contains(key)) continue;
                mergedKeys.Add(key);
                list.Add(ci);
            }

            list.Sort(delegate(EclipseMatComponentItem x, EclipseMatComponentItem y)
            {
                int cmp = y.HasDelta.CompareTo(x.HasDelta);
                if (cmp != 0) return cmp;
                cmp = y.DeltaBytes.CompareTo(x.DeltaBytes);
                if (cmp != 0) return cmp;
                return y.AfterBytes.CompareTo(x.AfterBytes);
            });

            RemoveRepeated(list);
            int limit = series ? list.Count : Math.Min(list.Count, 40);
            for (int i = 0; i < limit; i++)
            {
                list[i].Rank = i + 1;
                res.Components.Add(list[i]);
            }
        }

        // System_Overview and Top_Components print the same consumer tables. Keep one of two equal rows.
        private static void RemoveRepeated(List<EclipseMatComponentItem> list)
        {
            HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
            list.RemoveAll(delegate(EclipseMatComponentItem item) {
                return !seen.Add(string.Join("\u001f", new string[] { item.DetailNote, item.ComponentName,
                    item.HasBefore + ":" + item.BeforeBytes, item.DuringBytes + "", item.HasAfter + ":" + item.AfterBytes }));
            });
        }

        private static Dictionary<string, string> ReadHtmlPagesFromZip(string zipPath)
        {
            Dictionary<string, string> pages = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            using (FileStream fs = new FileStream(zipPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (ZipArchive za = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                for (int i = 0; i < za.Entries.Count; i++)
                {
                    ZipArchiveEntry entry = za.Entries[i];
                    if (entry.FullName.EndsWith(".html", StringComparison.OrdinalIgnoreCase) ||
                        entry.FullName.EndsWith(".htm", StringComparison.OrdinalIgnoreCase))
                    {
                        using (Stream s = entry.Open())
                        using (StreamReader sr = new StreamReader(s, Encoding.UTF8, true))
                        {
                            pages[entry.FullName] = sr.ReadToEnd();
                        }
                    }
                }
            }
            return pages;
        }

        private static List<string> ExtractCells(string trInnerHtml)
        {
            List<string> list = new List<string>();
            MatchCollection ms = TdThRegex.Matches(trInnerHtml);
            for (int i = 0; i < ms.Count; i++)
            {
                list.Add(StripHtml(ms[i].Groups[2].Value));
            }
            return list;
        }

        internal static string StripHtml(string html)
        {
            if (string.IsNullOrEmpty(html)) return "";
            string noScript = ScriptStyleRegex.Replace(html, " ");
            string noTags = TagRegex.Replace(noScript, " ");
            string decoded = DecodeHtmlEntities(noTags);
            return NormalizeSpace(decoded);
        }

        private static string StripHtmlPreserveNewlines(string html)
        {
            if (string.IsNullOrEmpty(html)) return "";
            string noScript = ScriptStyleRegex.Replace(html, " ");
            string withBreaks = BlockTagBreakRegex.Replace(noScript, "\n");
            string noTags = TagRegex.Replace(withBreaks, " ");
            return DecodeHtmlEntities(noTags);
        }

        private static string NormalizeSpace(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return WhitespaceRegex.Replace(text, " ").Trim();
        }

        private static string DecodeHtmlEntities(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Replace("&nbsp;", " ")
                 .Replace("&amp;", "&")
                 .Replace("&lt;", "<")
                 .Replace("&gt;", ">")
                 .Replace("&quot;", "\"")
                 .Replace("&#39;", "'")
                 .Replace("&apos;", "'")
                 .Replace("&raquo;", "»")
                 .Replace("&laquo;", "«");
            s = NumericEntityRegex.Replace(s, delegate(Match m)
            {
                int code;
                if (int.TryParse(m.Groups[1].Value, out code) && code >= 32 && code <= 0xFFFF)
                    return ((char)code).ToString();
                return " ";
            });
            s = HexEntityRegex.Replace(s, delegate(Match m)
            {
                int code;
                if (int.TryParse(m.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out code) && code >= 32 && code <= 0xFFFF)
                    return ((char)code).ToString();
                return " ";
            });
            return s;
        }

        private static string CleanMatObjectName(string name)
        {
            if (string.IsNullOrEmpty(name)) return "";
            // Remove trailing "@ 0x7f123456" hex address suffix if present for clean Before/After matching
            string cleaned = MatAddressSuffixRegex.Replace(name, "").Trim();
            return cleaned;
        }

        private static bool TryParseLongCount(string text, out long value)
        {
            value = 0;
            if (string.IsNullOrEmpty(text)) return false;
            string s = text.Trim();
            Match m = LeadingIntRegex.Match(s);
            if (!m.Success) return false;
            string digits = m.Value.Replace(",", "");
            return long.TryParse(digits, NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
        }

        private static bool TryParseByteSize(string text, out long bytes)
        {
            bytes = 0;
            if (string.IsNullOrEmpty(text)) return false;
            Match m = ByteWithUnitRegex.Match(text);
            if (m.Success)
            {
                double val;
                if (!double.TryParse(m.Groups[1].Value.Replace(",", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out val))
                    return false;
                string unit = m.Groups[2].Value.ToUpperInvariant();
                if (unit == "GB" || unit == "GIB") bytes = (long)Math.Round(val * 1024.0 * 1024.0 * 1024.0);
                else if (unit == "MB" || unit == "MIB") bytes = (long)Math.Round(val * 1024.0 * 1024.0);
                else if (unit == "KB" || unit == "KIB") bytes = (long)Math.Round(val * 1024.0);
                else bytes = (long)Math.Round(val);
                return true;
            }
            return TryParseLongCount(text, out bytes);
        }

        internal static bool TryParseSignedByteSize(string text, out long bytes)
        {
            bytes = 0;
            if (string.IsNullOrEmpty(text)) return false;
            string trimmed = text.Trim();
            bool neg = trimmed.StartsWith("-", StringComparison.Ordinal);
            string unsignedText = trimmed.TrimStart('+', '-', ' ');
            long absVal;
            if (!TryParseByteSize(unsignedText, out absVal)) return false;
            bytes = neg ? -absVal : absVal;
            return true;
        }
    }
}
