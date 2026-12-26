using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Net;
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
        public string SourceReport { get; set; } // e.g. "試験後 (After)" or "前後の差分 (suspects2)"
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
        public string Status { get; set; }        // "大幅に増加", "増加", "変化なし", "減少", or that one dump does not list it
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
            get
            {
                const string first = "前半（Before → During）", second = "後半（During → After）";
                return "Eclipse MAT の差分レポート (suspects2) は、" + (HasFirstSuspects2 && HasSecondSuspects2 ? first + "・" + second + "とも取得しました。"
                    : !HasFirstSuspects2 && !HasSecondSuspects2 ? first + "・" + second + "とも取得できませんでした。"
                    : (HasFirstSuspects2 ? first : second) + "だけを取得しました。");
            }
        }
        public bool HasFirstSuspects2 { get; set; }
        public bool HasSecondSuspects2 { get; set; }
        public bool IsSeries { get { return !string.IsNullOrEmpty(DuringHprofFile); } }
        // One dump only: nothing is missing, there is just nothing to compare it with.
        public bool IsSingle { get { return string.IsNullOrEmpty(BeforeHprofFile) || string.IsNullOrEmpty(AfterHprofFile); } }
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

        // Name, the three measurements, both changes and both rates of change.
        public string[] SeriesOverviewRow(int index)
        {
            EclipseMatMetricDelta d = OverviewDeltas[index];
            return new[] { d.MetricName, d.BeforeDisplay, d.DuringDisplay, d.AfterDisplay, d.FirstDeltaDisplay,
                d.SecondDeltaDisplay, d.FirstRateDisplay, d.SecondRateDisplay };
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
            @"<h([1-6])\b[^>]*>((?:(?!</h\1>).)*?Problem\s+Suspect\s+(\d+)(?:(?!</h\1>).)*)</h\1>",
            RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex SuspectTextBlockRegex = new Regex(
            @"Problem\s+Suspect\s+(\d+)\b",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex PercentRegex = new Regex(
            @"(\d{1,3}(?:\.\d+)?)\s*%",
            RegexOptions.Compiled);
        // Not inside a word: the end of an address such as 0x7600000b is no number of bytes.
        private static readonly Regex ByteWithUnitRegex = new Regex(
            @"(?<!\w)([\d,]+(?:\.\d+)?)\s*(bytes?|B|KB|KiB|MB|MiB|GB|GiB)\b",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);
        // Headings of a suspect, each on a line of its own. A class name may contain the same words.
        private static readonly Regex KeywordsRegex = new Regex(@"^Keywords(?=[\s:]|$)[\s:]*", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex DetailsRegex = new Regex(@"^Details\s*(?:»|$)", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex SpaceBeforePunctuationRegex = new Regex(@"\s+(?=[,.;:)](?:\s|$))", RegexOptions.Compiled);
        // "occupies 300,312,166 (59.03%) bytes"
        private static readonly Regex OccupiedRegex = new Regex(@"(?<!\w)([\d,]+)\s*\((\d{1,3}(?:\.\d+)?)\s*%\)\s*bytes?", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex BlockTagBreakRegex = new Regex(@"</?(p|div|br|li|tr|h[1-6])\b[^>]*>", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex MatAddressSuffixRegex = new Regex(@"\s*@\s*0x[0-9a-fA-F]+\b", RegexOptions.Compiled);
        private static readonly Regex LastHeadingRegex = new Regex(@"<h[1-6]\b[^>]*>(.*?)</h[1-6]>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.RightToLeft);
        private static readonly Regex LeadingIntRegex = new Regex(@"^[\+\-]?[\d,]+", RegexOptions.Compiled);

        // The reports that list suspects, as sheet 10 names them.
        private const string SourceFirstHalf = "前半の差分 (suspects2)", SourceSecondHalf = "後半の差分 (suspects2)",
            SourceBefore = "試験前 (Before)", SourceDuring = "中間 (During)", SourceAfter = "試験後 (After)";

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
                beforeSuspects.AddRange(ParseLeakSuspectsPages(pages, SourceBefore));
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
                afterSuspects.AddRange(ParseLeakSuspectsPages(pages, early ? SourceDuring : SourceAfter));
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
                    early ? SourceFirstHalf : late ? SourceSecondHalf : "前後の差分 (suspects2)");
                EclipseMatDetailParser.ReadComparedTrees(pages, fromPhase, toPhase, holderSizes);
                res.SuspectDetails.AddRange(EclipseMatDetailParser.ParseSuspects(pages,
                    early ? "Before → During" : late ? "During → After" : "Before → After", s2));
                if (s2.Count > 0)
                {
                    res.HasSuspects2Comparison = true;
                    diffSuspects.AddRange(s2);
                }
                else if (HasNoSuspectMessage(pages))
                {
                    // MAT ran the comparison and says so itself. This is a result, not a missing report.
                    res.HasSuspects2Comparison = true;
                    res.Notes.Add("Eclipse MAT の差分レポート (suspects2) に、増加した容疑はありませんでした（No leak suspect was found）。");
                }
                else
                {
                    res.Notes.Add("Eclipse MAT の差分レポート (suspects2) から、容疑の一覧を読み取れませんでした（容疑がないという意味ではありません）。");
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
            HashSet<string> knownBefore = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (EclipseMatSuspectItem item in beforeSuspects) knownBefore.Add(FirstKeyword(item));
            for (int i = 0; i < diffSuspects.Count; i++) res.Suspects.Add(diffSuspects[i]);
            for (int i = 0; i < afterSuspects.Count; i++)
            {
                EclipseMatSuspectItem item = afterSuspects[i];
                if (beforeSuspects.Count > 0 && FirstKeyword(item).Length > 0 && !knownBefore.Contains(FirstKeyword(item)))
                    item.Title += late ? "（During のレポートには記載なし）" : "（Before のレポートには記載なし）";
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
                bool complete = (res.BeforeOverview != null || res.BeforeHprofFile.Length == 0) && (res.AfterOverview != null || res.AfterHprofFile.Length == 0);
                res.Status = complete ? "Success" : "PartialSuccess";
            }
            else
            {
                res.Status = "FallbackError";
                res.WarningMessage = "Eclipse MAT のレポートから結果を読み取れませんでした。本ツールの分析結果だけを出力します。";
            }

            return res;
        }

        // Each interval uses MAT's own baseline. Merge by metric and measurement kind,
        // keeping absent components unknown even when they appear in the other interval.
        public static EclipseMatComparisonResult MergeSeries(EclipseMatComparisonResult first, EclipseMatComparisonResult second)
        {
            if (string.IsNullOrEmpty(first.AfterHprofFile) || first.AfterHprofFile != second.BeforeHprofFile)
                throw new ArgumentException("Eclipse MAT の前半と後半で、中間（During）のファイルが一致しません。");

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
                result.WarningMessage = "Eclipse MAT の結果を前半・後半とも取得できませんでした。本ツールの分析結果だけを出力します。";
                return result;
            }

            result.Status = first.Status == "Success" && second.Status == "Success" && result.HasSuspects2Comparison
                ? "Success" : "PartialSuccess";
            result.Notes.Add(result.IntervalStatus);
            if (result.Status == "PartialSuccess")
                result.WarningMessage = "Eclipse MAT の結果の一部を取得できませんでした。計測できなかった増減は N/A と表示します。";

            result.SuspectDetails.AddRange(first.SuspectDetails);
            result.SuspectDetails.AddRange(second.SuspectDetails);
            Dictionary<string, EclipseMatHolderSize> holderSizes = new Dictionary<string, EclipseMatHolderSize>(StringComparer.Ordinal);
            EclipseMatDetailParser.Merge(holderSizes, first.HolderSizes);
            EclipseMatDetailParser.Merge(holderSizes, second.HolderSizes);
            result.HolderSizes = EclipseMatDetailParser.Sorted(holderSizes);

            // As with two dumps: the comparisons first, then the later dump before the earlier one.
            foreach (string source in new string[] { SourceFirstHalf, SourceSecondHalf, SourceAfter, SourceDuring, SourceBefore })
                foreach (EclipseMatComparisonResult interval in new[] { first, second })
                    foreach (EclipseMatSuspectItem item in interval.Suspects)
                        if (item.SourceReport == source) result.Suspects.Add(item);

            Dictionary<string, EclipseMatMetricDelta> metrics = new Dictionary<string, EclipseMatMetricDelta>(StringComparer.Ordinal);
            Dictionary<string, EclipseMatComponentItem> components = new Dictionary<string, EclipseMatComponentItem>(StringComparer.Ordinal);
            foreach (EclipseMatComparisonResult interval in new[] { first, second })
            {
                bool early = interval == first;
                string label = early ? "前半" : "後半";
                foreach (string note in interval.Notes) result.Notes.Add(label + ": " + note);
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
                if (cmp == 0) cmp = LargestSize(y).CompareTo(LargestSize(x));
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

        private static long LargestSize(EclipseMatComponentItem item)
        {
            return Math.Max(item.AfterBytes, Math.Max(item.DuringBytes ?? 0, item.BeforeBytes));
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
                        if (!int.TryParse(m.Groups[3].Value, out idx)) idx = items.Count + 1;
                        if (!seenIndices.Add(idx)) continue;

                        int startPos = m.Index + m.Length;
                        int endPos = (i + 1 < headingMatches.Count) ? headingMatches[i + 1].Index : Math.Min(html.Length, startPos + 16000);
                        items.Add(BuildSuspectItemFromPlain(sourceLabel, idx, StripHtml(m.Groups[2].Value),
                            StripHtmlPreserveNewlines(html.Substring(startPos, endPos - startPos))));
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

                        int startPos = m.Index + m.Length;
                        int endPos = (i + 1 < textMatches.Count) ? textMatches[i + 1].Index : Math.Min(plain.Length, startPos + 4000);
                        string body = plain.Substring(startPos, endPos - startPos).Trim();
                        // A mention without a description (a link, a table of contents) is not the suspect itself.
                        if (body.Length < 10 || !seenIndices.Add(idx)) continue;
                        items.Add(BuildSuspectItemFromPlain(sourceLabel, idx, "Problem Suspect " + idx, body));
                    }
                }
            }

            return items;
        }

        private static string FirstKeyword(EclipseMatSuspectItem item)
        {
            int end = item.Keywords.IndexOf('\n');
            return end < 0 ? item.Keywords : item.Keywords.Substring(0, end);
        }

        // One line per HTML block: the description, "Keywords" with the keywords, "Details »".
        private static EclipseMatSuspectItem BuildSuspectItemFromPlain(string sourceLabel, int idx, string title, string plain)
        {
            EclipseMatSuspectItem item = new EclipseMatSuspectItem();
            item.SourceReport = sourceLabel;
            item.SuspectIndex = idx;
            item.Title = string.IsNullOrEmpty(title) ? ("Problem Suspect " + idx) : title.Trim();

            List<string> description = new List<string>(), keywords = new List<string>();
            List<string> target = description;
            foreach (string part in plain.Split('\n'))
            {
                string line = NormalizeSpace(part);
                if (DetailsRegex.IsMatch(line)) break;
                Match heading = KeywordsRegex.Match(line);
                if (heading.Success)
                {
                    target = keywords;
                    line = line.Substring(heading.Length);
                }
                if (line.Length > 0) target.Add(line);
            }
            item.Keywords = Shorten(string.Join("\n", keywords.ToArray()), 400);
            string text = SpaceBeforePunctuationRegex.Replace(string.Join(" ", description.ToArray()), "");
            item.Description = Shorten(text, 420);

            Match occupied = OccupiedRegex.Match(text);
            double share;
            string pctText = occupied.Success ? occupied.Groups[2].Value : PercentRegex.Match(text).Groups[1].Value;
            if (double.TryParse(pctText, NumberStyles.Float, CultureInfo.InvariantCulture, out share))
            {
                item.OccupiedPercent = share;
                item.HasOccupiedPercent = true;
            }
            long size;
            if (occupied.Success ? TryParseLongCount(occupied.Groups[1].Value, out size) : TryParseByteSize(ByteWithUnitRegex.Match(text).Value, out size))
            {
                item.OccupiedBytes = size;
                item.HasOccupiedBytes = true;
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

        private static string Shorten(string text, int length)
        {
            return text.Length <= length ? text : text.Substring(0, length).TrimEnd() + "…";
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
                MatchCollection rawCells = TdThRegex.Matches(trHtml);
                if (rawCells.Count < 2) continue;
                List<string> cells = new List<string>(rawCells.Count);
                for (int c = 0; c < rawCells.Count; c++)
                    cells.Add(StripHtml(rawCells[c].Groups[2].Value));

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

                MatNameCell cell = MatNameCell.Parse(rawCells[nameCol].Groups[2].Value);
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
                entry.Note = (retainedCol >= 0 ? "Retained Heap" : "Shallow Heap") + (kind.Length == 0 ? "" : "（" + kind + "別）");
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
                    ci.DetailNote = "2 つのダンプの差分";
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

            EclipseMatSnapshotOverview none = new EclipseMatSnapshotOverview();
            b = b ?? none;
            a = a ?? none;
            AddMetricDelta(res.OverviewDeltas, "使用ヒープ (Used Heap)", true, b.HasUsedHeapBytes, b.UsedHeapBytes, a.HasUsedHeapBytes, a.UsedHeapBytes);
            AddMetricDelta(res.OverviewDeltas, "オブジェクト数 (Objects)", false, b.HasNumberOfObjects, b.NumberOfObjects, a.HasNumberOfObjects, a.NumberOfObjects);
            AddMetricDelta(res.OverviewDeltas, "クラス数 (Classes)", false, b.HasNumberOfClasses, b.NumberOfClasses, a.HasNumberOfClasses, a.NumberOfClasses);
            AddMetricDelta(res.OverviewDeltas, "ClassLoader の数 (Class Loaders)", false, b.HasNumberOfClassLoaders, b.NumberOfClassLoaders, a.HasNumberOfClassLoaders, a.NumberOfClassLoaders);
            AddMetricDelta(res.OverviewDeltas, "GC Root の数 (GC Roots)", false, b.HasNumberOfGcRoots, b.NumberOfGcRoots, a.HasNumberOfGcRoots, a.NumberOfGcRoots);
            AddMetricDelta(res.OverviewDeltas, "到達不能オブジェクトの容量 (Unreachable)", true, b.HasUnreachableObjects, b.UnreachableObjectsBytes, a.HasUnreachableObjects, a.UnreachableObjectsBytes);
        }

        private static void AddMetricDelta(List<EclipseMatMetricDelta> list, string name, bool isSize, bool hasB, long valB, bool hasA, long valA)
        {
            if (!hasB && !hasA) return;
            double scale = isSize ? MB : 1.0;
            string number = isSize ? "#,##0.00" : "#,##0", unit = isSize ? " MB" : "", signed = "+" + number + ";-" + number + ";" + (isSize ? "0.00" : "0");
            long diff = valA - valB;
            bool comparable = hasB && hasA;
            double pct = comparable && valB > 0 ? 100.0 * diff / valB : 0;
            list.Add(new EclipseMatMetricDelta {
                MetricName = name,
                Unit = isSize ? "MB" : "件",
                BeforeDisplay = hasB ? (valB / scale).ToString(number, CultureInfo.InvariantCulture) + unit : "N/A",
                AfterDisplay = hasA ? (valA / scale).ToString(number, CultureInfo.InvariantCulture) + unit : "N/A",
                DeltaDisplay = comparable ? (diff / scale).ToString(signed, CultureInfo.InvariantCulture) + unit : "N/A",
                ChangePercentDisplay = comparable && valB > 0 ? pct.ToString("+#,##0.0;-#,##0.0;0.0", CultureInfo.InvariantCulture) + "%" : "N/A",
                Assessment = !comparable ? "比較対象なし"
                    : valB == 0 ? (diff > 0 ? "増加" : "変化なし")
                    : pct >= 25.0 ? "大幅に増加（要確認）" : pct >= 10.0 ? "増加" : pct <= -10.0 ? "減少" : "ほぼ横ばい"
            });
        }

        private static void MergeComponents(
            EclipseMatComparisonResult res,
            List<ParsedComponentEntry> beforeComps,
            List<ParsedComponentEntry> afterComps,
            List<EclipseMatComponentItem> compareTableItems, bool series)
        {
            Dictionary<string, EclipseMatComponentItem> merged = new Dictionary<string, EclipseMatComponentItem>(StringComparer.Ordinal);

            foreach (ParsedComponentEntry e in beforeComps)
            {
                EclipseMatComponentItem item = ComponentOf(merged, e);
                if (item.HasBefore && e.Bytes <= item.BeforeBytes) continue;
                item.BeforeBytes = e.Bytes;
                item.HasBefore = true;
            }
            foreach (ParsedComponentEntry e in afterComps)
            {
                EclipseMatComponentItem item = ComponentOf(merged, e);
                if (item.HasAfter && e.Bytes <= item.AfterBytes) continue;
                item.AfterBytes = e.Bytes;
                item.HasAfter = true;
                if (e.HasShare)
                {
                    item.AfterSharePercent = e.SharePercent;
                    item.HasAfterShare = true;
                }
            }

            List<EclipseMatComponentItem> list = new List<EclipseMatComponentItem>(merged.Values);
            for (int i = 0; i < list.Count; i++)
            {
                EclipseMatComponentItem it = list[i];
                it.HasDelta = it.HasBefore && it.HasAfter;
                if (!it.HasDelta)
                {
                    it.Status = res.IsSingle ? "比較対象なし" : it.HasAfter ? "Before の一覧に記載なし" : "After の一覧に記載なし";
                    continue;
                }
                it.DeltaBytes = it.AfterBytes - it.BeforeBytes;
                if (it.DeltaBytes > 0)
                {
                    double ratio = (it.BeforeBytes > 0) ? ((double)it.DeltaBytes / it.BeforeBytes) : 1.0;
                    it.Status = (ratio >= 0.30 || it.DeltaBytes >= 10L * 1024 * 1024) ? "大幅に増加" : "増加";
                }
                else if (it.DeltaBytes < 0)
                {
                    it.Status = "減少";
                }
                else
                {
                    it.Status = "変化なし";
                }
            }

            // The compare table lists one class once per page it is printed on.
            HashSet<string> compared = new HashSet<string>(StringComparer.Ordinal);
            foreach (EclipseMatComponentItem ci in compareTableItems)
                if (compared.Add(ci.ComponentName)) list.Add(ci);

            list.Sort(delegate(EclipseMatComponentItem x, EclipseMatComponentItem y)
            {
                int cmp = y.HasDelta.CompareTo(x.HasDelta);
                if (cmp != 0) return cmp;
                cmp = y.DeltaBytes.CompareTo(x.DeltaBytes);
                if (cmp != 0) return cmp;
                cmp = y.AfterBytes.CompareTo(x.AfterBytes);
                if (cmp == 0) cmp = y.BeforeBytes.CompareTo(x.BeforeBytes);
                return cmp != 0 ? cmp : StringComparer.Ordinal.Compare(x.ComponentName, y.ComponentName);
            });

            RemoveRepeated(list);
            int limit = series ? list.Count : Math.Min(list.Count, 40);
            for (int i = 0; i < limit; i++)
            {
                list[i].Rank = i + 1;
                res.Components.Add(list[i]);
            }
        }

        private static EclipseMatComponentItem ComponentOf(Dictionary<string, EclipseMatComponentItem> merged, ParsedComponentEntry e)
        {
            string key = e.Category + "\u001f" + e.Note + "\u001f" + e.Name;
            EclipseMatComponentItem item;
            if (!merged.TryGetValue(key, out item))
                merged[key] = item = new EclipseMatComponentItem { Category = e.Category, ComponentName = e.Name, DetailNote = e.Note, Kind = e.Kind };
            return item;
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
            return NormalizeSpace(WebUtility.HtmlDecode(noTags));
        }

        private static string StripHtmlPreserveNewlines(string html)
        {
            if (string.IsNullOrEmpty(html)) return "";
            string noScript = ScriptStyleRegex.Replace(html, " ");
            string withBreaks = BlockTagBreakRegex.Replace(noScript, "\n");
            string noTags = TagRegex.Replace(withBreaks, " ");
            return WebUtility.HtmlDecode(noTags);
        }

        private static string NormalizeSpace(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return WhitespaceRegex.Replace(text, " ").Trim();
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
