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
    // Histogram & Unified Snapshot Models
    // =========================================================================

    public class HistogramEntry
    {
        public int Rank { get; set; }
        public long Instances { get; set; }
        public long Bytes { get; set; }
        public string RawClassName { get; set; }
        public string ClassName { get; set; }
        public string ModuleName { get; set; }
        public string Layer { get; set; }
        public string ClassLoaderName { get; set; }
        public long RetainedBytes { get; set; }
    }

    public class SnapshotData
    {
        public string SnapshotId { get; set; }
        public string FilePath { get; set; }
        public string FileName { get; set; }
        public string SourceType { get; set; } // "HPROF" or "HISTOGRAM"
        public string Phase { get; set; }      // "Before", "During", "After", "Unknown"
        public int SequenceOrder { get; set; }
        public DateTime TimestampUtc { get; set; }
        public bool HasReliableTimestamp { get; set; }
        // Where TimestampUtc came from: "HprofHeader", "Manifest", "FileName", "LastWriteTime"
        // or "Unknown" (an HPROF header out of range; TimestampUtc is then 1970-01-01 and is not a time).
        public string TimestampSource { get; set; }
        // The acquisition time read from the HPROF header or the manifest. It is kept when a
        // Before/Before or After/After pair is ordered by its file name times, which then replace
        // TimestampUtc, so that the reports can still show the time that was confirmed.
        public DateTime AcquisitionTimestampUtc { get; set; }
        public bool HasAcquisitionTimestamp { get; set; }
        public string CaptureGroup { get; set; }
        public long FileSizeBytes { get; set; }
        public long TotalInstances { get; set; }
        public long TotalBytes { get; set; }
        public long WarAppBytes { get; set; }
        public long JBossBytes { get; set; }
        public long ThirdPartyBytes { get; set; }
        public long JdkBytes { get; set; }
        public int ClassCount { get; set; }
        public string AnalysisMode { get; set; }
        public double ParseSeconds { get; set; }
        public List<string> Warnings { get; set; }
        public Dictionary<string, HistogramEntry> Classes { get; set; }
        public HprofAnalysisResult HprofDetail { get; set; }
        // A missing row is not a zero count when the histogram is incomplete.
        public bool IsIncompleteHistogram { get; set; }

        public SnapshotData()
        {
            Warnings = new List<string>();
            Classes = new Dictionary<string, HistogramEntry>(StringComparer.Ordinal);
        }
    }

    // Points of each rule of LeakAnalyzer.ComputeLeakScore (README: リークスコア (0〜100) の算出方法).
    // Total is their sum before the 0..100 clamp and Score the clamped value (= LeakScore).
    public class LeakScoreBreakdown
    {
        // Several snapshots
        public int GrowthPoints { get; set; }               // 1. net growth magnitude (0..32)
        public int RetentionPatternPoints { get; set; }     // 2. unreclaimed ratio or growth rate (-22..26)
        public int MonotonicityPoints { get; set; }         // 3. monotonic increase (0..14)
        public int NoGrowthAppRetainedPoints { get; set; }  // WAR/APP without net growth, retained share >= 25% (+20)
        public int RetainedSharePoints { get; set; }        // 4. retained share bands (0..18)
        public int ContainerGrowthPoints { get; set; }      // 4. retained grew while the shallow size did not (+12)
        // Single snapshot
        public int HeapSharePoints { get; set; }            // larger of shallow / retained share (0..55)
        // Both
        public int StaticHolderPoints { get; set; }
        public int ThreadLocalPoints { get; set; }
        public int CollectionOwnerPoints { get; set; }
        public int AppPoints { get; set; }
        public int Total { get; set; }
        public int Score { get; set; }
    }

    public class TimeSeriesClassRow
    {
        public int Rank { get; set; }
        public string RiskLevel { get; set; }
        public int LeakScore { get; set; }
        public LeakScoreBreakdown ScoreBreakdown { get; set; }
        public string ClassName { get; set; }
        public string Layer { get; set; }
        public string ClassLoaderName { get; set; }
        public string PackagePrefix { get; set; }

        // Per-snapshot aligned arrays (indexed 0..SnapshotCount-1)
        public long[] SnapshotInstances { get; set; }
        public long[] SnapshotBytes { get; set; }

        // Key phase metrics
        public long BeforeInstances { get; set; }
        public long BeforeBytes { get; set; }
        public long PeakDuringInstances { get; set; }
        public long PeakDuringBytes { get; set; }
        public long AfterInstances { get; set; }
        public long AfterBytes { get; set; }

        public long DeltaBeforeToDuringBytes { get; set; }
        public long DeltaDuringToAfterBytes { get; set; }
        public long NetGrowthBytes { get; set; }
        public long NetGrowthInstances { get; set; }
        public double GrowthPercent { get; set; }         // e.g. 250.0 (or 9999 for NEW)
        public bool IsNewClass { get; set; }
        public double UnreclaimedRatio { get; set; }      // 0.0..2.0 (After-Before)/(PeakDuring-Before)
        // True only when UnreclaimedRatio was computed from a real During peak for this class.
        // When false the ratio is not measurable for this class and reports must show N/A;
        // UnreclaimedRatio is then 0.0 and must never be read as a measured value.
        public bool HasUnreclaimedRatio { get; set; }
        public double MonotonicityRatio { get; set; }     // 0.0..1.0

        // HPROF enriched metrics
        public long BeforeRetainedBytes { get; set; }
        public long LatestRetainedBytes { get; set; }
        public bool HasLatestRetained { get; set; }
        public long RetainedDeltaBytes { get; set; }
        // True only when RetainedDeltaBytes is a real Before-HPROF vs After-HPROF retained delta.
        // When false (no baseline HPROF) RetainedDeltaBytes is 0 and must not be interpreted
        // as a retained-size change.
        public bool HasRetainedDelta { get; set; }
        public double LatestRetainedPercent { get; set; }
        public string SuspectedHolder { get; set; }
        public string ShortestPathToGcRoot { get; set; }
        public string Diagnosis { get; set; }
    }

    public class ExecutiveFinding
    {
        public int Priority { get; set; }
        public string Severity { get; set; }
        public string Category { get; set; }
        public string TargetProgram { get; set; }
        public string EvidenceSummary { get; set; }
        public string RootCausePath { get; set; }
        public string RecommendedAction { get; set; }
    }

    public class CombinedAnalysisReport
    {
        public string EnvironmentName { get; set; }
        public DateTime GeneratedAtLocal { get; set; }
        public string OverallVerdict { get; set; } // "CRITICAL", "HIGH", "MEDIUM", "LOW"
        public string OverallVerdictJa { get; set; }
        public bool HasHprof { get; set; }
        public bool HasMultipleSnapshots { get; set; }
        // A single snapshot is one end of the test only. The column of the other end shows N/A.
        public bool HasBeforePoint
        {
            get { return HasMultipleSnapshots || (Snapshots.Count == 1 && string.Equals(Snapshots[0].Phase, "Before", StringComparison.OrdinalIgnoreCase)); }
        }
        public bool HasAfterPoint { get { return HasMultipleSnapshots || !HasBeforePoint; } }
        public bool HasDuringPhase { get; set; }
        public bool HasComparableShallow { get; set; }
        public bool CanChartShallowTrend { get; set; }
        public int BeforeSnapshotIndex { get; set; }
        public int PeakDuringSnapshotIndex { get; set; }
        public int AfterSnapshotIndex { get; set; }

        // "SINGLE" (1 snapshot) / "BEFORE_AFTER" (2-point comparison, no During snapshot) / "TIME_SERIES" (Before + During + After)
        public string ComparisonMode { get; set; }
        public bool IsIndependentComparison { get { return ComparisonMode == "INDEPENDENT_PAIR" || ComparisonMode == "INDEPENDENT_SERIES"; } }
        // True only when a During (middle) snapshot exists among >= 3 snapshots.
        // Unreclaimed Ratio / During Peak / Monotonicity are meaningful only in this case; otherwise reports show them as N/A.
        public bool HasTrendMetrics { get; set; }
        // Human-readable notes (Japanese) on how the inputs were interpreted (shown on the summary sheet / console / JSON).
        public List<string> AnalysisNotes { get; set; }

        public long BaselineTotalBytes { get; set; }
        public long PeakTotalBytes { get; set; }
        public long FinalTotalBytes { get; set; }
        public long NetTotalHeapGrowthBytes { get; set; }
        public double TotalUnreclaimedRatio { get; set; }
        // The thresholds the report was made with; the guide sheet explains them.
        public ScoringOptions Scoring { get; internal set; }
        public bool IsTotalUnreclaimedHigh
        {
            get { return HasTotalUnreclaimedRatio && TotalUnreclaimedRatio >= Scoring.HighUnreclaimedRatioThreshold; }
        }
        // True only when TotalUnreclaimedRatio was computed from a real During peak that
        // exceeded Before (positive denominator). When false the total ratio is not
        // measurable and reports must show N/A; TotalUnreclaimedRatio is then 0.0 and
        // must never be read as a measured value.
        public bool HasTotalUnreclaimedRatio { get; set; }
        public long BaselineWarBytes { get; set; }
        public long FinalWarBytes { get; set; }
        public long NetWarGrowthBytes { get; set; }

        public List<string> DetectedWars { get; set; }
        public List<SnapshotData> Snapshots { get; set; }
        public HprofAnalysisResult PrimaryHprof { get; set; }
        public HprofAnalysisResult BaselineHprof { get; set; }
        public List<ExecutiveFinding> Findings { get; set; }
        public List<TimeSeriesClassRow> LeakSuspects { get; set; }
        public List<TimeSeriesClassRow> TimeSeriesRows { get; set; }
        public JhatComparison JhatResult { get; set; }
        public EclipseMatComparisonResult EclipseMatResult { get; set; }
        public SuspectDeepDiveResult SuspectDeepDive { get; set; }

        public CombinedAnalysisReport()
        {
            DetectedWars = new List<string>();
            Snapshots = new List<SnapshotData>();
            Findings = new List<ExecutiveFinding>();
            LeakSuspects = new List<TimeSeriesClassRow>();
            TimeSeriesRows = new List<TimeSeriesClassRow>();
            BeforeSnapshotIndex = 0;
            PeakDuringSnapshotIndex = -1;
            AfterSnapshotIndex = 0;
            ComparisonMode = "SINGLE";
            HasTrendMetrics = false;
            Scoring = new ScoringOptions();
            AnalysisNotes = new List<string>();
        }
    }

    // =========================================================================
    // OpenJDK 21 GC.class_histogram (.txt) Parser
    // =========================================================================

    public static class HistogramParser
    {
        private static readonly Regex AnsiRegex = new Regex(@"\x1B\[[0-9;?]*[A-Za-z]", RegexOptions.Compiled);
        private static readonly Regex HeaderRegex = new Regex(@"^\s*num\s+#instances\s+#bytes\b", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex PidLineRegex = new Regex(@"^\s*\d+:\s*$", RegexOptions.Compiled);
        private static readonly Regex TotalPrefixRegex = new Regex(@"^\s*Total(?:\s+(?=[0-9,+-])|\s*$)", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        // Ignore timestamps such as 12:34:56 in terminal logs.
        private static readonly Regex RowCandidateRegex = new Regex(
            @"^\s*\d+:(?!\d{2}:\d{2})",
            RegexOptions.Compiled);

        private static bool SkipSpace(string line, ref int pos)
        {
            int start = pos;
            while (pos < line.Length && char.IsWhiteSpace(line[pos])) pos++;
            return pos > start;
        }

        // Parse counts in place to avoid Match, Group and numeric substring allocations per row.
        // If commas are present, the first group has 1..3 digits and all others have exactly 3.
        private static bool TryReadNumber(string line, ref int pos, bool allowGrouping, out long value)
        {
            value = 0;
            int digits = 0;
            bool grouped = false;
            while (pos < line.Length)
            {
                char c = line[pos];
                if (c >= '0' && c <= '9')
                {
                    int digit = c - '0';
                    if (value > (long.MaxValue - digit) / 10) return false;
                    value = value * 10 + digit;
                    digits++;
                }
                else if (allowGrouping && c == ',')
                {
                    if (digits == 0 || digits > 3 || (grouped && digits != 3)) return false;
                    grouped = true;
                    digits = 0;
                }
                else break;
                pos++;
            }
            return grouped ? digits == 3 : digits > 0;
        }

        private static bool TryReadRow(string line, out int rank, out long instances, out long bytes,
            out string rawClass, out string module)
        {
            rank = 0;
            instances = bytes = 0;
            rawClass = module = "";
            int pos = 0;
            SkipSpace(line, ref pos);
            long row;
            if (!TryReadNumber(line, ref pos, false, out row) || row > int.MaxValue ||
                pos == line.Length || line[pos++] != ':' || !SkipSpace(line, ref pos) ||
                !TryReadNumber(line, ref pos, true, out instances) || !SkipSpace(line, ref pos) ||
                !TryReadNumber(line, ref pos, true, out bytes) || !SkipSpace(line, ref pos) ||
                pos == line.Length) return false;
            rank = (int)row;
            int start = pos;
            while (pos < line.Length && !char.IsWhiteSpace(line[pos])) pos++;
            rawClass = line.Substring(start, pos - start);
            SkipSpace(line, ref pos);
            if (pos == line.Length) return true;
            if (line[pos++] != '(') return false;
            int end = line.IndexOf(')', pos);
            if (end <= pos) return false;
            module = line.Substring(pos, end - pos);
            pos = end + 1;
            SkipSpace(line, ref pos);
            return pos == line.Length;
        }

        public static SnapshotData ParseFile(string filePath, string phase, string snapshotId, DateTime? explicitTimestampUtc, AnalysisOptions opts)
        {
            DateTime start = DateTime.UtcNow;
            FileInfo fi = new FileInfo(filePath);
            if (!fi.Exists) throw new FileNotFoundException("Histogram file not found.", filePath);

            SnapshotData snap = new SnapshotData();
            snap.FilePath = filePath;
            snap.FileName = fi.Name;
            snap.SnapshotId = string.IsNullOrEmpty(snapshotId) ? Path.GetFileNameWithoutExtension(fi.Name) : snapshotId;
            snap.SourceType = "HISTOGRAM";
            snap.Phase = string.IsNullOrEmpty(phase) ? "Unknown" : phase;
            if (explicitTimestampUtc.HasValue)
            {
                DateTime ts = explicitTimestampUtc.Value;
                snap.TimestampUtc = (ts.Kind == DateTimeKind.Local)
                    ? ts.ToUniversalTime()
                    : DateTime.SpecifyKind(ts, DateTimeKind.Utc);
                snap.HasReliableTimestamp = true;
                // The caller knows whether the time came from a manifest, a file name or the
                // file's modification time, and corrects the source (Analyze-HeapDumps.ps1).
                snap.TimestampSource = "Manifest";
                snap.AcquisitionTimestampUtc = snap.TimestampUtc;
                snap.HasAcquisitionTimestamp = true;
            }
            else
            {
                snap.TimestampUtc = fi.LastWriteTimeUtc;
                snap.HasReliableTimestamp = false;
                snap.TimestampSource = "LastWriteTime";
            }
            snap.FileSizeBytes = fi.Length;
            snap.AnalysisMode = "Histogram-Text";

            long sumInstances = 0;
            long sumBytes = 0;
            long declaredTotalInst = -1;
            long declaredTotalBytes = -1;
            int parsedRows = 0;
            int skippedRows = 0;
            int totalLines = 0;
            bool foundRowAfterTotal = false;
            int headerCount = 0;

            FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            Stream input = null;
            try
            {
                input = filePath.EndsWith(".gz", StringComparison.OrdinalIgnoreCase)
                    ? (Stream)new GZipStream(fs, CompressionMode.Decompress, false)
                    : (Stream)fs;
            }
            catch
            {
                fs.Dispose();
                throw;
            }
            // detectEncodingFromByteOrderMarks=true handles BOTH Linux UTF-8 and Windows PowerShell 5.1 '>' UTF-16LE output!
            using (StreamReader sr = new StreamReader(input, Encoding.UTF8, true, 65536))
            {
                string line;
                while ((line = sr.ReadLine()) != null)
                {
                    if (line.Length == 0) continue;
                    if (line.IndexOf('\x1B') >= 0) line = AnsiRegex.Replace(line, "");
                    int rank;
                    long inst, bytes;
                    string rawCls, mod;
                    if (TryReadRow(line, out rank, out inst, out bytes, out rawCls, out mod))
                    {
                        // Nonnegative per-class counts cannot overflow if both running totals fit.
                        if (inst > long.MaxValue - sumInstances || bytes > long.MaxValue - sumBytes)
                        {
                            skippedRows++;
                            continue;
                        }

                        // ClassClassifier.FormatJvmClassName normalizes per-JVM-run lambda/hidden-class
                        // address suffixes ($$Lambda$0x...) so the same logical class matches across
                        // snapshots even when they were captured from different JVM runs / tasks.
                        string formatted = ClassClassifier.FormatJvmClassName(rawCls);

                        HistogramEntry existing;
                        if (snap.Classes.TryGetValue(formatted, out existing))
                        {
                            existing.Instances += inst;
                            existing.Bytes += bytes;
                            if (string.IsNullOrEmpty(existing.ModuleName) && !string.IsNullOrEmpty(mod))
                            {
                                existing.ModuleName = mod;
                                if (string.IsNullOrEmpty(existing.ClassLoaderName)) existing.ClassLoaderName = mod;
                            }
                        }
                        else
                        {
                            snap.Classes[formatted] = new HistogramEntry
                            {
                                Rank = rank,
                                Instances = inst,
                                Bytes = bytes,
                                RawClassName = rawCls,
                                ClassName = formatted,
                                ModuleName = mod,
                                Layer = ClassClassifier.ClassifyLayer(formatted, "", opts),
                                ClassLoaderName = string.IsNullOrEmpty(mod) ? "" : mod
                            };
                        }

                        if (totalLines > 0) foundRowAfterTotal = true;
                        sumInstances += inst;
                        sumBytes += bytes;
                        parsedRows++;
                        continue;
                    }

                    if (HeaderRegex.IsMatch(line))
                    {
                        headerCount++;
                        continue;
                    }
                    // jcmd can print "<pid>:" before the first header or class row.
                    if (headerCount == 0 && parsedRows == 0 && totalLines == 0 && PidLineRegex.IsMatch(line)) continue;
                    Match tm = TotalPrefixRegex.Match(line);
                    if (tm.Success)
                    {
                        totalLines++;
                        int pos = tm.Length;
                        bool valid = TryReadNumber(line, ref pos, true, out declaredTotalInst) &&
                            SkipSpace(line, ref pos) && TryReadNumber(line, ref pos, true, out declaredTotalBytes);
                        SkipSpace(line, ref pos);
                        if (!valid || pos != line.Length)
                        {
                            snap.Warnings.Add("Total 行の件数またはバイト数が不正です。桁区切りと数値の範囲を確認してください。");
                            declaredTotalInst = declaredTotalBytes = -1;
                        }
                        continue;
                    }

                    if (RowCandidateRegex.IsMatch(line))
                        skippedRows++;
                }
            }

            if (parsedRows == 0)
                snap.Warnings.Add("GC.class_histogram のクラス行が 1 行もありません。");

            if (skippedRows > 0)
                snap.Warnings.Add(string.Format(
                    "読み取れないクラス行が {0:N0} 行ありました。このスナップショットの合計値が実際より小さい可能性があります。",
                    skippedRows));

            if (declaredTotalInst >= 0 && declaredTotalBytes >= 0)
            {
                if (declaredTotalInst != sumInstances || declaredTotalBytes != sumBytes)
                {
                    snap.Warnings.Add(string.Format(
                        "Total 行（{0:N0} 件、{1:N0} バイト）と、クラス行の合計（{2:N0} 件、{3:N0} バイト）が一致しません。ファイルが途中で切れているか、書き込みの途中だった可能性があります。",
                        declaredTotalInst, declaredTotalBytes, sumInstances, sumBytes));
                }
            }
            else if (parsedRows > 0 && totalLines == 0)
            {
                snap.Warnings.Add("Total 行がありません。取得が中断され、ヒストグラムが途中で切れている可能性があります。");
            }

            if (headerCount > 1)
                snap.Warnings.Add("ヒストグラムの見出しが複数あります。1 回分の出力だけを指定してください。");
            if (totalLines > 1 || foundRowAfterTotal)
                snap.Warnings.Add("Total 行が複数あるか、Total 行の後にクラス行があります。複数回分の出力が 1 つのファイルに混在している可能性があります。");
            snap.IsIncompleteHistogram = headerCount > 1 || parsedRows == 0 || skippedRows > 0 || totalLines != 1 ||
                foundRowAfterTotal || declaredTotalInst != sumInstances || declaredTotalBytes != sumBytes;

            snap.TotalInstances = declaredTotalInst >= 0 ? declaredTotalInst : sumInstances;
            snap.TotalBytes = declaredTotalBytes >= 0 ? declaredTotalBytes : sumBytes;
            snap.ClassCount = snap.Classes.Count;
            RecalculateLayerTotals(snap);
            snap.ParseSeconds = Math.Round((DateTime.UtcNow - start).TotalSeconds, 3);
            return snap;
        }

        public static SnapshotData FromHprofResult(HprofAnalysisResult hprof)
        {
            SnapshotData snap = new SnapshotData();
            snap.SnapshotId = hprof.SnapshotId;
            snap.FilePath = hprof.FilePath;
            snap.FileName = hprof.FileName;
            snap.SourceType = "HPROF";
            snap.Phase = hprof.Phase;
            snap.TimestampUtc = hprof.TimestampUtc;
            // HprofAnalyzer stores 1970-01-01 when the header value is out of range.
            bool headerTime = hprof.TimestampUtc > new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            snap.TimestampSource = headerTime ? "HprofHeader" : "Unknown";
            snap.HasAcquisitionTimestamp = headerTime;
            if (headerTime) snap.AcquisitionTimestampUtc = hprof.TimestampUtc;
            snap.FileSizeBytes = hprof.FileSizeBytes;
            snap.TotalInstances = hprof.TotalObjects;
            snap.TotalBytes = hprof.TotalShallowBytes;
            snap.AnalysisMode = hprof.AnalysisModeUsed;
            snap.ParseSeconds = hprof.ParseSeconds;
            snap.HprofDetail = hprof;
            snap.Warnings.AddRange(hprof.Warnings);

            int rank = 0;
            for (int i = 0; i < hprof.ClassStats.Count; i++)
            {
                HprofClassStat cs = hprof.ClassStats[i];
                rank++;
                HistogramEntry existing;
                if (snap.Classes.TryGetValue(cs.ClassName, out existing))
                {
                    existing.Instances += cs.InstanceCount;
                    existing.Bytes += cs.ShallowBytes;
                    existing.RetainedBytes += cs.RetainedContribution;
                    if (!ClassClassifier.IsActionableAppLayer(existing.Layer) && ClassClassifier.IsActionableAppLayer(cs.Layer))
                    {
                        existing.Layer = cs.Layer;
                        existing.ClassLoaderName = cs.ClassLoaderName;
                    }
                }
                else
                {
                    snap.Classes[cs.ClassName] = new HistogramEntry
                    {
                        Rank = rank,
                        Instances = cs.InstanceCount,
                        Bytes = cs.ShallowBytes,
                        RetainedBytes = cs.RetainedContribution,
                        RawClassName = cs.RawName,
                        ClassName = cs.ClassName,
                        Layer = cs.Layer,
                        ClassLoaderName = cs.ClassLoaderName
                    };
                }
            }

            snap.ClassCount = snap.Classes.Count;
            RecalculateLayerTotals(snap);
            return snap;
        }

        public static void RecalculateLayerTotals(SnapshotData snap)
        {
            long war = 0, jboss = 0, third = 0, jdk = 0;
            foreach (HistogramEntry e in snap.Classes.Values)
            {
                if (ClassClassifier.IsActionableAppLayer(e.Layer)) war += e.Bytes;
                else if (e.Layer == "JBOSS_EAP") jboss += e.Bytes;
                else if (e.Layer != null && e.Layer.StartsWith("3RD_PARTY")) third += e.Bytes;
                else jdk += e.Bytes;
            }
            snap.WarAppBytes = war;
            snap.JBossBytes = jboss;
            snap.ThirdPartyBytes = third;
            snap.JdkBytes = jdk;
        }
    }

    // =========================================================================
    // Multi-Snapshot Time-Series Comparison & Leak Scoring Engine
    // =========================================================================

    public class ScoringOptions
    {
        public bool IndependentCapturePair { get; set; }
        public string EnvironmentName { get; set; }
        public int TopSuspects { get; set; }
        public int TopHistogramClasses { get; set; }
        public long MinGrowthBytesForAlert { get; set; }
        public double HighUnreclaimedRatioThreshold { get; set; }
        public int CriticalThreshold { get; set; }
        public int HighThreshold { get; set; }
        public int MediumThreshold { get; set; }

        // Below this score a class is only informational. Unlike the others it cannot be configured.
        public const int LowThreshold = 15;

        public ScoringOptions()
        {
            EnvironmentName = "ECS / OpenJDK 21 / JBoss EAP 8.1.9";
            TopSuspects = 100;
            TopHistogramClasses = 500;
            MinGrowthBytesForAlert = 1024L * 1024L; // 1 MB
            HighUnreclaimedRatioThreshold = 0.70;
            CriticalThreshold = 75;
            HighThreshold = 55;
            MediumThreshold = 35;
        }
    }

    public static class LeakAnalyzer
    {
        public static CombinedAnalysisReport AnalyzeSnapshots(List<SnapshotData> snapshots, ScoringOptions opts)
        {
            if (opts == null) opts = new ScoringOptions();
            CombinedAnalysisReport report = new CombinedAnalysisReport();
            report.EnvironmentName = opts.EnvironmentName;
            report.Scoring = opts;
            report.GeneratedAtLocal = DateTime.Now;

            if (snapshots == null || snapshots.Count == 0)
            {
                report.OverallVerdict = "INFO";
                report.OverallVerdictJa = "データなし";
                return report;
            }

            // Preserve chronological / sequence order
            List<SnapshotData> ordered = new List<SnapshotData>(snapshots);
            ordered.Sort(delegate(SnapshotData a, SnapshotData b)
            {
                int cmp = a.SequenceOrder.CompareTo(b.SequenceOrder);
                if (cmp != 0) return cmp;
                cmp = a.TimestampUtc.CompareTo(b.TimestampUtc);
                if (cmp != 0) return cmp;
                return StringComparer.Ordinal.Compare(a.SnapshotId ?? "", b.SnapshotId ?? "");
            });
            for (int i = 0; i < ordered.Count; i++)
            {
                SnapshotData snapshot = ordered[i];
                if (snapshot.IsIncompleteHistogram)
                    throw new InvalidDataException(string.Format(
                        "ヒストグラムが不完全なため、リーク判定を中止しました。{1}（対象: {0}）ファイルを取得し直してから、もう一度実行してください。",
                        string.IsNullOrEmpty(snapshot.FilePath) ? DescribeSnapshot(snapshot) : snapshot.FilePath,
                        string.Join(" ", snapshot.Warnings.ToArray())));
            }
            report.Snapshots = ordered;
            report.HasMultipleSnapshots = (ordered.Count >= 2);

            // Identify Before / During(Peak) / After snapshot indices
            int beforeIdx = 0;
            int afterIdx = ordered.Count - 1;
            List<int> duringIndices = new List<int>();

            // Choose endpoints within each labelled phase by reliable acquisition time, not manifest row order.
            int bHist = FindEndpoint(ordered, "Before", "HISTOGRAM", true);
            int aHist = FindEndpoint(ordered, "After", "HISTOGRAM", false);
            int bDump = FindEndpoint(ordered, "Before", "HPROF", true);
            int aDump = FindEndpoint(ordered, "After", "HPROF", false);
            int phaseBefore = FindEndpoint(ordered, "Before", null, true);
            int phaseAfter = FindEndpoint(ordered, "After", null, false);
            if (bHist >= 0 && aHist >= 0) { beforeIdx = bHist; afterIdx = aHist; }
            else if (bDump >= 0 && aDump >= 0) { beforeIdx = bDump; afterIdx = aDump; }
            else {
                if (phaseBefore >= 0) beforeIdx = phaseBefore;
                if (phaseAfter >= 0) afterIdx = phaseAfter;
                if (ordered.Count >= 2 && beforeIdx == afterIdx)
                {
                    if (phaseBefore >= 0 && phaseAfter < 0)
                        afterIdx = (beforeIdx == ordered.Count - 1) ? 0 : ordered.Count - 1;
                    else if (phaseAfter >= 0 && phaseBefore < 0)
                        beforeIdx = (afterIdx == 0) ? ordered.Count - 1 : 0;
                }
            }
            SnapshotData beforeTime = ordered[beforeIdx];
            SnapshotData afterTime = ordered[afterIdx];
            if (ConflictingCaptureGroups(beforeTime, afterTime))
                throw new InvalidDataException("Before と After の採取元（captureGroup）が異なるため、比較できません。");
            if (ordered.Count >= 2 && beforeTime.HasReliableTimestamp && afterTime.HasReliableTimestamp &&
                beforeTime.TimestampUtc >= afterTime.TimestampUtc)
                throw new InvalidDataException(string.Format(
                    "採取時刻が逆順または同時刻のため、前後比較を中止しました（Before {0:yyyy-MM-dd HH:mm:ss}、After {1:yyyy-MM-dd HH:mm:ss}、UTC）。",
                    beforeTime.TimestampUtc, afterTime.TimestampUtc));
            if (ordered.Count >= 2 && ((!beforeTime.HasReliableTimestamp && !beforeTime.HasAcquisitionTimestamp) ||
                (!afterTime.HasReliableTimestamp && !afterTime.HasAcquisitionTimestamp)))
                report.AnalysisNotes.Add("採取時刻を確かめられないファイルがあります。シート 08 の「時刻の出典」を見て、実際の採取順と合っているか確認してください。");
            for (int i = 0; i < ordered.Count; i++)
            {
                if (string.Equals(ordered[i].Phase, "During", StringComparison.OrdinalIgnoreCase))
                    duringIndices.Add(i);
            }
            // Two snapshots can never contain a separate During (peak) point: the second one is the After/end state.
            // Otherwise the same snapshot would be used as both Peak and After (Unreclaimed Ratio = 100% artefact).
            if (ordered.Count == 2 && duringIndices.Count > 0)
            {
                duringIndices.Clear();
                report.AnalysisNotes.Add("スナップショットが 2 件のため、During の指定は使わず、Before → After の2時点比較として分析しました。");
            }
            // If >= 3 snapshots and no explicit "During" labels, treat middle snapshots as During.
            // Snapshots explicitly labeled Before/After (e.g. Before HPROF + Before histogram + After HPROF) are NOT a During point.
            if (duringIndices.Count == 0 && ordered.Count >= 3)
            {
                for (int i = 0; i < ordered.Count; i++)
                {
                    if (IsBeforeOrAfterPhase(ordered[i].Phase) || i == beforeIdx || i == afterIdx) continue;
                    duringIndices.Add(i);
                }
            }

            report.HasComparableShallow = beforeIdx != afterIdx && SameShallowSource(beforeTime, afterTime);
            for (int i = duringIndices.Count - 1; i >= 0; i--)
            {
                int idx = duringIndices[i];
                SnapshotData point = ordered[idx];
                bool afterBefore = point.HasReliableTimestamp && beforeTime.HasReliableTimestamp
                    ? point.TimestampUtc > beforeTime.TimestampUtc
                    : (beforeIdx < afterIdx ? idx > beforeIdx : string.Equals(point.Phase, "During", StringComparison.OrdinalIgnoreCase));
                bool beforeAfter = point.HasReliableTimestamp && afterTime.HasReliableTimestamp
                    ? point.TimestampUtc < afterTime.TimestampUtc
                    : (beforeIdx < afterIdx ? idx < afterIdx : string.Equals(point.Phase, "During", StringComparison.OrdinalIgnoreCase));
                if (!report.HasComparableShallow || idx == beforeIdx || idx == afterIdx || !afterBefore || !beforeAfter ||
                    !SameShallowSource(beforeTime, point) || ConflictingCaptureGroups(beforeTime, point) ||
                    ConflictingCaptureGroups(afterTime, point))
                {
                    string reason = !report.HasComparableShallow ? "Before と After で入力の種類が異なるため"
                        : !SameShallowSource(beforeTime, point) ? "入力の種類が Before・After と異なるため"
                        : ConflictingCaptureGroups(beforeTime, point) || ConflictingCaptureGroups(afterTime, point)
                            ? "採取元（captureGroup）が Before・After と異なるため"
                            : "採取順が Before と After の間に入らないため";
                    report.AnalysisNotes.Add(DescribeSnapshot(point) + "は、" + reason + "、ピーク集計から除外しました。");
                    duringIndices.RemoveAt(i);
                }
            }
            // A fully timed series need not follow the sequence in the manifest.
            if (duringIndices.TrueForAll(delegate(int i) { return ordered[i].HasReliableTimestamp; }))
                duringIndices.Sort(delegate(int a, int b) {
                    int cmp = ordered[a].TimestampUtc.CompareTo(ordered[b].TimestampUtc);
                    return cmp != 0 ? cmp : a.CompareTo(b);
                });
            // The summary line chart uses the unfiltered table rows. Do not
            // connect different models, excluded points, or out-of-order rows.
            report.CanChartShallowTrend = !opts.IndependentCapturePair && report.HasComparableShallow && beforeIdx == 0 &&
                afterIdx == ordered.Count - 1 && duringIndices.Count == ordered.Count - 2;
            for (int i = 0; report.CanChartShallowTrend && i < duringIndices.Count; i++)
                report.CanChartShallowTrend = duringIndices[i] == i + 1;
            if (report.HasMultipleSnapshots && !report.HasComparableShallow)
                report.AnalysisNotes.Add("Before と After で入力の種類（ヒストグラム / HPROF）が異なり、サイズの数え方がそろわないため、純増・増加率・残存率は N/A としました。");

            int peakDuringIdx = -1;
            long peakTotalBytes = ordered[beforeIdx].TotalBytes;
            for (int i = 0; i < duringIndices.Count; i++)
            {
                int idx = duringIndices[i];
                if (peakDuringIdx < 0 || ordered[idx].TotalBytes > peakTotalBytes)
                {
                    peakTotalBytes = ordered[idx].TotalBytes;
                    peakDuringIdx = idx;
                }
            }

            report.BeforeSnapshotIndex = beforeIdx;
            report.PeakDuringSnapshotIndex = peakDuringIdx;
            report.AfterSnapshotIndex = afterIdx;
            report.HasDuringPhase = (duringIndices.Count > 0);
            report.HasTrendMetrics = !opts.IndependentCapturePair && report.HasDuringPhase && ordered.Count >= 3;
            if (ordered.Count < 2)
            {
                report.ComparisonMode = "SINGLE";
            }
            else if (!report.HasComparableShallow)
            {
                report.ComparisonMode = "REFERENCE_ONLY";
            }
            else if (opts.IndependentCapturePair)
            {
                report.ComparisonMode = report.HasDuringPhase ? "INDEPENDENT_SERIES" : "INDEPENDENT_PAIR";
                report.AnalysisNotes.Add("ZIP 内の採取元フォルダが異なるため、同じ JVM・同じ試験条件で採取したものか確認できません。差分は参考値として示し、リーク判定と保持構造の比較は行いません。");
            }
            else if (report.HasDuringPhase)
            {
                report.ComparisonMode = "TIME_SERIES";
            }
            else
            {
                report.ComparisonMode = "BEFORE_AFTER";
                report.AnalysisNotes.Add(string.Format(
                    "2時点比較モード（Before: {0} → After: {1}）。中間の計測値がないため、During の最大値・区間差分・残存率・単調増加率は N/A です。前後の増減と新たに出現したクラスを確認してください。",
                    DescribeSnapshot(ordered[beforeIdx]), DescribeSnapshot(ordered[afterIdx])));
                if (beforeIdx > afterIdx)
                {
                    report.AnalysisNotes.Add("入力の順序が After → Before だったため、フェーズの指定に従って Before → After の差分を算出しました。");
                }
            }
            // A Before/During dump is only historical evidence. Never attach its
            // retained sizes, root paths or structural verdicts to the final phase.
            SnapshotData primarySnapshot = opts.IndependentCapturePair ? null : FindHprofForEndpoint(ordered, afterIdx, "After", beforeTime);
            SnapshotData baselineSnapshot = primarySnapshot == null || !report.HasMultipleSnapshots
                ? null : FindHprofForEndpoint(ordered, beforeIdx, "Before", afterTime);
            HprofAnalysisResult primaryHprof = primarySnapshot == null ? null : primarySnapshot.HprofDetail;
            HprofAnalysisResult baselineHprof = baselineSnapshot == null ? null : baselineSnapshot.HprofDetail;
            bool primaryHasRetained = primaryHprof != null && primaryHprof.HasComputedRetained;
            bool comparableRetained = primaryHasRetained && baselineHprof != null && baselineHprof.HasComputedRetained &&
                primaryHprof.RetainedIsLowerBound == baselineHprof.RetainedIsLowerBound &&
                !ConflictingCaptureGroups(primarySnapshot, baselineSnapshot) &&
                (!primarySnapshot.HasReliableTimestamp || !baselineSnapshot.HasReliableTimestamp ||
                 primarySnapshot.TimestampUtc > baselineSnapshot.TimestampUtc);

            bool hasAnyHprof = false;
            HashSet<string> warSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < ordered.Count; i++)
            {
                HprofAnalysisResult h = ordered[i].HprofDetail;
                if (h == null) continue;
                hasAnyHprof = true;
                for (int w = 0; w < h.DetectedWars.Count; w++) warSet.Add(h.DetectedWars[w]);
            }
            if (primaryHprof == null && hasAnyHprof && !opts.IndependentCapturePair)
                report.AnalysisNotes.Add("試験後（After）に対応する HPROF を特定できないため、スコアと「優先して調べる項目」に保持量や保持元の情報を使っていません。ファイルの指定、採取時刻、採取元を確認してください。");
            if (primaryHprof != null && report.HasMultipleSnapshots)
                report.AnalysisNotes.Add("試験後の保持量・保持元・GC Root 経路は、" + DescribeSnapshot(primarySnapshot) + "から求めました。");
            if (primaryHprof != null && !primaryHasRetained)
                report.AnalysisNotes.Add("Streaming モードで解析したため、GC Root からの到達可能性・保持量・GC Root 経路は算出していません。必要な場合は、メモリに余裕のある PC で Full または Pruned モードを指定してください。");

            report.HasHprof = (primaryHprof != null);
            report.PrimaryHprof = primaryHprof;
            report.BaselineHprof = baselineHprof;
            report.DetectedWars.AddRange(warSet);
            report.DetectedWars.Sort(StringComparer.OrdinalIgnoreCase);

            // Cross-enrich Histogram text snapshots with WAR ModuleClassLoader attribution from HPROF!
            Dictionary<string, string> hprofClassLayer = new Dictionary<string, string>(StringComparer.Ordinal);
            Dictionary<string, string> hprofClassLoader = new Dictionary<string, string>(StringComparer.Ordinal);
            // Class names whose HPROF entries disagree on layer across different ClassLoaders
            // (e.g. the same class name loaded by both a WAR module and a JBoss module).
            // A single name -> layer mapping cannot represent them, so they are excluded from
            // layer propagation instead of being attributed to the wrong layer.
            HashSet<string> ambiguousLayerClasses = new HashSet<string>(StringComparer.Ordinal);
            Dictionary<string, long> primaryRetainedMap = new Dictionary<string, long>(StringComparer.Ordinal);
            Dictionary<string, long> baselineRetainedMap = new Dictionary<string, long>(StringComparer.Ordinal);
            // README: "Static 保持元" and "ThreadLocal 値". The class referenced by a static field
            // (often HashMap, byte[] or String) and a ThreadLocal's key class are not credited:
            // their class row sums every instance in the heap, not the one being held.
            HashSet<string> staticHolderOwnerClasses = new HashSet<string>(StringComparer.Ordinal);
            HashSet<string> threadLocalValueClasses = new HashSet<string>(StringComparer.Ordinal);
            HashSet<string> collectionOwnerClasses = new HashSet<string>(StringComparer.Ordinal);

            if (primaryHprof != null)
            {
                for (int i = 0; i < primaryHprof.ClassStats.Count; i++)
                {
                    HprofClassStat cs = primaryHprof.ClassStats[i];
                    string prevLayer;
                    if (hprofClassLayer.TryGetValue(cs.ClassName, out prevLayer))
                    {
                        bool prevApp = ClassClassifier.IsActionableAppLayer(prevLayer);
                        bool curApp = ClassClassifier.IsActionableAppLayer(cs.Layer);
                        if ((prevApp || curApp) &&
                            !string.Equals(prevLayer ?? "", cs.Layer ?? "", StringComparison.Ordinal))
                        {
                            ambiguousLayerClasses.Add(cs.ClassName);
                        }
                    }
                    if (!hprofClassLayer.ContainsKey(cs.ClassName) || ClassClassifier.IsActionableAppLayer(cs.Layer))
                    {
                        hprofClassLayer[cs.ClassName] = cs.Layer;
                        hprofClassLoader[cs.ClassName] = cs.ClassLoaderName;
                    }
                    long prevR;
                    primaryRetainedMap[cs.ClassName] = primaryRetainedMap.TryGetValue(cs.ClassName, out prevR)
                        ? (prevR + cs.RetainedContribution) : cs.RetainedContribution;
                }
                for (int i = 0; i < primaryHprof.StaticHolders.Count; i++)
                {
                    if (!string.IsNullOrEmpty(primaryHprof.StaticHolders[i].OwnerClassName))
                        staticHolderOwnerClasses.Add(primaryHprof.StaticHolders[i].OwnerClassName);
                }
                for (int i = 0; i < primaryHprof.ThreadLocals.Count; i++)
                {
                    if (!string.IsNullOrEmpty(primaryHprof.ThreadLocals[i].ValueClassName))
                        threadLocalValueClasses.Add(primaryHprof.ThreadLocals[i].ValueClassName);
                }
                for (int i = 0; i < primaryHprof.OversizedCollections.Count; i++)
                {
                    CollectionDiagnostic cd = primaryHprof.OversizedCollections[i];
                    string ownerCls = !string.IsNullOrEmpty(cd.OwnerHolderClassName) ? cd.OwnerHolderClassName : cd.OwnerClassName;
                    if (!string.IsNullOrEmpty(ownerCls))
                        collectionOwnerClasses.Add(ownerCls);
                }

                // Propagate HPROF WAR layer info back into all histogram snapshots & recalculate WAR totals!
                for (int s = 0; s < ordered.Count; s++)
                {
                    if (ordered[s].SourceType == "HISTOGRAM")
                    {
                        foreach (HistogramEntry entry in ordered[s].Classes.Values)
                        {
                            if (ambiguousLayerClasses.Contains(entry.ClassName))
                                continue; // Layer is ambiguous across ClassLoaders; keep histogram classification.
                            string lyr;
                            if (hprofClassLayer.TryGetValue(entry.ClassName, out lyr))
                            {
                                entry.Layer = lyr;
                                string cl;
                                if (hprofClassLoader.TryGetValue(entry.ClassName, out cl))
                                    entry.ClassLoaderName = cl;
                            }
                        }
                        HistogramParser.RecalculateLayerTotals(ordered[s]);
                    }
                }

                if (ambiguousLayerClasses.Count > 0)
                {
                    report.AnalysisNotes.Add(string.Format(
                        "同じ名前のクラスが複数の ClassLoader にあり、どのレイヤーに属するか決められないクラスが {0} 件ありました。これらには HPROF から判別した WAR を反映せず、パッケージ名による分類のまま集計しています。",
                        ambiguousLayerClasses.Count));
                }
            }

            if (comparableRetained)
            {
                for (int i = 0; i < baselineHprof.ClassStats.Count; i++)
                {
                    HprofClassStat cs = baselineHprof.ClassStats[i];
                    long prevR;
                    baselineRetainedMap[cs.ClassName] = baselineRetainedMap.TryGetValue(cs.ClassName, out prevR)
                        ? (prevR + cs.RetainedContribution) : cs.RetainedContribution;
                }
            }

            report.BaselineTotalBytes = ordered[beforeIdx].TotalBytes;
            report.FinalTotalBytes = ordered[afterIdx].TotalBytes;
            report.PeakTotalBytes = peakDuringIdx >= 0
                ? Math.Max(peakTotalBytes, Math.Max(report.BaselineTotalBytes, report.FinalTotalBytes))
                : Math.Max(report.BaselineTotalBytes, report.FinalTotalBytes);
            report.NetTotalHeapGrowthBytes = report.HasComparableShallow ? report.FinalTotalBytes - report.BaselineTotalBytes : 0;

            report.BaselineWarBytes = ordered[beforeIdx].WarAppBytes;
            report.FinalWarBytes = ordered[afterIdx].WarAppBytes;
            report.NetWarGrowthBytes = report.HasComparableShallow ? report.FinalWarBytes - report.BaselineWarBytes : 0;

            if (report.HasTrendMetrics)
            {
                long peakDelta = ordered[peakDuringIdx].TotalBytes - ordered[beforeIdx].TotalBytes;
                if (peakDelta > 0)
                {
                    report.TotalUnreclaimedRatio = Math.Max(0.0, Math.Min(2.0, (double)report.NetTotalHeapGrowthBytes / (double)peakDelta));
                    report.HasTotalUnreclaimedRatio = true;
                }
                else
                    // During peak did not exceed Before: the ratio has no valid denominator.
                    // Leave 0.0 with HasTotalUnreclaimedRatio = false so reports show N/A
                    // instead of a measured-looking 0.0%.
                    report.TotalUnreclaimedRatio = 0.0;
            }
            else
            {
                // No During snapshot: not measurable. Reports/JSON present this as N/A
                // (HasTotalUnreclaimedRatio = false); never fabricate 1.0 here.
                report.TotalUnreclaimedRatio = 0.0;
            }

            // Gather union of all class names across all snapshots
            HashSet<string> allClasses = new HashSet<string>(StringComparer.Ordinal);
            for (int s = 0; s < ordered.Count; s++)
            {
                foreach (string cn in ordered[s].Classes.Keys) allClasses.Add(cn);
            }

            int snapCount = ordered.Count;
            long finalHeapRef = Math.Max(1L, report.FinalTotalBytes);
            long retainedHeapRef = primaryHasRetained
                ? Math.Max(1L, !primaryHprof.RetainedIsLowerBound && primaryHprof.ReachableShallowBytes > 0
                    ? primaryHprof.ReachableShallowBytes : primaryHprof.TotalShallowBytes)
                : 1L;

            List<TimeSeriesClassRow> allRows = new List<TimeSeriesClassRow>(allClasses.Count);

            foreach (string clsName in allClasses)
            {
                TimeSeriesClassRow row = new TimeSeriesClassRow();
                row.ClassName = clsName;
                row.SnapshotInstances = new long[snapCount];
                row.SnapshotBytes = new long[snapCount];

                string resolvedLayer = null;
                string resolvedCl = "";

                for (int s = 0; s < snapCount; s++)
                {
                    HistogramEntry he;
                    if (ordered[s].Classes.TryGetValue(clsName, out he))
                    {
                        row.SnapshotInstances[s] = he.Instances;
                        row.SnapshotBytes[s] = he.Bytes;
                        if (resolvedLayer == null || ClassClassifier.IsActionableAppLayer(he.Layer))
                            resolvedLayer = he.Layer;
                        if (!string.IsNullOrEmpty(he.ClassLoaderName))
                            resolvedCl = he.ClassLoaderName;
                    }
                }
                row.Layer = resolvedLayer ?? "JDK";
                row.ClassLoaderName = resolvedCl;

                row.BeforeInstances = row.SnapshotInstances[beforeIdx];
                row.BeforeBytes = row.SnapshotBytes[beforeIdx];
                row.AfterInstances = row.SnapshotInstances[afterIdx];
                row.AfterBytes = row.SnapshotBytes[afterIdx];

                if (duringIndices.Count > 0)
                {
                    long pkB = -1, pkI = -1;
                    for (int d = 0; d < duringIndices.Count; d++)
                    {
                        int idx = duringIndices[d];
                        if (row.SnapshotBytes[idx] > pkB)
                        {
                            pkB = row.SnapshotBytes[idx];
                            pkI = row.SnapshotInstances[idx];
                        }
                    }
                    row.PeakDuringBytes = Math.Max(0, pkB);
                    row.PeakDuringInstances = Math.Max(0, pkI);
                }
                else
                {
                    row.PeakDuringBytes = Math.Max(row.BeforeBytes, row.AfterBytes);
                    row.PeakDuringInstances = Math.Max(row.BeforeInstances, row.AfterInstances);
                }

                row.DeltaBeforeToDuringBytes = report.HasDuringPhase ? row.PeakDuringBytes - row.BeforeBytes : 0;
                row.DeltaDuringToAfterBytes = report.HasDuringPhase ? row.AfterBytes - row.PeakDuringBytes : 0;
                row.NetGrowthBytes = report.HasComparableShallow ? row.AfterBytes - row.BeforeBytes : 0;
                row.NetGrowthInstances = report.HasComparableShallow ? row.AfterInstances - row.BeforeInstances : 0;

                if (report.HasComparableShallow && row.BeforeBytes == 0 && row.AfterBytes > 0)
                {
                    row.IsNewClass = true;
                    row.GrowthPercent = 9999.0;
                }
                else if (report.HasComparableShallow && row.BeforeBytes > 0)
                {
                    row.GrowthPercent = Math.Round(100.0 * row.NetGrowthBytes / row.BeforeBytes, 1);
                }
                else
                {
                    row.GrowthPercent = 0.0;
                }

                if (report.HasTrendMetrics && row.DeltaBeforeToDuringBytes > 0)
                {
                    row.UnreclaimedRatio = Math.Max(0.0, Math.Min(2.0, (double)row.NetGrowthBytes / (double)row.DeltaBeforeToDuringBytes));
                    row.HasUnreclaimedRatio = true;
                }
                else
                {
                    // No During peak for this class: the ratio is not measurable.
                    // Do NOT substitute 1.0 (a fabricated "100% unreclaimed"); reports show N/A
                    // based on HasUnreclaimedRatio.
                    row.UnreclaimedRatio = 0.0;
                    row.HasUnreclaimedRatio = false;
                }

                // Only the selected same-source Before, During and After points are comparable.
                if (report.HasTrendMetrics)
                {
                    int incSteps = 0, previous = beforeIdx;
                    for (int step = 0; step <= duringIndices.Count; step++)
                    {
                        int current = step < duringIndices.Count ? duringIndices[step] : afterIdx;
                        if (row.SnapshotBytes[current] > row.SnapshotBytes[previous] ||
                            (row.SnapshotBytes[current] == row.SnapshotBytes[previous] &&
                             row.SnapshotInstances[current] > row.SnapshotInstances[previous])) incSteps++;
                        previous = current;
                    }
                    row.MonotonicityRatio = Math.Round((double)incSteps / (duringIndices.Count + 1), 2);
                }

                // Enrich with HPROF Retained Size & GC Root Path
                long latestRet;
                if (primaryHasRetained && primaryRetainedMap.TryGetValue(clsName, out latestRet))
                {
                    row.HasLatestRetained = true;
                    row.LatestRetainedBytes = latestRet;
                    row.LatestRetainedPercent = Math.Round(100.0 * latestRet / retainedHeapRef, 2);
                }
                long baseRet;
                if (row.HasLatestRetained && baselineRetainedMap.TryGetValue(clsName, out baseRet))
                {
                    row.BeforeRetainedBytes = baseRet;
                    row.RetainedDeltaBytes = row.LatestRetainedBytes - baseRet;
                    row.HasRetainedDelta = true;
                }
                else
                {
                    // No baseline HPROF: a retained delta does not exist. Previously the shallow
                    // NetGrowthBytes was substituted here, which mislabeled shallow growth as a
                    // retained-size delta in scores, diagnoses and reports.
                    row.RetainedDeltaBytes = 0;
                    row.HasRetainedDelta = false;
                }

                if (primaryHprof != null)
                {
                    string path, holder;
                    if (primaryHprof.ClassSampleGcRootPaths.TryGetValue(clsName, out path))
                        row.ShortestPathToGcRoot = path;
                    if (primaryHprof.ClassSampleHolders.TryGetValue(clsName, out holder))
                        row.SuspectedHolder = holder;
                }

                // Compute Leak Suspicion Score (0..100) together with the points of each rule
                row.ScoreBreakdown = opts.IndependentCapturePair ? new LeakScoreBreakdown() : ComputeLeakScore(
                    row, report, opts, finalHeapRef,
                    staticHolderOwnerClasses.Contains(clsName),
                    threadLocalValueClasses.Contains(clsName),
                    collectionOwnerClasses.Contains(clsName));
                row.LeakScore = row.ScoreBreakdown.Score;
                row.RiskLevel = opts.IndependentCapturePair ? "N/A" : ScoreToRisk(row.LeakScore, opts);

                allRows.Add(row);
            }

            // Build Leak Suspects Ranking (sorted by LeakScore desc, then NetGrowth/Retained desc)
            List<TimeSeriesClassRow> suspects = new List<TimeSeriesClassRow>();
            for (int i = 0; !opts.IndependentCapturePair && i < allRows.Count; i++)
            {
                TimeSeriesClassRow r = allRows[i];
                bool relevant = (r.LeakScore >= 15) ||
                                (r.NetGrowthBytes >= opts.MinGrowthBytesForAlert) ||
                                (r.LatestRetainedPercent >= 2.0) ||
                                (ClassClassifier.IsActionableAppLayer(r.Layer) && (r.NetGrowthBytes > 65536 || r.LatestRetainedBytes > 262144));
                if (relevant) suspects.Add(r);
            }
            suspects.Sort(delegate(TimeSeriesClassRow a, TimeSeriesClassRow b)
            {
                int c = b.LeakScore.CompareTo(a.LeakScore);
                if (c != 0) return c;
                long va = Math.Max(a.NetGrowthBytes, a.LatestRetainedBytes);
                long vb = Math.Max(b.NetGrowthBytes, b.LatestRetainedBytes);
                c = vb.CompareTo(va);
                return c != 0 ? c : StringComparer.Ordinal.Compare(a.ClassName, b.ClassName);
            });
            int maxSus = Math.Min(suspects.Count, Math.Max(20, opts.TopSuspects));
            for (int i = 0; i < maxSus; i++)
            {
                suspects[i].Rank = i + 1;
                report.LeakSuspects.Add(suspects[i]);
            }

            // Include the initial footprint even when the entire class disappears during the test.
            allRows.Sort(delegate(TimeSeriesClassRow a, TimeSeriesClassRow b)
            {
                long va = Math.Max(Math.Max(a.BeforeBytes, a.AfterBytes), a.PeakDuringBytes);
                long vb = Math.Max(Math.Max(b.BeforeBytes, b.AfterBytes), b.PeakDuringBytes);
                int c = vb.CompareTo(va);
                if (c != 0) return c;
                c = b.LeakScore.CompareTo(a.LeakScore);
                return c != 0 ? c : StringComparer.Ordinal.Compare(a.ClassName, b.ClassName);
            });
            int maxHisto = Math.Max(50, opts.TopHistogramClasses);
            // Only rows returned in either table need display strings. Rank is set exclusively
            // for selected suspects, and each class occurs once in allRows.
            for (int i = 0; i < allRows.Count; i++)
            {
                TimeSeriesClassRow row = allRows[i];
                if (i < maxHisto || (ClassClassifier.IsActionableAppLayer(row.Layer) &&
                    (row.AfterBytes >= 4096 || row.NetGrowthBytes > 0)))
                    report.TimeSeriesRows.Add(row);
                else if (row.Rank == 0) continue;

                row.PackagePrefix = ClassClassifier.ExtractPackagePrefix(row.ClassName, 3);
                row.Diagnosis = opts.IndependentCapturePair ? "採取元が異なるため、差分は参考値です。" : BuildClassDiagnosis(row, opts, report.HasMultipleSnapshots, finalHeapRef);
            }

            // Synthesize Executive Findings & Overall Verdict
            if (opts.IndependentCapturePair)
            {
                report.OverallVerdict = "INFO";
                report.OverallVerdictJa = "判定保留（採取元が異なる参考比較）";
            }
            else BuildExecutiveFindings(report, opts);
            return report;
        }

        private static bool SameShallowSource(SnapshotData a, SnapshotData b)
        {
            return !string.IsNullOrEmpty(a.SourceType) &&
                string.Equals(a.SourceType, b.SourceType, StringComparison.OrdinalIgnoreCase);
        }

        private static bool ConflictingCaptureGroups(SnapshotData a, SnapshotData b)
        {
            return !string.IsNullOrWhiteSpace(a.CaptureGroup) && !string.IsNullOrWhiteSpace(b.CaptureGroup) &&
                !string.Equals(a.CaptureGroup, b.CaptureGroup, StringComparison.Ordinal);
        }

        private static int FindEndpoint(List<SnapshotData> ordered, string phase, string kind, bool earliest)
        {
            int sequence = -1, reliable = -1;
            for (int i = 0; i < ordered.Count; i++)
            {
                SnapshotData point = ordered[i];
                if (!string.Equals(point.Phase, phase, StringComparison.OrdinalIgnoreCase) ||
                    (kind != null && !string.Equals(point.SourceType, kind, StringComparison.OrdinalIgnoreCase))) continue;
                if (sequence < 0 || !earliest) sequence = i;
                if (point.HasReliableTimestamp && (reliable < 0 ||
                    (earliest ? point.TimestampUtc < ordered[reliable].TimestampUtc : point.TimestampUtc > ordered[reliable].TimestampUtc)))
                    reliable = i;
            }
            // Prefer the reliable acquisition time whenever this phase/kind group
            // has any timestamped point; sequence order is only the fallback for
            // groups with no reliable timestamps at all.
            return reliable >= 0 ? reliable : sequence;
        }

        private static SnapshotData FindHprofForEndpoint(List<SnapshotData> ordered, int endpoint, string phase, SnapshotData opposite)
        {
            SnapshotData at = ordered[endpoint];
            if (ordered.Count == 1) return at.HprofDetail == null ? null : at;
            if (at.HprofDetail != null &&
                (string.Equals(at.Phase, phase, StringComparison.OrdinalIgnoreCase) ||
                 string.IsNullOrEmpty(at.Phase) ||
                 string.Equals(at.Phase, "Unknown", StringComparison.OrdinalIgnoreCase)))
                return at;
            if (!string.Equals(at.Phase, phase, StringComparison.OrdinalIgnoreCase) ||
                !at.HasReliableTimestamp || string.IsNullOrWhiteSpace(at.CaptureGroup)) return null;
            // The manifest's common captureGroup is an explicit operator assertion of
            // same task, JVM and test. A phase label or similar time alone is not provenance.
            long closestTicks = TimeSpan.FromMinutes(5).Ticks + 1;
            SnapshotData closest = null;
            for (int i = 0; i < ordered.Count; i++)
            {
                SnapshotData other = ordered[i];
                if (other.HprofDetail == null || !other.HasReliableTimestamp ||
                    !string.Equals(other.Phase, phase, StringComparison.OrdinalIgnoreCase) ||
                    !string.Equals(other.CaptureGroup, at.CaptureGroup, StringComparison.Ordinal)) continue;
                if (opposite.HasReliableTimestamp && (string.Equals(phase, "After", StringComparison.OrdinalIgnoreCase)
                    ? other.TimestampUtc <= opposite.TimestampUtc : other.TimestampUtc >= opposite.TimestampUtc)) continue;
                long ticks = Math.Abs((other.TimestampUtc - at.TimestampUtc).Ticks);
                if (ticks < closestTicks) { closest = other; closestTicks = ticks; }
            }
            return closest;
        }

        private static bool IsBeforeOrAfterPhase(string phase)
        {
            return string.Equals(phase, "Before", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(phase, "After", StringComparison.OrdinalIgnoreCase);
        }

        private static string DescribeSnapshot(SnapshotData s)
        {
            string name = !string.IsNullOrEmpty(s.FileName) ? s.FileName : s.SnapshotId;
            return string.Format("{0}（{1}）", name ?? "名前のない入力", s.SourceType == "HISTOGRAM" ? "ヒストグラム" : s.SourceType ?? "種類不明");
        }

        // All score conditions live here; the breakdown and the score come from the same
        // branches so a report never has to re-derive them.
        private static LeakScoreBreakdown ComputeLeakScore(
            TimeSeriesClassRow row,
            CombinedAnalysisReport report,
            ScoringOptions opts,
            long finalHeapBytes,
            bool isStaticHolder,
            bool isThreadLocal,
            bool isCollectionOwner)
        {
            LeakScoreBreakdown b = new LeakScoreBreakdown();
            bool isApp = ClassClassifier.IsActionableAppLayer(row.Layer);

            if (report.HasMultipleSnapshots)
            {
                // 1. Net Persistent Growth Magnitude (0..32 pts)
                if (row.NetGrowthBytes > 0)
                {
                    double mb = row.NetGrowthBytes / (1024.0 * 1024.0);
                    double shareOfHeap = 100.0 * row.NetGrowthBytes / finalHeapBytes;
                    if (mb >= 100.0 || shareOfHeap >= 15.0) b.GrowthPoints = 32;
                    else if (mb >= 30.0 || shareOfHeap >= 8.0) b.GrowthPoints = 26;
                    else if (mb >= 10.0 || shareOfHeap >= 3.0) b.GrowthPoints = 20;
                    else if (mb >= 2.0 || shareOfHeap >= 1.0) b.GrowthPoints = 14;
                    else if (mb >= 0.5 || row.NetGrowthInstances >= 1000) b.GrowthPoints = 8;
                    else if (isApp && row.NetGrowthInstances >= 50) b.GrowthPoints = 5;

                    // 2. Post-Test Retention Ratio / Growth Pattern (0..26 pts, or penalty for transient load!)
                    if (report.HasDuringPhase && row.DeltaBeforeToDuringBytes > 0)
                    {
                        if (row.UnreclaimedRatio >= 0.90) b.RetentionPatternPoints = 26;
                        else if (row.UnreclaimedRatio >= opts.HighUnreclaimedRatioThreshold) b.RetentionPatternPoints = 20;
                        else if (row.UnreclaimedRatio >= 0.45) b.RetentionPatternPoints = 11;
                        else if (row.UnreclaimedRatio < 0.20) b.RetentionPatternPoints = -22; // Reclaimed after load -> transient!
                    }
                    else
                    {
                        if (row.IsNewClass)
                        {
                            // New classes are judged by absolute size only. GrowthPercent holds
                            // the 9999 display sentinel for new classes; letting it fall through
                            // to the growth-rate branches below would award +22 to any new
                            // class, however small.
                            if (mb >= 1.0 || row.AfterInstances >= 500) b.RetentionPatternPoints = 20;
                        }
                        else if (row.GrowthPercent >= 200.0) b.RetentionPatternPoints = 22;
                        else if (row.GrowthPercent >= 50.0) b.RetentionPatternPoints = 15;
                        else if (row.GrowthPercent >= 15.0) b.RetentionPatternPoints = 8;
                    }

                    // 3. Monotonicity across snapshots (0..14 pts)
                    //    A genuine Before/During/After series uses monotonicity.
                    //    Only exactly two input files qualify for the two-point bonus below.
                    if (report.HasTrendMetrics)
                    {
                        if (row.MonotonicityRatio >= 0.99) b.MonotonicityPoints = 14;
                        else if (row.MonotonicityRatio >= 0.66) b.MonotonicityPoints = 9;
                        else if (row.MonotonicityRatio >= 0.50) b.MonotonicityPoints = 4;
                    }
                    else if (report.Snapshots != null && report.Snapshots.Count == 2)
                    {
                        b.MonotonicityPoints = 6; // Exactly 2 snapshots: an increase is the only observable direction.
                    }
                    // 3+ snapshots without a During point: monotonicity is not credited, matching
                    // the N/A policy for trend metrics. Awarding the 2-point bonus there inflated
                    // scores for Before x N / After x N inputs.
                }
                else
                {
                    // Items 1-3 need net growth. A WAR/APP class holding a quarter of the heap
                    // still scores here; items 4 and 5 below have their own conditions, so a
                    // holder that kept one instance (cache, registry) is not hidden.
                    if (row.LatestRetainedPercent >= 25.0 && isApp) b.NoGrowthAppRetainedPoints = 20;
                }

                // 4. HPROF retained size (0..18 pts), or a container that kept its count but holds more (12 pts),
                //    and the kind of the holder (static 8, ThreadLocal 10, collection 6)
                if (report.HasHprof)
                {
                    if (row.LatestRetainedPercent >= 25.0) b.RetainedSharePoints = 18;
                    else if (row.LatestRetainedPercent >= 10.0) b.RetainedSharePoints = 13;
                    else if (row.LatestRetainedPercent >= 4.0) b.RetainedSharePoints = 8;
                    else if (row.LatestRetainedPercent >= 1.0) b.RetainedSharePoints = 4;

                    if (row.HasRetainedDelta && row.RetainedDeltaBytes > opts.MinGrowthBytesForAlert && row.NetGrowthBytes <= 0)
                        b.ContainerGrowthPoints = 12; // Container class stayed 1 instance, but Retained Size grew massively!
                }

                if (isStaticHolder && (row.NetGrowthBytes > 0 || row.LatestRetainedPercent >= 3.0)) b.StaticHolderPoints = 8;
                if (isThreadLocal && (row.NetGrowthBytes > 0 || isApp)) b.ThreadLocalPoints = 10;
                if (isCollectionOwner && row.LatestRetainedPercent >= 3.0) b.CollectionOwnerPoints = 6;

                // 5. Actionable WAR / APP Class Ownership Bonus (0..10 pts)
                if (isApp && (row.NetGrowthBytes > 0 || row.LatestRetainedPercent >= 2.0))
                    b.AppPoints = 10;
            }
            else
            {
                // Single-snapshot post-mortem scoring
                double shallowPct = 100.0 * row.AfterBytes / finalHeapBytes;
                double domPct = Math.Max(shallowPct, row.LatestRetainedPercent);

                if (domPct >= 30.0) b.HeapSharePoints = 55;
                else if (domPct >= 15.0) b.HeapSharePoints = 42;
                else if (domPct >= 5.0) b.HeapSharePoints = 30;
                else if (domPct >= 1.0) b.HeapSharePoints = 18;
                else if (domPct >= 0.2) b.HeapSharePoints = 8;

                if (isStaticHolder) b.StaticHolderPoints = 15;
                if (isThreadLocal) b.ThreadLocalPoints = 18;
                if (isCollectionOwner) b.CollectionOwnerPoints = 12;
                if (isApp && domPct >= 0.5) b.AppPoints = 15;
            }

            b.Total = b.GrowthPoints + b.RetentionPatternPoints + b.MonotonicityPoints + b.NoGrowthAppRetainedPoints +
                b.RetainedSharePoints + b.ContainerGrowthPoints + b.HeapSharePoints +
                b.StaticHolderPoints + b.ThreadLocalPoints + b.CollectionOwnerPoints + b.AppPoints;
            b.Score = Math.Max(0, Math.Min(100, b.Total));
            return b;
        }

        private static string ScoreToRisk(int score, ScoringOptions opts)
        {
            if (score >= opts.CriticalThreshold) return "CRITICAL";
            if (score >= opts.HighThreshold) return "HIGH";
            if (score >= opts.MediumThreshold) return "MEDIUM";
            if (score >= ScoringOptions.LowThreshold) return "LOW";
            return "INFO";
        }

        private static string BuildClassDiagnosis(TimeSeriesClassRow row, ScoringOptions opts, bool compared, long heapBytes)
        {
            StringBuilder sb = new StringBuilder();

            if (row.NetGrowthBytes > 0)
            {
                sb.AppendFormat("試験の前後で {0}（インスタンス数は {1:+#,0;-#,0;±0} 件）。", ReportText.SizeThen(row.NetGrowthBytes, "増えました"), row.NetGrowthInstances);
                if (row.HasUnreclaimedRatio)
                {
                    sb.AppendFormat("残存率は {0:0.0}% で、", row.UnreclaimedRatio * 100.0);
                    if (row.UnreclaimedRatio >= opts.HighUnreclaimedRatioThreshold)
                        sb.Append("基準以上です。負荷を止めた後も増加が続くか、保持元と併せて確認してください。");
                    else if (row.UnreclaimedRatio < 0.20)
                        sb.Append("試験中に増えた分の大部分が解放されています。一時的な負荷によるものと考えられます。");
                    else
                        sb.Append("増えた分の一部が残っています。キャッシュの有効期限やセッションの終了時期を確認してください。");
                }
            }
            else if (row.HasRetainedDelta && row.RetainedDeltaBytes > opts.MinGrowthBytesForAlert)
            {
                sb.AppendFormat("オブジェクト自体の合計サイズは増えていませんが、保持量は {0}。参照先のコレクションなどを確認してください。", ReportText.SizeThen(row.RetainedDeltaBytes, "増えました"));
            }
            else if (row.LatestRetainedBytes >= 1048576)
            {
                sb.AppendFormat("保持量は {0}（ヒープの {1:0.0}%）です。", ReportText.FormatSize(row.LatestRetainedBytes, false), row.LatestRetainedPercent);
            }
            else if (!compared)
            {
                // The share of the heap is all that one histogram says.
                sb.AppendFormat("オブジェクト自体の合計サイズは {0}（ヒープの {1:0.0}%）です。増えているかどうかは、別の時点のデータと比較してください。",
                    ReportText.FormatSize(row.AfterBytes, false), 100.0 * row.AfterBytes / heapBytes);
            }

            if (!string.IsNullOrEmpty(row.SuspectedHolder))
                sb.Append("推定保持元は ").Append(ReportText.HolderName(row.SuspectedHolder)).Append(" です。");
            return sb.ToString();
        }

        public static string JBossCategoryLabel(string category)
        {
            switch (category)
            {
                case "HTTP_SESSION": return "HTTP セッション";
                case "WELD_CDI": return "Weld CDI スコープ";
                case "HIBERNATE_JPA": return "Hibernate / JPA 永続化コンテキスト";
                case "JDBC_POOL": return "JDBC / JCA リソース";
                case "OFFHEAP_NATIVE": return "ヒープ外メモリ / ネイティブリソース";
                case "CLASSLOADER_LEAK": return "WAR の ClassLoader 重複";
                default: return category ?? "";
            }
        }

        // Score and growth of a suspect. What was not measured is N/A.
        private static string SuspectEvidence(CombinedAnalysisReport report, TimeSeriesClassRow s)
        {
            return string.Format("スコア {0}/100、純増 {1}、残存率 {2}、保持量 {3}",
                s.LeakScore, report.HasComparableShallow ? ReportText.FormatSize(s.NetGrowthBytes, true) : "N/A",
                (report.HasDuringPhase && s.HasUnreclaimedRatio) ? string.Format("{0:0.0}%", s.UnreclaimedRatio * 100.0) : "N/A",
                s.HasLatestRetained ? ReportText.FormatSize(s.LatestRetainedBytes, false) : "N/A");
        }

        private static void BuildExecutiveFindings(CombinedAnalysisReport report, ScoringOptions opts)
        {
            int prio = 0;
            Dictionary<string, ExecutiveFinding> holders = new Dictionary<string, ExecutiveFinding>(StringComparer.Ordinal); // static fields listed below

            // 1. Duplicate WAR ClassLoader Leak (highest priority!)
            if (report.PrimaryHprof != null)
            {
                HashSet<string> reportedWarModules = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < report.PrimaryHprof.ClassLoaders.Count; i++)
                {
                    ClassLoaderDiagnostic cld = report.PrimaryHprof.ClassLoaders[i];
                    if (cld.IsWarDeployment && cld.DuplicateCountForSameModule > 1 && reportedWarModules.Add(cld.ModuleName ?? ""))
                    {
                        prio++;
                        report.Findings.Add(new ExecutiveFinding
                        {
                            Priority = prio,
                            Severity = "CRITICAL",
                            Category = "WAR の ClassLoader 重複",
                            TargetProgram = cld.ModuleName,
                            EvidenceSummary = string.Format("同じ WAR の ModuleClassLoader が {0} 個あります。{1}", cld.DuplicateCountForSameModule,
                                report.PrimaryHprof.HasComputedRetained
                                    ? "保持量は最大のもので " + ReportText.SizeThen(cld.RetainedBytes, "です。")
                                    : "保持量は計測していません。"),
                            RootCausePath = string.IsNullOrEmpty(cld.GcRootPath) ? cld.Warning : cld.GcRootPath,
                            RecommendedAction = "再デプロイ時に未解除の ThreadLocal・JDBC ドライバ・MBean や未停止の Timer スレッドを特定し、アプリ停止時に解放してください。"
                        });
                    }
                }

                // 2. Worker ThreadLocal Leaks
                int tlCriticalCount = 0;
                long tlCriticalBytes = 0;
                string tlSample = "";
                string tlTarget = "";
                for (int i = 0; i < report.PrimaryHprof.ThreadLocals.Count; i++)
                {
                    ThreadLocalDiagnostic tld = report.PrimaryHprof.ThreadLocals[i];
                    if (tld.RiskLevel == "CRITICAL" || (tld.IsUndertowOrWorkerThread && ClassClassifier.IsActionableAppLayer(tld.ValueLayer)))
                    {
                        tlCriticalCount++;
                        tlCriticalBytes += tld.ValueRetainedBytes;
                        if (string.IsNullOrEmpty(tlTarget))
                        {
                            tlTarget = tld.ValueClassName;
                            tlSample = string.Format("Thread \"{0}\" -> Key:{1} -> Value:{2}", tld.ThreadName, tld.ThreadLocalKeyClass, tld.ValueClassName);
                        }
                    }
                }
                if (tlCriticalCount > 0)
                {
                    prio++;
                    report.Findings.Add(new ExecutiveFinding
                    {
                        Priority = prio,
                        Severity = "CRITICAL",
                        Category = "ワーカースレッドの ThreadLocal 解放漏れの疑い",
                        TargetProgram = tlTarget,
                        EvidenceSummary = string.Format("ワーカースレッドに、対応が必要な ThreadLocal の値が {0} 件残っています（保持量の合計 {1}）。", tlCriticalCount, ReportText.FormatSize(tlCriticalBytes, false)),
                        RootCausePath = tlSample,
                        RecommendedAction = "サーブレットの Filter や Interceptor では、finally ブロックで必ず ThreadLocal.remove() を呼び出してください。"
                    });
                }

                // 3. Top WAR/APP static fields
                for (int i = 0; i < report.PrimaryHprof.StaticHolders.Count && prio < 6; i++)
                {
                    StaticHolderDiagnostic sh = report.PrimaryHprof.StaticHolders[i];
                    if (ClassClassifier.IsActionableAppLayer(sh.Layer) && sh.RetainedPercent >= 5.0)
                    {
                        prio++;
                        ExecutiveFinding finding = new ExecutiveFinding
                        {
                            Priority = prio,
                            Severity = sh.RetainedPercent >= 15.0 ? "CRITICAL" : "HIGH",
                            Category = "static フィールドによる保持",
                            TargetProgram = sh.OwnerClassName + "." + sh.FieldName,
                            EvidenceSummary = string.Format("static フィールドが参照する {2} が、{0}（ヒープの {1:0.0}%）を保持しています。", ReportText.FormatSize(sh.TargetRetainedBytes, false), sh.RetainedPercent, sh.TargetClassName),
                            RootCausePath = string.Format("[STATIC] {0}.{1} -> {2}", sh.OwnerClassName, sh.FieldName, sh.TargetClassName),
                            RecommendedAction = "データを削除する処理があるか確認し、上限がない場合は、件数の上限（LRU、Caffeine、Infinispan など）や有効期限 (TTL) を設けてください。"
                        };
                        report.Findings.Add(finding);
                        if (!holders.ContainsKey(finding.TargetProgram)) holders.Add(finding.TargetProgram, finding);
                    }
                }
            }

            // 4. Suspect classes. One holder is one finding, however many classes it keeps.
            HashSet<string> addedTargets = new HashSet<string>(StringComparer.Ordinal);
            for (int i = 0; i < report.Findings.Count; i++) addedTargets.Add(report.Findings[i].TargetProgram);

            for (int i = 0; i < report.LeakSuspects.Count && report.Findings.Count < 10; i++)
            {
                TimeSeriesClassRow s = report.LeakSuspects[i];
                if (s.RiskLevel != "CRITICAL" && s.RiskLevel != "HIGH") continue;
                string key = string.IsNullOrEmpty(s.SuspectedHolder) ? s.ClassName : ReportText.HolderName(s.SuspectedHolder);
                ExecutiveFinding holder;
                // The class with the highest score explains the static field that keeps it, unless it is only the owner of the field.
                if (holders.TryGetValue(key, out holder) && (s.NetGrowthBytes > 0 || !key.StartsWith(s.ClassName + ".", StringComparison.Ordinal)))
                {
                    holder.EvidenceSummary += "\nその中で最も疑わしいクラスは " + s.ClassName + " です（" + SuspectEvidence(report, s) + "）。";
                    holders.Remove(key);
                }
                if (addedTargets.Contains(s.ClassName) || addedTargets.Contains(key)) continue;
                addedTargets.Add(s.ClassName);
                addedTargets.Add(key);

                prio++;
                report.Findings.Add(new ExecutiveFinding
                {
                    Priority = prio,
                    Severity = s.RiskLevel,
                    Category = s.Layer == "APP_CANDIDATE" ? "アプリクラスの増加・滞留（所属は推定）"
                        : s.Layer == "APP" ? "アプリクラスの増加・滞留"
                        : ClassClassifier.IsActionableAppLayer(s.Layer) ? "WAR クラスの増加・滞留"
                        : "JDK / フレームワークのオブジェクト滞留",
                    TargetProgram = s.ClassName + (string.IsNullOrEmpty(s.SuspectedHolder) ? "" : "\n（保持元: " + ReportText.HolderName(s.SuspectedHolder) + "）"),
                    EvidenceSummary = SuspectEvidence(report, s),
                    RootCausePath = string.IsNullOrEmpty(s.ShortestPathToGcRoot) ? ReportText.MissingRootPath(report) : s.ShortestPathToGcRoot,
                    // The diagnosis (ratio / growth) is evidence, not a remedy; it stays in the
                    // evidence column here and in the diagnosis column of sheet 02.
                    RecommendedAction = ReportText.SuspectAction(report)
                });
            }

            // 5. JBoss / Off-Heap critical/high diagnostics
            if (report.PrimaryHprof != null)
            {
                for (int i = 0; i < report.PrimaryHprof.JBossDiagnostics.Count && report.Findings.Count < 12; i++)
                {
                    JBossResourceDiagnostic jd = report.PrimaryHprof.JBossDiagnostics[i];
                    if (jd.RiskLevel != "CRITICAL" && jd.RiskLevel != "HIGH") continue;
                    if (jd.Category == "CLASSLOADER_LEAK") continue; // already reported above
                    prio++;
                    report.Findings.Add(new ExecutiveFinding
                    {
                        Priority = prio,
                        Severity = jd.RiskLevel,
                        Category = "JBoss・コンテナ: " + JBossCategoryLabel(jd.Category),
                        TargetProgram = jd.ClassName,
                        EvidenceSummary = jd.Detail,
                        RootCausePath = "シート 07 を参照してください。",
                        RecommendedAction = jd.Remediation
                    });
                }
            }

            // Overall Verdict
            string worst = "LOW";
            for (int i = 0; i < report.Findings.Count; i++)
            {
                if (report.Findings[i].Severity == "CRITICAL") { worst = "CRITICAL"; break; }
                if (report.Findings[i].Severity == "HIGH") worst = "HIGH";
                else if (report.Findings[i].Severity == "MEDIUM" && worst == "LOW") worst = "MEDIUM";
            }
            if (report.LeakSuspects.Count > 0)
            {
                string topRisk = report.LeakSuspects[0].RiskLevel;
                // A deduplicated or truncated finding must not hide a higher class risk.
                if (topRisk == "CRITICAL" || (topRisk == "HIGH" && worst != "CRITICAL") ||
                    (topRisk == "MEDIUM" && worst == "LOW")) worst = topRisk;
            }

            if (report.ComparisonMode == "REFERENCE_ONLY" && worst == "LOW")
            {
                report.OverallVerdict = "INFO";
                report.OverallVerdictJa = "判定保留（前後で入力の種類が異なる）";
                return;
            }
            report.OverallVerdict = worst;
            if (worst == "CRITICAL") report.OverallVerdictJa = "最優先で調査（CRITICAL）";
            else if (worst == "HIGH") report.OverallVerdictJa = "優先して調査（HIGH）";
            else if (worst == "MEDIUM") report.OverallVerdictJa = "継続監視を推奨（MEDIUM）";
            else report.OverallVerdictJa = "目立った兆候なし（LOW）";
        }
    }
}
