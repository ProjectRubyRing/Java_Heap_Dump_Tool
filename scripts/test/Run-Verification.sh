#!/usr/bin/env bash
# =============================================================================
# Run-Verification.sh
# End-to-End CI / Dev Verification on Linux (OpenJDK 21 + .NET C# 5.0 + Python)
#
# Verifies:
#   1. Real OpenJDK 21 jcmd GC.heap_dump (.hprof & .hprof.gz) + GC.class_histogram (.txt)
#   2. Strict C# 5.0 (<LangVersion>5</LangVersion>) compilation for PowerShell 5.1 Add-Type
#   3. Full-Graph, Pruned-Leaf-Graph, and Streaming HPROF modes
#   4. JBoss EAP 8.1.9 ModuleClassLoader WAR auto-detection, Duplicate ClassLoader leak,
#      Static Cache leak, Undertow Worker ThreadLocal leak, HTTP Session, DirectByteBuffer,
#      and Transient Noise suppression
#   5. 9-sheet Excel (.xlsx) generation & XML/OpenXML structure integrity
#   6. PowerShell 5.1 encoding (UTF-8 BOM), syntax constraints, and bash syntax checks
# =============================================================================
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"
WORK_DIR="${REPO_ROOT}/test-output/ci_verify"
rm -rf "${WORK_DIR}"
mkdir -p "${WORK_DIR}/java_classes" "${WORK_DIR}/dumps" "${WORK_DIR}/harness"

echo "=== [Step 1] Compiling & Running LeakSimulator on Real OpenJDK 21 ==="
java -version
javac -encoding UTF-8 -d "${WORK_DIR}/java_classes" \
    "${REPO_ROOT}/scripts/test/sim_src/org/jboss/modules/Module.java" \
    "${REPO_ROOT}/scripts/test/sim_src/org/jboss/modules/ModuleClassLoader.java" \
    "${REPO_ROOT}/scripts/test/sim_src/io/undertow/server/session/InMemorySessionManager.java" \
    "${REPO_ROOT}/scripts/test/sim_src/com/example/orderapp/WarOrderDto.java" \
    "${REPO_ROOT}/scripts/test/sim_src/com/example/orderapp/WarOrderCache.java" \
    "${REPO_ROOT}/scripts/test/LeakSimulator.java"

java -Xmx512m -cp "${WORK_DIR}/java_classes" LeakSimulator "${WORK_DIR}/dumps" 1

# Also create a .hprof.gz copy to verify transparent GZip decompression!
gzip -1 -c "${WORK_DIR}/dumps/03_after.hprof" > "${WORK_DIR}/dumps/03_after_copy.hprof.gz"

echo ""
echo "=== [Step 2] Compiling C# Core Engine under STRICT C# 5.0 (LangVersion=5) ==="
cat > "${WORK_DIR}/harness/VerifyHarness.csproj" <<EOF
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <TargetFramework>net8.0</TargetFramework>
    <LangVersion>5</LangVersion>
    <Nullable>disable</Nullable>
    <ImplicitUsings>disable</ImplicitUsings>
  </PropertyGroup>
  <ItemGroup>
    <Compile Include="${REPO_ROOT}/src/core/HeapDumpEngine.cs" />
    <Compile Include="${REPO_ROOT}/src/core/HistogramParser.cs" />
    <Compile Include="${REPO_ROOT}/src/core/OpenXmlWorkbookWriter.cs" />
    <Compile Include="${REPO_ROOT}/src/core/OpenXmlReportBuilder.cs" />
    <Compile Include="${REPO_ROOT}/src/core/EclipseMatParser.cs" />
    <Compile Include="${REPO_ROOT}/src/core/JhatComparison.cs" />
  </ItemGroup>
</Project>
EOF

cat > "${WORK_DIR}/harness/Program.cs" <<'EOF'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using JavaHeapDumpTool;

public static class Program
{
    private static int _pass = 0;
    private static int _fail = 0;

    private static void Assert(bool cond, string msg)
    {
        if (cond) { _pass++; Console.WriteLine("  [PASS] " + msg); }
        else { _fail++; Console.WriteLine("  [FAIL] " + msg); }
    }

    public static int Main(string[] args)
    {
        string dumpDir = args[0];
        string outXlsx = args[1];

        AnalysisOptions opts = new AnalysisOptions();
        opts.AppPackagePrefixes = new string[] { "com.example.orderapp.", "LeakSimulator" };

        // 1. Test HistogramParser on real OpenJDK 21 jcmd output + UTF-16LE + ANSI banner
        string bHistoPath = Path.Combine(dumpDir, "01_before_histogram.txt");
        string dHistoPath = Path.Combine(dumpDir, "02_during_histogram.txt");
        string aHistoPath = Path.Combine(dumpDir, "03_after_histogram.txt");

        // Create UTF-16LE copy with ECS banner & ANSI color codes to test Windows PowerShell '>' output
        string rawHisto = File.ReadAllText(aHistoPath, Encoding.UTF8);
        string noisyPath = Path.Combine(dumpDir, "noisy_utf16_histo.txt");
        File.WriteAllText(noisyPath,
            "Starting session with SessionId: ecs-exec-999\r\n\x1B[32m" + rawHisto + "\x1B[0m\r\nExiting session.\r\n",
            Encoding.Unicode);
        SnapshotData noisySnap = HistogramParser.ParseFile(noisyPath, "After", "noisy_after", null, opts);
        Assert(noisySnap.ClassCount > 100 && noisySnap.TotalBytes > 1000000,
            string.Format("Real OpenJDK 21 UTF-16LE+ANSI histogram parsed ({0} classes, {1:0.00} MB)", noisySnap.ClassCount, noisySnap.TotalBytes / (1024.0 * 1024.0)));

        // 2. Test HprofAnalyzer (Full mode) on real OpenJDK 21 Before/During/After HPROFs
        HprofAnalyzer analyzer = new HprofAnalyzer(opts);
        HprofAnalysisResult hpBefore = analyzer.Analyze(Path.Combine(dumpDir, "01_before.hprof"), "Before", "01_before");
        HprofAnalysisResult hpDuring = analyzer.Analyze(Path.Combine(dumpDir, "02_during.hprof"), "During", "02_during");
        HprofAnalysisResult hpAfter  = analyzer.Analyze(Path.Combine(dumpDir, "03_after.hprof"),  "After",  "03_after");

        Console.WriteLine(string.Format("  HPROF Before: {0:N0} objs, {1:0.00} MB, {2:0.00}s, Mode={3}",
            hpBefore.TotalObjects, hpBefore.TotalShallowBytes / 1048576.0, hpBefore.ParseSeconds, hpBefore.AnalysisModeUsed));
        Console.WriteLine(string.Format("  HPROF During: {0:N0} objs, {1:0.00} MB, {2:0.00}s, Mode={3}",
            hpDuring.TotalObjects, hpDuring.TotalShallowBytes / 1048576.0, hpDuring.ParseSeconds, hpDuring.AnalysisModeUsed));
        Console.WriteLine(string.Format("  HPROF After : {0:N0} objs, {1:0.00} MB, {2:0.00}s, Mode={3}",
            hpAfter.TotalObjects, hpAfter.TotalShallowBytes / 1048576.0, hpAfter.ParseSeconds, hpAfter.AnalysisModeUsed));

        Assert(hpAfter.DetectedWars.Contains("order-app.war"),
            "Auto-detected WAR 'order-app.war' from real OpenJDK 21 ModuleClassLoader! Found: [" + string.Join(", ", hpAfter.DetectedWars.ToArray()) + "]");

        bool foundDupWarCl = false;
        for (int i = 0; i < hpAfter.ClassLoaders.Count; i++)
        {
            if (hpAfter.ClassLoaders[i].IsWarDeployment && hpAfter.ClassLoaders[i].DuplicateCountForSameModule >= 2)
                foundDupWarCl = true;
        }
        Assert(foundDupWarCl, "Detected duplicate WAR ModuleClassLoader leak (2 instances of deployment.order-app.war)");

        bool foundWarStatic = false;
        for (int i = 0; i < hpAfter.StaticHolders.Count; i++)
        {
            StaticHolderDiagnostic sh = hpAfter.StaticHolders[i];
            if (sh.OwnerClassName == "com.example.orderapp.WarOrderCache" && sh.FieldName == "WAR_STATIC_MAP" && sh.TargetRetainedBytes > 5 * 1024 * 1024)
            {
                foundWarStatic = true;
                Console.WriteLine(string.Format("    -> Found WAR Static Leak: {0}.{1} ({2}) retains {3:0.00} MB",
                    sh.OwnerClassName, sh.FieldName, sh.Layer, sh.TargetRetainedBytes / 1048576.0));
            }
        }
        Assert(foundWarStatic, "Detected WarOrderCache.WAR_STATIC_MAP static field retaining >5MB via Dominator Tree");

        bool foundUndertowTl = false;
        for (int i = 0; i < hpAfter.ThreadLocals.Count; i++)
        {
            ThreadLocalDiagnostic tl = hpAfter.ThreadLocals[i];
            if (tl.IsUndertowOrWorkerThread && tl.ThreadName.StartsWith("default task-") && tl.ValueClassName.Contains("RequestAuditContext"))
            {
                foundUndertowTl = true;
                Console.WriteLine(string.Format("    -> Found Undertow ThreadLocal Leak: Thread='{0}' Value='{1}' Retained={2:0.00} MB Risk={3}",
                    tl.ThreadName, tl.ValueClassName, tl.ValueRetainedBytes / 1048576.0, tl.RiskLevel));
            }
        }
        Assert(foundUndertowTl, "Detected Undertow 'default task-*' worker ThreadLocal leak (RequestAuditContext)");

        Assert(hpAfter.HttpSessionCount >= 500,
            string.Format("Detected Undertow HTTP Sessions ({0} sessions)", hpAfter.HttpSessionCount));
        Assert(hpAfter.DirectBufferTotalCapacityBytes >= 35L * 1024 * 1024,
            string.Format("Detected DirectByteBuffer off-heap capacity ({0:0.00} MB)", hpAfter.DirectBufferTotalCapacityBytes / 1048576.0));

        bool foundCollection = false;
        for (int i = 0; i < hpAfter.OversizedCollections.Count; i++)
        {
            CollectionDiagnostic cd = hpAfter.OversizedCollections[i];
            if (cd.CollectionClassName.Contains("ConcurrentHashMap") && cd.RetainedBytes > 5 * 1024 * 1024)
            {
                foundCollection = true;
                Console.WriteLine(string.Format("    -> Oversized Collection: {0} size={1} retained={2:0.00} MB owner={3} path={4}",
                    cd.CollectionClassName, cd.ElementCount, cd.RetainedBytes / 1048576.0, cd.OwnerClassName, cd.OwnerGcRootPath));
                break;
            }
        }
        Assert(foundCollection, "Detected oversized ConcurrentHashMap with Owner & GC Root path");

        // 3. Test GZip .hprof.gz + Pruned-Leaf Mode + Streaming Mode
        AnalysisOptions prunedOpts = new AnalysisOptions();
        prunedOpts.Mode = "Pruned";
        prunedOpts.AppPackagePrefixes = opts.AppPackagePrefixes;
        HprofAnalysisResult hpGzPruned = new HprofAnalyzer(prunedOpts).Analyze(Path.Combine(dumpDir, "03_after_copy.hprof.gz"), "After", "03_after_gz");
        Assert(hpGzPruned.AnalysisModeUsed.StartsWith("Pruned") && hpGzPruned.DetectedWars.Contains("order-app.war") && hpGzPruned.StaticHolders.Count > 0,
            string.Format("Transparent .hprof.gz + Pruned-Leaf-Graph Mode succeeded ({0:0.00}s, Mode={1})", hpGzPruned.ParseSeconds, hpGzPruned.AnalysisModeUsed));

        AnalysisOptions streamOpts = new AnalysisOptions();
        streamOpts.Mode = "Streaming";
        streamOpts.AppPackagePrefixes = opts.AppPackagePrefixes;
        HprofAnalysisResult hpStream = new HprofAnalyzer(streamOpts).Analyze(Path.Combine(dumpDir, "03_after.hprof"), "After", "03_after_stream");
        Assert(hpStream.AnalysisModeUsed == "Streaming" && hpStream.DetectedWars.Contains("order-app.war"),
            string.Format("Streaming Mode succeeded ({0:0.00}s)", hpStream.ParseSeconds));

        // 4. Test Hybrid Time-Series Analysis (Histograms + HPROFs combined!)
        List<SnapshotData> snaps = new List<SnapshotData>();
        SnapshotData s1 = HistogramParser.FromHprofResult(hpBefore); s1.SequenceOrder = 1; snaps.Add(s1);
        SnapshotData s2 = HistogramParser.ParseFile(dHistoPath, "During", "02_during_histo", null, opts); s2.SequenceOrder = 2; snaps.Add(s2);
        SnapshotData s3 = HistogramParser.FromHprofResult(hpDuring); s3.SequenceOrder = 3; snaps.Add(s3);
        SnapshotData s4 = HistogramParser.FromHprofResult(hpAfter);  s4.SequenceOrder = 4; snaps.Add(s4);

        CombinedAnalysisReport report = LeakAnalyzer.AnalyzeSnapshots(snaps, new ScoringOptions());
        Assert(report.OverallVerdict == "CRITICAL", "Combined Verdict = CRITICAL (Actual: " + report.OverallVerdict + ")");
        Assert(report.Findings.Count >= 4, string.Format("Generated {0} prioritized Executive Findings", report.Findings.Count));

        // Check WarOrderDto (real leak) vs TemporaryOrderBatch (transient load noise)
        TimeSeriesClassRow warDtoRow = null;
        TimeSeriesClassRow transientRow = null;
        for (int i = 0; i < report.TimeSeriesRows.Count; i++)
        {
            if (report.TimeSeriesRows[i].ClassName == "com.example.orderapp.WarOrderDto") warDtoRow = report.TimeSeriesRows[i];
            if (report.TimeSeriesRows[i].ClassName == "LeakSimulator$TemporaryOrderBatch") transientRow = report.TimeSeriesRows[i];
        }
        Assert(warDtoRow != null && warDtoRow.Layer == "WAR:order-app.war" && warDtoRow.UnreclaimedRatio >= 0.90 && warDtoRow.LeakScore >= 70,
            string.Format("WarOrderDto correctly scored as WAR leak (Layer={0}, Score={1}, Unreclaimed={2:0.0}%, Retained={3:0.00} MB, Holder={4})",
                warDtoRow != null ? warDtoRow.Layer : "null",
                warDtoRow != null ? warDtoRow.LeakScore : -1,
                warDtoRow != null ? warDtoRow.UnreclaimedRatio * 100 : -1,
                warDtoRow != null ? warDtoRow.LatestRetainedBytes / 1048576.0 : -1,
                warDtoRow != null ? warDtoRow.SuspectedHolder : "null"));

        Assert(transientRow != null && transientRow.UnreclaimedRatio <= 0.05 && transientRow.RiskLevel != "CRITICAL" && transientRow.RiskLevel != "HIGH",
            string.Format("TemporaryOrderBatch transient spike correctly suppressed (Unreclaimed={0:0.0}%, Score={1}, Risk={2})",
                transientRow != null ? transientRow.UnreclaimedRatio * 100 : -1,
                transientRow != null ? transientRow.LeakScore : -1,
                transientRow != null ? transientRow.RiskLevel : "null"));

        // 4b. Two-file (Before / After only) comparison on real OpenJDK 21 HPROFs
        List<SnapshotData> twoSnaps = new List<SnapshotData>();
        SnapshotData t1 = HistogramParser.FromHprofResult(hpBefore); t1.SequenceOrder = 1; twoSnaps.Add(t1);
        SnapshotData t2 = HistogramParser.FromHprofResult(hpAfter);  t2.SequenceOrder = 2; twoSnaps.Add(t2);
        CombinedAnalysisReport twoReport = LeakAnalyzer.AnalyzeSnapshots(twoSnaps, new ScoringOptions());
        Assert(twoReport.ComparisonMode == "BEFORE_AFTER" && !twoReport.HasDuringPhase && !twoReport.HasTrendMetrics &&
               twoReport.PeakDuringSnapshotIndex == -1 && twoReport.BeforeSnapshotIndex == 0 && twoReport.AfterSnapshotIndex == 1,
            "Two-file (Before/After HPROF) report runs in BEFORE_AFTER mode (no During, trend metrics N/A) (Mode=" + twoReport.ComparisonMode + ")");
        TimeSeriesClassRow twoDto = null;
        for (int i = 0; i < twoReport.TimeSeriesRows.Count; i++)
        {
            if (twoReport.TimeSeriesRows[i].ClassName == "com.example.orderapp.WarOrderDto") twoDto = twoReport.TimeSeriesRows[i];
        }
        Assert(twoReport.OverallVerdict == "CRITICAL" && twoDto != null && twoDto.Layer == "WAR:order-app.war" && twoDto.NetGrowthBytes > 0 && twoDto.LeakScore >= 55,
            string.Format("Two-file comparison still detects WarOrderDto WAR leak (Verdict={0}, Score={1}, NetGrowth={2:0.00} MB)",
                twoReport.OverallVerdict, twoDto != null ? twoDto.LeakScore : -1, twoDto != null ? twoDto.NetGrowthBytes / 1048576.0 : -1));
        string twoXlsx = Path.Combine(Path.GetDirectoryName(outXlsx), "TwoFile_HeapLeakReport.xlsx");
        OpenXmlReportBuilder.Generate(twoReport, twoXlsx, "Meiryo UI", true);
        Assert(File.Exists(twoXlsx) && new FileInfo(twoXlsx).Length > 10000,
            string.Format("Generated two-file (Before/After) Excel workbook ({0:N0} bytes)", new FileInfo(twoXlsx).Length));

        // 5. Generate full 9-sheet Excel report
        OpenXmlReportBuilder.Generate(report, outXlsx, "Meiryo UI", true);
        Assert(File.Exists(outXlsx) && new FileInfo(outXlsx).Length > 10000,
            string.Format("Generated 9-sheet Excel workbook ({0:N0} bytes): {1}", new FileInfo(outXlsx).Length, outXlsx));

        Console.WriteLine(string.Format("\n=== C# Verification Summary: PASS={0}, FAIL={1} ===", _pass, _fail));
        return _fail == 0 ? 0 : 1;
    }
}
EOF

dotnet run --project "${WORK_DIR}/harness/VerifyHarness.csproj" -c Release -- "${WORK_DIR}/dumps" "${WORK_DIR}/Verified_HeapLeakReport.xlsx"

echo ""
echo "=== [Step 3] Validating Generated Excel (.xlsx) XML & Charts + PS 5.1 Static Checks ==="
python3 - "${REPO_ROOT}" "${WORK_DIR}/Verified_HeapLeakReport.xlsx" <<'PYEOF'
import os, sys, zipfile, re
import xml.etree.ElementTree as ET

repo_root = sys.argv[1]
xlsx_path = sys.argv[2]

# 1. Inspect XLSX zip & XML well-formedness
with zipfile.ZipFile(xlsx_path, 'r') as z:
    names = z.namelist()
    print(f"  [PASS] XLSX zip valid ({len(names)} entries)")
    for n in names:
        if n.endswith('.xml') or n.endswith('.rels'):
            ET.fromstring(z.read(n))
    print("  [PASS] All XML / .rels parts inside .xlsx are well-formed XML")

    wb_xml = ET.fromstring(z.read('xl/workbook.xml'))
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    sheets = [s.attrib['name'] for s in wb_xml.findall('.//m:sheet', ns)]
    assert len(sheets) == 9, f"Expected 9 sheets, got {len(sheets)}"
    print(f"  [PASS] All 9 worksheets present: {sheets}")

    charts = [n for n in names if n.startswith('xl/charts/chart')]
    # The mixed histogram / HPROF series must not join unlike measurements.
    assert len(charts) == 1 and b'<c:barChart>' in z.read(charts[0]), charts
    print("  [PASS] Mixed sources show the suspect chart only")

with zipfile.ZipFile(os.path.join(os.path.dirname(xlsx_path), "TwoFile_HeapLeakReport.xlsx")) as z:
    charts = [z.read(n) for n in z.namelist() if n.startswith('xl/charts/chart')]
    assert len(charts) == 2 and any(b'<c:lineChart>' in x for x in charts) and any(b'<c:barChart>' in x for x in charts)
    print("  [PASS] Comparable HPROFs show both trend and suspect charts")

# 2. Verify all .ps1 / .psm1 files have UTF-8 BOM, CRLF, and no PS7-only syntax
ps_files = []
for root, _, files in os.walk(repo_root):
    if 'test-output' in root or '.git' in root:
        continue
    for fn in files:
        if fn.endswith(('.ps1', '.psm1', '.psd1')):
            ps_files.append(os.path.join(root, fn))

ps7_bad_patterns = [
    (r'-AsHashtable\b', 'ConvertFrom-Json -AsHashtable (PS7 only)'),
    (r'ForEach-Object\s+-Parallel\b', 'ForEach-Object -Parallel (PS7 only)'),
    (r'\?\?=', 'Null-coalescing assignment ??= (PS7 only)'),
]

for p in sorted(ps_files):
    raw = open(p, 'rb').read()
    rel = os.path.relpath(p, repo_root)
    assert raw.startswith(b'\xef\xbb\xbf'), f"Missing UTF-8 BOM on {rel} (required for Japanese Windows PS 5.1!)"
    text = raw.decode('utf-8-sig')
    for pat, desc in ps7_bad_patterns:
        assert not re.search(pat, text), f"PS7-only construct '{desc}' found in {rel}"
    print(f"  [PASS] PS 5.1 check OK (UTF-8 BOM + strict 5.1): {rel}")

# 3. Check bash scripts have LF endings (no CRLF)
for root, _, files in os.walk(repo_root):
    if 'test-output' in root or '.git' in root:
        continue
    for fn in files:
        if fn.endswith('.sh'):
            p = os.path.join(root, fn)
            raw = open(p, 'rb').read()
            rel = os.path.relpath(p, repo_root)
            assert not raw.startswith(b'\xef\xbb\xbf'), f"Unexpected BOM on bash script {rel}"
            assert b'\r\n' not in raw, f"CRLF line endings found on bash script {rel}"
            print(f"  [PASS] Bash script check OK (UTF-8 no BOM + LF): {rel}")
PYEOF

echo ""
echo "=== [Step 4] Bash Syntax Check ==="
bash -n "${REPO_ROOT}/scripts/ecs/capture_in_container.sh"
bash -n "${REPO_ROOT}/scripts/test/Run-Verification.sh"
echo "  [PASS] bash -n passed for all .sh scripts"
echo ""
echo "ALL VERIFICATION CHECKS PASSED!"
