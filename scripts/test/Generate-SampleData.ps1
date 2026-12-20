#Requires -Version 5.1
<#
.SYNOPSIS
    実動作検証用のサンプルデータ (Before / During / After の HPROF & GC.class_histogram) を生成し、
    必要に応じてそのまま Analyze-HeapDumps.ps1 で Excel レポート出力まで検証するスクリプト。

.DESCRIPTION
    - Windows PC に JDK 21 (javac / java / jcmd) がある場合は、本物の OpenJDK 21 JVM を起動して
      JBoss EAP 8.1.9 WAR リークシナリオ (Static Cache, Undertow ThreadLocal, HttpSession,
      重複 ModuleClassLoader, DirectByteBuffer, 一過性ノイズ) を実行し、実物の jcmd ダンプを生成します。
    - JDK が未導入の Windows 11 PC でも動作するよう、-SyntheticOnly または JDK 未検出時は
      純粋な .NET/PowerShell で準拠 HPROF 1.0.2 バイナリおよび OpenJDK 21 形式ヒストグラムを生成します。

.EXAMPLE
    .\scripts\test\Generate-SampleData.ps1 -RunAnalysis

.EXAMPLE
    .\scripts\test\Generate-SampleData.ps1 -SyntheticOnly -RunAnalysis -ExcelEngine Com
#>
[CmdletBinding()]
param(
    [string]$OutputDir = '.\sample-data',
    [switch]$SyntheticOnly,
    [switch]$RunAnalysis,
    [ValidateSet('Com', 'Auto', 'OpenXml')]
    [string]$ExcelEngine = 'Com',
    [string]$ReportOutputPath = '.\output\Sample_HeapLeakReport.xlsx',
    [switch]$OpenReport
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptRoot = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path))
$testDir    = Join-Path $scriptRoot 'scripts\test'
$absOutDir  = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDir)

if (-not (Test-Path -LiteralPath $absOutDir)) {
    New-Item -ItemType Directory -Path $absOutDir -Force | Out-Null
}

function Write-SyntheticHistogram {
    param(
        [string]$Path,
        [int]$WarDtoCount,
        [long]$WarDtoBytes,
        [int]$ByteArrCount,
        [long]$ByteArrBytes,
        [int]$ChmNodeCount,
        [long]$ChmNodeBytes,
        [int]$TransientCount,
        [long]$TransientBytes,
        [int]$SessionCount,
        [long]$SessionBytes
    )
    $rows = @(
        @{ Inst = $ByteArrCount;    Bytes = $ByteArrBytes;    Name = '[B (java.base@21.0.5)' },
        @{ Inst = $WarDtoCount;     Bytes = $WarDtoBytes;     Name = 'com.example.orderapp.WarOrderDto' },
        @{ Inst = $ChmNodeCount;    Bytes = $ChmNodeBytes;    Name = 'java.util.concurrent.ConcurrentHashMap$Node (java.base@21.0.5)' },
        @{ Inst = $TransientCount;  Bytes = $TransientBytes;  Name = 'com.example.orderapp.TemporaryOrderBatch' },
        @{ Inst = $SessionCount;    Bytes = $SessionBytes;    Name = 'io.undertow.server.session.InMemorySessionManager$SessionImpl' },
        @{ Inst = 48200;            Bytes = 1542400;          Name = 'java.lang.String (java.base@21.0.5)' },
        @{ Inst = 1200;             Bytes = 384000;           Name = '[Ljava.lang.Object; (java.base@21.0.5)' },
        @{ Inst = 2;                Bytes = 1048576;          Name = 'com.example.orderapp.RequestAuditContext' },
        @{ Inst = 2;                Bytes = 128;              Name = 'org.jboss.modules.ModuleClassLoader' },
        @{ Inst = 1;                Bytes = 64;               Name = 'com.example.orderapp.WarOrderCache' }
    ) | Sort-Object { $_.Bytes } -Descending

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('12345:')
    [void]$sb.AppendLine(' num     #instances         #bytes  class name (module)')
    [void]$sb.AppendLine('-------------------------------------------------------')
    $idx = 1
    [long]$totInst = 0
    [long]$totBytes = 0
    foreach ($r in $rows) {
        if ($r.Inst -le 0) { continue }
        [void]$sb.AppendLine(("{0,4}: {1,13} {2,14}  {3}" -f $idx, $r.Inst, $r.Bytes, $r.Name))
        $totInst += $r.Inst
        $totBytes += $r.Bytes
        $idx++
    }
    [void]$sb.AppendLine(("Total {0,13} {1,14}" -f $totInst, $totBytes))
    [System.IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
}

function Write-SyntheticHprof {
    <#
    .SYNOPSIS
        JDK 未導入 Windows PC でも HPROF パーサ・Dominator Tree・JBoss WAR 診断を
        実動作検証できるよう、準拠 JAVA PROFILE 1.0.2 (64bit) バイナリを生成する。
    #>
    param(
        [string]$Path,
        [int]$WarItemCount,
        [int]$PayloadSizeBytes,
        [int]$TransientItemCount,
        [long]$EpochMs
    )

    $writerCode = @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

public static class SyntheticHprofBuilder
{
    private static void WriteU1(BinaryWriter bw, byte v) { bw.Write(v); }
    private static void WriteU2(BinaryWriter bw, ushort v) { bw.Write((byte)(v >> 8)); bw.Write((byte)(v & 0xFF)); }
    private static void WriteU4(BinaryWriter bw, uint v) {
        bw.Write((byte)(v >> 24)); bw.Write((byte)((v >> 16) & 0xFF));
        bw.Write((byte)((v >> 8) & 0xFF)); bw.Write((byte)(v & 0xFF));
    }
    private static void WriteU8(BinaryWriter bw, long v) {
        WriteU4(bw, (uint)((ulong)v >> 32));
        WriteU4(bw, (uint)((ulong)v & 0xFFFFFFFFUL));
    }
    private static void WriteRecord(BinaryWriter bw, byte tag, Action<BinaryWriter> body) {
        using (MemoryStream ms = new MemoryStream()) {
            using (BinaryWriter sub = new BinaryWriter(ms, Encoding.UTF8, true)) { body(sub); }
            byte[] data = ms.ToArray();
            WriteU1(bw, tag);
            WriteU4(bw, 0);
            WriteU4(bw, (uint)data.Length);
            bw.Write(data);
        }
    }

    public static void Build(string path, int warItems, int payloadBytes, int transientItems, long epochMs)
    {
        long nextStrId = 100;
        Dictionary<string, long> strs = new Dictionary<string, long>();
        Func<string, long> S = delegate(string s) {
            long id;
            if (!strs.TryGetValue(s, out id)) { id = nextStrId++; strs[s] = id; }
            return id;
        };

        // Pre-register strings
        string[] allStrs = new string[] {
            "java/lang/Object", "java/lang/String", "java/lang/Thread",
            "java/lang/ThreadLocal$ThreadLocalMap", "java/lang/ThreadLocal$ThreadLocalMap$Entry",
            "java/lang/ThreadLocal", "java/util/concurrent/ConcurrentHashMap",
            "java/util/concurrent/ConcurrentHashMap$Node", "[Ljava/util/concurrent/ConcurrentHashMap$Node;",
            "[Ljava/lang/ThreadLocal$ThreadLocalMap$Entry;", "[Ljava/lang/Object;",
            "org/jboss/modules/Module", "org/jboss/modules/ModuleClassLoader",
            "com/example/orderapp/WarOrderCache", "com/example/orderapp/WarOrderDto",
            "com/example/orderapp/RequestAuditContext", "com/example/orderapp/TemporaryOrderBatch",
            "io/undertow/server/session/InMemorySessionManager$SessionImpl",
            "java/nio/DirectByteBuffer",
            "value", "coder", "name", "module", "threadLocals", "table", "referent",
            "baseCount", "key", "val", "WAR_STATIC_MAP", "documentBlob", "rawRequestBody", "workBuffer",
            "capacity", "TRANSIENT_HOLD"
        };
        for (int i = 0; i < allStrs.Length; i++) S(allStrs[i]);

        // Class IDs
        const long CLS_OBJ = 0x1001, CLS_STR = 0x1002, CLS_THR = 0x1003;
        const long CLS_TLM = 0x1004, CLS_TLE = 0x1005, CLS_TL = 0x1006;
        const long CLS_CHM = 0x1007, CLS_CHMN = 0x1008, CLS_CHMN_ARR = 0x1009;
        const long CLS_TLE_ARR = 0x100A, CLS_OBJ_ARR = 0x100B;
        const long CLS_MOD = 0x100C, CLS_MCL = 0x100D;
        const long CLS_WAR_CACHE = 0x100E, CLS_WAR_DTO = 0x100F;
        const long CLS_AUDIT = 0x1010, CLS_TRANSIENT = 0x1011, CLS_SESS = 0x1012, CLS_DBB = 0x1013;

        // Well-known object IDs
        const long OBJ_MOD1 = 0x2001, OBJ_MCL1 = 0x2002, OBJ_MOD_STR1 = 0x2003, OBJ_MOD_BYTES1 = 0x2004;
        const long OBJ_MOD2 = 0x2011, OBJ_MCL2 = 0x2012, OBJ_MOD_STR2 = 0x2013, OBJ_MOD_BYTES2 = 0x2014;
        const long OBJ_CHM = 0x2100, OBJ_CHM_TABLE = 0x2101;
        const long OBJ_THR = 0x2200, OBJ_THR_NAME = 0x2201, OBJ_THR_NAME_B = 0x2202;
        const long OBJ_TLM = 0x2203, OBJ_TLE_ARR = 0x2204, OBJ_TLE = 0x2205, OBJ_TL_KEY = 0x2206;
        const long OBJ_AUDIT = 0x2207, OBJ_AUDIT_B = 0x2208;
        const long OBJ_TRANS_ARR = 0x2300;
        const long OBJ_DBB = 0x2400;

        using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write))
        using (BinaryWriter bw = new BinaryWriter(fs))
        {
            bw.Write(Encoding.ASCII.GetBytes("JAVA PROFILE 1.0.2"));
            bw.Write((byte)0);
            WriteU4(bw, 8);
            WriteU8(bw, epochMs);

            foreach (KeyValuePair<string, long> kv in strs) {
                WriteRecord(bw, 0x01, delegate(BinaryWriter sub) {
                    WriteU8(sub, kv.Value);
                    sub.Write(Encoding.UTF8.GetBytes(kv.Key));
                });
            }

            long[] cIds = new long[] {
                CLS_OBJ, CLS_STR, CLS_THR, CLS_TLM, CLS_TLE, CLS_TL, CLS_CHM, CLS_CHMN, CLS_CHMN_ARR,
                CLS_TLE_ARR, CLS_OBJ_ARR, CLS_MOD, CLS_MCL, CLS_WAR_CACHE, CLS_WAR_DTO, CLS_AUDIT, CLS_TRANSIENT, CLS_SESS, CLS_DBB
            };
            string[] cNames = new string[] {
                "java/lang/Object", "java/lang/String", "java/lang/Thread",
                "java/lang/ThreadLocal$ThreadLocalMap", "java/lang/ThreadLocal$ThreadLocalMap$Entry",
                "java/lang/ThreadLocal", "java/util/concurrent/ConcurrentHashMap",
                "java/util/concurrent/ConcurrentHashMap$Node", "[Ljava/util/concurrent/ConcurrentHashMap$Node;",
                "[Ljava/lang/ThreadLocal$ThreadLocalMap$Entry;", "[Ljava/lang/Object;",
                "org/jboss/modules/Module", "org/jboss/modules/ModuleClassLoader",
                "com/example/orderapp/WarOrderCache", "com/example/orderapp/WarOrderDto",
                "com/example/orderapp/RequestAuditContext", "com/example/orderapp/TemporaryOrderBatch",
                "io/undertow/server/session/InMemorySessionManager$SessionImpl", "java/nio/DirectByteBuffer"
            };
            for (int i = 0; i < cIds.Length; i++) {
                uint serial = (uint)(i + 1);
                long cid = cIds[i];
                long sn = S(cNames[i]);
                WriteRecord(bw, 0x02, delegate(BinaryWriter sub) {
                    WriteU4(sub, serial); WriteU8(sub, cid); WriteU4(sub, 0); WriteU8(sub, sn);
                });
            }

            WriteRecord(bw, 0x0C, delegate(BinaryWriter sub) {
                // Roots
                WriteU1(sub, 0x05); WriteU8(sub, CLS_WAR_CACHE);
                WriteU1(sub, 0x05); WriteU8(sub, CLS_MCL);
                WriteU1(sub, 0x08); WriteU8(sub, OBJ_THR); WriteU4(sub, 1); WriteU4(sub, 0);
                WriteU1(sub, 0x01); WriteU8(sub, OBJ_MCL1); WriteU8(sub, 1);
                WriteU1(sub, 0x01); WriteU8(sub, OBJ_MCL2); WriteU8(sub, 2);
                WriteU1(sub, 0x01); WriteU8(sub, OBJ_DBB); WriteU8(sub, 3);
                if (transientItems > 0) { WriteU1(sub, 0x01); WriteU8(sub, OBJ_TRANS_ARR); WriteU8(sub, 4); }

                Action<long, long, long, int, string[], long[], string[], byte[]> WriteCls =
                    delegate(long cid, long sup, long cl, int isz, string[] sNames, long[] sVals, string[] fNames, byte[] fTypes) {
                        WriteU1(sub, 0x20); WriteU8(sub, cid); WriteU4(sub, 0); WriteU8(sub, sup); WriteU8(sub, cl);
                        WriteU8(sub, 0); WriteU8(sub, 0); WriteU8(sub, 0); WriteU8(sub, 0); WriteU4(sub, (uint)isz);
                        WriteU2(sub, 0);
                        WriteU2(sub, (ushort)sNames.Length);
                        for (int k = 0; k < sNames.Length; k++) { WriteU8(sub, S(sNames[k])); WriteU1(sub, 2); WriteU8(sub, sVals[k]); }
                        WriteU2(sub, (ushort)fNames.Length);
                        for (int k = 0; k < fNames.Length; k++) { WriteU8(sub, S(fNames[k])); WriteU1(sub, fTypes[k]); }
                    };

                WriteCls(CLS_OBJ, 0, 0, 0, new string[0], new long[0], new string[0], new byte[0]);
                WriteCls(CLS_STR, CLS_OBJ, 0, 9, new string[0], new long[0], new string[] { "value", "coder" }, new byte[] { 2, 8 });
                WriteCls(CLS_THR, CLS_OBJ, 0, 16, new string[0], new long[0], new string[] { "name", "threadLocals" }, new byte[] { 2, 2 });
                WriteCls(CLS_TLM, CLS_OBJ, 0, 8, new string[0], new long[0], new string[] { "table" }, new byte[] { 2 });
                WriteCls(CLS_TLE, CLS_OBJ, 0, 16, new string[0], new long[0], new string[] { "referent", "value" }, new byte[] { 2, 2 });
                WriteCls(CLS_TL, CLS_OBJ, 0, 0, new string[0], new long[0], new string[0], new byte[0]);
                WriteCls(CLS_CHM, CLS_OBJ, 0, 16, new string[0], new long[0], new string[] { "baseCount", "table" }, new byte[] { 11, 2 });
                WriteCls(CLS_CHMN, CLS_OBJ, 0, 16, new string[0], new long[0], new string[] { "key", "val" }, new byte[] { 2, 2 });
                WriteCls(CLS_CHMN_ARR, CLS_OBJ, 0, 0, new string[0], new long[0], new string[0], new byte[0]);
                WriteCls(CLS_TLE_ARR, CLS_OBJ, 0, 0, new string[0], new long[0], new string[0], new byte[0]);
                WriteCls(CLS_OBJ_ARR, CLS_OBJ, 0, 0, new string[0], new long[0], new string[0], new byte[0]);
                WriteCls(CLS_MOD, CLS_OBJ, 0, 8, new string[0], new long[0], new string[] { "name" }, new byte[] { 2 });
                WriteCls(CLS_MCL, CLS_OBJ, 0, 8, new string[0], new long[0], new string[] { "module" }, new byte[] { 2 });
                WriteCls(CLS_WAR_CACHE, CLS_OBJ, OBJ_MCL1, 0, new string[] { "WAR_STATIC_MAP" }, new long[] { OBJ_CHM }, new string[0], new byte[0]);
                WriteCls(CLS_WAR_DTO, CLS_OBJ, OBJ_MCL1, 8, new string[0], new long[0], new string[] { "documentBlob" }, new byte[] { 2 });
                WriteCls(CLS_AUDIT, CLS_OBJ, OBJ_MCL1, 8, new string[0], new long[0], new string[] { "rawRequestBody" }, new byte[] { 2 });
                WriteCls(CLS_TRANSIENT, CLS_OBJ, OBJ_MCL2, 8, new string[0], new long[0], new string[] { "workBuffer" }, new byte[] { 2 });
                WriteCls(CLS_SESS, CLS_OBJ, 0, 0, new string[0], new long[0], new string[0], new byte[0]);
                WriteCls(CLS_DBB, CLS_OBJ, 0, 4, new string[0], new long[0], new string[] { "capacity" }, new byte[] { 10 });

                Action<long, string, long> WriteStr = delegate(long strObj, string text, long arrObj) {
                    byte[] b = Encoding.ASCII.GetBytes(text);
                    WriteU1(sub, 0x23); WriteU8(sub, arrObj); WriteU4(sub, 0); WriteU4(sub, (uint)b.Length); WriteU1(sub, 8); sub.Write(b);
                    WriteU1(sub, 0x21); WriteU8(sub, strObj); WriteU4(sub, 0); WriteU8(sub, CLS_STR); WriteU4(sub, 9);
                    WriteU8(sub, arrObj); WriteU1(sub, 0);
                };

                // 2 duplicate ModuleClassLoaders for deployment.order-app.war
                WriteStr(OBJ_MOD_STR1, "deployment.order-app.war", OBJ_MOD_BYTES1);
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_MOD1); WriteU4(sub, 0); WriteU8(sub, CLS_MOD); WriteU4(sub, 8); WriteU8(sub, OBJ_MOD_STR1);
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_MCL1); WriteU4(sub, 0); WriteU8(sub, CLS_MCL); WriteU4(sub, 8); WriteU8(sub, OBJ_MOD1);

                WriteStr(OBJ_MOD_STR2, "deployment.order-app.war", OBJ_MOD_BYTES2);
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_MOD2); WriteU4(sub, 0); WriteU8(sub, CLS_MOD); WriteU4(sub, 8); WriteU8(sub, OBJ_MOD_STR2);
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_MCL2); WriteU4(sub, 0); WriteU8(sub, CLS_MCL); WriteU4(sub, 8); WriteU8(sub, OBJ_MOD2);

                // Undertow worker thread ("default task-1") with leaked ThreadLocal -> RequestAuditContext
                WriteStr(OBJ_THR_NAME, "default task-1", OBJ_THR_NAME_B);
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_THR); WriteU4(sub, 0); WriteU8(sub, CLS_THR); WriteU4(sub, 16); WriteU8(sub, OBJ_THR_NAME); WriteU8(sub, OBJ_TLM);
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_TLM); WriteU4(sub, 0); WriteU8(sub, CLS_TLM); WriteU4(sub, 8); WriteU8(sub, OBJ_TLE_ARR);
                WriteU1(sub, 0x22); WriteU8(sub, OBJ_TLE_ARR); WriteU4(sub, 0); WriteU4(sub, 1); WriteU8(sub, CLS_TLE_ARR); WriteU8(sub, OBJ_TLE);
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_TL_KEY); WriteU4(sub, 0); WriteU8(sub, CLS_TL); WriteU4(sub, 0);
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_TLE); WriteU4(sub, 0); WriteU8(sub, CLS_TLE); WriteU4(sub, 16); WriteU8(sub, OBJ_TL_KEY); WriteU8(sub, OBJ_AUDIT);
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_AUDIT); WriteU4(sub, 0); WriteU8(sub, CLS_AUDIT); WriteU4(sub, 8); WriteU8(sub, OBJ_AUDIT_B);
                WriteU1(sub, 0x23); WriteU8(sub, OBJ_AUDIT_B); WriteU4(sub, 0); WriteU4(sub, 524288); WriteU1(sub, 8); sub.Write(new byte[524288]);

                // DirectByteBuffer (64MB native capacity)
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_DBB); WriteU4(sub, 0); WriteU8(sub, CLS_DBB); WriteU4(sub, 4); WriteU4(sub, 67108864);

                // WarOrderCache.WAR_STATIC_MAP (ConcurrentHashMap -> WarOrderDto -> byte[])
                WriteU1(sub, 0x21); WriteU8(sub, OBJ_CHM); WriteU4(sub, 0); WriteU8(sub, CLS_CHM); WriteU4(sub, 16); WriteU8(sub, warItems); WriteU8(sub, OBJ_CHM_TABLE);
                WriteU1(sub, 0x22); WriteU8(sub, OBJ_CHM_TABLE); WriteU4(sub, 0); WriteU4(sub, (uint)warItems); WriteU8(sub, CLS_CHMN_ARR);
                for (int i = 0; i < warItems; i++) WriteU8(sub, 0x100000L + i * 3L);

                byte[] payload = new byte[payloadBytes];
                for (int i = 0; i < warItems; i++) {
                    long nodeId = 0x100000L + i * 3L;
                    long dtoId  = nodeId + 1;
                    long arrId  = nodeId + 2;
                    WriteU1(sub, 0x21); WriteU8(sub, nodeId); WriteU4(sub, 0); WriteU8(sub, CLS_CHMN); WriteU4(sub, 16); WriteU8(sub, OBJ_MOD_STR1); WriteU8(sub, dtoId);
                    WriteU1(sub, 0x21); WriteU8(sub, dtoId); WriteU4(sub, 0); WriteU8(sub, CLS_WAR_DTO); WriteU4(sub, 8); WriteU8(sub, arrId);
                    WriteU1(sub, 0x23); WriteU8(sub, arrId); WriteU4(sub, 0); WriteU4(sub, (uint)payloadBytes); WriteU1(sub, 8); sub.Write(payload);
                }

                // Transient items during peak load
                if (transientItems > 0) {
                    WriteU1(sub, 0x22); WriteU8(sub, OBJ_TRANS_ARR); WriteU4(sub, 0); WriteU4(sub, (uint)transientItems); WriteU8(sub, CLS_OBJ_ARR);
                    for (int i = 0; i < transientItems; i++) WriteU8(sub, 0x500000L + i * 2L);
                    for (int i = 0; i < transientItems; i++) {
                        long tId = 0x500000L + i * 2L;
                        long bId = tId + 1;
                        WriteU1(sub, 0x21); WriteU8(sub, tId); WriteU4(sub, 0); WriteU8(sub, CLS_TRANSIENT); WriteU4(sub, 8); WriteU8(sub, bId);
                        WriteU1(sub, 0x23); WriteU8(sub, bId); WriteU4(sub, 0); WriteU4(sub, (uint)payloadBytes); WriteU1(sub, 8); sub.Write(payload);
                    }
                }
            });
        }
    }
}
'@

    if (([System.Management.Automation.PSTypeName]'SyntheticHprofBuilder').Type -eq $null) {
        Add-Type -TypeDefinition $writerCode -Language CSharp -ErrorAction Stop
    }
    [SyntheticHprofBuilder]::Build($Path, $WarItemCount, $PayloadSizeBytes, $TransientItemCount, $EpochMs)
}

$hasJdk = (-not $SyntheticOnly) -and
          ($null -ne (Get-Command javac -ErrorAction SilentlyContinue)) -and
          ($null -ne (Get-Command java -ErrorAction SilentlyContinue)) -and
          ($null -ne (Get-Command jcmd -ErrorAction SilentlyContinue))

# ProcessHandle and InputStream.readAllBytes in LeakSimulator require Java 9+.
# A PC configured with JDK 8 for jhat may also have javac 8 on PATH.
if ($hasJdk) {
    $versions = & {
        $ErrorActionPreference = 'Continue' # Java 8 prints version information on stderr.
        & javac -version 2>&1
        & java -version 2>&1
    } | Out-String
    if ($versions -match '(?m)^(?:javac |(?:java|openjdk) version ")1\.') {
        Write-Warning 'Java 8 以前の環境では LeakSimulator を実行できないため、合成サンプルを生成します。'
        $hasJdk = $false
    }
}

if ($hasJdk) {
    Write-Host 'JDK (javac / java / jcmd) を検出しました。実物の OpenJDK ヒープダンプを生成します...' -ForegroundColor Cyan
    $buildDir = Join-Path $absOutDir '_sim_classes'
    if (Test-Path -LiteralPath $buildDir) { Remove-Item -LiteralPath $buildDir -Recurse -Force }
    New-Item -ItemType Directory -Path $buildDir -Force | Out-Null

    $javaSources = @(
        (Join-Path $testDir 'sim_src\org\jboss\modules\Module.java'),
        (Join-Path $testDir 'sim_src\org\jboss\modules\ModuleClassLoader.java'),
        (Join-Path $testDir 'sim_src\io\undertow\server\session\InMemorySessionManager.java'),
        (Join-Path $testDir 'sim_src\com\example\orderapp\WarOrderDto.java'),
        (Join-Path $testDir 'sim_src\com\example\orderapp\WarOrderCache.java'),
        (Join-Path $testDir 'LeakSimulator.java')
    )
    & javac -encoding UTF-8 -d $buildDir @javaSources
    if ($LASTEXITCODE -ne 0) { throw 'LeakSimulator.java のコンパイルに失敗しました。' }

    & java -Xmx512m -cp $buildDir LeakSimulator $absOutDir 1
    if ($LASTEXITCODE -ne 0) { throw 'LeakSimulator の実行に失敗しました。' }

    Remove-Item -LiteralPath $buildDir -Recurse -Force
}
else {
    Write-Host '合成サンプルデータ (準拠 HPROF 1.0.2 + OpenJDK 21 ヒストグラム) を生成します...' -ForegroundColor Cyan
    $baseMs = [long]([DateTimeOffset]::UtcNow.AddMinutes(-30).ToUnixTimeMilliseconds())
    Write-SyntheticHprof -Path (Join-Path $absOutDir '01_before.hprof') -WarItemCount 100  -PayloadSizeBytes 8192 -TransientItemCount 0    -EpochMs $baseMs
    Write-SyntheticHprof -Path (Join-Path $absOutDir '02_during.hprof') -WarItemCount 1200 -PayloadSizeBytes 8192 -TransientItemCount 1500 -EpochMs ($baseMs + 900000)
    Write-SyntheticHprof -Path (Join-Path $absOutDir '03_after.hprof')  -WarItemCount 1450 -PayloadSizeBytes 8192 -TransientItemCount 0    -EpochMs ($baseMs + 1800000)

    Write-SyntheticHistogram -Path (Join-Path $absOutDir '01_before_histogram.txt') `
        -WarDtoCount 100  -WarDtoBytes 3200    -ByteArrCount 2500 -ByteArrBytes 1800000  -ChmNodeCount 150  -ChmNodeBytes 4800  -TransientCount 10   -TransientBytes 82000    -SessionCount 20  -SessionBytes 640
    Write-SyntheticHistogram -Path (Join-Path $absOutDir '02_during_histogram.txt') `
        -WarDtoCount 1200 -WarDtoBytes 38400   -ByteArrCount 6800 -ByteArrBytes 26400000 -ChmNodeCount 1400 -ChmNodeBytes 44800 -TransientCount 1500 -TransientBytes 12300000 -SessionCount 600 -SessionBytes 19200
    Write-SyntheticHistogram -Path (Join-Path $absOutDir '03_after_histogram.txt') `
        -WarDtoCount 1450 -WarDtoBytes 46400   -ByteArrCount 4100 -ByteArrBytes 14200000 -ChmNodeCount 1650 -ChmNodeBytes 52800 -TransientCount 5    -TransientBytes 41000    -SessionCount 580 -SessionBytes 18560
}

Write-Host ("サンプルデータ生成完了: {0}" -f $absOutDir) -ForegroundColor Green
Get-ChildItem -LiteralPath $absOutDir | Format-Table Name, Length, LastWriteTime -AutoSize

if ($RunAnalysis) {
    $analyzeScript = Join-Path $scriptRoot 'Analyze-HeapDumps.ps1'
    & $analyzeScript `
        -InputDir $absOutDir `
        -AppPackagePrefixes 'com.example.orderapp.' `
        -OutputPath $ReportOutputPath `
        -ExcelEngine $ExcelEngine `
        -ExportJsonSummary `
        -OpenReport:$OpenReport
}
