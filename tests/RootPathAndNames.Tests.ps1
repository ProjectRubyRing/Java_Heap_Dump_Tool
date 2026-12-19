#Requires -Version 5.1
<#
.SYNOPSIS
    GC Root 最短経路・スレッドのフレーム表示・名前解決 (WAR 自動判別)・エンジンのコンパイル設定の回帰テスト。
    バイト単位で組み立てた HPROF を使うため JDK・Excel は不要です。

    - クラスのインスタンスが 20 万件を超えても、そのクラスの static フィールド経由の経路を見つける
      (以前は逆方向 BFS が訪問上限に達し「経路なし」になっていた)
    - Java フレームのルートは、スタック先頭ではなく該当フレームのメソッドを表示する
    - 長い経路は GC Root 側と対象側を残して途中を省略する
    - 名前解決キャッシュが上限に達した後でも、ModuleClassLoader のモジュール名から WAR を判別する
    - PowerShell 7 でも最適化を有効にしてエンジンをコンパイルし、古いキャッシュ DLL を削除する
#>
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$core = Join-Path $repo 'src/core'
$work = Join-Path ([IO.Path]::GetTempPath()) ('heap-rootpath-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($work)

function Assert-Case([bool]$Ok, [string]$Label) {
    if (-not $Ok) { throw "FAIL: $Label" }
    Write-Host "PASS: $Label"
}

# The engine must be loaded through EngineLoader (not Add-Type) to check its compiler options.
$isCore = $PSVersionTable.PSEdition -eq 'Core'
$runtimeTag = if ($isCore) { "Core_$($PSVersionTable.PSVersion.Major)_$([Environment]::Version.Major)" } else { "Desktop_$([Environment]::Version.Major).$([Environment]::Version.Minor)" }
$alreadyLoaded = $null -ne ('JavaHeapDumpTool.HprofAnalyzer' -as [type])
$cache = Join-Path $work 'cache'
[void][IO.Directory]::CreateDirectory($cache)
$staleSame = Join-Path $cache "JavaHeapDumpTool.Core.$runtimeTag.AAAAAAAAAAAA.dll"
$staleLegacy = Join-Path $cache 'JavaHeapDumpTool.Core.BBBBBBBBBBBB.dll'
$otherRuntime = Join-Path $cache 'JavaHeapDumpTool.Core.Other_9_9.CCCCCCCCCCCC.dll'
foreach ($f in @($staleSame, $staleLegacy, $otherRuntime)) { [IO.File]::WriteAllText($f, 'stale') }
Import-Module (Join-Path $repo 'src/powershell/EngineLoader.psm1') -Force
Initialize-HeapDumpEngine -CoreSourceDir $core -CacheDir $cache

try {
    if (-not $alreadyLoaded) {
        $debuggable = @([JavaHeapDumpTool.HprofAnalyzer].Assembly.GetCustomAttributes([Diagnostics.DebuggableAttribute], $false))
        Assert-Case (@($debuggable | Where-Object { $_.IsJITOptimizerDisabled }).Count -eq 0) "engine is compiled with JIT optimization enabled ($($PSVersionTable.PSEdition))"
        Assert-Case (-not (Test-Path -LiteralPath $staleSame) -and -not (Test-Path -LiteralPath $staleLegacy) -and (Test-Path -LiteralPath $otherRuntime)) 'older cache DLLs of this runtime are removed, other runtimes are kept'
    }

    Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Text;

public static class RootPathFixture
{
    private static void U1(BinaryWriter w, int v) { w.Write((byte)v); }
    private static void U4(BinaryWriter w, long v) { w.Write((byte)(v >> 24)); w.Write((byte)(v >> 16)); w.Write((byte)(v >> 8)); w.Write((byte)v); }
    private static void U2(BinaryWriter w, int v) { w.Write((byte)(v >> 8)); w.Write((byte)v); }
    private static void Id(BinaryWriter w, long v) { U4(w, v >> 32); U4(w, v & 0xFFFFFFFFL); }

    private static byte[] Body(Action<BinaryWriter> fill)
    {
        using (MemoryStream ms = new MemoryStream())
        using (BinaryWriter b = new BinaryWriter(ms))
        {
            fill(b);
            b.Flush();
            return ms.ToArray();
        }
    }

    private static void Record(BinaryWriter w, int tag, byte[] body) { U1(w, tag); U4(w, 0); U4(w, body.Length); w.Write(body); }

    private static void Header(BinaryWriter w)
    {
        w.Write(Encoding.ASCII.GetBytes("JAVA PROFILE 1.0.2\0"));
        U4(w, 8);
        Id(w, 1765000000000L);
    }

    private static void Strings(BinaryWriter w, string[] names)
    {
        for (int i = 0; i < names.Length; i++)
        {
            long id = i + 1;
            string text = names[i];
            Record(w, 0x01, Body(b => { Id(b, id); b.Write(Encoding.UTF8.GetBytes(text)); }));
        }
    }

    private static void LoadClass(BinaryWriter w, int serial, long classId, long nameId)
    {
        Record(w, 0x02, Body(b => { U4(b, serial); Id(b, classId); U4(b, 0); Id(b, nameId); }));
    }

    // fields: (nameId, type) pairs; statics: (nameId, objectId) pairs
    private static void ClassDump(BinaryWriter b, long cls, long super, long loader, int instanceSize, long[] statics, long[] fields)
    {
        U1(b, 0x20); Id(b, cls); U4(b, 0); Id(b, super); Id(b, loader);
        Id(b, 0); Id(b, 0); Id(b, 0); Id(b, 0); U4(b, instanceSize);
        U2(b, 0);
        U2(b, statics.Length / 2);
        for (int i = 0; i < statics.Length; i += 2) { Id(b, statics[i]); U1(b, 2); Id(b, statics[i + 1]); }
        U2(b, fields.Length / 2);
        for (int i = 0; i < fields.Length; i += 2) { Id(b, fields[i]); U1(b, (int)fields[i + 1]); }
    }

    private static void Instance(BinaryWriter b, long id, long cls, params long[] refs)
    {
        U1(b, 0x21); Id(b, id); U4(b, 0); Id(b, cls); U4(b, refs.Length * 8);
        foreach (long r in refs) Id(b, r);
    }

    private static void StringObject(BinaryWriter b, long id, long cls, long valueArray)
    {
        U1(b, 0x21); Id(b, id); U4(b, 0); Id(b, cls); U4(b, 9); Id(b, valueArray); U1(b, 0); // LATIN1
    }

    private static void ByteArray(BinaryWriter b, long id, string latin1)
    {
        byte[] data = Encoding.ASCII.GetBytes(latin1);
        U1(b, 0x23); Id(b, id); U4(b, 0); U4(b, data.Length); U1(b, 8); b.Write(data);
    }

    private static void Finish(BinaryWriter w, byte[] segment)
    {
        Record(w, 0x1C, segment);
        Record(w, 0x2C, new byte[0]);
    }

    // A thread's context ClassLoader defines fixture.Item; the Item class keeps a registry of
    // `items` instances in a static field. Every instance also refers back to its class.
    public static void WritePathFixture(string path, int items)
    {
        using (BinaryWriter w = new BinaryWriter(new BufferedStream(File.Create(path), 1 << 20)))
        {
            Header(w);
            Strings(w, new string[] {
                "java/lang/Object", "java/lang/Thread", "fixture/IsolatingLoader", "fixture/Item",
                "fixture/Registry", "[Ljava/lang/Object;", "fixture/Holder",
                "contextClassLoader", "REGISTRY", "elements", "sleep", "handleRequest", "Holder.java" });
            long[] classes = { 100, 101, 102, 103, 104, 105, 106 };
            for (int i = 0; i < classes.Length; i++) LoadClass(w, i + 1, classes[i], i + 1);
            // Frame 0 = Thread.sleep (top of stack), frame 1 = Holder.handleRequest:42
            Record(w, 0x04, Body(b => { Id(b, 900); Id(b, 11); Id(b, 0); Id(b, 0); U4(b, 2); U4(b, 0); }));
            Record(w, 0x04, Body(b => { Id(b, 901); Id(b, 12); Id(b, 0); Id(b, 13); U4(b, 7); U4(b, 42); }));
            Record(w, 0x05, Body(b => { U4(b, 1); U4(b, 1); U4(b, 2); Id(b, 900); Id(b, 901); }));
            Finish(w, Body(b =>
            {
                U1(b, 0x08); Id(b, 1000); U4(b, 1); U4(b, 1);      // thread object (serial 1, trace 1)
                U1(b, 0x03); Id(b, 1005); U4(b, 1); U4(b, 1);      // local variable in frame 1
                ClassDump(b, 100, 0, 0, 0, new long[0], new long[0]);
                ClassDump(b, 101, 100, 0, 8, new long[0], new long[] { 8, 2 });
                ClassDump(b, 102, 100, 0, 0, new long[0], new long[0]);
                ClassDump(b, 103, 100, 1001, 0, new long[] { 9, 1002 }, new long[0]);
                ClassDump(b, 104, 100, 0, 8, new long[0], new long[] { 10, 2 });
                ClassDump(b, 105, 100, 0, 0, new long[0], new long[0]);
                ClassDump(b, 106, 100, 0, 0, new long[0], new long[0]);
                Instance(b, 1000, 101, 1001);
                Instance(b, 1001, 102);
                Instance(b, 1002, 104, 1003);
                U1(b, 0x22); Id(b, 1003); U4(b, 0); U4(b, items); Id(b, 105);
                for (int i = 0; i < items; i++) Id(b, 2000000L + i);
                for (int i = 0; i < items; i++) Instance(b, 2000000L + i, 103);
                Instance(b, 1005, 106);
            }));
        }
    }

    // A ModuleClassLoader named "deployment.demo.war" plus enough unrelated String / byte[]
    // objects to fill the general name caches. moduleFirst decides whether the Module object
    // precedes its name String in the file.
    public static void WriteModuleFixture(string path, int fillers, bool moduleFirst)
    {
        using (BinaryWriter w = new BinaryWriter(new BufferedStream(File.Create(path), 1 << 20)))
        {
            Header(w);
            Strings(w, new string[] {
                "java/lang/Object", "java/lang/String", "org/jboss/modules/Module",
                "org/jboss/modules/ModuleClassLoader", "com/acme/App", "value", "coder", "name", "module" });
            long[] classes = { 100, 101, 102, 103, 104 };
            for (int i = 0; i < classes.Length; i++) LoadClass(w, i + 1, classes[i], i + 1);
            Finish(w, Body(b =>
            {
                U1(b, 0x01); Id(b, 5000); Id(b, 1);                // JNI global -> ModuleClassLoader
                ClassDump(b, 100, 0, 0, 0, new long[0], new long[0]);
                ClassDump(b, 101, 100, 0, 9, new long[0], new long[] { 6, 2, 7, 8 });
                ClassDump(b, 102, 100, 0, 8, new long[0], new long[] { 8, 2 });
                ClassDump(b, 103, 100, 0, 8, new long[0], new long[] { 9, 2 });
                ClassDump(b, 104, 100, 5000, 0, new long[0], new long[0]);
                if (moduleFirst) { Instance(b, 5000, 103, 5001); Instance(b, 5001, 102, 5002); }
                for (int i = 0; i < fillers; i++)
                {
                    StringObject(b, 4000000L + i, 101, 3000000L + i);
                    ByteArray(b, 3000000L + i, "filler-" + i);
                }
                StringObject(b, 5002, 101, 5003);
                ByteArray(b, 5003, "deployment.demo.war");
                if (!moduleFirst) { Instance(b, 5000, 103, 5001); Instance(b, 5001, 102, 5002); }
                Instance(b, 6000, 104);
            }));
        }
    }
}
'@

    function Invoke-Analysis([string]$Path, [string]$Mode = 'Full', [int]$MaxDepth = 0) {
        $options = New-Object JavaHeapDumpTool.AnalysisOptions
        $options.Mode = $Mode
        if ($MaxDepth -gt 0) { $options.MaxGcRootPathDepth = $MaxDepth }
        return (New-Object JavaHeapDumpTool.HprofAnalyzer($options)).Analyze($Path, 'After', 'fixture')
    }

    $pathDump = Join-Path $work 'root-path.hprof'
    [RootPathFixture]::WritePathFixture($pathDump, 250000)
    foreach ($mode in 'Full', 'Pruned') {
        $r = Invoke-Analysis $pathDump $mode
        $itemPath = $r.ClassSampleGcRootPaths['fixture.Item']
        Assert-Case ($itemPath -like '`[THREAD`]*.contextClassLoader (fixture.IsolatingLoader) -> .<loaded class> (fixture.Item) -> .static REGISTRY (fixture.Registry) -> .elements (java.lang.Object`[`]) -> `[0`] (fixture.Item)' -and
            $itemPath -notlike '*limit*') "$mode finds the static path through a class with 250,000 instances ($itemPath)"
        Assert-Case ($r.ClassSampleHolders['fixture.Item'] -eq 'fixture.Registry.elements') "$mode reports the last non-array holder on the path"
        $holderPath = $r.ClassSampleGcRootPaths['fixture.Holder']
        Assert-Case ($holderPath -like '`[JAVA_STACK_FRAME`]*@ fixture.Holder.handleRequest:42' -and $holderPath -notlike '*Thread.sleep*') "$mode names the frame holding the local variable ($holderPath)"
    }
    $short = Invoke-Analysis $pathDump 'Full' 3
    $truncated = $short.ClassSampleGcRootPaths['fixture.Item']
    Assert-Case ($truncated -like '`[THREAD`]* -> .contextClassLoader (fixture.IsolatingLoader) -> ...(2 段省略)... -> .elements (java.lang.Object`[`]) -> `[0`] (fixture.Item)') "long paths keep both ends and show the omitted hop count ($truncated)"

    foreach ($moduleFirst in $true, $false) {
        $moduleDump = Join-Path $work ("module-{0}.hprof" -f $moduleFirst)
        [RootPathFixture]::WriteModuleFixture($moduleDump, 305000, $moduleFirst)
        foreach ($mode in 'Full', 'Streaming') {
            $r = Invoke-Analysis $moduleDump $mode
            $layout = if ($moduleFirst) { 'Module before its name' } else { 'name before its Module' }
            $app = @($r.ClassStats | Where-Object { $_.ClassName -eq 'com.acme.App' })
            Assert-Case (@($r.DetectedWars) -contains 'demo.war' -and $app.Count -eq 1 -and $app[0].Layer -eq 'WAR:demo.war' -and
                (($r.Warnings -join ' ') -notlike '*ModuleClassLoader が*')) "$mode detects the WAR after the name caches are full ($layout)"
        }
    }
    Write-Host 'GC root path, frame and name resolution regressions passed' -ForegroundColor Green
}
finally {
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}
