#Requires -Version 5.1
<#
.SYNOPSIS
    GC Root 最短経路・スレッドのフレーム表示・名前解決 (WAR 自動判別)・保持元の表示・エンジンのコンパイル設定の回帰テスト。
    バイト単位で組み立てた HPROF を使うため JDK・Excel は不要です。

    - クラスのインスタンスが 20 万件を超えても、そのクラスの static フィールド経由の経路を見つける
      (以前は逆方向 BFS が訪問上限に達し「経路なし」になっていた)
    - Java フレームのルートは、スタック先頭ではなく該当フレームのメソッドを表示する
    - Pruned モードでも、static フィールド・スレッド・ローカル変数が直接保持する byte[] と、共有の byte[] を表示する
    - 長い経路は GC Root 側と対象側を残して途中を省略する
    - 名前解決キャッシュが上限に達した後でも、ModuleClassLoader のモジュール名から WAR を判別する
    - クラスの保持元は、そのクラスの static フィールドのうち最も多く保持するもの。JVM 内部の項目は数えない。
      同じ static フィールドを「優先して調べる項目」に 2 回載せない
    - 大きさが同じクラス・パッケージの順序は、PowerShell の版によらず名前順になる。
      同じ WAR が何度もロードされ、名前まで同じときは、オブジェクト ID の順になる
    - JDBC リソースは、名前が似ているだけのクラスを数えない
    - HTTP セッションの保持量は、10 万件を超えても全件を合計する
    - PowerShell 7 でも最適化を有効にしてエンジンをコンパイルし、古いキャッシュ DLL を削除する
#>
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$core = Join-Path $repo 'src/core'
# This process keeps the engine loaded that it compiles in its folder. Only a later run can remove that folder.
Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Directory -Filter 'heap-rootpath-*' |
    Where-Object { $_.LastWriteTime -lt [DateTime]::Now.AddDays(-1) } | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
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
using System.Collections.Generic;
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

    public static void WriteSessionFixture(string path, int sessions)
    {
        using (BinaryWriter w = new BinaryWriter(new BufferedStream(File.Create(path), 1 << 20)))
        {
            Header(w);
            Strings(w, new string[] { "java/lang/Object", "[Ljava/lang/Object;", "io/undertow/server/session/InMemorySessionManager$SessionImpl" });
            for (int i = 0; i < 3; i++) LoadClass(w, i + 1, 100 + i, i + 1);
            Finish(w, Body(b =>
            {
                for (int i = 0; i < 3; i++) ClassDump(b, 100 + i, i == 0 ? 0 : 100, 0, 0, new long[0], new long[0]);
                U1(b, 0x01); Id(b, 1000); Id(b, 1);                // JNI global
                U1(b, 0x22); Id(b, 1000); U4(b, 0); U4(b, sessions); Id(b, 101);
                for (int i = 0; i < sessions; i++) Id(b, 2000 + i);
                for (int i = 0; i < sessions; i++) Instance(b, 2000 + i, 102);
            }));
        }
    }

    // One class that is loaded again and again, as after redeployments. All copies have the same size.
    public static void WriteCopiesFixture(string path, int copies)
    {
        using (BinaryWriter w = new BinaryWriter(new BufferedStream(File.Create(path), 1 << 20)))
        {
            Header(w);
            Strings(w, new string[] { "java/lang/Object", "[Ljava/lang/Object;", "com/acme/Registry", "ITEMS" });
            LoadClass(w, 1, 100, 1);
            LoadClass(w, 2, 101, 2);
            for (int i = 0; i < copies; i++) LoadClass(w, 3 + i, 1000 + i, 3);
            Finish(w, Body(b =>
            {
                ClassDump(b, 100, 0, 0, 0, new long[0], new long[0]);
                ClassDump(b, 101, 100, 0, 0, new long[0], new long[0]);
                for (int i = 0; i < copies; i++)
                {
                    int copy = i * 7 % copies;                      // not in the order of the IDs
                    U1(b, 0x05); Id(b, 1000 + copy);               // sticky class
                    ClassDump(b, 1000 + copy, 100, 0, 0, new long[] { 4, 2000 + copy }, new long[0]);
                    U1(b, 0x22); Id(b, 2000 + copy); U4(b, 0); U4(b, 500); Id(b, 101);
                    b.Write(new byte[500 * 8]);
                }
            }));
        }
    }

    // Large byte arrays that a static field, a ThreadLocal value, a local variable and two pages keep.
    public static void WriteBufferFixture(string path)
    {
        using (BinaryWriter w = new BinaryWriter(new BufferedStream(File.Create(path), 1 << 20)))
        {
            Header(w);
            string[] classes = {
                "java/lang/Object", "java/lang/Thread", "java/lang/ThreadLocal", "java/lang/ThreadLocal$ThreadLocalMap",
                "java/lang/ThreadLocal$ThreadLocalMap$Entry", "[Ljava/lang/ThreadLocal$ThreadLocalMap$Entry;",
                "com/acme/ImageCache", "com/acme/Page", "[Ljava/lang/Object;" };
            string[] names = { "threadLocals", "table", "referent", "value", "BUFFER", "image", "render", "ImageCache.java" };
            List<string> strings = new List<string>(classes);
            strings.AddRange(names);
            Strings(w, strings.ToArray());
            for (int i = 0; i < classes.Length; i++) LoadClass(w, i + 1, 100 + i, i + 1);
            Record(w, 0x04, Body(b => { Id(b, 900); Id(b, 16); Id(b, 0); Id(b, 17); U4(b, 7); U4(b, 42); }));
            Record(w, 0x05, Body(b => { U4(b, 1); U4(b, 1); U4(b, 1); Id(b, 900); }));
            Finish(w, Body(b =>
            {
                long[][] fields = { new long[0], new long[] { 10, 2 }, new long[0], new long[] { 11, 2 }, new long[] { 12, 2, 13, 2 },
                                    new long[0], new long[0], new long[] { 15, 2 }, new long[0] };
                for (int i = 0; i < classes.Length; i++)
                {
                    U1(b, 0x05); Id(b, 100 + i);                   // sticky class
                    ClassDump(b, 100 + i, i == 0 ? 0 : 100, 0, 4 * fields[i].Length, i == 6 ? new long[] { 14, 3000 } : new long[0], fields[i]);
                }
                U1(b, 0x08); Id(b, 1000); U4(b, 1); U4(b, 1);      // thread object
                U1(b, 0x03); Id(b, 3002); U4(b, 1); U4(b, 0);      // local variable in ImageCache.render
                U1(b, 0x01); Id(b, 1007); Id(b, 1);                // JNI global
                Instance(b, 1000, 101, 1001);
                Instance(b, 1001, 103, 1002);
                U1(b, 0x22); Id(b, 1002); U4(b, 0); U4(b, 16); Id(b, 105);
                for (int i = 0; i < 16; i++) Id(b, i == 5 ? 1003 : 0);
                Instance(b, 1003, 104, 1004, 3001);
                Instance(b, 1004, 102);
                U1(b, 0x22); Id(b, 1007); U4(b, 0); U4(b, 2); Id(b, 108); Id(b, 1005); Id(b, 1006);
                Instance(b, 1005, 107, 3003);
                Instance(b, 1006, 107, 3003);
                int[] sizes = { 300000, 200000, 150000, 100000 };
                for (int i = 0; i < sizes.Length; i++) ByteArray(b, 3000 + i, new string('x', sizes[i]));
            }));
        }
    }

    // OrderCache keeps its orders in a static field, next to the larger constants that the JVM keeps there.
    // Also 40 classes of the same size in a mixed order, and 250 instances each of a JDBC class and
    // of a class with a similar name.
    public static void WriteHolderFixture(string path)
    {
        using (BinaryWriter w = new BinaryWriter(new BufferedStream(File.Create(path), 1 << 20)))
        {
            Header(w);
            List<string> names = new List<string>(new string[] {
                "java/lang/Object", "[Ljava/lang/Object;", "com/acme/OrderCache", "com/acme/Order",
                "org/postgresql/jdbc/PgPreparedStatement", "com/acme/db/ResultSetMapper" });
            for (int i = 0; i < 40; i++) names.Add("tie/p" + (i * 7 % 40).ToString("00") + "/C");
            int classes = names.Count;
            names.AddRange(new string[] { "<resolved_references>", "ORDERS", "payload" });
            Strings(w, names.ToArray());
            for (int i = 0; i < classes; i++) LoadClass(w, i + 1, 100 + i, i + 1);
            Finish(w, Body(b =>
            {
                for (int i = 0; i < classes; i++)
                {
                    U1(b, 0x05); Id(b, 100 + i);                   // sticky class
                    ClassDump(b, 100 + i, i == 0 ? 0 : 100, 0, i == 3 ? 8 : 0,
                        i == 2 ? new long[] { classes + 1, 2100, classes + 2, 2000 } : new long[0], i == 3 ? new long[] { classes + 3, 2 } : new long[0]);
                }
                U1(b, 0x22); Id(b, 2000); U4(b, 0); U4(b, 300); Id(b, 101);
                for (int i = 0; i < 300; i++) Id(b, 3000 + i);
                for (int i = 0; i < 300; i++) { Instance(b, 3000 + i, 103, 4000 + i); ByteArray(b, 4000 + i, new string('x', 1000)); }
                U1(b, 0x22); Id(b, 2100); U4(b, 0); U4(b, 1); Id(b, 101); Id(b, 2101);
                ByteArray(b, 2101, new string('x', 600000));
                U1(b, 0x01); Id(b, 2200); Id(b, 1);                // JNI global
                U1(b, 0x22); Id(b, 2200); U4(b, 0); U4(b, 540); Id(b, 101);
                for (int i = 0; i < 540; i++) Id(b, 5000 + i);
                for (int i = 0; i < 540; i++) Instance(b, 5000 + i, i < 40 ? 106 + i : i % 2 == 0 ? 104 : 105);
            }));
        }
    }

    // Worker thread ("default task-1") holding a byte[] ONLY via inheritableThreadLocals,
    // plus DirectByteBufferR (subclass of DirectByteBuffer) with 1 root (40 MB) + 1 sliced view (att != 0).
    // When outOfOrder=false, mimics HotSpot layout (ROOT_THREAD_OBJ at end -> fused Pass 1+2A).
    // When outOfOrder=true, places a CLASS_DUMP after an instance to force Pass 2A fallback.
    public static void WriteInheritableAndDirectBufferFixture(string path, bool outOfOrder)
    {
        using (BinaryWriter w = new BinaryWriter(new BufferedStream(File.Create(path), 1 << 20)))
        {
            Header(w);
            string[] classes = {
                "java/lang/Object", "java/lang/String", "java/lang/Thread", "java/lang/InheritableThreadLocal",
                "java/lang/ThreadLocal$ThreadLocalMap", "java/lang/ThreadLocal$ThreadLocalMap$Entry",
                "[Ljava/lang/ThreadLocal$ThreadLocalMap$Entry;",
                "java/nio/DirectByteBuffer", "java/nio/DirectByteBufferR", "com/acme/LateHolder" };
            string[] names = { "value", "coder", "name", "threadLocals", "inheritableThreadLocals",
                "table", "referent", "att", "capacity" };
            List<string> strings = new List<string>(classes);
            strings.AddRange(names);
            Strings(w, strings.ToArray());
            for (int i = 0; i < classes.Length; i++) LoadClass(w, i + 1, 100 + i, i + 1);
            // Field name string IDs: value=11, coder=12, name=13, threadLocals=14, inheritableThreadLocals=15, table=16, referent=17, att=18, capacity=19
            Finish(w, Body(b =>
            {
                long[][] fields = {
                    new long[0],
                    new long[] { 11, 2, 12, 8 },           // String: value(obj), coder(byte)
                    new long[] { 13, 2, 14, 2, 15, 2 },    // Thread: name, threadLocals, inheritableThreadLocals
                    new long[0],                            // InheritableThreadLocal
                    new long[] { 16, 2 },                   // ThreadLocalMap: table
                    new long[] { 17, 2, 11, 2 },            // Entry: referent, value
                    new long[0],                            // Entry[]
                    new long[] { 18, 2, 19, 10 },           // DirectByteBuffer: att(obj), capacity(int)
                    new long[0],                            // DirectByteBufferR (subclass of DirectByteBuffer)
                    new long[0]                             // LateHolder
                };
                int[] sizes = { 0, 9, 24, 0, 8, 16, 0, 12, 12, 0 };
                int firstLoop = outOfOrder ? classes.Length - 1 : classes.Length;
                for (int i = 0; i < firstLoop; i++)
                {
                    long superId = i == 0 ? 0 : (i == 8 ? 107 : 100);
                    U1(b, 0x05); Id(b, 100 + i);
                    ClassDump(b, 100 + i, superId, 0, sizes[i], new long[0], fields[i]);
                }
                // Thread name String "default task-1" (Latin-1)
                ByteArray(b, 4001, "default task-1");
                U1(b, 0x21); Id(b, 4000); U4(b, 0); Id(b, 101); U4(b, 9); Id(b, 4001); U1(b, 0);
                // Thread instance: name=4000, threadLocals=0, inheritableThreadLocals=2001
                Instance(b, 2000, 102, 4000, 0, 2001);
                Instance(b, 2001, 104, 2002);
                U1(b, 0x22); Id(b, 2002); U4(b, 0); U4(b, 4); Id(b, 106); Id(b, 0); Id(b, 2003); Id(b, 0); Id(b, 0);
                Instance(b, 2003, 105, 2004, 2005);
                Instance(b, 2004, 103);
                ByteArray(b, 2005, new string('z', 1200000));
                // DirectByteBufferR root (att=0, capacity=40MB) and sliced view (att=3000, capacity=40MB)
                int cap40M = 40 * 1024 * 1024;
                U1(b, 0x21); Id(b, 3000); U4(b, 0); Id(b, 108); U4(b, 12); Id(b, 0); U4(b, cap40M);
                U1(b, 0x21); Id(b, 3001); U4(b, 0); Id(b, 108); U4(b, 12); Id(b, 3000); U4(b, cap40M);
                U1(b, 0x01); Id(b, 3000); Id(b, 1);
                U1(b, 0x01); Id(b, 3001); Id(b, 1);
                if (outOfOrder)
                {
                    // Emit LateHolder CLASS_DUMP after objects to force Pass 2A fallback
                    U1(b, 0x05); Id(b, 109);
                    ClassDump(b, 109, 100, 0, 0, new long[0], new long[0]);
                }
                // HotSpot-style trailing ROOT_THREAD_OBJ after objects
                U1(b, 0x08); Id(b, 2000); U4(b, 1); U4(b, 0);
            }));
        }
    }
}
'@

    function Invoke-Analysis([string]$Path, [string]$Mode = 'Full', [int]$MaxDepth = 0) {
        $options = New-Object JavaHeapDumpTool.AnalysisOptions
        $options.Mode = $Mode
        $options.AppPackagePrefixes = [string[]]@('com.acme.')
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

    $bufferDump = Join-Path $work 'buffers.hprof'
    [RootPathFixture]::WriteBufferFixture($bufferDump)
    foreach ($mode in 'Full', 'Pruned') {
        $r = Invoke-Analysis $bufferDump $mode
        $fields = @($r.StaticHolders | ForEach-Object { '{0}.{1} = {2} {3} {4}' -f $_.OwnerClassName, $_.FieldName, $_.TargetClassName, $_.TargetShallowBytes, $_.TargetRetainedBytes }) -join ', '
        Assert-Case ($fields -eq 'com.acme.ImageCache.BUFFER = byte[] 300016 300016') "$mode lists a byte array in a static field ($fields)"
        $values = @($r.ThreadLocals | ForEach-Object { '{0} = {1} {2} {3}' -f $_.ThreadLocalKeyClass, $_.ValueClassName, $_.ValueShallowBytes, $_.ValueRetainedBytes }) -join ', '
        Assert-Case ($values -eq 'java.lang.ThreadLocal = byte[] 200016 200016') "$mode lists a byte array in a ThreadLocal ($values)"
        # Each object that keeps an array of its own or a shared one, and the array as the place where the memory is.
        $largest = @($r.TopDominators | ForEach-Object { '{0} {1} / {2} {3}' -f $_.ClassName, $_.RetainedBytes, $_.AccumulationPointClass, $_.AccumulationPointRetainedBytes }) -join ', '
        Assert-Case ($largest -eq 'com.acme.ImageCache 300040 / byte[] 300016, java.lang.Thread 200192 / byte[] 200016, byte[] 150016 / byte[] 150016, java.lang.Object[] 100088 / byte[] 100016') `
            "$mode attributes the arrays to the objects that keep them ($largest)"
        $framePath = $r.TopDominators[2].ShortestPathToGcRoot
        $arrayPath = $r.ClassSampleGcRootPaths['byte[]']
        Assert-Case ($framePath -like '`[JAVA_STACK_FRAME`]*@ com.acme.ImageCache.render:42' -and
            $arrayPath -eq '[SYSTEM_STATIC_CLASS] com.acme.ImageCache -> .static BUFFER (byte[])' -and
            $r.ClassSampleHolders['byte[]'] -eq 'com.acme.ImageCache.static BUFFER') "$mode shows the path to an array ($framePath / $arrayPath)"
    }

    $holderDump = Join-Path $work 'holder.hprof'
    [RootPathFixture]::WriteHolderFixture($holderDump)
    foreach ($mode in 'Full', 'Pruned') {
        $r = Invoke-Analysis $holderDump $mode
        $fields = @($r.StaticHolders | ForEach-Object { $_.OwnerClassName + '.' + $_.FieldName })
        Assert-Case ($r.ClassSampleHolders['com.acme.OrderCache'] -eq 'com.acme.OrderCache.static ORDERS' -and ($fields -join ',') -eq 'com.acme.OrderCache.ORDERS') `
            "$mode names the static field that keeps the data of its class, not what the JVM stores there ($($fields -join ', '))"
        $own = @($r.TopDominators | Where-Object { $_.ClassName -eq 'com.acme.OrderCache' })
        Assert-Case ($own.Count -eq 1 -and $own[0].IsClassObject -and $own[0].DiagnosisHint -like 'static フィールド*') "$mode explains a class object by its static fields"

        $snapshots = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
        $snapshots.Add([JavaHeapDumpTool.HistogramParser]::FromHprofResult($r))
        $report = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($snapshots, (New-Object JavaHeapDumpTool.ScoringOptions))
        $about = @($report.Findings | Where-Object { ($_.TargetProgram -split "`n")[0] -like 'com.acme.OrderCache*' -or $_.TargetProgram -like '*com.acme.OrderCache.ORDERS*' })
        Assert-Case ($about.Count -eq 1 -and $about[0].TargetProgram -eq 'com.acme.OrderCache.ORDERS' -and $about[0].EvidenceSummary -like '*com.acme.Order です*') `
            "$mode lists a static field once, together with the class that it keeps ($(@($about | ForEach-Object { $_.TargetProgram -replace "`n", ' ' }) -join ' / '))"
    }
    foreach ($mode in 'Full', 'Streaming') {
        $r = Invoke-Analysis $holderDump $mode
        $expected = (0..39 | ForEach-Object { 'tie.p{0:00}' -f $_ }) -join ','
        $classOrder = @($r.ClassStats | Where-Object { $_.ClassName -like 'tie.*' } | ForEach-Object { $_.ClassName -replace '\.C$' }) -join ','
        $packageOrder = @($r.PackageSummaries | Where-Object { $_.PackagePrefix -like 'tie.*' } | ForEach-Object { $_.PackagePrefix }) -join ','
        Assert-Case ($classOrder -eq $expected -and $packageOrder -eq $expected) "$mode orders classes and packages of the same size by name"
        $jdbc = @($r.JBossDiagnostics | Where-Object { $_.Category -eq 'JDBC_POOL' } | ForEach-Object { $_.ClassName })
        Assert-Case (($jdbc -join ',') -eq 'org.postgresql.jdbc.PgPreparedStatement') "$mode counts statements as JDBC resources, not a class with a similar name ($($jdbc -join ', '))"
    }

    $copiesDump = Join-Path $work 'copies.hprof'
    [RootPathFixture]::WriteCopiesFixture($copiesDump, 40)
    $r = Invoke-Analysis $copiesDump
    $classIds = @($r.ClassStats | Where-Object { $_.ClassName -eq 'com.acme.Registry' } | ForEach-Object { $_.ClassObjectId })
    $targetIds = @($r.StaticHolders | ForEach-Object { $_.TargetObjectId })
    Assert-Case (($classIds -join ',') -eq ((1000..1039) -join ',') -and $targetIds.Count -ge 20 -and ($targetIds -join ',') -eq ((2000..(1999 + $targetIds.Count)) -join ',')) `
        "40 copies of one class are listed by object ID ($($classIds.Count) classes, $($targetIds.Count) static fields)"

    $sessionDump = Join-Path $work 'sessions.hprof'
    [RootPathFixture]::WriteSessionFixture($sessionDump, 120000)
    $r = Invoke-Analysis $sessionDump
    # An object without fields has 16 bytes.
    Assert-Case ($r.HttpSessionCount -eq 120000 -and $r.HttpSessionTotalRetainedBytes -eq 120000 * 16) `
        "the retained size of all 120,000 sessions is added up ($($r.HttpSessionTotalRetainedBytes) bytes)"

    # Regression: InheritableThreadLocal detection + DirectByteBufferR subclass OFFHEAP_NATIVE aggregation
    # + exact equivalence between fused Pass 1+2A (HotSpot layout) and out-of-order Pass 2A fallback.
    $fusedDump = Join-Path $work 'itl-dbb-fused.hprof'
    $fallbackDump = Join-Path $work 'itl-dbb-fallback.hprof'
    [RootPathFixture]::WriteInheritableAndDirectBufferFixture($fusedDump, $false)
    [RootPathFixture]::WriteInheritableAndDirectBufferFixture($fallbackDump, $true)
    foreach ($mode in 'Full', 'Pruned', 'Streaming') {
        $rf = Invoke-Analysis $fusedDump $mode
        $rb = Invoke-Analysis $fallbackDump $mode
        Assert-Case ($rf.ThreadLocals.Count -eq 1 -and $rf.ThreadLocals[0].ThreadName -eq 'default task-1' -and $rf.ThreadLocals[0].IsUndertowOrWorkerThread) `
            "$mode detects InheritableThreadLocal on worker thread default task-1"
        if ($mode -ne 'Streaming') {
            Assert-Case ($rf.ThreadLocals[0].ThreadLocalKeyClass -eq 'java.lang.InheritableThreadLocal' -and $rf.ThreadLocals[0].ValueRetainedBytes -eq 1200016 -and $rf.ThreadLocals[0].RiskLevel -eq 'CRITICAL') `
                "$mode classifies worker InheritableThreadLocal byte[] (1.2 MB) as CRITICAL"
        }
        $off = @($rf.JBossDiagnostics | Where-Object { $_.Category -eq 'OFFHEAP_NATIVE' -and $_.ClassName -eq 'java.nio.DirectByteBuffer' })
        Assert-Case ($off.Count -eq 1 -and $off[0].InstanceCount -eq 2 -and $off[0].ExtraMetricBytes -eq (40 * 1024 * 1024)) `
            "$mode aggregates DirectByteBufferR subclass into OFFHEAP_NATIVE without double-counting sliced views"
        Assert-Case ($rf.TotalObjects -eq $rb.TotalObjects -and $rf.TotalShallowBytes -eq $rb.TotalShallowBytes -and
            $rf.ReachableObjects -eq $rb.ReachableObjects -and $rf.DirectBufferTotalCapacityBytes -eq $rb.DirectBufferTotalCapacityBytes -and
            $rf.ThreadLocals.Count -eq $rb.ThreadLocals.Count -and $rf.JBossDiagnostics.Count -eq $rb.JBossDiagnostics.Count) `
            "$mode fused Pass 1+2A matches out-of-order Pass 2A fallback identically"
    }

    Write-Host 'GC root path, holder, frame and name resolution regressions passed' -ForegroundColor Green
}
finally {
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}
