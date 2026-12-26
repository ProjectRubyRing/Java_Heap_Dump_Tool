#Requires -Version 5.1
<#
.SYNOPSIS
    肥大化コレクション診断の回帰テスト (JDK・Excel 不要)。バイト単位で組み立てた HPROF で次を確認します。
      - 要素数が不明なコレクションを容量で埋めて「満杯」と報告しない (CopyOnWriteArrayList だけは配列長が要素数)
      - ArrayDeque の head / tail からの件数、ConcurrentHashMap の baseCount + CounterCell の合計
      - 容量・空きスロット率・Retained が未計測のときはフラグが false (0 を測定値にしない)
      - Full と Streaming で件数とフラグが一致し、Streaming は Retained を持たない
      - 候補が上限 (50,000 件) を超えても、後から現れた大きい Map が残る
#>
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$core = Join-Path $repo 'src/core'
if (-not ('JavaHeapDumpTool.HprofAnalyzer' -as [type])) {
    if ($PSVersionTable.PSEdition -eq 'Core') {
        Add-Type -Path @(Get-ChildItem -LiteralPath $core -Filter '*.cs' | Select-Object -ExpandProperty FullName) -CompilerOptions '/langversion:5'
    }
    else {
        Import-Module (Join-Path $repo 'src/powershell/EngineLoader.psm1') -Force
        Initialize-HeapDumpEngine -CoreSourceDir $core
    }
}

Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

public static class CollectionHprofFixture
{
    private const byte OBJ = 2, INT = 10, LONG = 11;

    private sealed class Writer
    {
        private readonly MemoryStream _heap = new MemoryStream();
        private readonly MemoryStream _top = new MemoryStream();
        private readonly Dictionary<string, long> _strings = new Dictionary<string, long>();
        private long _nextString = 1;
        private int _serial;

        private static void U1(Stream s, int v) { s.WriteByte((byte)v); }
        private static void U2(Stream s, int v) { U1(s, v >> 8); U1(s, v); }
        private static void U4(Stream s, long v) { U2(s, (int)(v >> 16) & 0xFFFF); U2(s, (int)v & 0xFFFF); }
        private static void U8(Stream s, long v) { U4(s, (long)((ulong)v >> 32)); U4(s, v & 0xFFFFFFFFL); }

        private void Record(byte tag, byte[] body)
        {
            U1(_top, tag); U4(_top, 0); U4(_top, body.Length); _top.Write(body, 0, body.Length);
        }

        private long Str(string s)
        {
            long id;
            if (_strings.TryGetValue(s, out id)) return id;
            id = 0x100000 + _nextString++;
            _strings[s] = id;
            MemoryStream b = new MemoryStream();
            U8(b, id);
            byte[] text = Encoding.UTF8.GetBytes(s);
            b.Write(text, 0, text.Length);
            Record(0x01, b.ToArray());
            return id;
        }

        public void Class(long id, string name, long super, long loader, string[] fields, byte[] types, string[] statics, long[] staticRefs)
        {
            long nameId = Str(name);
            MemoryStream lc = new MemoryStream();
            U4(lc, ++_serial); U8(lc, id); U4(lc, 0); U8(lc, nameId);
            Record(0x02, lc.ToArray());
            long[] fieldNameIds = new long[fields.Length];
            for (int i = 0; i < fields.Length; i++) fieldNameIds[i] = Str(fields[i]);
            long[] staticNameIds = new long[statics.Length];
            for (int i = 0; i < statics.Length; i++) staticNameIds[i] = Str(statics[i]);
            int size = 0;
            for (int i = 0; i < types.Length; i++) size += types[i] == INT ? 4 : 8;
            U1(_heap, 0x20); U8(_heap, id); U4(_heap, 0); U8(_heap, super); U8(_heap, loader);
            for (int i = 0; i < 4; i++) U8(_heap, 0);
            U4(_heap, size);
            U2(_heap, 0);
            U2(_heap, statics.Length);
            for (int i = 0; i < statics.Length; i++) { U8(_heap, staticNameIds[i]); U1(_heap, OBJ); U8(_heap, staticRefs[i]); }
            U2(_heap, fields.Length);
            for (int i = 0; i < fields.Length; i++) { U8(_heap, fieldNameIds[i]); U1(_heap, types[i]); }
        }

        // values: int fields as int, long / object fields as long, in declaration order.
        public void Instance(long id, long cls, byte[] types, long[] values)
        {
            MemoryStream b = new MemoryStream();
            for (int i = 0; i < types.Length; i++)
            {
                if (types[i] == INT) U4(b, values[i]); else U8(b, values[i]);
            }
            U1(_heap, 0x21); U8(_heap, id); U4(_heap, 0); U8(_heap, cls); U4(_heap, b.Length);
            byte[] data = b.ToArray();
            _heap.Write(data, 0, data.Length);
        }

        public void ObjArray(long id, long cls, long[] elements)
        {
            U1(_heap, 0x22); U8(_heap, id); U4(_heap, 0); U4(_heap, elements.Length); U8(_heap, cls);
            for (int i = 0; i < elements.Length; i++) U8(_heap, elements[i]);
        }

        public void StickyRoot(long id) { U1(_heap, 0x05); U8(_heap, id); }

        public void Save(string path)
        {
            using (FileStream f = File.Create(path))
            {
                byte[] magic = Encoding.ASCII.GetBytes("JAVA PROFILE 1.0.2\0");
                f.Write(magic, 0, magic.Length);
                U4(f, 8);
                U8(f, 1765800000000L);
                byte[] top = _top.ToArray();
                f.Write(top, 0, top.Length);
                byte[] heap = _heap.ToArray();
                U1(f, 0x1C); U4(f, 0); U4(f, heap.Length); f.Write(heap, 0, heap.Length);
                U1(f, 0x2C); U4(f, 0); U4(f, 0);
            }
        }
    }

    private static readonly string[] None = new string[0];
    private static readonly long[] NoRefs = new long[0];

    private const long CLS_OBJECT = 0x1000, CLS_HASHMAP = 0x1001, CLS_CHM = 0x1002, CLS_CELL = 0x1003, CLS_CELL_ARR = 0x1004,
        CLS_COWAL = 0x1005, CLS_DEQUE = 0x1006, CLS_LINKED = 0x1007, CLS_HASHSET = 0x1008, CLS_OBJ_ARR = 0x1009,
        CLS_CHM_NO_BASECOUNT = 0x100A, CLS_DEQUE_NO_INDEX = 0x100B, CLS_HOLDER = 0x100C;

    private static readonly byte[] MapTypes = { INT, OBJ };
    private static readonly byte[] ChmTypes = { LONG, OBJ, OBJ };
    private static readonly byte[] DequeTypes = { OBJ, INT, INT };

    private static long[] Empty(int n) { return new long[n]; }

    private static void CommonClasses(Writer w)
    {
        w.Class(CLS_OBJECT, "java/lang/Object", 0, 0, None, new byte[0], None, NoRefs);
        w.Class(CLS_HASHMAP, "java/util/HashMap", CLS_OBJECT, 0, new[] { "size", "table" }, MapTypes, None, NoRefs);
        w.Class(CLS_CHM, "java/util/concurrent/ConcurrentHashMap", CLS_OBJECT, 0, new[] { "baseCount", "table", "counterCells" }, ChmTypes, None, NoRefs);
        w.Class(CLS_CELL, "java/util/concurrent/ConcurrentHashMap$CounterCell", CLS_OBJECT, 0, new[] { "value" }, new[] { LONG }, None, NoRefs);
        w.Class(CLS_CELL_ARR, "[Ljava/util/concurrent/ConcurrentHashMap$CounterCell;", CLS_OBJECT, 0, None, new byte[0], None, NoRefs);
        w.Class(CLS_COWAL, "java/util/concurrent/CopyOnWriteArrayList", CLS_OBJECT, 0, new[] { "array" }, new[] { OBJ }, None, NoRefs);
        w.Class(CLS_DEQUE, "java/util/ArrayDeque", CLS_OBJECT, 0, new[] { "elements", "head", "tail" }, DequeTypes, None, NoRefs);
        w.Class(CLS_LINKED, "java/util/LinkedList", CLS_OBJECT, 0, new[] { "size", "first" }, MapTypes, None, NoRefs);
        w.Class(CLS_HASHSET, "java/util/HashSet", CLS_OBJECT, 0, new[] { "map" }, new[] { OBJ }, None, NoRefs);
        w.Class(CLS_OBJ_ARR, "[Ljava/lang/Object;", CLS_OBJECT, 0, None, new byte[0], None, NoRefs);
        // Same names loaded by another loader, without the fields that give the element count.
        w.Class(CLS_CHM_NO_BASECOUNT, "java/util/concurrent/ConcurrentHashMap", CLS_OBJECT, 0x5000, new[] { "table" }, new[] { OBJ }, None, NoRefs);
        w.Class(CLS_DEQUE_NO_INDEX, "java/util/ArrayDeque", CLS_OBJECT, 0x5000, new[] { "elements" }, new[] { OBJ }, None, NoRefs);
    }

    // Object IDs used by the size fixture (also read by the test).
    public const long CHM_WITH_CELLS = 0x2000, CHM_NO_BASECOUNT = 0x2010, COWAL = 0x2020, DEQUE_WRAPPED = 0x2030,
        DEQUE_NO_INDEX = 0x2040, LINKED = 0x2050, SET_BEFORE_MAP = 0x2060, MAP_AFTER_SET = 0x2061,
        SET_AFTER_MAP = 0x2070, MAP_BEFORE_SET = 0x2071, SET_SMALL_MAP = 0x2080, SMALL_MAP = 0x2081;

    public static void WriteSizes(string path)
    {
        Writer w = new Writer();
        CommonClasses(w);
        long[] all = { CHM_WITH_CELLS, CHM_NO_BASECOUNT, COWAL, DEQUE_WRAPPED, DEQUE_NO_INDEX, LINKED, SET_BEFORE_MAP, SET_AFTER_MAP, SET_SMALL_MAP };
        string[] statics = new string[all.Length];
        for (int i = 0; i < all.Length; i++) statics[i] = "s" + i;
        w.Class(CLS_HOLDER, "fixture/Holder", CLS_OBJECT, 0, None, new byte[0], statics, all);
        w.StickyRoot(CLS_HOLDER);

        // baseCount 40 + CounterCells 100 + 60 = 200 elements in a 512-slot table.
        w.Instance(CHM_WITH_CELLS, CLS_CHM, ChmTypes, new long[] { 40, 0x3000, 0x3001 });
        w.ObjArray(0x3001, CLS_CELL_ARR, new long[] { 0x2001, 0, 0x2002 });
        w.Instance(0x2001, CLS_CELL, new[] { LONG }, new long[] { 100 });
        w.Instance(0x2002, CLS_CELL, new[] { LONG }, new long[] { 60 });
        w.ObjArray(0x3000, CLS_OBJ_ARR, Empty(512));
        // No baseCount: the table length is not the element count.
        w.Instance(CHM_NO_BASECOUNT, CLS_CHM_NO_BASECOUNT, new[] { OBJ }, new long[] { 0x3010 });
        w.ObjArray(0x3010, CLS_OBJ_ARR, Empty(64));
        // The array is dumped after its list.
        w.Instance(COWAL, CLS_COWAL, new[] { OBJ }, new long[] { 0x3020 });
        w.ObjArray(0x3020, CLS_OBJ_ARR, Empty(150));
        // Wrapped: head 200, tail 40 in 256 slots = 96 elements.
        w.Instance(DEQUE_WRAPPED, CLS_DEQUE, DequeTypes, new long[] { 0x3030, 200, 40 });
        w.ObjArray(0x3030, CLS_OBJ_ARR, Empty(256));
        w.Instance(DEQUE_NO_INDEX, CLS_DEQUE_NO_INDEX, new[] { OBJ }, new long[] { 0x3040 });
        w.ObjArray(0x3040, CLS_OBJ_ARR, Empty(128));
        // No slot array at all.
        w.Instance(LINKED, CLS_LINKED, MapTypes, new long[] { 120, 0 });
        // A set dumped before its map, and one after it; the internal maps are not listed twice.
        w.Instance(SET_BEFORE_MAP, CLS_HASHSET, new[] { OBJ }, new long[] { MAP_AFTER_SET });
        w.Instance(MAP_AFTER_SET, CLS_HASHMAP, MapTypes, new long[] { 300, 0x3060 });
        w.ObjArray(0x3060, CLS_OBJ_ARR, Empty(512));
        w.Instance(MAP_BEFORE_SET, CLS_HASHMAP, MapTypes, new long[] { 150, 0x3070 });
        w.ObjArray(0x3070, CLS_OBJ_ARR, Empty(256));
        w.Instance(SET_AFTER_MAP, CLS_HASHSET, new[] { OBJ }, new long[] { MAP_BEFORE_SET });
        // A set whose map has fewer than 100 entries is not a candidate (as before).
        w.Instance(SET_SMALL_MAP, CLS_HASHSET, new[] { OBJ }, new long[] { SMALL_MAP });
        w.Instance(SMALL_MAP, CLS_HASHMAP, MapTypes, new long[] { 30, 0x3080 });
        w.ObjArray(0x3080, CLS_OBJ_ARR, Empty(64));
        w.Save(path);
    }

    public const long LARGE_LATE_MAP = 0x7FFFFF;
    public const long LARGE_AFTER_TINY = 0x9FFFFF;

    // fillers maps with 100 entries, then one map with 5,000 entries at the end of the dump.
    public static void WriteLimit(string path, int fillers)
    {
        Writer w = new Writer();
        CommonClasses(w);
        for (int i = 0; i < fillers; i++) w.Instance(0x400000 + i, CLS_HASHMAP, MapTypes, new long[] { 100, 0 });
        w.Instance(LARGE_LATE_MAP, CLS_HASHMAP, MapTypes, new long[] { 5000, 0 });
        w.Save(path);
    }

    // Many tiny ConcurrentHashMap / ArrayDeque / CopyOnWriteArrayList instances followed by one large map.
    public static void WriteTinySpecialCollections(string path, int tinyChmCount)
    {
        Writer w = new Writer();
        CommonClasses(w);
        w.Class(CLS_HOLDER, "fixture/Holder", CLS_OBJECT, 0, None, new byte[0], new[] { "big" }, new[] { LARGE_AFTER_TINY });
        w.StickyRoot(CLS_HOLDER);
        long id = 0x500000;
        for (int i = 0; i < tinyChmCount; i++)
            w.Instance(id++, CLS_CHM, ChmTypes, new long[] { 1, 0, 0 });
        for (int i = 0; i < 1000; i++)
            w.Instance(id++, CLS_DEQUE, DequeTypes, new long[] { 0, 0, 1 });
        for (int i = 0; i < 1000; i++)
        {
            long arrId = id++;
            w.Instance(id++, CLS_COWAL, new[] { OBJ }, new long[] { arrId });
            w.ObjArray(arrId, CLS_OBJ_ARR, Empty(1));
        }
        w.Instance(LARGE_AFTER_TINY, CLS_HASHMAP, MapTypes, new long[] { 600, 0 });
        w.Save(path);
    }
}
'@

function Check([bool]$Ok, [string]$Label) {
    if (-not $Ok) { throw "FAIL: $Label" }
    Write-Host "PASS: $Label"
}
function Invoke-Fixture([string]$Path, [string]$Mode) {
    $o = New-Object JavaHeapDumpTool.AnalysisOptions
    $o.Mode = $Mode
    $o.MinCollectionElements = 1
    return (New-Object JavaHeapDumpTool.HprofAnalyzer($o)).Analyze($Path, 'After', $Mode)
}
function Get-ById($Result, [long]$Id) { return ,@($Result.OversizedCollections | Where-Object { $_.ObjectId -eq $Id }) }

$work = Join-Path ([IO.Path]::GetTempPath()) ('heap-collections-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($work)
# Paths of Eclipse MAT and Java 8 that are saved on this PC must not take part in the tests.
$previousToolPaths = $env:HEAP_TOOL_PATHS_FILE
$env:HEAP_TOOL_PATHS_FILE = Join-Path $work 'no-tool-paths.json'
try {
    $sizes = Join-Path $work 'sizes.hprof'
    [CollectionHprofFixture]::WriteSizes($sizes)
    $full = Invoke-Fixture $sizes 'Full'
    $stream = Invoke-Fixture $sizes 'Streaming'
    Check ($full.AnalysisModeUsed -eq 'Full-Graph' -and $stream.AnalysisModeUsed -eq 'Streaming') 'fixture analysed in Full and Streaming mode'

    foreach ($r in @($full, $stream)) {
        $m = $r.AnalysisModeUsed
        $chm = Get-ById $r ([CollectionHprofFixture]::CHM_WITH_CELLS)
        Check ($chm.Count -eq 1 -and $chm[0].ElementCount -eq 200 -and $chm[0].HasBackingCapacity -and $chm[0].BackingCapacity -eq 512 -and
            $chm[0].HasEmptySlotRatio -and $chm[0].EmptySlotRatio -eq 60.9) "$m ConcurrentHashMap counts baseCount plus CounterCell values"
        Check ((Get-ById $r ([CollectionHprofFixture]::CHM_NO_BASECOUNT)).Count -eq 0) "$m ConcurrentHashMap without baseCount is not reported as a full table"
        $cow = Get-ById $r ([CollectionHprofFixture]::COWAL)
        Check ($cow.Count -eq 1 -and $cow[0].ElementCount -eq 150 -and $cow[0].BackingCapacity -eq 150 -and $cow[0].HasEmptySlotRatio -and
            $cow[0].EmptySlotRatio -eq 0) "$m CopyOnWriteArrayList uses its array length, read after the list"
        $deque = Get-ById $r ([CollectionHprofFixture]::DEQUE_WRAPPED)
        Check ($deque.Count -eq 1 -and $deque[0].ElementCount -eq 96 -and $deque[0].BackingCapacity -eq 256 -and
            $deque[0].EmptySlotRatio -eq 62.5) "$m wrapped ArrayDeque counts from head and tail"
        Check ((Get-ById $r ([CollectionHprofFixture]::DEQUE_NO_INDEX)).Count -eq 0) "$m ArrayDeque without head/tail is not reported as full"
        $linked = Get-ById $r ([CollectionHprofFixture]::LINKED)
        Check ($linked.Count -eq 1 -and $linked[0].ElementCount -eq 120 -and -not $linked[0].HasBackingCapacity -and
            -not $linked[0].HasEmptySlotRatio) "$m LinkedList has no measured capacity or empty-slot ratio"
        $setA = Get-ById $r ([CollectionHprofFixture]::SET_BEFORE_MAP)
        $setB = Get-ById $r ([CollectionHprofFixture]::SET_AFTER_MAP)
        Check ($setA.Count -eq 1 -and $setA[0].ElementCount -eq 300 -and $setA[0].BackingCapacity -eq 512 -and
            $setB.Count -eq 1 -and $setB[0].ElementCount -eq 150 -and $setB[0].BackingCapacity -eq 256) "$m HashSet size comes from its map, whichever is dumped first"
        Check ((Get-ById $r ([CollectionHprofFixture]::MAP_AFTER_SET)).Count -eq 0 -and (Get-ById $r ([CollectionHprofFixture]::MAP_BEFORE_SET)).Count -eq 0) "$m internal map of a listed HashSet is not listed twice"
        Check ((Get-ById $r ([CollectionHprofFixture]::SET_SMALL_MAP)).Count -eq 0 -and (Get-ById $r ([CollectionHprofFixture]::SMALL_MAP)).Count -eq 0) "$m set with a small map stays below the listing threshold"
    }
    $fullKeys = @($full.OversizedCollections | Sort-Object ObjectId | ForEach-Object { '{0}:{1}:{2}:{3}:{4}' -f $_.ObjectId, $_.ElementCount, $_.HasBackingCapacity, $_.BackingCapacity, $_.HasEmptySlotRatio })
    $streamKeys = @($stream.OversizedCollections | Sort-Object ObjectId | ForEach-Object { '{0}:{1}:{2}:{3}:{4}' -f $_.ObjectId, $_.ElementCount, $_.HasBackingCapacity, $_.BackingCapacity, $_.HasEmptySlotRatio })
    Check ($fullKeys.Count -eq 6 -and ($fullKeys -join ',') -eq ($streamKeys -join ',')) 'Full and Streaming list the same collections with the same counts and flags'
    Check (@($full.OversizedCollections | Where-Object { -not $_.HasRetainedBytes }).Count -eq 0) 'Full mode marks retained sizes as measured'
    Check (@($stream.OversizedCollections | Where-Object { $_.HasRetainedBytes }).Count -eq 0) 'Streaming does not present retained sizes as measured'

    # Regression: real HPROF OversizedCollections must populate OwnerHolderClassName so CollectionOwnerPoints
    # is awarded in LeakAnalyzer, and 0-instance static-holder classes get a GC Root sample path.
    $chmFull = (Get-ById $full ([CollectionHprofFixture]::CHM_WITH_CELLS))[0]
    Check ($chmFull.OwnerClassName -eq 'fixture.Holder.static s0' -and $chmFull.OwnerHolderClassName -eq 'fixture.Holder') 'Full mode exposes bare OwnerHolderClassName alongside field-qualified OwnerClassName'
    Check ($full.ClassSampleGcRootPaths.ContainsKey('fixture.Holder') -and $full.ClassSampleGcRootPaths['fixture.Holder'] -like '*fixture.Holder*') '0-instance static-holder class gets a GC Root sample path'
    $snapSingle = [JavaHeapDumpTool.HistogramParser]::FromHprofResult($full)
    $snapList = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
    $snapList.Add($snapSingle)
    $repSingle = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($snapList, (New-Object JavaHeapDumpTool.ScoringOptions))
    $holderSus = @($repSingle.LeakSuspects | Where-Object { $_.ClassName -eq 'fixture.Holder' })
    Check ($holderSus.Count -eq 1 -and $holderSus[0].ScoreBreakdown.CollectionOwnerPoints -eq 12) 'real HPROF collection owner receives CollectionOwnerPoints'

    # Sheet 06 shows N/A, not a measured 0, for values that were not measured (OpenXML report).
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $config = Join-Path $work 'config.json'
    [IO.File]::WriteAllText($config, '{ "analysis": { "minCollectionElements": 1 } }')
    foreach ($mode in 'Full', 'Streaming') {
        $xlsx = Join-Path $work "sizes-$mode.xlsx"
        & (Join-Path $repo 'Analyze-HeapDumps.ps1') -AfterFiles $sizes -NoDialog -ConfigPath $config -AnalysisMode $mode -ExcelEngine OpenXml -NoCharts -OutputPath $xlsx *> $null
        $zip = [IO.Compression.ZipFile]::OpenRead($xlsx)
        try {
            $rd = New-Object IO.StreamReader($zip.GetEntry('xl/worksheets/sheet6.xml').Open())
            try { $sheet = $rd.ReadToEnd() } finally { $rd.Dispose() }
        } finally { $zip.Dispose() }
        $cell = {
            param([string]$Ref)
            $m = [regex]::Match($sheet, ('<c r="{0}"[^>]*>(.*?)</c>' -f $Ref))
            if (-not $m.Success) { return $null }
            $t = [regex]::Match($m.Groups[1].Value, '<t[^>]*>(.*?)</t>|<v>(.*?)</v>')
            if ($t.Groups[1].Success) { return $t.Groups[1].Value } else { return $t.Groups[2].Value }
        }
        $rowOf = {
            param([long]$Id)
            $m = [regex]::Match($sheet, ('<c r="B(\d+)"[^>]*><is><t[^>]*>0x{0:X}</t>' -f $Id))
            if ($m.Success) { return [int]$m.Groups[1].Value } else { return -1 }
        }
        $linkedRow = & $rowOf ([CollectionHprofFixture]::LINKED)
        $chmRow = & $rowOf ([CollectionHprofFixture]::CHM_WITH_CELLS)
        Check ($linkedRow -gt 0 -and (& $cell "E$linkedRow") -eq 'N/A' -and (& $cell "F$linkedRow") -eq 'N/A' -and
            (& $cell "D$linkedRow") -eq '120') "$mode sheet 06 shows N/A for the capacity and empty-slot ratio of a LinkedList"
        Check ($chmRow -gt 0 -and (& $cell "D$chmRow") -eq '200' -and (& $cell "E$chmRow") -eq '512' -and (& $cell "F$chmRow") -ne 'N/A') "$mode sheet 06 keeps measured capacity and empty-slot ratio as numbers"
        if ($mode -eq 'Streaming') {
            Check ((& $cell "G$chmRow") -eq 'N/A' -and (& $cell "H$chmRow") -eq 'N/A') 'Streaming sheet 06 shows N/A instead of 0.00 for the retained size and share'
        } else {
            Check ((& $cell "G$chmRow") -ne 'N/A') 'Full sheet 06 shows the measured retained size'
        }
    }

    $limit = Join-Path $work 'limit.hprof'
    [CollectionHprofFixture]::WriteLimit($limit, 50000)
    $limited = Invoke-Fixture $limit 'Streaming'
    $first = @($limited.OversizedCollections)[0]
    Check ($first.ObjectId -eq [CollectionHprofFixture]::LARGE_LATE_MAP -and $first.ElementCount -eq 5000) 'a large map dumped after 50,000 smaller candidates is kept'
    Check ((@($limited.Warnings) -join ' ') -like '*上限 50,000 件*1 件*') 'dropping candidates over the limit is reported as a warning'

    # Regression: >50,000 tiny 1-entry CHM / ArrayDeque / COWAL instances must not trigger the 50,000 candidate overflow warning.
    $tiny = Join-Path $work 'tiny-special.hprof'
    [CollectionHprofFixture]::WriteTinySpecialCollections($tiny, 52000)
    foreach ($mode in 'Full', 'Streaming') {
        $defOpts = New-Object JavaHeapDumpTool.AnalysisOptions
        $defOpts.Mode = $mode
        $resTiny = (New-Object JavaHeapDumpTool.HprofAnalyzer($defOpts)).Analyze($tiny, 'After', $mode)
        Check ((@($resTiny.Warnings) -join ' ') -notlike '*50,000*') "$mode ignores tiny 1-entry CHM/ArrayDeque/COWAL without overflow warning"
        $foundBig = Get-ById $resTiny ([CollectionHprofFixture]::LARGE_AFTER_TINY)
        Check ($foundBig.Count -eq 1 -and $foundBig[0].ElementCount -eq 600) "$mode still reports the 600-element map after 52,000 tiny special collections"
    }

    # Regression: Streaming mode honors MinCollectionElements (500 excludes all <=300 collections in sizes.hprof).
    $stream500Opts = New-Object JavaHeapDumpTool.AnalysisOptions
    $stream500Opts.Mode = 'Streaming'
    $stream500Opts.MinCollectionElements = 500
    $stream500 = (New-Object JavaHeapDumpTool.HprofAnalyzer($stream500Opts)).Analyze($sizes, 'After', 'Streaming500')
    Check ($stream500.OversizedCollections.Count -eq 0) 'Streaming mode filters collections below MinCollectionElements'
}
finally {
    $env:HEAP_TOOL_PATHS_FILE = $previousToolPaths
    Remove-Item -LiteralPath $work -Recurse -Force
}
Write-Host 'Collection diagnostics regressions: PASS' -ForegroundColor Green
