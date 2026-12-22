#Requires -Version 5.1
<#
.SYNOPSIS
    オブジェクトグラフ構築の回帰テスト (JDK・Excel 不要)。乱数で作った参照グラフの HPROF で次を確認します。
      - オブジェクト ID の並び方 (連続・逆順・端数あり・まばら・乱数、4 バイト / 8 バイト) によらず、
        保持量が総当たりの計算 (そのオブジェクトを除いたとき到達できなくなる量) と一致する。
        プリミティブ配列は、共有・二重参照・static フィールド・GC Root・オブジェクト配列から参照されるものを含む
      - Pruned モードの結果は、すべての項目が Full モードと一致する
      - 長いリストでも、配列を共有する 2 つの保持元に共通する支配ノードがすぐに求まる
      - 同じ ID のレコードが重複しても、後続オブジェクトの参照がずれない
      - .hprof.gz と、複数ダンプの同時解析 (HprofBatch) の結果が、1 件ずつの解析と一致する
      - 同時解析で 1 件が壊れていても、エラーはそのダンプだけに出る。中断後にファイルを開いたままにしない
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
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text;

// One instance per class, so that the report shows the retained size of every single object.
// Every eighth object is an object array. Each object refers to other objects and to byte arrays.
public sealed class RandomHeap
{
    private const int References = 3, Arrays = 2;
    private readonly int _count;
    private readonly int _idSize;
    private readonly long[] _classIds, _objectIds, _arrayIds;
    private readonly int[][] _targets, _held; // objects and byte arrays that an object refers to
    private readonly int[] _static;           // the byte array in the static field of a class, or -1
    private readonly int[] _arrayLengths;
    private readonly bool[] _root, _arrayRoot;
    private int _duplicate = -1;

    public RandomHeap(int count, string ids, int seed)
    {
        _count = count;
        _idSize = ids.EndsWith("4") ? 4 : 8;
        Random random = new Random(seed);
        long[] all = new long[3 * count];
        HashSet<long> used = new HashSet<long>();
        for (int i = 0; i < all.Length; i++)
        {
            long id;
            switch (ids)
            {
                case "Dense": id = 0x700000000L + 8L * i; break;
                case "Descending": id = 0x700000000L - 24L * i; break;
                case "Unaligned": id = 0x700000001L + 3L * i; break;
                case "Sparse": id = 0x100000000L + (long)i * (1 << 20); break; // a new page of the map for each object
                case "Dense4": id = 0x10000L + 4L * i; break;
                case "Scattered4": do { id = (uint)random.Next(1, int.MaxValue) * (i % 2 + 1L); } while (!used.Add(id)); break;
                default: // "Scattered": objects may use the highest bit, classes do not
                    do { id = ((long)random.Next() << 33) ^ ((long)random.Next() << 8) ^ random.Next(256); if (i < count) id &= long.MaxValue; }
                    while (id == 0 || !used.Add(id));
                    break;
            }
            all[i] = id;
        }
        _classIds = new long[count]; _objectIds = new long[count]; _arrayIds = new long[count];
        Array.Copy(all, 0, _classIds, 0, count); Array.Copy(all, count, _objectIds, 0, count); Array.Copy(all, 2 * count, _arrayIds, 0, count);
        _targets = new int[count][]; _held = new int[count][]; _static = new int[count];
        _arrayLengths = new int[count]; _root = new bool[count]; _arrayRoot = new bool[count];
        for (int i = 0; i < count; i++)
        {
            // Some byte arrays are large enough for the lists of the largest objects and static fields.
            _arrayLengths[i] = i % 40 == 39 ? 70000 + random.Next(90000) : random.Next(400);
            _root[i] = random.Next(60) == 0;
            _arrayRoot[i] = random.Next(80) == 0;
            _static[i] = i % 10 != 0 ? -1 : i % 20 == 0 ? 39 + 40 * random.Next(count / 40) : random.Next(count);
            // Mostly references to objects nearby, some to any object, some null.
            _targets[i] = new int[References];
            for (int r = 0; r < References; r++) _targets[i][r] = random.Next(10) == 0 ? -1 : Near(random, i);
            // Mostly the array with the same number, some shared arrays, some arrays twice.
            _held[i] = new int[Arrays];
            _held[i][0] = random.Next(10) < 7 ? i : Near(random, i);
            int second = random.Next(10);
            _held[i][1] = second < 5 ? -1 : second < 7 ? _held[i][0] : Near(random, i);
        }
        _root[0] = true;
    }

    private int Near(Random random, int i)
    {
        return random.Next(5) == 0 ? random.Next(_count) : Math.Min(_count - 1, i + random.Next(1, 12));
    }

    private static bool IsObjectArray(int i) { return i % 8 == 5; }

    // Only for even numbers: an object with an odd number is written after its repeated record.
    public void AddDuplicateRecord(int index) { _duplicate = index; }

    private static void U2(Stream s, int v) { s.WriteByte((byte)(v >> 8)); s.WriteByte((byte)v); }
    private static void U4(Stream s, long v) { U2(s, (int)(v >> 16) & 0xFFFF); U2(s, (int)v & 0xFFFF); }
    private void Id(Stream s, long v) { if (_idSize == 8) U4(s, (long)((ulong)v >> 32)); U4(s, v & 0xFFFFFFFFL); }

    private static void Record(Stream file, byte tag, MemoryStream body)
    {
        file.WriteByte(tag); U4(file, 0); U4(file, body.Length); body.WriteTo(file);
    }

    private void Text(Stream file, long id, string text)
    {
        MemoryStream body = new MemoryStream();
        Id(body, id); byte[] bytes = Encoding.UTF8.GetBytes(text); body.Write(bytes, 0, bytes.Length);
        Record(file, 0x01, body);
    }

    private void Object(Stream heap, int i, int firstTarget)
    {
        heap.WriteByte((byte)(IsObjectArray(i) ? 0x22 : 0x21)); Id(heap, _objectIds[i]); U4(heap, 0);
        if (IsObjectArray(i)) U4(heap, References + Arrays);
        Id(heap, _classIds[i]);
        if (!IsObjectArray(i)) U4(heap, _idSize * (References + Arrays));
        for (int r = 0; r < References; r++)
        {
            int target = firstTarget < 0 ? _targets[i][r] : firstTarget;
            Id(heap, target < 0 ? 0 : _objectIds[target]);
        }
        foreach (int array in _held[i]) Id(heap, array < 0 ? 0 : _arrayIds[array]);
    }

    // fillerBytes: random data in the middle of the file, so that a compressed copy needs several blocks.
    public void Write(string path, int fillerBytes)
    {
        using (FileStream file = File.Create(path))
        {
            byte[] magic = Encoding.ASCII.GetBytes("JAVA PROFILE 1.0.2\0");
            file.Write(magic, 0, magic.Length); U4(file, _idSize); U4(file, 0x19B); U4(file, 0x12345678);
            for (int r = 0; r < References + Arrays; r++) Text(file, 1 + r, "f" + r);
            Text(file, 50, "BUFFER");
            for (int i = 0; i < _count; i++)
            {
                Text(file, 100 + i, IsObjectArray(i) ? "[Lscale/C" + i + ";" : "scale/C" + i);
                MemoryStream load = new MemoryStream(); U4(load, i + 1); Id(load, _classIds[i]); U4(load, 0); Id(load, 100 + i);
                Record(file, 0x02, load);
            }
            for (int from = 0; from < _count; from += 100)
            {
                MemoryStream heap = new MemoryStream();
                for (int i = from; i < Math.Min(_count, from + 100); i++)
                {
                    if (_root[i]) { heap.WriteByte(0xFF); Id(heap, _objectIds[i]); }
                    if (_arrayRoot[i]) { heap.WriteByte(0xFF); Id(heap, _arrayIds[i]); }
                    int fields = IsObjectArray(i) ? 0 : References + Arrays;
                    heap.WriteByte(0x20); Id(heap, _classIds[i]); U4(heap, 0);
                    for (int k = 0; k < 6; k++) Id(heap, 0);
                    U4(heap, _idSize * fields); U2(heap, 0); U2(heap, _static[i] < 0 ? 0 : 1);
                    if (_static[i] >= 0) { Id(heap, 50); heap.WriteByte(2); Id(heap, _arrayIds[_static[i]]); }
                    U2(heap, fields);
                    for (int r = 0; r < fields; r++) { Id(heap, 1 + r); heap.WriteByte(2); }
                    if (i % 2 == 0) Object(heap, i, -1);
                    // A repeated ID with other references: the first record counts.
                    if (i == _duplicate) Object(heap, i, 0);
                    heap.WriteByte(0x23); Id(heap, _arrayIds[i]); U4(heap, 0); U4(heap, _arrayLengths[i]); heap.WriteByte(8);
                    heap.Write(new byte[_arrayLengths[i]], 0, _arrayLengths[i]);
                    if (i % 2 == 1) Object(heap, i, -1);
                }
                Record(file, 0x1C, heap);
                if (from == 0 && fillerBytes > 0)
                {
                    MemoryStream filler = new MemoryStream();
                    byte[] data = new byte[fillerBytes]; new Random(1).NextBytes(data);
                    filler.WriteByte(0x23); Id(filler, 0x7777); U4(filler, 0); U4(filler, fillerBytes); filler.WriteByte(8); filler.Write(data, 0, data.Length);
                    Record(file, 0x1C, filler);
                }
            }
            Record(file, 0x2C, new MemoryStream());
        }
    }

    private static long Align8(long v) { return (v + 7) & ~7L; }
    private long ObjectBytes(int i) { return IsObjectArray(i) ? Align8(16 + 4 * (References + Arrays)) : Align8(12 + _idSize * (References + Arrays)); }

    // The bytes of all objects { 0 } and byte arrays { 1 } that are reachable without one object or class.
    private long[] Reachable(int withoutObject, int withoutClass)
    {
        bool[] seen = new bool[_count], seenArrays = new bool[_count];
        int[] stack = new int[_count];
        int top = 0;
        long[] bytes = new long[2];
        Action<int> array = delegate(int a)
        {
            if (a < 0 || seenArrays[a]) return;
            seenArrays[a] = true;
            bytes[1] += Align8(16 + _arrayLengths[a]);
        };
        for (int i = 0; i < _count; i++)
        {
            if (_root[i] && i != withoutObject) { seen[i] = true; stack[top++] = i; }
            if (_arrayRoot[i]) array(i);
            if (i == withoutClass) continue;
            bytes[0] += _static[i] < 0 ? 16 : 24;
            array(_static[i]);
        }
        while (top > 0)
        {
            int i = stack[--top];
            bytes[0] += ObjectBytes(i);
            foreach (int a in _held[i]) array(a);
            foreach (int target in _targets[i])
                if (target >= 0 && target != withoutObject && !seen[target]) { seen[target] = true; stack[top++] = target; }
        }
        return bytes;
    }

    // What becomes unreachable without the instance of a class and without its class object.
    public Dictionary<string, long> ExpectedRetained()
    {
        Dictionary<string, long> result = new Dictionary<string, long>();
        long[] all = Reachable(-1, -1);
        for (int i = 0; i < _count; i++)
        {
            long[] withoutObject = Reachable(i, -1), withoutClass = Reachable(-1, i);
            result["scale.C" + i + (IsObjectArray(i) ? "[]" : "")] = 2 * (all[0] + all[1]) - withoutObject[0] - withoutObject[1] - withoutClass[0] - withoutClass[1];
        }
        result["byte[]"] = all[1];
        result["(all)"] = all[0] + all[1];
        return result;
    }
}

public static class ResultText
{
    // Every value of an analysis result that does not depend on the file, the time or the mode.
    public static string Of(object result) { StringBuilder text = new StringBuilder(); Append(text, "", result); return text.ToString(); }

    private static void Append(StringBuilder text, string name, object value)
    {
        IDictionary map = value as IDictionary;
        IEnumerable list = value as IEnumerable;
        if (value == null || value is string || value.GetType().IsValueType) text.Append(name).Append(" = ").Append(value).Append('\n');
        else if (map != null)
        {
            SortedDictionary<string, object> sorted = new SortedDictionary<string, object>(StringComparer.Ordinal);
            foreach (DictionaryEntry entry in map) sorted.Add(entry.Key.ToString(), entry.Value);
            foreach (KeyValuePair<string, object> entry in sorted) Append(text, name + "[" + entry.Key + "]", entry.Value);
        }
        else if (list != null)
        {
            int i = 0;
            foreach (object item in list) Append(text, name + "[" + i++ + "]", item);
        }
        else
            foreach (PropertyInfo p in value.GetType().GetProperties())
                if (Array.IndexOf(new string[] { "FilePath", "FileName", "FileSizeBytes", "SnapshotId", "ParseSeconds", "AnalysisModeUsed" }, p.Name) < 0)
                    Append(text, name + "." + p.Name, p.GetValue(value, null));
    }
}

public static class CommonDominatorCheck
{
    // Each node has one of the `reach` nodes before it as its parent; with 1 this is a list.
    // Returns the number of wrong answers for random pairs of nodes.
    public static int CountWrong(Assembly engine, int count, int reach, int pairs)
    {
        object parents = Activator.CreateInstance(engine.GetType("JavaHeapDumpTool.PagedArray`1").MakeGenericType(typeof(int)), count + 1);
        Action<int, int> set = (Action<int, int>)Delegate.CreateDelegate(typeof(Action<int, int>), parents, "set_Item");
        Random random = new Random(3);
        int[] parent = new int[count + 1];
        for (int n = 2; n <= count; n++) { parent[n] = Math.Max(1, n - random.Next(1, reach + 1)); set(n, parent[n]); }
        object common = Activator.CreateInstance(engine.GetType("JavaHeapDumpTool.CommonDominators"), parents, count);
        Func<int, int, int> find = (Func<int, int, int>)Delegate.CreateDelegate(typeof(Func<int, int, int>), common, "Find");
        int wrong = 0;
        for (int i = 0; i < pairs; i++)
        {
            int a = random.Next(1, count + 1), b = random.Next(1, count + 1), x = a, y = b;
            if (reach == 1) x = Math.Min(a, b);
            else while (x != y) { if (x > y) x = parent[x]; else y = parent[y]; }
            if (find(a, b) != x) wrong++;
        }
        return wrong;
    }
}
'@

$script:passed = 0
function Assert-That([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw "FAIL: $Message" }
    $script:passed++
    Write-Host "PASS: $Message" -ForegroundColor Green
}

function Get-Analysis([string]$Path, [string]$Mode) {
    $options = New-Object JavaHeapDumpTool.AnalysisOptions
    $options.Mode = $Mode
    return (New-Object JavaHeapDumpTool.HprofAnalyzer($options)).Analyze($Path, 'After', 'after')
}

$work = Join-Path ([IO.Path]::GetTempPath()) ('heap-scale-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($work)
try {
    foreach ($ids in 'Dense', 'Descending', 'Unaligned', 'Sparse', 'Scattered', 'Dense4', 'Scattered4') {
        $heap = New-Object RandomHeap(1200, $ids, 7)
        if ($ids -in 'Dense', 'Scattered') { $heap.AddDuplicateRecord(150) }
        $path = Join-Path $work "$ids.hprof"
        $heap.Write($path, 0)
        $expected = $heap.ExpectedRetained()
        $texts = @{}
        foreach ($mode in 'Full', 'Pruned') {
            $result = Get-Analysis $path $mode
            $texts[$mode] = [ResultText]::Of($result)
            $wrong = @($result.ClassStats | Where-Object { $_.RetainedBytes -ne $expected[$_.ClassName] })
            Assert-That ($wrong.Count -eq 0 -and $result.ClassStats.Count -eq 1201 -and $result.ReachableShallowBytes -eq $expected['(all)'] -and $result.AnalysisModeUsed -like "$mode*") `
                "$ids / ${mode}: 1,200 個のオブジェクトと配列の保持量が総当たりの計算と一致する"
        }
        Assert-That ($texts.Full -ceq $texts.Pruned -and $texts.Full -match '\.TopDominators\[\d+\]\.ClassName = byte\[\]' -and $texts.Full -match '\.StaticHolders\[\d+\]\.TargetClassName = byte\[\]') `
            "${ids}: Pruned モードの結果は、すべての項目が Full モードと一致する"
    }

    $engine = [JavaHeapDumpTool.HprofAnalyzer].Assembly
    Assert-That ([CommonDominatorCheck]::CountWrong($engine, 3000, 40, 20000) -eq 0) '共通の支配ノードが、1 段ずつたどった結果と一致する'
    Assert-That ([CommonDominatorCheck]::CountWrong($engine, 1000000, 1, 100000) -eq 0) '100 万個のオブジェクトがつながったリストでも、共通の支配ノードが求まる'

    # Too many arrays for the table, and too many shared arrays: they are counted, and no object gets their size
    $classes = [Array]::CreateInstance($engine.GetType('JavaHeapDumpTool.ClassMeta'), 12)
    $classes[8] = [Activator]::CreateInstance($engine.GetType('JavaHeapDumpTool.ClassMeta'))
    $leaves = [Activator]::CreateInstance($engine.GetType('JavaHeapDumpTool.LeafArrays'), @(3, 3, $classes))
    $longs = $engine.GetType('JavaHeapDumpTool.PagedArray`1').MakeGenericType([long])
    $ints = $engine.GetType('JavaHeapDumpTool.PagedArray`1').MakeGenericType([int])
    $keys = [Activator]::CreateInstance($longs, @(3))
    $map = [Activator]::CreateInstance($engine.GetType('JavaHeapDumpTool.PagedObjectIdMap'), @($keys, $leaves.Ids, 6, 8L, 64L, 120L))
    foreach ($node in 1, 2) { $keys.set_Item($node, 8L * $node); [void]$map.TryAdd(8L * $node, $node) }
    foreach ($id in 24L, 32L, 32L, 40L, 48L) { $leaves.Add($map, $id, 104, 8) }
    $map.Complete()
    foreach ($array in 1, 2) { foreach ($node in 1, 2) { $leaves.AddHolder($array, $node, 0) } }
    $leaves.AddHolder(3, 2, 0)
    $vertex = [Activator]::CreateInstance($ints, @(4)); $parent = [Activator]::CreateInstance($ints, @(4)); $retained = [Activator]::CreateInstance($longs, @(4))
    foreach ($node in 1, 2) { $vertex.set_Item($node + 1, $node); $parent.set_Item($node + 1, $node) }      # GC roots -> node 1 -> node 2
    $leaves.AddRetained($retained, $parent, $vertex, 3, 2)
    Assert-That ($leaves.Count -eq 3 -and $leaves.Untraced -eq 2 -and $map.Lookup(24) -eq -2 -and $map.Lookup(40) -eq -4 -and $map.Lookup(48) -eq -1 -and
        (@(1..3 | ForEach-Object { $retained.get_Item($_) }) -join ',') -eq '104,104,104' -and $leaves.ReachableBytes -eq 312) '表に入らない配列の数を数え、保持元が分からない配列の容量をどのオブジェクトにも足さない'

    # Compressed copy with several blocks
    $heap = New-Object RandomHeap(1200, 'Dense', 11)
    $plain = Join-Path $work 'large.hprof'
    $heap.Write($plain, 6500000)
    $compressed = "$plain.gz"
    $in = [IO.File]::OpenRead($plain)
    try {
        $out = New-Object IO.Compression.GZipStream([IO.File]::Create($compressed), [IO.Compression.CompressionMode]::Compress)
        try { $in.CopyTo($out) } finally { $out.Dispose() }
    }
    finally { $in.Dispose() }
    $single = @{ 'large.hprof' = [ResultText]::Of((Get-Analysis $plain 'Full')) }
    Assert-That (([ResultText]::Of((Get-Analysis $compressed 'Full'))) -ceq $single['large.hprof']) '.hprof.gz の結果が .hprof と一致する'

    # Several dumps at the same time, one after the other and in between
    foreach ($name in 'Dense.hprof', 'Scattered4.hprof') { $single[$name] = [ResultText]::Of((Get-Analysis (Join-Path $work $name) 'Full')) }
    $single['large.hprof.gz'] = $single['large.hprof']
    $names = 'large.hprof', 'Dense.hprof', 'large.hprof.gz', 'Scattered4.hprof'
    $start = [JavaHeapDumpTool.HprofBatch].GetMethod('Start', [Reflection.BindingFlags]'Instance,NonPublic', $null, [Type[]]@([long]), $null)
    foreach ($case in @(@{ Limit = 0L; Parallel = 1 }, @{ Limit = 130MB; Parallel = 1 }, @{ Limit = 100GB; Parallel = [Math]::Min(4, [Environment]::ProcessorCount) })) {
        $options = New-Object JavaHeapDumpTool.AnalysisOptions
        $options.Mode = 'Full'
        $batch = New-Object JavaHeapDumpTool.HprofBatch($options)
        try {
            foreach ($name in $names) { $batch.Add((Join-Path $work $name), 'After', $name) }
            [void]$start.Invoke($batch, @([long]$case.Limit))
            $same = $true
            for ($i = 0; $i -lt $names.Count; $i++) {
                while (-not $batch.Wait($i, 100)) { }
                $result = $batch.GetResult($i)
                $same = $same -and $result.SnapshotId -ceq $names[$i] -and [ResultText]::Of($result) -ceq $single[$names[$i]]
            }
            Assert-That ($same -and $batch.MaxParallel -eq $case.Parallel) ("同時解析 (メモリ上限 {0:N0} MB、最大 {1} 件) の結果が 1 件ずつの解析と一致する" -f ($case.Limit / 1MB), $batch.MaxParallel)
        }
        finally { $batch.Dispose() }
    }

    # An error belongs to its dump
    $bytes = [IO.File]::ReadAllBytes((Join-Path $work 'Dense.hprof'))
    [IO.File]::WriteAllBytes((Join-Path $work 'broken.hprof'), [byte[]]$bytes[0..($bytes.Length - 2000)])
    $batch = New-Object JavaHeapDumpTool.HprofBatch((New-Object JavaHeapDumpTool.AnalysisOptions))
    try {
        foreach ($name in 'large.hprof', 'broken.hprof', 'Dense.hprof') { $batch.Add((Join-Path $work $name), 'After', $name) }
        $batch.Start()
        $first = $batch.GetResult(0)
        $failure = $null
        try { [void]$batch.GetResult(1) } catch { $failure = $_.Exception.GetBaseException() }
        $last = $batch.GetResult(2)
        Assert-That ($failure -is [IO.EndOfStreamException] -and $first.TotalObjects -gt 3600 -and [ResultText]::Of($last) -ceq $single['Dense.hprof']) '壊れたダンプのエラーは、そのダンプだけに出る'
    }
    finally { $batch.Dispose() }

    # Stopped at once: every job ends and no file stays open
    $batch = New-Object JavaHeapDumpTool.HprofBatch((New-Object JavaHeapDumpTool.AnalysisOptions))
    foreach ($name in $names) { $batch.Add((Join-Path $work $name), 'After', $name) }
    $batch.Start()
    $batch.Dispose()
    foreach ($name in $names) { [IO.File]::Delete((Join-Path $work $name)) }
    Assert-That (@($names | Where-Object { [IO.File]::Exists((Join-Path $work $_)) }).Count -eq 0) '中断すると全件が終了し、入力ファイルを開いたままにしない'
    Write-Host "Object graph regressions: $script:passed PASS" -ForegroundColor Green
}
finally { Remove-Item -LiteralPath $work -Recurse -Force }
