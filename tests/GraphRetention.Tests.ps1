#Requires -Version 5.1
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

# Byte-level fixture: ordinary strong fields, a hidden/inherited weak referent,
# and primitive leaves reached by objects, statics, arrays or directly by a GC root.
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

public static class RetentionGraphFixture
{
    private static void U2(BinaryWriter w, int v) { w.Write((byte)(v >> 8)); w.Write((byte)v); }
    private static void U4(BinaryWriter w, int v) { U2(w, v >> 16); U2(w, v); }
    private static void Id(BinaryWriter w, int v) { U4(w, 0); U4(w, v); }

    private static void Record(BinaryWriter w, byte tag, Action<BinaryWriter> body)
    {
        using (var buffer = new MemoryStream())
        using (var sub = new BinaryWriter(buffer))
        {
            body(sub);
            w.Write(tag);
            U4(w, 0);
            U4(w, (int)buffer.Length);
            w.Write(buffer.ToArray());
        }
    }

    private static void ClassDump(BinaryWriter w, int cls, int parent, int staticName,
        int staticTarget, params int[] fields)
    {
        w.Write((byte)0x20);
        Id(w, cls);
        U4(w, 0);
        Id(w, parent);
        for (int i = 0; i < 5; i++) Id(w, 0);
        U4(w, 8 * fields.Length);
        U2(w, 0);
        U2(w, staticName == 0 ? 0 : 1);
        if (staticName != 0) { Id(w, staticName); w.Write((byte)2); Id(w, staticTarget); }
        U2(w, fields.Length);
        foreach (int name in fields) { Id(w, name); w.Write((byte)2); }
    }

    private static void Instance(BinaryWriter w, int id, int cls, params int[] fields)
    {
        w.Write((byte)0x21);
        Id(w, id);
        U4(w, 0);
        Id(w, cls);
        U4(w, 8 * fields.Length);
        foreach (int field in fields) Id(w, field);
    }

    public static void Write(string path)
    {
        string[] classes = {
            "java/lang/Object", "java/lang/ref/Reference", "java/lang/ref/WeakReference",
            "fixture/ShadowReference", "fixture/WeakOnly", "fixture/StrongShadow",
            "fixture/WeakShadow", "fixture/HolderA", "fixture/HolderB", "[Ljava/lang/Object;",
            "fixture/Same", "fixture/Same"
        };
        string[] fields = { "referent", "shared", "unique", "alias", "directRoot", "staticShared", "byObjectArray" };
        using (var w = new BinaryWriter(File.Create(path)))
        {
            w.Write(Encoding.ASCII.GetBytes("JAVA PROFILE 1.0.2\0"));
            U4(w, 8);
            Id(w, 1200000000);
            for (int i = 0; i < classes.Length; i++)
            {
                Record(w, 0x01, sub => { Id(sub, 10 + i); sub.Write(Encoding.UTF8.GetBytes(classes[i])); });
                Record(w, 0x02, sub => { U4(sub, 1 + i); Id(sub, 100 + i); U4(sub, 0); Id(sub, 10 + i); });
            }
            for (int i = 0; i < fields.Length; i++)
                Record(w, 0x01, sub => { Id(sub, 40 + i); sub.Write(Encoding.UTF8.GetBytes(fields[i])); });
            Record(w, 0x1C, sub =>
            {
                foreach (int id in new[] { 200, 201, 202, 203, 204, 205, 206, 402 })
                    { sub.Write((byte)0xFF); Id(sub, id); }
                ClassDump(sub, 100, 0, 0, 0);
                ClassDump(sub, 101, 100, 0, 0, 40);
                ClassDump(sub, 102, 101, 0, 0);
                ClassDump(sub, 103, 102, 0, 0, 40);
                ClassDump(sub, 104, 100, 0, 0);
                ClassDump(sub, 105, 100, 0, 0);
                ClassDump(sub, 106, 100, 0, 0);
                ClassDump(sub, 107, 100, 45, 403, 41, 42, 43, 44, 46);
                ClassDump(sub, 108, 100, 0, 0, 41, 45);
                ClassDump(sub, 109, 100, 0, 0);
                // The first instance dominates the second instance of a distinct class with the same name.
                ClassDump(sub, 110, 100, 0, 0, 41);
                ClassDump(sub, 111, 100, 0, 0);
                Instance(sub, 206, 110, 207);
                Instance(sub, 207, 111);
                Instance(sub, 200, 102, 300);
                Instance(sub, 201, 103, 301, 302); // nearest referent is strong; inherited referent is not
                Instance(sub, 202, 107, 400, 401, 401, 402, 404);
                Instance(sub, 203, 108, 400, 403);
                Instance(sub, 205, 102, 406); // weak reference to a primitive leaf
                Instance(sub, 300, 104);
                Instance(sub, 301, 105);
                Instance(sub, 302, 106);
                sub.Write((byte)0x22);
                Id(sub, 204);
                U4(sub, 0);
                U4(sub, 2);
                Id(sub, 109);
                Id(sub, 404);
                Id(sub, 405);
                for (int id = 400; id <= 406; id++)
                {
                    sub.Write((byte)0x23);
                    Id(sub, id);
                    U4(sub, 0);
                    U4(sub, 1024);
                    sub.Write((byte)8);
                    sub.Write(new byte[1024]);
                }
            });
            Record(w, 0x2C, sub => {});
        }
    }
}
'@

function Assert-Equal {
    param($Expected, $Actual, [string]$Message)
    if ($Expected -cne $Actual) { throw ("${Message}: expected={0}; actual={1}" -f $Expected, $Actual) }
}

$fixture = Join-Path ([IO.Path]::GetTempPath()) ("heap-graph-" + [guid]::NewGuid().ToString('N') + '.hprof')
try {
    [RetentionGraphFixture]::Write($fixture)
    $results = @{}
    foreach ($mode in @('Full', 'Pruned')) {
        $options = New-Object JavaHeapDumpTool.AnalysisOptions
        $options.Mode = $mode
        $analyzer = New-Object JavaHeapDumpTool.HprofAnalyzer($options)
        $results[$mode] = $analyzer.Analyze($fixture, 'After', $mode)
        $h = $results[$mode]
        $classes = @{}
        foreach ($stat in $h.ClassStats) { $classes[$stat.ClassName] = $stat }
        # Class mirrors remain rooted; the 16-byte instance must not contribute.
        $snap = [JavaHeapDumpTool.HistogramParser]::FromHprofResult($h)
        $same = $snap.Classes['fixture.Same']
        Assert-Equal 72 $same.Bytes "$mode two class objects and two instances"
        Assert-Equal 72 $same.RetainedBytes "$mode retained size of same-name classes excludes nested subtrees"
        $snapshots = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
        $snapshots.Add($snap)
        $report = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($snapshots, $null)
        $row = $report.TimeSeriesRows | Where-Object { $_.ClassName -eq 'fixture.Same' }
        Assert-Equal 72 $row.LatestRetainedBytes "$mode leak scoring uses the merged retained size"

        Assert-Equal ($classes['fixture.WeakOnly'].ShallowBytes - 16) $classes['fixture.WeakOnly'].RetainedBytes "$mode weak-only retained bytes"
        Assert-Equal ($classes['fixture.WeakShadow'].ShallowBytes - 16) $classes['fixture.WeakShadow'].RetainedBytes "$mode inherited weak retained bytes"
        Assert-Equal $false $h.ClassSampleGcRootPaths.ContainsKey('fixture.WeakOnly') "$mode weak-only GC root path"
        Assert-Equal $true $h.ClassSampleGcRootPaths.ContainsKey('fixture.StrongShadow') "$mode strong shadow GC root path"
        Assert-Equal ($classes['fixture.HolderA'].ShallowBytes + 1040) $classes['fixture.HolderA'].RetainedBytes "$mode HolderA retains only one exclusive array"
        Assert-Equal $classes['fixture.HolderB'].ShallowBytes $classes['fixture.HolderB'].RetainedBytes "$mode HolderB retains no shared arrays"
    }
    Assert-Equal $results.Full.UnreachableObjects $results.Pruned.UnreachableObjects 'Pruned counts weak-only objects and arrays as unreachable'
    Assert-Equal $results.Full.UnreachableShallowBytes $results.Pruned.UnreachableShallowBytes 'Pruned preserves known unreachable bytes'
    Assert-Equal 3 ($results.Full.ReachableObjects - $results.Pruned.ReachableObjects) 'Pruned reports shared leaf reachability as unknown'
    Assert-Equal (3 * 1040) ($results.Full.ReachableShallowBytes - $results.Pruned.ReachableShallowBytes) 'Pruned separately counts directly rooted/unique leaves'
    Assert-Equal $true ([string]::Join(' ', $results.Pruned.Warnings) -like '*下限推計*') 'Pruned warns about omitted shared arrays'
    Write-Host 'Graph retention regressions: PASS (Full and Pruned)' -ForegroundColor Green
}
finally {
    if (Test-Path -LiteralPath $fixture) { Remove-Item -LiteralPath $fixture -Force }
}
