#Requires -Version 5.1
# Figures for MAT and jhat, and the comparison of what a suspect holds in each dump.
# Needs neither Java, Eclipse MAT nor Excel: the dumps are small HPROF files written here.
# With a JDK (8 or later) the collections of a real JVM are compared as well.
param([string]$JavaHome = '')
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$mod = Join-Path $repo 'src/powershell'
Import-Module (Join-Path $mod 'EngineLoader.psm1') -Force
$dive = Import-Module (Join-Path $mod 'SuspectDeepDive.psm1') -Force -PassThru
Initialize-HeapDumpEngine -CoreSourceDir (Join-Path $repo 'src/core')
$com = Import-Module (Join-Path $mod 'ExcelComReport.psm1') -Force -PassThru
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Check($Pass, $Description) {
    if (-not $Pass) { throw "FAIL: $Description" }
    Write-Host "PASS: $Description"
}

# The heap of a small shop: static maps, a list, plain fields and objects with values.
Add-Type -Language CSharp -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

public sealed class ShopHeap
{
    private const byte Reference = 2, Bool = 4, Byte = 8, Int = 10;
    private readonly MemoryStream _heap = new MemoryStream();
    private readonly Dictionary<string, long> _names = new Dictionary<string, long>();
    private readonly List<string> _classNames = new List<string>();
    private readonly Dictionary<string, long> _classes = new Dictionary<string, long>();
    private long _next = 0x10000;

    private static void Put(Stream s, long value, int bytes)
    {
        for (int i = bytes - 1; i >= 0; i--) s.WriteByte((byte)(value >> (8 * i)));
    }

    private long Name(string text)
    {
        long id;
        if (!_names.TryGetValue(text, out id)) _names.Add(text, id = _names.Count + 1);
        return id;
    }

    // fields: "name:L" (reference), "name:I" or "name:Z"; statics the same, with their values.
    private long Class(string name, long parent, string fields, string statics, params long[] values)
    {
        long id = _next += 16;
        _classNames.Add(name);
        _classes.Add(name, id);
        string[] own = fields.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
        string[] shared = statics.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
        Put(_heap, 0x05, 1); Put(_heap, id, 8);
        Put(_heap, 0x20, 1); Put(_heap, id, 8); Put(_heap, 0, 4); Put(_heap, parent, 8);
        for (int i = 0; i < 5; i++) Put(_heap, 0, 8);
        int size = 0;
        foreach (string f in own) size += Size(f);
        Put(_heap, size, 4); Put(_heap, 0, 2); Put(_heap, shared.Length, 2);
        for (int i = 0; i < shared.Length; i++)
        {
            Put(_heap, Name(shared[i].Split(':')[0]), 8); Put(_heap, Type(shared[i]), 1); Put(_heap, values[i], Size(shared[i]));
        }
        Put(_heap, own.Length, 2);
        foreach (string f in own) { Put(_heap, Name(f.Split(':')[0]), 8); Put(_heap, Type(f), 1); }
        return id;
    }

    private static byte Type(string field) { char c = field[field.Length - 1]; return c == 'L' ? Reference : c == 'I' ? Int : c == 'B' ? Byte : Bool; }
    private static int Size(string field) { byte t = Type(field); return t == Reference ? 8 : t == Int ? 4 : 1; }

    private long Object(string className, string layout, params long[] values)
    {
        long id = _next += 16;
        int size = 0;
        foreach (char c in layout) size += Size(":" + c);
        Put(_heap, 0x21, 1); Put(_heap, id, 8); Put(_heap, 0, 4); Put(_heap, _classes[className], 8); Put(_heap, size, 4);
        for (int i = 0; i < layout.Length; i++) Put(_heap, values[i], Size(":" + layout[i]));
        return id;
    }

    private long Bytes(byte[] data)
    {
        long id = _next += 16;
        Put(_heap, 0x23, 1); Put(_heap, id, 8); Put(_heap, 0, 4); Put(_heap, data.Length, 4); Put(_heap, Byte, 1);
        _heap.Write(data, 0, data.Length);
        return id;
    }

    private long Array(string className, long[] items)
    {
        long id = _next += 16;
        Put(_heap, 0x22, 1); Put(_heap, id, 8); Put(_heap, 0, 4); Put(_heap, items.Length, 4); Put(_heap, _classes[className], 8);
        foreach (long item in items) Put(_heap, item, 8);
        return id;
    }

    private long Text(string value)
    {
        return Object("java.lang.String", "LB", Bytes(Encoding.ASCII.GetBytes(value)), 0);
    }

    private long Map(List<long[]> entries)
    {
        long[] table = new long[16];
        for (int i = 0; i < entries.Count; i++)
        {
            int slot = i % table.Length;
            table[slot] = Object("java.util.HashMap$Node", "ILLL", slot, entries[i][0], entries[i][1], table[slot]);
        }
        return Object("java.util.HashMap", "LI", Array("java.util.HashMap$Node[]", table), entries.Count);
    }

    // orders: "id|status|bytes"; tokens: "user|token"
    public static void Write(string path, string[] orders, string[] tokens, int limit, long epochMs)
    {
        ShopHeap h = new ShopHeap();
        long root = h.Class("java.lang.Object", 0, "", "");
        h.Class("java.lang.String", root, "value:L coder:B", "");
        h.Class("byte[]", root, "", "");
        h.Class("java.util.HashMap", root, "table:L size:I", "");
        h.Class("java.util.HashMap$Node", root, "hash:I key:L value:L next:L", "");
        h.Class("java.util.HashMap$Node[]", root, "", "");
        h.Class("com.example.shop.Order", root, "id:L status:L paid:Z payload:L", "");
        List<long[]> orderEntries = new List<long[]>(), tokenEntries = new List<long[]>();
        foreach (string order in orders)
        {
            string[] p = order.Split('|');
            long key = h.Text(p[0]);
            orderEntries.Add(new long[] { key, h.Object("com.example.shop.Order", "LLZL", key, h.Text(p[1]), p[1] == "NEW" ? 0 : 1, h.Bytes(new byte[int.Parse(p[2])])) });
        }
        foreach (string token in tokens) tokenEntries.Add(new long[] { h.Text(token.Split('|')[0]), h.Text(token.Split('|')[1]) });
        h.Class("com.example.shop.OrderCache", root, "", "ORDERS:L TOKENS:L LIMIT:I", h.Map(orderEntries), h.Map(tokenEntries), limit);
        h.Save(path, epochMs);
    }

    private static string Internal(string name)
    {
        if (name == "byte[]") return "[B";
        return name.EndsWith("[]") ? "[L" + name.Substring(0, name.Length - 2).Replace('.', '/') + ";" : name.Replace('.', '/');
    }

    private void Save(string path, long epochMs)
    {
        using (FileStream f = File.Create(path))
        {
            byte[] head = Encoding.ASCII.GetBytes("JAVA PROFILE 1.0.2\0");
            f.Write(head, 0, head.Length); Put(f, 8, 4); Put(f, epochMs, 8);
            foreach (string name in _classNames) Name(Internal(name));
            foreach (KeyValuePair<string, long> n in _names)
            {
                byte[] text = Encoding.UTF8.GetBytes(n.Key);
                Put(f, 0x01, 1); Put(f, 0, 4); Put(f, text.Length + 8, 4); Put(f, n.Value, 8); f.Write(text, 0, text.Length);
            }
            for (int i = 0; i < _classNames.Count; i++)
            {
                Put(f, 0x02, 1); Put(f, 0, 4); Put(f, 24, 4); Put(f, i + 1, 4); Put(f, _classes[_classNames[i]], 8); Put(f, 0, 4); Put(f, _names[Internal(_classNames[i])], 8);
            }
            Put(f, 0x0C, 1); Put(f, 0, 4); Put(f, _heap.Length, 4);
            _heap.WriteTo(f);
        }
    }
}
'@

function Read-Parts([string]$Path) {
    $parts = @{}
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($entry in $zip.Entries) {
            $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
            try { $parts[$entry.FullName] = $reader.ReadToEnd() } finally { $reader.Dispose() }
        }
    } finally { $zip.Dispose() }
    return $parts
}

function Get-SheetNames($Parts) { return @(([xml]$Parts['xl/workbook.xml']).workbook.sheets.sheet | ForEach-Object { $_.name }) }

# Cell reference -> text of one worksheet.
function Read-Cells($Parts, [string]$Sheet) {
    $cells = @{}
    $number = [Array]::IndexOf([string[]](Get-SheetNames $Parts), $Sheet) + 1
    $xml = [xml]$Parts["xl/worksheets/sheet$number.xml"]
    foreach ($cell in $xml.SelectNodes("//*[local-name()='c']")) { if ($cell.InnerText -ne '') { $cells[$cell.r] = $cell.InnerText } }
    return $cells
}

function New-MatZip([string]$Path, $Pages) {
    $zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($name in $Pages.Keys) {
            $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open())
            try { $writer.Write($Pages[$name]) } finally { $writer.Dispose() }
        }
    } finally { $zip.Dispose() }
    return $Path
}

# One table row as MAT 1.17 writes it: the branches of the tree stand in front of the icon.
function New-MatRow([string]$Branch, [string]$Field, [string]$Object, [string]$Root, $Numbers) {
    $name = $(if ($Field) { "<strong>$Field</strong> " }) + '<a href="mat://object/0xe0">' + $Object + '</a>' + $(if ($Root) { " <strong>$Root</strong>" })
    return "<tr><td>$Branch<img src=""i.gif"" alt=""""><ul><li>$name</li></ul></td>" + (@($Numbers | ForEach-Object { "<td align=""right"">$_</td>" }) -join '') + '</tr>'
}

function New-Report($Dumps, $MatZips) {
    $snapshots = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
    foreach ($phase in @('Before', 'During', 'After' | Where-Object { $Dumps.Contains($_) })) {
        $options = New-Object JavaHeapDumpTool.AnalysisOptions
        $options.AppPackagePrefixes = [string[]]@('com.example.')
        $result = (New-Object JavaHeapDumpTool.HprofAnalyzer($options)).Analyze($Dumps[$phase], $phase, $phase)
        $snapshot = [JavaHeapDumpTool.HistogramParser]::FromHprofResult($result)
        $snapshot.SequenceOrder = $snapshots.Count + 1
        $snapshots.Add($snapshot)
    }
    $report = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($snapshots, (New-Object JavaHeapDumpTool.ScoringOptions))
    if ($MatZips) {
        $report.EclipseMatResult = [JavaHeapDumpTool.EclipseMatReportParser]::BuildComparison('', '', 'before.hprof', 'after.hprof',
            $MatZips.BeforeOverview, '', '', $MatZips.AfterOverview, $MatZips.AfterSuspects, '', '', '', 1)
    }
    return $report
}

$dir = Join-Path ([IO.Path]::GetTempPath()) ('heap figures ' + [Guid]::NewGuid().ToString('N'))
# A temporary folder of its own shows whether anything is left behind.
$temp = Join-Path $dir 'temp'
[void][IO.Directory]::CreateDirectory($temp)
$previous = @{}
foreach ($name in 'TEMP', 'TMP', 'TMPDIR') {
    $previous[$name] = [Environment]::GetEnvironmentVariable($name)
    [Environment]::SetEnvironmentVariable($name, $temp)
}
try {
    $secret = 'k7Qm2xV9pLr4TzW8'
    $start = [long]([DateTimeOffset]'2026-12-01T10:00:00Z').ToUnixTimeMilliseconds()
    $dumps = [ordered]@{}
    foreach ($phase in 'Before', 'During', 'After') { $dumps[$phase] = Join-Path $dir "$phase.hprof" }
    [ShopHeap]::Write($dumps.Before, @('A-1|NEW|100', 'A-2|NEW|100', 'A-3|NEW|100'), @(), 10, $start)
    [ShopHeap]::Write($dumps.During, @('A-1|NEW|100', 'A-2|NEW|100', 'D-1|NEW|40000', 'D-2|NEW|40000'), @(), 10, $start + 600000)
    [ShopHeap]::Write($dumps.After, @('A-1|NEW|100', 'A-2|SHIPPED|100', 'D-1|NEW|40000', 'B-1|NEW|40000', 'B-2|NEW|40000'), @("taro|$secret"), 50, $start + 1200000)

    # ----- What MAT says about the suspect -----
    $overview = { param($Heap, $Objects) "<html><table><tr><td>Used heap dump</td><td>$Heap</td></tr><tr><td>Number of objects</td><td>$Objects</td></tr></table></html>" }
    $path = '<h5>Shortest Paths To the Accumulation Point</h5><table><thead><tr><th>Class Name</th><th>Shallow Heap</th><th>Retained Heap</th></tr></thead><tbody class="tree">' +
        (New-MatRow '' '' 'java.util.HashMap$Node[16] @ 0xe1' '' @('144', '120,900')) +
        (New-MatRow '\' 'table' 'java.util.HashMap @ 0xe2' '' @('48', '121,000')) +
        (New-MatRow '.\' 'ORDERS' 'class com.example.shop.OrderCache @ 0xe3' '' @('20', '121,400')) +
        (New-MatRow '..+' '[3]' 'java.lang.Object[10] @ 0xe4' '' @('56', '122,000')) +
        (New-MatRow '...\' 'elementData' 'java.util.ArrayList @ 0xe5' '' @('24', '122,100')) +
        (New-MatRow '....\' 'classes' 'jdk.internal.loader.ClassLoaders$AppClassLoader @ 0xe6' 'System Class' @('96', '122,400')) +
        (New-MatRow '..+' '&lt;class&gt;' 'com.example.shop.Helper @ 0xe7' '' @('16', '16')) +
        '<tr class="totals"><td>..\<img src="i.gif" alt=""><ul><li>Total: 2 entries</li></ul></td><td></td><td></td></tr></tbody></table>'
    $classes = '<h5>All Accumulated Objects by Class</h5><table><thead><tr><th>Class Name</th><th>Objects</th><th>Shallow Heap</th></tr></thead><tbody>' +
        '<tr><td><img src="i.gif" alt=""><a href="#">byte[]</a><br><a href="#">First 10 of 15 objects</a></td><td>15</td><td>120,400</td></tr>' +
        '<tr><td><img src="i.gif" alt=""><a href="#">com.example.shop.Order</a><br><a href="#">All 5 objects</a></td><td>5</td><td>160</td></tr>' +
        '<tr class="totals"><td><ul><li>Total: 2 entries</li></ul></td><td>20</td><td>120,560</td></tr></tbody></table>'
    $text = '<p>The class <strong><q>com.example.shop.OrderCache</q></strong>, loaded by <strong><q>app</q></strong>, occupies <strong>121,400 (80.93%)</strong> bytes.'
    $mat = @{
        BeforeOverview = New-MatZip (Join-Path $dir 'bo.zip') @{ 'index.html' = & $overview '2.0 KB' '30' }
        AfterOverview  = New-MatZip (Join-Path $dir 'ao.zip') @{ 'index.html' = & $overview '146.5 KB' '60' }
        AfterSuspects  = New-MatZip (Join-Path $dir 'as.zip') @{
            'index.html' = "<html><h3>Problem Suspect 1</h3><div>$text</div></html>"
            'pages/1.html' = "<html><head><title>Problem Suspect 1</title></head><body>$text$path$classes</body></html>"
        }
    }
    $pair = [ordered]@{ Before = $dumps.Before; After = $dumps.After }
    $report = New-Report $pair $mat
    $suspect = $report.EclipseMatResult.SuspectDetails[0]
    Check ($suspect.HolderKind -eq 'static' -and $suspect.HolderClass -eq 'com.example.shop.OrderCache' -and $suspect.HolderMember -eq 'ORDERS') 'MAT names the static field that holds the accumulated data'
    Check ($suspect.Path.Count -eq 6 -and $suspect.Path[0].DisplayName -eq 'java.util.HashMap$Node[16]' -and $suspect.Path[5].GcRoot -eq 'System Class' -and
        $suspect.Path[3].OtherReferrers -eq 1 -and $suspect.Path[2].RetainedBytes -eq 121400) 'the path from the accumulation point to the GC root is read in order'
    Check ($suspect.Classes.Count -eq 2 -and $suspect.Classes[0].Objects -eq 15 -and $suspect.Classes[0].ShallowBytes -eq 120400) 'the accumulated classes are read without their total'

    # ----- What the holder contains before and after -----
    $deep = Invoke-SuspectDeepDive -Report $report
    $target = $deep.Targets[0]
    $states = $target.States
    Check ($target.Title -eq 'OrderCache.ORDERS' -and $target.Outcome -eq '増えたまま残存' -and $null -eq $states[1]) 'the suspect of MAT comes first, and a dump that was not taken stays unknown'
    Check ($states[0].Count -eq 3 -and $states[2].Count -eq 5 -and $states[2].Added -eq 3 -and $states[2].Removed -eq 1 -and
        $states[2].Bytes -gt $states[0].Bytes + 120000) 'items are matched by their key: 3 added, 1 removed'
    $sample = @{}
    foreach ($row in $target.Samples) { $sample[$row.Name] = $row }
    Check ($sample['A-2'].Status -match '値が変化' -and $sample['A-2'].Values[0] -match 'status = "NEW"' -and $sample['A-2'].Values[0] -match 'paid = false' -and
        $sample['A-2'].Values[2] -match 'status = "SHIPPED"' -and $sample['A-2'].Values[2] -match 'paid = true') 'the values set in an item are shown for both dumps'
    Check ($sample['A-3'].Status -match '消失' -and -not $sample['A-3'].Values[2] -and $sample['B-1'].Status -match 'After で新規' -and -not $sample['B-1'].Values[0]) 'removed and new items are told apart'
    $limit = @($target.Fields | Where-Object { $_.Name -eq 'LIMIT' })[0]
    Check ($limit.Status -eq '変化' -and $limit.Values[0] -eq '10' -and $limit.Values[2] -eq '50') 'other fields of the holder are compared as well'
    Check (@($target.Types | Where-Object { $_.ClassName -eq 'com.example.shop.Order' })[0].Objects[2] -eq 5) 'the contents are counted by class'
    Check (@($deep.Targets | Where-Object { $_.Member -like '<*' }).Count -eq 0) 'fields of the JVM are no suspects'

    $series = Invoke-SuspectDeepDive -Report (New-Report $dumps $mat)
    $states = $series.Targets[0].States
    Check ($states[1].Count -eq 4 -and $states[1].Added -eq 2 -and $states[1].Removed -eq 1 -and $states[2].Added -eq 2 -and $states[2].Removed -eq 1 -and
        ((@($states[2].Groups | Sort-Object Origin | ForEach-Object { $_.Count }) -join ',') -eq '2,1,2')) 'three dumps: the items of the last one are split by the dump they first appeared in'

    $zipped = [ordered]@{}
    foreach ($phase in 'Before', 'After') {
        $zipped[$phase] = Join-Path $dir "$phase.hprof.gz"
        $gzip = [IO.Compression.GZipStream]::new([IO.File]::Create($zipped[$phase]), [IO.Compression.CompressionMode]::Compress)
        try { $bytes = [IO.File]::ReadAllBytes($dumps[$phase]); $gzip.Write($bytes, 0, $bytes.Length) } finally { $gzip.Dispose() }
    }
    $files = { @([IO.Directory]::GetFileSystemEntries($temp) | Sort-Object) -join ',' }
    $kept = & $files
    $packed = Invoke-SuspectDeepDive -Report (New-Report $zipped $mat)
    Check ($packed.Targets[0].Headline -eq $target.Headline -and $packed.Files[2] -eq 'After.hprof.gz' -and (& $files) -eq $kept) 'compressed dumps give the same result and leave no temporary files'

    # ----- The report -----
    $jhat = @{}
    foreach ($phase in 'Before', 'After') {
        $snapshot = New-Object JavaHeapDumpTool.SnapshotData
        $snapshot.Phase = $phase; $snapshot.FileName = "$phase.hprof"
        $rows = if ($phase -eq 'Before') { 'com.example.shop.Order|3|75|25', 'byte[]|9|400|100' } else { 'com.example.shop.Order|5|125|25', 'byte[]|17|120500|40000' }
        $sum = @(0, 0); foreach ($row in $rows) { $sum[0] += [long]$row.Split('|')[1]; $sum[1] += [long]$row.Split('|')[2] }
        $snapshot.TotalInstances = $sum[0]
        $tsv = Join-Path $dir "$phase.tsv"
        [IO.File]::WriteAllText($tsv, ((@("JHAT1|2|7|$($rows.Count)") + $rows) -join "`n").Replace('|', "`t") + "`n")
        $jhat[$phase] = [JavaHeapDumpTool.JhatSnapshot]::Read($tsv, $snapshot)
    }
    $report.JhatResult = [JavaHeapDumpTool.JhatComparison]::Build($jhat.Before, $jhat.After, 'test', 10)
    $report.SuspectDeepDive = $deep
    $xlsx = Join-Path $dir 'report.xlsx'
    [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($report, $xlsx, 'Meiryo UI', $true)
    $parts = Read-Parts $xlsx
    $names = Get-SheetNames $parts
    Check (($names[9..13] -join ',') -eq '10_Eclipse_MAT分析結果,java8_jhat分析結果,MAT図解,jhat図解,容疑対象_前後比較図' -and $names.Count -eq 14) 'the figure sheets follow the numbered sheets'
    foreach ($name in $parts.Keys) { if ($name -match '\.(xml|rels)$') { [void][xml]$parts[$name] } }
    Check ([JavaHeapDumpTool.FigureReportBuilder]::Note($report) -match '容疑対象_前後比較図.*前後で比較') 'the summary can point to the figures'

    $drawing = @{}
    foreach ($i in 12..14) {
        $rel = ([xml]$parts["xl/worksheets/_rels/sheet$i.xml.rels"]).Relationships.Relationship.Target
        $drawing[$names[$i - 1]] = [xml]$parts['xl/' + $rel.Replace('../', '')]
    }
    $shapes = { param($Sheet) @($drawing[$Sheet].SelectNodes("//*[local-name()='sp']") | ForEach-Object { @($_.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join '' }) }
    $figure = (& $shapes '容疑対象_前後比較図') -join '|'
    Check ($figure -match '3 件' -and $figure -match '5 件' -and $figure -match 'まだ入っていません' -and $figure -match 'status = "NEW"' -and $figure -match 'status = "SHIPPED"' -and
        $figure -match '値が変わったもの 1 件' -and $figure -match 'B-1') 'the picture shows the contents of both dumps side by side, with an item that changed'
    $route = (& $shapes 'MAT図解') -join '|'
    Check ($route -match 'OrderCache' -and $route -match 'ORDERS' -and $route -match 'GC Root' -and $route -match '蓄積点') 'the picture of MAT shows the way from the GC root to the data'
    foreach ($xml in $drawing.Values) {
        $ids = @($xml.SelectNodes("//*[local-name()='cNvPr']") | ForEach-Object { $_.id })
        if (@($ids | Sort-Object -Unique).Count -ne $ids.Count) { throw 'FAIL: duplicate shape id' }
        foreach ($anchor in $xml.SelectNodes("//*[local-name()='twoCellAnchor']")) {
            $at = @($anchor.SelectNodes("*[local-name()='from' or local-name()='to']/*[local-name()='col' or local-name()='row']") | ForEach-Object { [int]$_.InnerText })
            if ($at[0] -ge $at[2] -or $at[1] -ge $at[3] -or $at[2] -gt 56) { throw "FAIL: figure outside the sheet: $($at -join ',')" }
        }
        $figures = $xml.SelectNodes("//*[local-name()='cNvPr'][../parent::*[local-name()='grpSp' or local-name()='graphicFrame']]")
        if ($figures.Count -eq 0 -or @($figures | Where-Object { -not $_.GetAttribute('descr') }).Count -gt 0) { throw 'FAIL: a figure has no description' }
    }
    Check $true 'every figure lies on its sheet, has its own number and is described in words'

    # The values stored in a chart are those of the cells that it refers to.
    $compared = 0
    foreach ($name in $parts.Keys) {
        if ($name -notmatch '^xl/charts/chart\d+\.xml$') { continue }
        foreach ($cache in ([xml]$parts[$name]).SelectNodes("//*[local-name()='numRef' or local-name()='strRef']")) {
            $formula = $cache.SelectSingleNode("*[local-name()='f']").InnerText
            if ($formula -notmatch "^'(MAT図解|jhat図解|容疑対象_前後比較図)'!\`$([A-Z]+)\`$(\d+):\`$[A-Z]+\`$(\d+)$") { continue }
            $sheet = $Matches[1]; $column = $Matches[2]; $first = [int]$Matches[3]; $last = [int]$Matches[4]
            $cells = Read-Cells $parts $sheet
            $points = @{}
            foreach ($point in $cache.SelectNodes(".//*[local-name()='pt']")) { $points[$first + [int]$point.idx] = $point.InnerText }
            foreach ($row in $first..$last) {
                $cell = $cells["$column$row"]
                $number = 0.0
                if ($cache.LocalName -eq 'strRef') { $same = $points[$row] -ceq $cell }
                # What a dump did not measure is no zero: neither the cell nor the chart has a number.
                elseif (-not [double]::TryParse($cell, 'Float', [Globalization.CultureInfo]::InvariantCulture, [ref]$number)) { $same = -not $points.ContainsKey($row) }
                else { $same = [Math]::Abs([double]$points[$row] - $number) -lt 1e-6 }
                if (-not $same) { throw "FAIL: ${formula}: row $row shows '$($points[$row])' instead of '$cell'" }
                $compared++
            }
        }
    }
    Check ($compared -ge 20) 'the charts show the numbers of their tables'

    $targets = Read-Cells $parts '容疑対象_前後比較図'
    $links = @(foreach ($i in 12, 14) { ([xml]$parts["xl/worksheets/sheet$i.xml"]).SelectNodes("//*[local-name()='hyperlink']") | ForEach-Object { $_.location } })
    $wrong = @($links | Where-Object { $_ -notmatch "^'容疑対象_前後比較図'!(A\d+)$" -or $targets[$Matches[1]] -notlike '容疑*' })
    Check ($links.Count -eq $deep.Targets.Count + 1 -and $wrong.Count -eq 0) 'the links lead to the start of a suspect'

    $plain = Join-Path $dir 'plain.xlsx'
    [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($report, $plain, 'Meiryo UI', $false)
    Check ((Get-SheetNames (Read-Parts $plain)).Count -eq 11) 'no figure sheets without charts'

    # ----- Data that must not be shown -----
    Check (@($parts.Values | Where-Object { $_.Contains($secret) }).Count -eq 0) 'a token is not written into the report'
    $tokens = @($deep.Targets[0].Fields | Where-Object { $_.Name -eq 'TOKENS' })[0]
    Check ($tokens.Status -eq '変化' -and $tokens.Values[2] -eq 'HashMap(1件)') 'a field that is named like a secret shows only the number of its entries'
    $report.SuspectDeepDive = Invoke-SuspectDeepDive -Report $report -HideValues
    $hidden = Join-Path $dir 'hidden.xlsx'
    [JavaHeapDumpTool.FigureReportBuilder]::Save($report, $hidden, 'Meiryo UI')
    $all = @((Read-Parts $hidden).Values) -join ''
    Check ($report.SuspectDeepDive.Targets[0].States[2].Count -eq 5 -and $all -notmatch 'SHIPPED|A-1|B-1' -and $all -match '文字') 'hidden values leave the counts and types only'

    # A map that is named like a secret keeps its contents to itself, whatever they look like.
    $vault = Join-Path $dir 'vault.hprof'
    [ShopHeap]::Write($vault, @('A-1|NEW|100'), @(1..150 | ForEach-Object { "user$_|pw-$_" }), 10, $start + 1800000)
    $guarded = New-Report ([ordered]@{ Before = $dumps.Before; After = $vault }) $mat
    $guarded.SuspectDeepDive = Invoke-SuspectDeepDive -Report $guarded
    $target = @($guarded.SuspectDeepDive.Targets | Where-Object { $_.Member -eq 'TOKENS' })[0]
    [JavaHeapDumpTool.FigureReportBuilder]::Save($guarded, $hidden, 'Meiryo UI')
    $all = @((Read-Parts $hidden).Values) -join ''
    Check ($target.States[2].Added -eq 150 -and $target.Samples.Count -gt 0 -and ($target.Notes -join '') -match '機密' -and $all -notmatch 'user1|pw-1') 'a map of tokens is counted without showing its keys and values'

    # A mistyped setting must not show values that were meant to be hidden.
    $settings = Join-Path $dir 'settings.json'
    [IO.File]::WriteAllText($settings, '{ "report": { "suspectValueDisplay": "hide" } }')
    $message = ''
    try { & (Join-Path $repo 'Analyze-HeapDumps.ps1') -NoDialog -ExcelEngine OpenXml -ConfigPath $settings -AfterFiles $dumps.After -OutputPath (Join-Path $dir 'typo.xlsx') *> $null }
    catch { $message = $_.Exception.Message }
    Check ($message -match 'suspectValueDisplay.*hide' -and -not [IO.File]::Exists((Join-Path $dir 'typo.xlsx'))) 'a mistyped display setting is refused'

    # ----- One dump, and a dump that cannot be read -----
    $single = New-Report ([ordered]@{ After = $dumps.After }) $mat
    $single.SuspectDeepDive = Invoke-SuspectDeepDive -Report $single
    $one = Join-Path $dir 'single.xlsx'
    [JavaHeapDumpTool.FigureReportBuilder]::Save($single, $one, 'Meiryo UI')
    $cells = (Read-Cells (Read-Parts $one) '容疑対象_前後比較図').Values -join '|'
    Check ($single.SuspectDeepDive.Targets[0].Outcome -eq '単一時点' -and $single.SuspectDeepDive.Targets[0].Samples.Count -eq 4 -and
        $cells -notmatch 'Before|During|前後比較|新規|残存|増え') 'a single dump is described without a comparison'

    $broken = New-Report $pair $mat
    $bytes = [IO.File]::ReadAllBytes($dumps.After)
    [IO.File]::WriteAllBytes($dumps.After, $bytes[0..($bytes.Length - 100)])
    $notes = $broken.AnalysisNotes.Count
    $nothing = Invoke-SuspectDeepDive -Report $broken -WarningAction SilentlyContinue
    Check ($null -eq $nothing -and $broken.AnalysisNotes.Count -eq $notes + 1 -and $broken.AnalysisNotes[$notes] -match '比較できませんでした') 'a damaged dump is reported and does not stop the report'
    [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($broken, $one, 'Meiryo UI', $true)
    Check ((Get-SheetNames (Read-Parts $one))[-1] -eq 'MAT図解') 'the other figures are still there'

    # ----- Every kind of collection, as a real JVM stores it -----
    if ($JavaHome) {
        $jvm = [ordered]@{ Before = Join-Path $dir 'jvm/Before.hprof'; After = Join-Path $dir 'jvm/After.hprof' }
        [void][IO.Directory]::CreateDirectory((Join-Path $dir 'jvm'))
        & (Join-Path $JavaHome 'bin/javac') -encoding UTF-8 -d (Join-Path $dir 'jvm') (Join-Path $PSScriptRoot 'java/HeldCollections.java')
        if ($LASTEXITCODE -eq 0) { & (Join-Path $JavaHome 'bin/java') -cp (Join-Path $dir 'jvm') HeldCollections (Join-Path $dir 'jvm') }
        if ($LASTEXITCODE -ne 0) { throw 'FAIL: HeldCollections did not write its dumps' }
        $held = @((Invoke-SuspectDeepDive -Report (New-Report $jvm $null) -MaxTargets 100).Targets | Where-Object { $_.HolderClass -like 'HeldCollections*' })
        $wrong = @($held | Where-Object {
            $now = $_.States[2]
            $_.States[0].Count -ne 10 -or $now.Count -ne 200 -or $now.Added -ne 195 -or $now.Removed -ne 5 -or
                $_.Samples[0].Name -notmatch '^(id=)?ITEM-7$' -or $_.Samples[0].Status -notmatch '値が変化'
        } | ForEach-Object { $_.Title })
        if ($wrong.Count -gt 0) { throw "FAIL: compared incorrectly: $($wrong -join ', ')" }
        Check ($held.Count -eq 32) 'every collection of a real JVM is compared item by item'
    }

    # ----- Excel COM: the same sheets are copied into its workbook -----
    $report.SuspectDeepDive = $deep
    $log = New-Object 'System.Collections.Generic.List[string]'
    function New-Fake($Properties, $Methods) {
        $object = New-Object PSObject -Property $Properties
        foreach ($name in $Methods.Keys) { $object | Add-Member -MemberType ScriptMethod -Name $name -Value $Methods[$name] }
        return $object
    }
    $sheet = New-Fake @{ Name = '01'; Log = $log } @{ Select = { $this.Log.Add('select ' + $this.Name) } }
    $final = New-Fake @{ Name = '10' } @{}
    $target = New-Fake @{ Worksheets = (New-Fake @{ Count = 2; First = $sheet; Last = $final } @{ Item = { param($i) if ($i -eq 1) { $this.First } else { $this.Last } } }) } @{}
    $source = New-Fake @{ Log = $log; Worksheets = (New-Fake @{ Log = $log; Fail = $false } @{ Copy = {
        param($Before, $After)
        if ($this.Fail) { throw 'no room' }
        $this.Log.Add('copy after ' + $After.Name)
    } }) } @{ Close = { param($Save) $this.Log.Add("close $Save") } }
    $excel = New-Fake @{ Workbooks = (New-Fake @{ Log = $log; Source = $source; Path = ''; Sheets = '' } @{ Open = {
        param($Path, $Links, $ReadOnly)
        $this.Path = $Path
        $this.Sheets = (Get-SheetNames (Read-Parts $Path)) -join ','
        $this.Log.Add("open $Links $ReadOnly")
        return $this.Source
    } }) } @{}
    $kept = & $files
    $copy = { param($e, $w, $r) Add-ExcelFigureSheets -Excel $e -Workbook $w -Report $r }
    & $com $copy $excel $target $report
    Check ($excel.Workbooks.Sheets -eq 'MAT図解,jhat図解,容疑対象_前後比較図' -and ($log -join ',') -eq 'open 0 True,copy after 10,select 01,close False') 'Excel copies all figure sheets behind the last sheet'
    Check ($excel.Workbooks.Path.StartsWith($temp) -and (& $files) -eq $kept) 'the copied file is deleted'
    $source.Worksheets.Fail = $true
    $log.Clear()
    $message = ''
    try { & $com $copy $excel $target $report } catch { $message = $_.Exception.Message }
    Check ($message -match 'no room' -and ($log -join ',') -eq 'open 0 True,close False' -and (& $files) -eq $kept) 'a failed copy is closed and deleted, and reported to the caller'
}
finally {
    foreach ($name in $previous.Keys) { [Environment]::SetEnvironmentVariable($name, $previous[$name]) }
    Remove-Item -LiteralPath $dir -Recurse -Force
}
