using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.ExceptionServices;
using System.Threading.Tasks;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // What a suspect holds in each dump, compared item by item.
    // Eclipse MAT and jhat name the suspects. The contents are read from the same HPROF files.
    // =========================================================================

    public sealed class SuspectDeepDiveOptions
    {
        public int MaxTargets { get; set; }
        public bool HideValues { get; set; }
        public int MaxSeconds { get; set; }
        // Items of one collection that are matched between the dumps.
        public int MaxEntries { get; set; }
        public int MaxReachableObjects { get; set; }

        public SuspectDeepDiveOptions()
        {
            MaxTargets = 5;
            MaxSeconds = 600;
            MaxEntries = 1000000;
            MaxReachableObjects = 20000000;
        }
    }

    // One field, or one entry of a small collection, of an example item.
    public sealed class SuspectPart
    {
        public string Name { get; set; }
        public string Value { get; set; }
        public bool Changed { get; set; }        // differs from the previous dump
    }

    // Items that were first seen in the same dump. The example is the same item in every dump.
    public sealed class SuspectContentGroup
    {
        public int Origin { get; set; }          // 0 = Before, 1 = During, 2 = After
        public long Count { get; set; }
        public string Pattern { get; set; }      // the most frequent kind of key
        public int PatternKinds { get; set; }
        public string ExampleKey { get; set; }   // null when an item has no key
        public string ExampleValue { get; set; } // one line; the class name when the parts are listed
        public bool ExampleChanged { get; set; }
        public List<SuspectPart> ExampleParts { get; set; }
        public int HiddenParts { get; set; }
        // Items that stayed: how many were compared with the dump they came from, and how many had another value.
        public long ComparedValues { get; set; }
        public long ChangedValues { get; set; }

        public SuspectContentGroup()
        {
            Pattern = "";
            ExampleParts = new List<SuspectPart>();
        }
    }

    // The contents in one dump.
    public sealed class SuspectSnapshot
    {
        public bool HolderExists { get; set; }   // the class is loaded, the instance or the thread exists
        public string ValueText { get; set; }    // the held object itself: "null", "ConcurrentHashMap", "byte[1,048,576]"
        public bool IsCollection { get; set; }
        public long Count { get; set; }
        public long Capacity { get; set; }       // -1 = not applicable
        public long Objects { get; set; }
        public long Bytes { get; set; }
        public bool SizeTruncated { get; set; }
        internal string SizeText { get { return SuspectDeepDiveResult.Size(Bytes) + (SizeTruncated ? " 以上" : ""); } }
        public long Added { get; set; }          // compared with the previous dump
        public long Removed { get; set; }
        public List<SuspectContentGroup> Groups { get; set; } // empty when the items were not matched

        public SuspectSnapshot()
        {
            ValueText = "";
            Capacity = -1;
            Groups = new List<SuspectContentGroup>();
        }
    }

    public sealed class SuspectPatternRow
    {
        public string Pattern { get; set; }
        public string Example { get; set; }
        public long?[] Counts { get; set; }
    }

    public sealed class SuspectValueRow
    {
        public string Name { get; set; }
        public string Status { get; set; }
        public string[] Values { get; set; }  // null = not measured
        public bool[] Changed { get; set; }   // differs from the previous dump
    }

    public sealed class SuspectTypeRow
    {
        public string ClassName { get; set; }
        public long?[] Objects { get; set; }
        public long?[] Bytes { get; set; }
    }

    public sealed class SuspectTarget
    {
        public int Rank { get; set; }
        public string Kind { get; set; }         // "static", "instance", "threadlocal", "local"
        public string HolderClass { get; set; }
        public string Member { get; set; }
        public string Path { get; set; }
        public string Layer { get; set; }
        public string ItemType { get; set; }     // the most frequent class of the items
        public string Headline { get; set; }
        public string Detail { get; set; }
        public string Outcome { get; set; }      // the headline in one word
        public string Unit { get; set; }         // " 件" or " スレッド"
        public bool ItemsMatched { get; set; }
        public List<string> Evidence { get; set; }
        public List<string> Notes { get; set; }
        public SuspectSnapshot[] States { get; set; } // null = this dump was not measured
        public List<SuspectPatternRow> Patterns { get; set; }
        public List<SuspectValueRow> Samples { get; set; }
        public List<SuspectValueRow> Fields { get; set; }
        public string FieldOwner { get; set; }   // the class that declares the listed fields
        public bool FieldsOfValue { get; set; }  // they belong to the held object, not to its holder
        public List<SuspectTypeRow> Types { get; set; }

        public SuspectTarget()
        {
            Evidence = new List<string>();
            Notes = new List<string>();
            States = new SuspectSnapshot[3];
            Patterns = new List<SuspectPatternRow>();
            Samples = new List<SuspectValueRow>();
            Fields = new List<SuspectValueRow>();
            Types = new List<SuspectTypeRow>();
        }

        // OrderCache.ORDERS, Session.attributes, ThreadLocal<Context>
        public string Title
        {
            get
            {
                string name = HeapContentInspector.SimpleName(HolderClass);
                if (Kind == "threadlocal") return "ThreadLocal<" + name + ">" + Path;
                if (Kind == "local") return "ローカル変数 " + name + Path;
                return name + (string.IsNullOrEmpty(Member) ? "" : "." + Member) + Path;
            }
        }

        public string KindText
        {
            get
            {
                return Kind == "static" ? "static フィールド" : Kind == "threadlocal" ? "スレッドごとの ThreadLocal" :
                    Kind == "local" ? "スレッドのローカル変数" : "インスタンスのフィールド";
            }
        }
    }

    public sealed class SuspectDeepDiveResult
    {
        public static readonly string[] PhaseNames = { "Before", "During", "After" };
        public string[] Files { get; set; }      // null = this dump was not measured
        public List<SuspectTarget> Targets { get; set; }
        public List<string> Notes { get; set; }
        public double Seconds { get; set; }
        public bool HasData { get { return Targets.Count > 0; } }

        public SuspectDeepDiveResult()
        {
            Files = new string[3];
            Targets = new List<SuspectTarget>();
            Notes = new List<string>();
        }

        internal List<int> MeasuredPhases()
        {
            List<int> phases = new List<int>();
            for (int i = 0; i < 3; i++) if (Files[i] != null) phases.Add(i);
            return phases;
        }

        internal static string Number(long value)
        {
            return value.ToString("N0", CultureInfo.InvariantCulture);
        }

        internal static string Size(long bytes)
        {
            double value = bytes;
            string unit = " B";
            if (Math.Abs(value) >= 1024.0 * 1024 * 1024) { value /= 1024.0 * 1024 * 1024; unit = " GB"; }
            else if (Math.Abs(value) >= 1024.0 * 1024) { value /= 1024.0 * 1024; unit = " MB"; }
            else if (Math.Abs(value) >= 1024) { value /= 1024; unit = " KB"; }
            else return Number(bytes) + unit;
            return value.ToString("N1", CultureInfo.InvariantCulture) + unit;
        }
    }

    public static class SuspectDeepDiveAnalyzer
    {
        // The paths are uncompressed HPROF files. An empty path means that the dump was not taken.
        public static SuspectDeepDiveResult Analyze(CombinedAnalysisReport report, string beforePath, string duringPath, string afterPath,
            SuspectDeepDiveOptions options)
        {
            using (SuspectDeepDiveSession session = new SuspectDeepDiveSession(report, new string[] { beforePath, duringPath, afterPath }, options))
                return session.Run();
        }
    }

    internal sealed class SuspectDeepDiveSession : IDisposable
    {
        private const int SmallCollection = 32; // a registry of a few entries is not the data itself
        private const int MaxSamplesPerGroup = 2;
        private const int MaxFieldRows = 8;
        private const int MaxExampleParts = 6;
        private const int MaxComparedValues = 5000;
        private const long MinGrowthItems = 100;
        private const long MinGrowthBytes = 65536;

        private sealed class PhaseHeap
        {
            public string Path;
            public HeapObjectReader Heap;
            public HeapContentInspector View;
            public HeapContentInspector Hidden; // shows types and lengths only
            public HprofAnalysisResult Detail;
            public List<HeapThreadLocal> ThreadLocals;
            public Dictionary<uint, string> ThreadNamesBySerial;
            // Of the collections that do not store their size, by object.
            public readonly Dictionary<long, long> Counts = new Dictionary<long, long>();
        }

        // What a candidate points to in one dump.
        private sealed class Found
        {
            public bool HolderExists;
            public HeapClass OwnerClass;
            public HeapObject Owner;         // the instance; null for a static field
            public bool OwnerMatched;        // cached match against Candidate.Signature
            public HeapObject Root;          // where the path starts
            public HeapObject Target;
            public HeapContainer Container;
            public List<HeapEntry> Entries;  // one entry per thread instead of a container
            public int Copies;
            public long Count;               // items; 0 without a collection
            public bool IsCollection { get { return Container != null || Entries != null; } }
        }

        private sealed class Candidate
        {
            public string Kind;
            public string Class;
            public string Member = "";
            public string Thread = "";
            public string Steps;             // the way that MAT found from the held object to the accumulation point
            public string Path = "";         // steps from the held object to the collection
            public bool PathDecided;
            public bool ByThread;            // a thread local without a large collection: compare it thread by thread
            public ulong Signature;
            public int MatRank;              // 3 = a suspect in the last dump, 1 = only in an earlier one
            public int Tier;                 // 3 = MatRank 3, 2 = the contents grew, 1 = MatRank 1
            public double Growth;
            public double Size;
            public readonly List<string> Evidence = new List<string>();
            public readonly Found[] At = new Found[3];

            public void AddEvidence(string text)
            {
                if (text != null && !Evidence.Contains(text)) Evidence.Add(text);
            }
        }

        // The items of one dump, matched by the hash of their key or content.
        private sealed class Items
        {
            public List<HeapEntry> Entries;
            public ulong[] Hashes;
            public Dictionary<ulong, int> Counts;
            public bool IsMap;
            public string KeyName;           // set when the keys are session IDs or similar
            public HeapContentInspector View; // hides the contents of a collection that is named like a secret: TOKENS

            public long ContentOf(int index) { return IsMap ? Entries[index].Value : Entries[index].Key; }

            public static Items None()
            {
                return new Items { Entries = new List<HeapEntry>(), Hashes = new ulong[0], Counts = new Dictionary<ulong, int>() };
            }
        }

        private struct Example
        {
            public string Text;
            public ulong Hash;
            public int Index;
            public bool Repeated; // one more copy of something that an earlier dump already had
        }

        private sealed class PreparedItems
        {
            public Items Items;
            public string[] Patterns;
            public string[] Texts;
            public Dictionary<string, long> ItemTypes;
        }

        private static readonly AnalysisOptions DefaultClassifyOptions = new AnalysisOptions();

        private readonly CombinedAnalysisReport _report;
        private readonly SuspectDeepDiveOptions _options;
        private readonly SuspectDeepDiveResult _result = new SuspectDeepDiveResult();
        private readonly PhaseHeap[] _phases = new PhaseHeap[3];
        private readonly Dictionary<string, Candidate> _candidates = new Dictionary<string, Candidate>(StringComparer.Ordinal);
        private readonly Stopwatch _watch = Stopwatch.StartNew();
        private int _first = -1, _last = -1;

        public SuspectDeepDiveSession(CombinedAnalysisReport report, string[] paths, SuspectDeepDiveOptions options)
        {
            _report = report;
            _options = options ?? new SuspectDeepDiveOptions();
            for (int i = 0; i < 3; i++)
            {
                if (string.IsNullOrEmpty(paths[i])) continue;
                _phases[i] = new PhaseHeap { Path = paths[i] };
                if (_first < 0) _first = i;
                _last = i;
            }
        }

        public void Dispose()
        {
            foreach (PhaseHeap p in _phases) if (p != null && p.Heap != null) p.Heap.Dispose();
        }

        // Each dump has a reader of its own, so that the dumps can be read at the same time.
        private void ForEachPhase(Action<int> work)
        {
            try { Parallel.For(0, 3, delegate(int p) { if (_phases[p] != null) work(p); }); }
            catch (AggregateException ex)
            {
                ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
            }
        }

        private bool OutOfTime { get { return _watch.Elapsed.TotalSeconds > _options.MaxSeconds; } }

        private string PhaseName(int phase) { return SuspectDeepDiveResult.PhaseNames[phase]; }

        public SuspectDeepDiveResult Run()
        {
            if (_first < 0 || _options.MaxTargets <= 0) return _result;
            FindSnapshots();
            AddMatCandidates();
            AddEngineCandidates();
            List<string> tracked = new List<string>();
            foreach (Candidate c in _candidates.Values) if (c.Kind == "instance") tracked.Add(c.Class);
            ForEachPhase(delegate(int p)
            {
                _phases[p].Heap = new HeapObjectReader(_phases[p].Path, tracked);
                _phases[p].View = new HeapContentInspector(_phases[p].Heap, _options.HideValues);
                _phases[p].Hidden = new HeapContentInspector(_phases[p].Heap, true);
                _phases[p].ThreadLocals = _phases[p].View.ThreadLocals();
            });
            AddProgramStatics();
            AddThreadLocals();

            List<Candidate> ranked = Rank();
            foreach (Candidate c in ranked)
            {
                if (_result.Targets.Count >= _options.MaxTargets) break;
                if (OutOfTime)
                {
                    _result.Notes.Add(string.Format(CultureInfo.InvariantCulture, "上限の {0} 秒に達したため、残りの容疑対象は調べていません。", _options.MaxSeconds));
                    break;
                }
                SuspectTarget target = Explain(c);
                if (target == null) continue;
                target.Rank = _result.Targets.Count + 1;
                _result.Targets.Add(target);
            }
            if (ranked.Count > _result.Targets.Count && _result.Targets.Count == _options.MaxTargets)
                _result.Notes.Add(string.Format(CultureInfo.InvariantCulture, "候補 {0} 件のうち、上位 {1} 件を表示しています。", ranked.Count, _result.Targets.Count));
            _result.Seconds = _watch.Elapsed.TotalSeconds;
            return _result;
        }

        // The dump of a phase is the one that the report compares, or the only one of that phase.
        private void FindSnapshots()
        {
            int[] compared = { _report.BeforeSnapshotIndex, _report.PeakDuringSnapshotIndex, _report.AfterSnapshotIndex };
            for (int i = 0; i < 3; i++)
            {
                if (_phases[i] == null) continue;
                SnapshotData found = null;
                for (int s = 0; s < _report.Snapshots.Count; s++)
                {
                    SnapshotData snapshot = _report.Snapshots[s];
                    if (snapshot.SourceType != "HPROF" || snapshot.Phase != PhaseName(i) && _report.Snapshots.Count > 1) continue;
                    if (found == null || s == compared[i]) found = snapshot;
                }
                if (found != null) _phases[i].Detail = found.HprofDetail;
                _result.Files[i] = found != null ? found.FileName : System.IO.Path.GetFileName(_phases[i].Path);
            }
        }

        // =====================================================================
        // Candidates
        // =====================================================================

        private Candidate Add(string kind, string className, string member, string path)
        {
            // Static fields such as <resolved_references> belong to the JVM.
            if (string.IsNullOrEmpty(className) || (member ?? "").StartsWith("<", StringComparison.Ordinal)) return null;
            string key = kind + "\n" + className + "\n" + member + "\n" + (kind == "instance" ? path : "");
            Candidate c;
            if (!_candidates.TryGetValue(key, out c))
            {
                c = new Candidate { Kind = kind, Class = className, Member = member ?? "" };
                if (kind == "instance" && !string.IsNullOrEmpty(path)) { c.Path = path; c.PathDecided = true; }
                _candidates.Add(key, c);
            }
            return c;
        }

        private void AddMatCandidates()
        {
            if (_report.EclipseMatResult == null) return;
            foreach (EclipseMatSuspectDetail d in _report.EclipseMatResult.SuspectDetails)
            {
                if (d.HolderKind.Length == 0) continue;
                bool atEnd = d.Phase.EndsWith(PhaseName(_last), StringComparison.Ordinal);
                // For an instance the member is the first step of the path.
                string steps = d.HolderKind == "instance" ? "." + d.HolderMember + (d.HolderSteps.Length > 0 ? "\n" + d.HolderSteps : "") : d.HolderSteps;
                Candidate c = Add(d.HolderKind, d.HolderClass, d.HolderKind == "static" ? d.HolderMember : "", null);
                if (c == null) continue;
                c.MatRank = Math.Max(c.MatRank, atEnd ? 3 : 1);
                if (c.Steps == null || atEnd) c.Steps = steps;
                if (d.HolderKind == "local") c.Thread = d.HolderThread;
                c.AddEvidence(string.Format(CultureInfo.InvariantCulture, d.IsDelta ? "MAT 差分（{0}）の容疑 {1}（+{2:0.0}%）" : "MAT {0} の容疑 {1}（{2:0.0}%）",
                    d.Phase, d.SuspectIndex, d.OccupiedPercent));
            }
        }

        // "a.B.static FIELD" or "a.B.field", as written by the analysis engine.
        private static bool SplitHolder(string text, out string className, out string member, out bool isStatic)
        {
            className = member = "";
            isStatic = false;
            if (string.IsNullOrEmpty(text) || text.EndsWith("]", StringComparison.Ordinal)) return false;
            const string marker = ".static ";
            int at = text.IndexOf(marker, StringComparison.Ordinal);
            isStatic = at > 0;
            if (at < 0) at = text.LastIndexOf('.');
            if (at <= 0) return false;
            className = text.Substring(0, at);
            member = text.Substring(at + (isStatic ? marker.Length : 1));
            return member.Length > 0 && !ClassClassifier.IsJdkClass(ClassClassifier.ExtractBaseClassName(className));
        }

        private void AddHolder(string text, string evidence)
        {
            string className, member;
            bool isStatic;
            if (!SplitHolder(text, out className, out member, out isStatic)) return;
            Candidate c = isStatic ? Add("static", className, member, null) : Add("instance", className, "", "." + member);
            if (c != null) c.AddEvidence(evidence);
        }

        // The kinds of evidence are told apart by how they begin.
        private const string OwnTool = "本ツール", OwnSuspect = OwnTool + "の容疑 ";

        private static string SuspectRank(TimeSeriesClassRow row)
        {
            return string.Format(CultureInfo.InvariantCulture, OwnSuspect + "{0} 位（スコア {1}）", row.Rank, row.LeakScore);
        }

        private void AddEngineCandidates()
        {
            int listed = 0;
            foreach (TimeSeriesClassRow row in _report.LeakSuspects)
            {
                if (listed++ >= 20) break;
                AddHolder(row.SuspectedHolder, SuspectRank(row));
            }
            HprofAnalysisResult detail = _phases[_last].Detail;
            if (detail == null) return;
            listed = 0;
            foreach (CollectionDiagnostic d in detail.OversizedCollections)
            {
                if (listed++ >= 30) break;
                AddHolder(d.OwnerClassName, OwnTool + "のコレクション " + d.Rank.ToString(CultureInfo.InvariantCulture) + " 位");
            }
            listed = 0;
            foreach (StaticHolderDiagnostic d in detail.StaticHolders)
            {
                if (listed++ >= 30) break;
                if (ClassClassifier.IsJdkClass(d.OwnerClassName)) continue;
                Candidate c = Add("static", d.OwnerClassName, d.FieldName, null);
                if (c != null) c.AddEvidence(OwnTool + "の static フィールド " + d.Rank.ToString(CultureInfo.InvariantCulture) + " 位");
            }
        }

        private string LayerOf(string className)
        {
            string name = ClassClassifier.ExtractBaseClassName(className);
            if (ClassClassifier.IsJdkClass(name)) return "JDK";
            for (int i = _last; i >= 0; i--)
                if (_phases[i] != null && _phases[i].Detail != null)
                    foreach (HprofClassStat s in _phases[i].Detail.ClassStats)
                        if (s.ClassName == name && s.Layer != "JDK") return s.Layer;
            return name.IndexOf('.') < 0 ? "APP_CANDIDATE" : ClassClassifier.ClassifyLayer(name, null, DefaultClassifyOptions);
        }

        // Growing collections below the static fields of the application, whether or not another
        // tool listed them, and those of any class that MAT found to retain more than before.
        private void AddProgramStatics()
        {
            Dictionary<string, string> grown = new Dictionary<string, string>(StringComparer.Ordinal);
            if (_report.EclipseMatResult != null)
                foreach (EclipseMatHolderSize s in _report.EclipseMatResult.HolderSizes)
                {
                    long growth = Math.Max(s.DuringBytes ?? 0, s.AfterBytes ?? 0) - (s.BeforeBytes ?? 0);
                    if (s.BeforeBytes.HasValue && growth >= MinGrowthBytes) grown[s.Name] = "MAT 保持量 +" + SuspectDeepDiveResult.Size(growth);
                }
            Dictionary<string, string> layers = new Dictionary<string, string>(StringComparer.Ordinal);
            if (_phases[_last].Detail != null)
                foreach (HprofClassStat s in _phases[_last].Detail.ClassStats) layers[s.ClassName] = s.Layer;
            int examined = 0;
            HeapObjectReader heap = _phases[_last].Heap;
            foreach (HeapClass c in heap.Classes)
            {
                if (ClassClassifier.IsJdkClass(ClassClassifier.ExtractBaseClassName(c.Name)) || c.Name.IndexOf("$$", StringComparison.Ordinal) >= 0) continue;
                string layer;
                if (!layers.TryGetValue(c.Name, out layer))
                    layer = c.Name.IndexOf('.') < 0 ? "APP_CANDIDATE" : ClassClassifier.ClassifyLayer(c.Name, null, DefaultClassifyOptions);
                if (!grown.ContainsKey(c.Name) && layer != "JDK" && !ClassClassifier.IsActionableAppLayer(layer)) continue;
                foreach (HeapStatic s in c.Statics)
                {
                    if (s.Type != HeapObjectReader.TypeObject || s.Bits == 0) continue;
                    HeapObject value = heap.Get(s.Bits);
                    if (value == null || value.Kind == HeapObjectKind.Class || value.ClassName == "java.lang.String") continue;
                    if (++examined > 5000 || OutOfTime) return;
                    if (value.Kind == HeapObjectKind.PrimitiveArray)
                    {
                        if (heap.ShallowSize(value) >= MinGrowthBytes) Add("static", c.Name, s.Name, null);
                        continue;
                    }
                    foreach (HeapContainer container in _phases[_last].View.FindContainers(value, 60, 4).Values)
                        if (container.Count < 0 || container.Count >= MinGrowthItems)
                        {
                            Candidate found = Add("static", c.Name, s.Name, null);
                            string growth;
                            if (found != null && grown.TryGetValue(c.Name, out growth)) found.AddEvidence(growth);
                            break;
                        }
                }
            }
        }

        private void AddThreadLocals()
        {
            HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (HeapThreadLocal v in _phases[_last].ThreadLocals)
                if (!ClassClassifier.IsJdkClass(ClassClassifier.ExtractBaseClassName(v.ValueClass)) && seen.Add(v.ValueClass))
                    Add("threadlocal", v.ValueClass, "", null);
        }

        // =====================================================================
        // Finding the held object
        // =====================================================================

        private List<HeapObject> Roots(Candidate c, int phase, int limit)
        {
            PhaseHeap h = _phases[phase];
            List<HeapObject> roots = new List<HeapObject>();
            HashSet<long> listed = new HashSet<long>();
            if (c.Kind == "static")
            {
                foreach (HeapClass k in h.Heap.ClassesNamed(c.Class))
                    foreach (HeapStatic s in k.Statics)
                        if (s.Name == c.Member && s.Type == HeapObjectReader.TypeObject && s.Bits != 0) AddObject(roots, listed, h.Heap.Get(s.Bits));
            }
            else if (c.Kind == "instance")
            {
                List<long> ids;
                if (h.Heap.TrackedInstances.TryGetValue(c.Class, out ids))
                    for (int i = 0; i < ids.Count && i < limit; i++) AddObject(roots, listed, h.Heap.Get(ids[i]));
            }
            else if (c.Kind == "threadlocal")
            {
                foreach (HeapThreadLocal v in h.ThreadLocals)
                    if (v.ValueClass == c.Class && roots.Count < limit) AddObject(roots, listed, h.Heap.Get(v.ValueId));
            }
            else
            {
                foreach (KeyValuePair<long, uint> local in h.Heap.Locals)
                {
                    HeapObject o = h.Heap.Get(local.Key);
                    if (o != null && o.ClassName == c.Class && ThreadOf(h, local.Value) == c.Thread) AddObject(roots, listed, o);
                }
            }
            return roots;
        }

        private static void AddObject(List<HeapObject> list, HashSet<long> listed, HeapObject o)
        {
            if (o != null && listed.Add(o.Id)) list.Add(o);
        }

        private static string ThreadOf(PhaseHeap h, uint serial)
        {
            if (h.ThreadNamesBySerial == null)
            {
                Dictionary<uint, string> map = new Dictionary<uint, string>(h.Heap.Threads.Count);
                foreach (KeyValuePair<long, uint> t in h.Heap.Threads)
                    if (!map.ContainsKey(t.Value)) map.Add(t.Value, h.Heap.ThreadName(t.Key));
                h.ThreadNamesBySerial = map;
            }
            string name;
            return h.ThreadNamesBySerial.TryGetValue(serial, out name) ? name : "";
        }

        private long CountOf(PhaseHeap h, HeapContainer container)
        {
            if (container.Count >= 0) return container.Count;
            long count;
            if (!h.Counts.TryGetValue(container.Inner.Id, out count))
                h.Counts.Add(container.Inner.Id, count = h.View.CountEntries(container, _options.MaxReachableObjects));
            return container.Count = count;
        }

        // Decide which collection below the held object explains the suspect. The same path is
        // then followed in every dump.
        private void DecidePath(Candidate c)
        {
            if (c.PathDecided) return;
            c.PathDecided = true;
            Dictionary<string, long>[] counts = new Dictionary<string, long>[3];
            for (int p = _last; p >= 0; p--)
            {
                counts[p] = new Dictionary<string, long>(StringComparer.Ordinal);
                if (_phases[p] == null) continue;
                foreach (HeapObject root in Roots(c, p, 200))
                {
                    string known = WalkToCollection(_phases[p].View, root, c.Steps);
                    if (known != null && CountOf(_phases[p], _phases[p].View.Open(_phases[p].View.Follow(root, known))) > SmallCollection)
                    {
                        c.Path = known; // MAT has already named the collection
                        return;
                    }
                    foreach (KeyValuePair<string, HeapContainer> kv in _phases[p].View.FindContainers(root, 300, 5))
                    {
                        long before;
                        counts[p].TryGetValue(kv.Key, out before);
                        counts[p][kv.Key] = Math.Max(before, CountOf(_phases[p], kv.Value));
                    }
                }
            }
            long bestGrowth = 0, bestPeak = 0;
            foreach (int p in new int[] { _last, 1, _first })
            {
                if (counts[p] == null) continue;
                foreach (string path in counts[p].Keys)
                {
                    long first = 0, last = 0, middle = 0;
                    if (counts[_first] != null) counts[_first].TryGetValue(path, out first);
                    if (counts[_last] != null) counts[_last].TryGetValue(path, out last);
                    if (counts[1] != null) counts[1].TryGetValue(path, out middle);
                    long growth = Math.Max(0, last - first), peak = Math.Max(first, Math.Max(middle, last));
                    int order = growth.CompareTo(bestGrowth);
                    if (order == 0) order = peak.CompareTo(bestPeak);
                    if (order == 0) order = CompareNatural(c.Path, path);
                    if (order <= 0) continue;
                    bestGrowth = growth;
                    bestPeak = peak;
                    c.Path = path;
                }
            }
            if (c.Kind == "threadlocal" && bestPeak <= SmallCollection) c.Path = "";
        }

        private static string WalkToCollection(HeapContentInspector view, HeapObject root, string steps)
        {
            string path = "";
            HeapObject current = root;
            string[] parts = string.IsNullOrEmpty(steps) ? new string[0] : steps.Split('\n');
            for (int i = 0; current != null; i++)
            {
                if (view.Open(current) != null) return path;
                if (i >= parts.Length) return null;
                current = view.Follow(current, parts[i]);
                path = path.Length == 0 ? parts[i] : path + "\n" + parts[i];
            }
            return null;
        }

        // Several instances of one class are told apart by the text that they hold (a deployment name, for example).
        private static ulong SignatureOf(PhaseHeap h, HeapObject o)
        {
            ulong signature = 0;
            if (o == null || o.Kind != HeapObjectKind.Instance || o.Class == null) return 0;
            foreach (HeapField f in h.Heap.FieldsOf(o.Class))
            {
                HeapObject value = f.Type == HeapObjectReader.TypeObject ? h.Heap.Get(h.Heap.RefAt(o, f)) : null;
                if (value != null && value.ClassName == "java.lang.String") signature = unchecked(signature * 31 + h.View.Fingerprint(value.Id));
            }
            return signature;
        }

        private Found Find(Candidate c, int phase)
        {
            PhaseHeap h = _phases[phase];
            Found best = new Found();
            if (c.Kind == "static")
            {
                List<HeapClass> classes = h.Heap.ClassesNamed(c.Class);
                best.HolderExists = classes.Count > 0;
                best.Copies = classes.Count;
                foreach (HeapClass k in classes)
                {
                    if (best.OwnerClass == null) best.OwnerClass = k;
                    foreach (HeapStatic s in k.Statics)
                        if (s.Name == c.Member && s.Type == HeapObjectReader.TypeObject) Offer(best, h, c, k, null, h.Heap.Get(s.Bits));
                }
                return best;
            }
            if (c.ByThread)
            {
                best.Entries = new List<HeapEntry>();
                foreach (HeapThreadLocal v in h.ThreadLocals)
                    if (v.ValueClass == c.Class) best.Entries.Add(new HeapEntry { Key = v.ThreadNameId, Value = v.ValueId });
                best.Count = best.Entries.Count;
                best.HolderExists = best.Entries.Count > 0;
                if (best.HolderExists) best.Owner = h.Heap.Get(best.Entries[0].Value);
                return best;
            }
            List<HeapObject> roots = Roots(c, phase, int.MaxValue);
            best.HolderExists = roots.Count > 0;
            best.Copies = roots.Count;
            foreach (HeapObject root in roots) Offer(best, h, c, root.Class, root, root);
            return best;
        }

        private void Offer(Found best, PhaseHeap h, Candidate c, HeapClass ownerClass, HeapObject owner, HeapObject root)
        {
            HeapObject target = h.View.Follow(root, c.Path);
            if (target == null) return;
            HeapContainer container = h.View.Open(target);
            long count = container == null ? 0 : CountOf(h, container);
            bool matches = c.Signature != 0 && owner != null && SignatureOf(h, owner) == c.Signature;
            bool bestMatches = best.OwnerMatched;
            if (best.Target != null && (bestMatches && !matches || bestMatches == matches && count <= best.Count)) return;
            best.Root = root;
            best.Target = target;
            best.Container = container;
            best.Count = count;
            best.Owner = owner;
            best.OwnerMatched = matches;
            best.OwnerClass = ownerClass;
        }

        private void Locate(Candidate c)
        {
            DecidePath(c);
            c.ByThread = c.Kind == "threadlocal" && c.Path.Length == 0;
            int reference = _last;
            if (c.Kind == "instance" || c.Kind == "threadlocal" && !c.ByThread)
            {
                // Choose the instance in the dump where it holds the most, then look for the same one.
                Found largest = null;
                for (int p = _last; p >= 0; p--)
                {
                    if (_phases[p] == null) continue;
                    Found f = Find(c, p);
                    c.At[p] = f;
                    if (largest == null || f.Count > largest.Count) { largest = f; reference = p; }
                }
                c.Signature = SignatureOf(_phases[reference], largest.Owner);
                if (c.Signature != 0)
                {
                    for (int p = 0; p < 3; p++)
                        if (_phases[p] != null && p != reference) c.At[p] = Find(c, p);
                }
                return;
            }
            for (int p = 0; p < 3; p++) if (_phases[p] != null) c.At[p] = Find(c, p);
        }

        // =====================================================================
        // Ranking
        // =====================================================================

        // Exact for small contents, estimated from a few items for large ones.
        private double SizeOf(PhaseHeap h, Found f)
        {
            HeapReachable all = h.View.MeasureReachable(RootsOf(f), 20000);
            return all.Truncated && f.IsCollection ? Math.Max(all.Bytes, f.Count * ItemSize(h, f)) : all.Bytes;
        }

        private static List<long> RootsOf(Found f)
        {
            List<long> roots = new List<long>();
            if (f.Entries != null) foreach (HeapEntry e in f.Entries) roots.Add(e.Value);
            else if (f.Target != null) roots.Add(f.Target.Id);
            return roots;
        }

        private double ItemSize(PhaseHeap h, Found f)
        {
            List<HeapEntry> entries = f.Entries ?? h.View.ReadEntries(f.Container, 200);
            if (entries.Count == 0) return 0;
            List<long> sample = new List<long>();
            int step = Math.Max(1, entries.Count / 5), taken = 0;
            for (int i = 0; i < entries.Count && taken < 5; i += step, taken++)
            {
                sample.Add(entries[i].Key);
                sample.Add(entries[i].Value);
            }
            return (double)h.View.MeasureReachable(sample, 20000).Bytes / taken;
        }

        private List<Candidate> Rank()
        {
            List<Candidate> ranked = new List<Candidate>();
            HashSet<string> shownObjects = new HashSet<string>(StringComparer.Ordinal);
            foreach (Candidate c in _candidates.Values)
            {
                if (OutOfTime) break;
                Locate(c);
                double[] sizes = new double[3];
                long first = c.At[_first].Count, last = c.At[_last].Count;
                Found[] found = Array.ConvertAll(c.At, delegate(Found f) { return f == null || (f.Target == null && f.Count == 0) ? null : f; });
                if (Array.TrueForAll(found, delegate(Found f) { return f == null; })) continue;
                ForEachPhase(delegate(int p) { if (found[p] != null) sizes[p] = SizeOf(_phases[p], found[p]); });
                c.Growth = sizes[_last] - sizes[_first];
                c.Size = sizes[_last];
                // Without a finding of MAT, only growth makes a holder suspicious.
                bool grew = _first == _last ? last >= MinGrowthItems || c.Size >= MinGrowthBytes
                    : last - first >= MinGrowthItems || c.Growth >= MinGrowthBytes;
                c.Tier = c.MatRank == 3 ? 3 : grew ? 2 : c.MatRank;
                if (c.Tier > 0) ranked.Add(c);
            }
            ranked.Sort(delegate(Candidate a, Candidate b) {
                int order = b.Tier.CompareTo(a.Tier);
                if (order == 0) order = b.Growth.CompareTo(a.Growth);
                if (order == 0) order = b.Size.CompareTo(a.Size);
                return order != 0 ? order : StringComparer.Ordinal.Compare(a.Class + "\n" + a.Member + "\n" + a.Kind + a.Path, b.Class + "\n" + b.Member + "\n" + b.Kind + b.Path);
            });
            // One collection can be reached through a static field and through the instance below it.
            List<Candidate> distinct = new List<Candidate>();
            foreach (Candidate c in ranked)
            {
                string key = null;
                for (int p = _last; p >= 0 && key == null; p--)
                    if (c.At[p] != null && c.At[p].Target != null) key = p + ":" + c.At[p].Target.Id;
                if (key != null && !shownObjects.Add(key))
                {
                    foreach (Candidate kept in distinct)
                        for (int p = _last; p >= 0; p--)
                            if (kept.At[p] != null && kept.At[p].Target != null)
                            {
                                if (p + ":" + kept.At[p].Target.Id == key) foreach (string e in c.Evidence) kept.AddEvidence(e);
                                break;
                            }
                    continue;
                }
                distinct.Add(c);
            }
            return distinct;
        }

        // =====================================================================
        // Contents
        // =====================================================================

        private SuspectTarget Explain(Candidate c)
        {
            SuspectTarget t = new SuspectTarget { Kind = c.Kind, HolderClass = c.Class, Member = c.Member, Layer = LayerOf(c.Class) };
            t.Path = _phases[_last].View.ShowPath(c.Path);
            t.Evidence.AddRange(c.Evidence);
            Items[] items = new Items[3];
            t.ItemsMatched = true;
            for (int p = 0; p < 3; p++)
                if (c.At[p] != null && c.At[p].Count > _options.MaxEntries) t.ItemsMatched = false;
            Dictionary<string, long[]> patterns = new Dictionary<string, long[]>(StringComparer.Ordinal);
            Dictionary<string, string> patternExamples = new Dictionary<string, string>(StringComparer.Ordinal);
            Dictionary<string, long> itemTypes = new Dictionary<string, long>(StringComparer.Ordinal);
            Dictionary<string, long[]>[] types = new Dictionary<string, long[]>[3];
            List<Example>[] examples = new List<Example>[3]; // of the last dump, by origin
            Example?[] followed = new Example?[3];           // the item of each origin that lasted longest
            HeapReachable[] sizes = new HeapReachable[3];
            PreparedItems[] prepared = new PreparedItems[3];
            bool secretField = HeapContentInspector.IsSecretName(FieldName(t.Member, t.Path));
            ForEachPhase(delegate(int p)
            {
                Found f = c.At[p];
                if (f == null) return;
                sizes[p] = _phases[p].View.MeasureReachable(RootsOf(f), _options.MaxReachableObjects);
                if (f.IsCollection) prepared[p] = PrepareItems(_phases[p], f, t.ItemsMatched, secretField);
            });
            for (int p = 0; p < 3; p++)
            {
                if (c.At[p] == null) continue;
                SuspectSnapshot s = t.States[p] = new SuspectSnapshot();
                Found f = c.At[p];
                PhaseHeap h = _phases[p];
                s.HolderExists = f.HolderExists;
                s.IsCollection = f.IsCollection;
                s.ValueText = !f.HolderExists ? "" : f.Entries != null ? "ThreadLocal" : f.Target == null ? "null"
                    : f.Container != null ? HeapContentInspector.SimpleName(f.Target.ClassName) : h.View.Describe(f.Target.Id, c.Member, 0);
                s.Count = f.Count;
                if (f.Container != null) s.Capacity = f.Container.Capacity;
                s.Objects = sizes[p].Objects;
                s.Bytes = sizes[p].Bytes;
                s.SizeTruncated = sizes[p].Truncated;
                types[p] = sizes[p].Types;
                if (f.IsCollection)
                {
                    items[p] = MergeItems(t, f, p, prepared[p], items, patterns, patternExamples, itemTypes, examples, followed);
                    prepared[p] = null;
                }
                else if (Array.Exists(c.At, delegate(Found other) { return other != null && other.IsCollection; }))
                {
                    items[p] = Items.None();
                    int previous = p - 1;
                    while (previous >= 0 && items[previous] == null) previous--;
                    if (previous >= 0) s.Removed = items[previous].Entries.Count;
                }
            }
            t.ItemType = MostFrequent(itemTypes);
            string end = "MAT " + PhaseName(_last);
            string[] order = { end, "MAT 差分", "MAT 保持量", "MAT", "jhat", OwnTool };
            AddPatterns(t, patterns, patternExamples);
            AddTypes(t, types);
            if (t.ItemsMatched)
            {
                CompareKept(t, items, examples, followed);
                AddExamples(t, items, followed);
                AddSamples(t, items, examples);
            }
            AddFields(t, c);
            AddClassEvidence(t);
            // The state after the test comes first.
            List<string> evidence = new List<string>();
            foreach (string prefix in order)
                foreach (string e in t.Evidence)
                    // Of the classes in one holder, the best placed one is enough.
                    if (e.StartsWith(prefix, StringComparison.Ordinal) && !evidence.Contains(e) && !(e.StartsWith(OwnSuspect, StringComparison.Ordinal) &&
                        evidence.Exists(delegate(string x) { return x.StartsWith(OwnSuspect, StringComparison.Ordinal); }))) evidence.Add(e);
            if (evidence.Count == 0) evidence.Add(OwnTool + "が検出した、前後で増えた保持元");
            t.Evidence = evidence;
            AddTargetNotes(t, c);
            WriteHeadline(t, c);
            return t;
        }

        private static string MostFrequent(Dictionary<string, long> counts)
        {
            string best = "";
            long most = 0;
            foreach (KeyValuePair<string, long> kv in counts)
                if (kv.Value > most || (kv.Value == most && StringComparer.Ordinal.Compare(kv.Key, best) < 0)) { best = kv.Key; most = kv.Value; }
            return best;
        }

        private static void Count(Dictionary<string, long> counts, string key)
        {
            long n;
            counts.TryGetValue(key, out n);
            counts[key] = n + 1;
        }

        // Shorter text first, so that ORD-2 comes before ORD-10.
        private static int CompareNatural(string a, string b)
        {
            int order = a.Length.CompareTo(b.Length);
            return order != 0 ? order : StringComparer.Ordinal.Compare(a, b);
        }

        private static void KeepSmallest(List<Example> best, Example e, int limit)
        {
            foreach (Example kept in best) if (kept.Hash == e.Hash) return;
            int at = best.Count;
            while (at > 0)
            {
                int order = e.Repeated.CompareTo(best[at - 1].Repeated);
                if (order == 0) order = CompareNatural(e.Text, best[at - 1].Text);
                if (order == 0) order = e.Hash.CompareTo(best[at - 1].Hash);
                if (order >= 0) break;
                at--;
            }
            if (at >= limit) return;
            best.Insert(at, e);
            if (best.Count > limit) best.RemoveAt(limit);
        }

        // Per-phase item reading and labeling, safe to run in parallel across phases.
        private PreparedItems PrepareItems(PhaseHeap h, Found f, bool itemsMatched, bool secretField)
        {
            Items current = new Items { IsMap = f.Entries != null || f.Container.IsMap };
            // A collection that is too large to be matched still shows what kind of data it holds.
            current.Entries = f.Entries ?? h.View.ReadEntries(f.Container, itemsMatched ? _options.MaxEntries : 100000);
            current.View = secretField ? h.Hidden : h.View;
            if (f.Container != null) current.KeyName = h.View.SecretKeyName(f.Container, current.Entries);
            int n = current.Entries.Count;
            current.Hashes = new ulong[n];
            current.Counts = new Dictionary<ulong, int>(itemsMatched ? n : 0);

            string[] entryPatterns = new string[n];
            string[] entryTexts = new string[n];
            Dictionary<string, long> phaseItemTypes = new Dictionary<string, long>(StringComparer.Ordinal);
            Dictionary<string, string> patternIntern = new Dictionary<string, string>(StringComparer.Ordinal);

            for (int i = 0; i < n; i++)
            {
                HeapEntry entry = current.Entries[i];
                HeapLabel label = current.View.Label(entry.Key, current.KeyName);
                current.Hashes[i] = label.Hash;
                string pat;
                if (!patternIntern.TryGetValue(label.Pattern, out pat))
                {
                    pat = label.Pattern;
                    if (patternIntern.Count < 8192) patternIntern.Add(pat, pat);
                }
                entryPatterns[i] = pat;
                entryTexts[i] = label.Text;
                if (!current.IsMap) Count(phaseItemTypes, h.Heap.ClassNameOf(entry.Key));
            }
            if (current.IsMap)
            {
                // Separate sweep over map values keeps HeapObjectReader's sequential cursor hot.
                for (int i = 0; i < n; i++)
                    Count(phaseItemTypes, h.Heap.ClassNameOf(current.Entries[i].Value));
            }

            return new PreparedItems
            {
                Items = current,
                Patterns = entryPatterns,
                Texts = entryTexts,
                ItemTypes = phaseItemTypes
            };
        }

        private Items MergeItems(SuspectTarget t, Found f, int phase, PreparedItems prep, Items[] items, Dictionary<string, long[]> patterns,
            Dictionary<string, string> patternExamples, Dictionary<string, long> itemTypes, List<Example>[] lastExamples, Example?[] followed)
        {
            Items current = prep.Items;
            if (t.ItemsMatched) f.Count = t.States[phase].Count = current.Entries.Count;
            foreach (KeyValuePair<string, long> kv in prep.ItemTypes)
            {
                long existing;
                itemTypes.TryGetValue(kv.Key, out existing);
                itemTypes[kv.Key] = existing + kv.Value;
            }

            int previous = phase - 1;
            while (previous >= 0 && items[previous] == null) previous--;
            long[] byOrigin = new long[3];
            long matched = 0;
            Dictionary<string, long>[] originPatterns = new Dictionary<string, long>[3];
            List<Example>[] originExamples = new List<Example>[3];
            string[] entryPatterns = prep.Patterns;
            string[] entryTexts = prep.Texts;
            int n = current.Entries.Count;

            for (int i = 0; i < n; i++)
            {
                ulong hash = current.Hashes[i];
                string pat = entryPatterns[i];
                string text = entryTexts[i];

                long[] row;
                if (!patterns.TryGetValue(pat, out row))
                {
                    if (patterns.Count >= 5000) pat = "その他の形式";
                    if (!patterns.TryGetValue(pat, out row)) patterns.Add(pat, row = new long[3]);
                }
                row[phase]++;
                string shown;
                if (!patternExamples.TryGetValue(pat, out shown) || CompareNatural(text, shown) < 0) patternExamples[pat] = text;
                if (!t.ItemsMatched) continue;

                // The same item can be listed more than once. The k-th copy counts as old when an
                // earlier dump also had at least k copies.
                int k, old;
                current.Counts.TryGetValue(hash, out k);
                current.Counts[hash] = ++k;
                int origin = phase;
                bool repeated = false;
                for (int p = phase - 1; p >= 0; p--)
                {
                    if (items[p] == null || !items[p].Counts.TryGetValue(hash, out old)) continue;
                    if (old < k) { repeated = true; continue; }
                    origin = p;
                    if (p == previous) matched++;
                }
                byOrigin[origin]++;
                if (originPatterns[origin] == null)
                {
                    originPatterns[origin] = new Dictionary<string, long>(StringComparer.Ordinal);
                    originExamples[origin] = new List<Example>();
                }
                Count(originPatterns[origin], pat);
                KeepSmallest(originExamples[origin], new Example { Text = text, Hash = hash, Index = i, Repeated = repeated && origin == phase },
                    _first == _last ? 2 * MaxSamplesPerGroup : MaxSamplesPerGroup);
            }
            if (!t.ItemsMatched) return current;

            SuspectSnapshot s = t.States[phase];
            if (previous >= 0)
            {
                s.Added = n - matched;
                s.Removed = items[previous].Entries.Count - matched;
            }
            for (int origin = 0; origin <= phase; origin++)
            {
                if (byOrigin[origin] == 0) continue;
                followed[origin] = originExamples[origin][0];
                s.Groups.Add(new SuspectContentGroup
                {
                    Origin = origin, Count = byOrigin[origin], Pattern = MostFrequent(originPatterns[origin]), PatternKinds = originPatterns[origin].Count
                });
            }
            if (phase == _last) for (int i = 0; i < 3; i++) lastExamples[i] = originExamples[i];
            return current;
        }

        private static SuspectContentGroup GroupOf(SuspectSnapshot s, int origin)
        {
            return s == null ? null : s.Groups.Find(delegate(SuspectContentGroup g) { return g.Origin == origin; });
        }

        // Values that never change show that nothing updates the items. A changed item is the better example.
        private void CompareKept(SuspectTarget t, Items[] items, List<Example>[] examples, Example?[] followed)
        {
            for (int origin = 0; origin < _last; origin++)
            {
                int end = _last;
                while (end > origin && GroupOf(t.States[end], origin) == null) end--;
                if (items[origin] == null || end == origin) continue;
                Items first = items[origin], last = items[end];
                HashSet<ulong> wanted = new HashSet<ulong>();
                int step = Math.Max(1, first.Hashes.Length / MaxComparedValues);
                for (int i = 0; i < first.Hashes.Length && wanted.Count < MaxComparedValues; i += step)
                {
                    ulong hash = first.Hashes[i];
                    if (last.Counts.ContainsKey(hash) && (origin == 0 || items[0] == null || !items[0].Counts.ContainsKey(hash))) wanted.Add(hash);
                }
                Dictionary<ulong, int> a = IndexOf(first, wanted), b = IndexOf(last, wanted);
                SuspectContentGroup group = GroupOf(t.States[end], origin);
                List<Example> changed = new List<Example>();
                List<ulong> kept = new List<ulong>(wanted);
                ulong[] before = new ulong[kept.Count], after = new ulong[kept.Count];
                for (int from = 0; from < kept.Count && !OutOfTime; )
                {
                    int start = from, stop = Math.Min(kept.Count, start + 10000);
                    ForEachPhase(delegate(int p)
                    {
                        if (p == origin) for (int i = start; i < stop; i++) before[i] = _phases[p].View.Fingerprint(first.ContentOf(a[kept[i]]));
                        if (p == end) for (int i = start; i < stop; i++) after[i] = _phases[p].View.Fingerprint(last.ContentOf(b[kept[i]]));
                    });
                    for (; from < stop; from++)
                    {
                        group.ComparedValues++;
                        if (before[from] == after[from]) continue;
                        group.ChangedValues++;
                        int at = b[kept[from]];
                        KeepSmallest(changed, new Example { Text = last.View.Label(last.Entries[at].Key, last.KeyName).Text, Hash = kept[from], Index = at }, 1);
                    }
                }
                if (changed.Count == 0) continue;
                followed[origin] = changed[0];
                if (end != _last) continue;
                examples[origin].RemoveAll(delegate(Example e) { return e.Hash == changed[0].Hash; });
                examples[origin].Insert(0, changed[0]);
                if (examples[origin].Count > MaxSamplesPerGroup) examples[origin].RemoveAt(MaxSamplesPerGroup);
            }
        }

        // Show the same item in every dump, so that its fields can be compared.
        private void AddExamples(SuspectTarget t, Items[] items, Example?[] followed)
        {
            HashSet<ulong> wanted = new HashSet<ulong>();
            foreach (Example? e in followed) if (e.HasValue) wanted.Add(e.Value.Hash);
            Dictionary<ulong, int>[] index = new Dictionary<ulong, int>[3];
            for (int p = 0; p < 3; p++) index[p] = IndexOf(items[p], wanted);
            for (int origin = 0; origin < 3; origin++)
            {
                if (!followed[origin].HasValue) continue;
                Example example = followed[origin].Value;
                Dictionary<string, string> previous = null;
                List<string> names = new List<string>();
                HashSet<string> changed = new HashSet<string>(StringComparer.Ordinal);
                ulong previousPrint = 0;
                bool seen = false;
                for (int p = 0; p < 3; p++)
                {
                    int at;
                    SuspectContentGroup g = t.States[p] == null ? null : t.States[p].Groups.Find(delegate(SuspectContentGroup x) { return x.Origin == origin; });
                    if (g == null || !index[p].TryGetValue(example.Hash, out at)) continue;
                    HeapContentInspector view = items[p].View;
                    long content = items[p].ContentOf(at);
                    HeapObject o = _phases[p].Heap.Get(content);
                    List<string[]> parts = view.Parts(content, 100);
                    Dictionary<string, string> prints = new Dictionary<string, string>(StringComparer.Ordinal);
                    g.ExampleKey = items[p].IsMap ? example.Text : null;
                    g.ExampleValue = parts.Count > 0 && o != null ? HeapContentInspector.SimpleName(o.ClassName) : Conceal(items[p], at, view.Describe(content, null, 1));
                    ulong print = view.Fingerprint(content);
                    g.ExampleChanged = seen && print != previousPrint;
                    foreach (string[] part in parts)
                    {
                        string old;
                        SuspectPart item = new SuspectPart { Name = part[0], Value = Conceal(items[p], at, part[1]) };
                        item.Changed = previous != null && (!previous.TryGetValue(part[0], out old) || old != part[2]);
                        if (item.Changed) changed.Add(part[0]);
                        if (!names.Contains(part[0])) names.Add(part[0]);
                        prints[part[0]] = part[2];
                        g.ExampleParts.Add(item);
                    }
                    previous = prints;
                    previousPrint = print;
                    seen = true;
                }
                // The changed fields come first, and every dump shows the same fields.
                List<string> shown = names.FindAll(delegate(string n) { return changed.Contains(n); });
                foreach (string n in names) if (!changed.Contains(n)) shown.Add(n);
                if (shown.Count > MaxExampleParts) shown.RemoveRange(MaxExampleParts, shown.Count - MaxExampleParts);
                shown.Sort(delegate(string a, string b) { return names.IndexOf(a).CompareTo(names.IndexOf(b)); });
                foreach (SuspectSnapshot s in t.States)
                    if (s != null)
                        foreach (SuspectContentGroup g in s.Groups)
                            if (g.Origin == origin)
                            {
                                g.HiddenParts = g.ExampleParts.RemoveAll(delegate(SuspectPart part) { return !shown.Contains(part.Name); });
                            }
            }
        }

        private static string Conceal(Items items, int at, string text)
        {
            return items.KeyName == null ? text : items.View.Conceal(text, items.Entries[at].Key);
        }

        private void AddPatterns(SuspectTarget t, Dictionary<string, long[]> patterns, Dictionary<string, string> examples)
        {
            List<string> names = new List<string>(patterns.Keys);
            names.Sort(delegate(string a, string b) {
                long x = Math.Max(patterns[a][0], Math.Max(patterns[a][1], patterns[a][2])), y = Math.Max(patterns[b][0], Math.Max(patterns[b][1], patterns[b][2]));
                return x != y ? y.CompareTo(x) : StringComparer.Ordinal.Compare(a, b);
            });
            const int limit = 6;
            int shown = names.Count > limit ? limit - 1 : names.Count;
            for (int i = 0; i < shown; i++) t.Patterns.Add(PatternRow(t, names[i], examples[names[i]], patterns[names[i]]));
            if (shown == names.Count) return;
            long[] rest = new long[3];
            for (int i = shown; i < names.Count; i++) for (int p = 0; p < 3; p++) rest[p] += patterns[names[i]][p];
            t.Patterns.Add(PatternRow(t, "その他 " + SuspectDeepDiveResult.Number(names.Count - shown) + " 種類", "", rest));
        }

        private static SuspectPatternRow PatternRow(SuspectTarget t, string pattern, string example, long[] counts)
        {
            SuspectPatternRow row = new SuspectPatternRow { Pattern = pattern, Example = example, Counts = new long?[3] };
            for (int p = 0; p < 3; p++) if (t.States[p] != null) row.Counts[p] = counts[p];
            return row;
        }

        private static void AddTypes(SuspectTarget t, Dictionary<string, long[]>[] types)
        {
            Dictionary<string, long> largest = new Dictionary<string, long>(StringComparer.Ordinal);
            foreach (Dictionary<string, long[]> phase in types)
                if (phase != null)
                    foreach (KeyValuePair<string, long[]> kv in phase)
                    {
                        long old;
                        largest.TryGetValue(kv.Key, out old);
                        largest[kv.Key] = Math.Max(old, kv.Value[1]);
                    }
            List<string> names = new List<string>(largest.Keys);
            names.Sort(delegate(string a, string b) {
                int order = largest[b].CompareTo(largest[a]);
                return order != 0 ? order : StringComparer.Ordinal.Compare(a, b);
            });
            const int limit = 6;
            for (int i = 0; i < Math.Min(limit, names.Count); i++)
            {
                bool rest = i == limit - 1 && names.Count > limit;
                SuspectTypeRow row = new SuspectTypeRow { ClassName = rest ? "その他" : names[i], Objects = new long?[3], Bytes = new long?[3] };
                for (int p = 0; p < 3; p++)
                {
                    if (types[p] == null) continue;
                    row.Objects[p] = row.Bytes[p] = 0;
                    for (int n = i; n < (rest ? names.Count : i + 1); n++)
                    {
                        long[] value;
                        if (!types[p].TryGetValue(names[n], out value)) continue;
                        row.Objects[p] += value[0];
                        row.Bytes[p] += value[1];
                    }
                }
                t.Types.Add(row);
            }
        }

        // =====================================================================
        // Items and fields, side by side
        // =====================================================================

        private static Dictionary<ulong, int> IndexOf(Items items, HashSet<ulong> wanted)
        {
            Dictionary<ulong, int> found = new Dictionary<ulong, int>();
            if (items != null)
                for (int i = 0; i < items.Hashes.Length; i++)
                    if (wanted.Contains(items.Hashes[i]) && !found.ContainsKey(items.Hashes[i])) found.Add(items.Hashes[i], i);
            return found;
        }

        private void AddSamples(SuspectTarget t, Items[] items, List<Example>[] examples)
        {
            Items last = items[_last];
            List<Example> chosen = new List<Example>();
            List<int> origins = new List<int>();
            HashSet<ulong> listed = new HashSet<ulong>();
            for (int origin = 0; origin < 3; origin++)
                if (last != null && examples[origin] != null)
                    foreach (Example e in examples[origin]) if (listed.Add(e.Hash)) { chosen.Add(e); origins.Add(origin); }
            // Items that are no longer there.
            for (int p = _last - 1; p >= 0; p--)
            {
                if (items[p] == null) continue;
                List<Example> gone = new List<Example>();
                int examined = 0;
                for (int i = 0; i < items[p].Hashes.Length && examined < 500; i++)
                {
                    ulong hash = items[p].Hashes[i];
                    if (last != null && last.Counts.ContainsKey(hash) || (p > 0 && items[0] != null && items[0].Counts.ContainsKey(hash))) continue;
                    examined++;
                    KeepSmallest(gone, new Example { Text = items[p].View.Label(items[p].Entries[i].Key, items[p].KeyName).Text, Hash = hash, Index = i }, 2);
                }
                foreach (Example e in gone) { chosen.Add(e); origins.Add(-1 - p); }
            }
            HashSet<ulong> wanted = new HashSet<ulong>();
            foreach (Example e in chosen) wanted.Add(e.Hash);
            Dictionary<ulong, int>[] index = new Dictionary<ulong, int>[3];
            for (int p = 0; p < 3; p++) index[p] = IndexOf(items[p], wanted);

            for (int i = 0; i < chosen.Count; i++)
            {
                SuspectValueRow row = new SuspectValueRow { Name = chosen[i].Text, Values = new string[3], Changed = new bool[3] };
                bool keyless = false;
                ulong previous = 0;
                bool existed = false, changed = false;
                for (int p = 0; p < 3; p++)
                {
                    if (t.States[p] == null) continue;
                    int at;
                    if (!index[p].TryGetValue(chosen[i].Hash, out at))
                    {
                        row.Values[p] = "";
                        row.Changed[p] = existed;
                        existed = false;
                        continue;
                    }
                    long content = items[p].ContentOf(at);
                    ulong print = items[p].View.Fingerprint(content);
                    row.Values[p] = Conceal(items[p], at, items[p].View.DescribeLines(content));
                    keyless |= !items[p].IsMap && items[p].View.Describe(content, null, 1) == chosen[i].Text;
                    int copies = items[p].Counts[chosen[i].Hash];
                    int line = row.Values[p].IndexOf('\n');
                    if (copies > 1) row.Values[p] = row.Values[p].Insert(line < 0 ? row.Values[p].Length : line, "  ×" + SuspectDeepDiveResult.Number(copies));
                    row.Changed[p] = existed ? print != previous : p > _first;
                    if (existed && print != previous) changed = true;
                    existed = true;
                    previous = print;
                }
                int origin = origins[i];
                row.Status = origin < 0 ? PhaseName(-1 - origin) + " の後に消失"
                    : origin == _last ? PhaseName(_last) + " で新規"
                    : PhaseName(origin) + " から残存" + (changed ? "・値が変化" : "");
                if (_first == _last) row.Status = "";
                if (keyless) row.Name = "（キーなし）";
                t.Samples.Add(row);
            }
        }

        // The object that holds the collection: SERVICE.cache.store -> the cache with its size limit.
        private static HeapObject ParentOf(HeapContentInspector view, HeapObject root, string path)
        {
            while (root != null && path.Length > 0)
            {
                int cut = path.LastIndexOf('\n');
                path = cut < 0 ? "" : path.Substring(0, cut);
                HeapObject parent = view.Follow(root, path);
                if (parent != null && parent.Kind == HeapObjectKind.Instance && view.Open(parent) == null) return parent;
            }
            return null;
        }

        // The field that refers to the collection itself.
        private static string FieldName(string member, string path)
        {
            foreach (string step in path.Split('\n')) if (step.StartsWith(".", StringComparison.Ordinal)) member = step.Substring(1);
            return member;
        }

        // The settings next to the collection, or the fields of the held object.
        private void AddFields(SuspectTarget t, Candidate c)
        {
            List<string> names = new List<string>();
            Dictionary<string, string[]> values = new Dictionary<string, string[]>(StringComparer.Ordinal);
            Dictionary<string, ulong[]> prints = new Dictionary<string, ulong[]>(StringComparer.Ordinal);
            for (int p = _last; p >= 0; p--)
            {
                Found f = c.At[p];
                if (f == null) continue;
                HeapContentInspector view = _phases[p].View;
                HeapObject owner = f.Target != null && !f.IsCollection && f.Target.Kind == HeapObjectKind.Instance ? f.Target
                    : f.Root != null ? ParentOf(view, f.Root, c.Path) : f.Owner;
                if (owner == null && c.Kind == "static" && f.OwnerClass != null)
                {
                    foreach (HeapStatic s in f.OwnerClass.Statics)
                    {
                        if (s.Name.StartsWith("<", StringComparison.Ordinal) || s.Name.StartsWith("$", StringComparison.Ordinal) || s.Name == "serialVersionUID") continue;
                        bool reference = s.Type == HeapObjectReader.TypeObject;
                        SetField(names, values, prints, p, s.Name, reference ? view.Describe(s.Bits, s.Name, 1) : view.DescribePrimitive(s.Bits, s.Type, s.Name),
                            reference ? view.Fingerprint(s.Bits) : (ulong)s.Bits);
                    }
                    continue;
                }
                if (owner == null || owner.Kind != HeapObjectKind.Instance || owner.Class == null) continue;
                if (owner == f.Target && HeapContentInspector.IsSecretName(FieldName(c.Member, c.Path))) view = _phases[p].Hidden;
                t.FieldOwner = owner.ClassName;
                t.FieldsOfValue |= owner == f.Target;
                foreach (HeapField field in _phases[p].Heap.FieldsOf(owner.Class))
                {
                    if (field.Name.StartsWith("this$", StringComparison.Ordinal) || values.ContainsKey(field.Name) && values[field.Name][p] != null) continue;
                    ulong print = field.Type == HeapObjectReader.TypeObject ? view.Fingerprint(_phases[p].Heap.RefAt(owner, field))
                        : (ulong)HeapObjectReader.ReadBits(owner.Body, field.Offset, field.Type);
                    SetField(names, values, prints, p, field.Name, view.DescribeField(owner, field, 1), print);
                }
            }
            // The row of the collection itself comes first.
            string member = FieldName(c.Member, c.Path);
            bool direct = c.Path.Length == 0 || c.Path[c.Path.LastIndexOf('\n') + 1] == '.';
            if (t.FieldOwner == null) t.FieldOwner = t.HolderClass;
            List<SuspectValueRow> rows = new List<SuspectValueRow>();
            foreach (string name in names)
            {
                SuspectValueRow row = new SuspectValueRow { Name = name, Status = "同じ", Values = new string[3], Changed = new bool[3] };
                int previous = -1;
                for (int p = 0; p < 3; p++)
                {
                    if (t.States[p] == null) continue;
                    row.Values[p] = values[name][p] ?? "";
                    if (values[name][p] == null) continue;
                    row.Changed[p] = previous < 0 ? p > _first : prints[name][p] != prints[name][previous];
                    // All items of the collection itself have been read.
                    SuspectSnapshot s = t.States[p];
                    if (name == member && direct && s.IsCollection && s.ValueText != "null")
                    {
                        row.Values[p] = s.ValueText + "(" + SuspectDeepDiveResult.Number(s.Count) + "件)";
                        if (previous >= 0) row.Changed[p] = t.ItemsMatched ? s.Added + s.Removed > 0 : s.Count != t.States[previous].Count;
                    }
                    if (row.Changed[p]) row.Status = "変化";
                    previous = p;
                }
                if (name == member) rows.Insert(0, row);
                else rows.Add(row);
            }
            int first = rows.Count > 0 && rows[0].Name == member ? 1 : 0;
            foreach (bool changed in new bool[] { true, false })
                for (int i = 0; i < rows.Count && t.Fields.Count < MaxFieldRows; i++)
                    if ((i < first) ? changed : (rows[i].Status == "変化") == changed) t.Fields.Add(rows[i]);
            if (rows.Count > t.Fields.Count)
                t.Notes.Add("保持元のフィールドは " + rows.Count.ToString(CultureInfo.InvariantCulture) + " 個のうち、変化したものを優先して " +
                    t.Fields.Count.ToString(CultureInfo.InvariantCulture) + " 個を表示しています。");
        }

        private static void SetField(List<string> names, Dictionary<string, string[]> values, Dictionary<string, ulong[]> prints, int phase,
            string name, string text, ulong print)
        {
            if (!values.ContainsKey(name))
            {
                names.Add(name);
                values.Add(name, new string[3]);
                prints.Add(name, new ulong[3]);
            }
            values[name][phase] = text;
            prints[name][phase] = print;
        }

        // =====================================================================
        // Explanation
        // =====================================================================

        private void AddClassEvidence(SuspectTarget t)
        {
            if (t.ItemType.Length == 0 || ClassClassifier.IsJdkClass(ClassClassifier.ExtractBaseClassName(t.ItemType))) return;
            foreach (TimeSeriesClassRow row in _report.LeakSuspects)
                if (row.ClassName == t.ItemType)
                {
                    string text = SuspectRank(row);
                    if (!t.Evidence.Contains(text)) t.Evidence.Add(text);
                }
            if (_report.JhatResult == null || !_report.JhatResult.HasData) return;
            JhatSnapshot[] snapshots = { _report.JhatResult.Before, _report.JhatResult.During, _report.JhatResult.After };
            List<string> counts = new List<string>();
            foreach (JhatSnapshot s in snapshots) if (s != null) counts.Add(SuspectDeepDiveResult.Number(s.StatsOf(t.ItemType).Count));
            t.Evidence.Add("jhat の " + HeapContentInspector.SimpleName(t.ItemType) + " " + string.Join(" → ", counts.ToArray()) + " 件");
        }

        private void AddTargetNotes(SuspectTarget t, Candidate c)
        {
            for (int p = 0; p < 3; p++)
            {
                if (c.At[p] == null) continue;
                if (c.At[p].Copies > 1 && c.Kind == "static")
                    t.Notes.Add(string.Format(CultureInfo.InvariantCulture, "{0} では、同じ名前のクラスが {1} 個ロードされています（ClassLoader が重複している可能性があります）。要素数が最も多いものを表示しています。",
                        PhaseName(p), c.At[p].Copies));
                else if (c.At[p].Copies > 1 && c.Kind == "instance")
                    t.Notes.Add(string.Format(CultureInfo.InvariantCulture, "{0} では、同じクラスのインスタンスが {1} 個あります。同じ文字列フィールドを持つインスタンスを優先し、該当しない場合は要素数が最も多いものを表示しています。",
                        PhaseName(p), SuspectDeepDiveResult.Number(c.At[p].Copies)));
                if (t.States[p].SizeTruncated)
                    t.Notes.Add(PhaseName(p) + " の容量は、到達できるオブジェクトが " + SuspectDeepDiveResult.Number(_options.MaxReachableObjects) + " 個を超えるため、途中までの値です。");
            }
            if (!_options.HideValues && HeapContentInspector.IsSecretName(FieldName(t.Member, t.Path)))
                t.Notes.Add("名前から機密情報と考えられるため、値の種類と長さだけを表示しています。");
            if (!t.ItemsMatched)
                t.Notes.Add("要素が " + SuspectDeepDiveResult.Number(_options.MaxEntries) + " 件を超えるため、1 件ずつの照合は行わず、件数と、先頭 100,000 件の種類だけを表示しています。");
        }

        private void WriteHeadline(SuspectTarget t, Candidate c)
        {
            SuspectSnapshot first = t.States[_first], last = t.States[_last], middle = _first < 1 && _last > 1 ? t.States[1] : null;
            string from = PhaseName(_first), to = PhaseName(_last);
            string unit = t.Unit = c.ByThread ? " スレッド" : " 件";
            long growth = last.IsCollection || first.IsCollection ? last.Count - first.Count : last.Bytes - first.Bytes;
            bool peak = middle != null && (last.IsCollection || first.IsCollection || middle.IsCollection ? middle.Count > Math.Max(first.Count, last.Count)
                : middle.Bytes > Math.Max(first.Bytes, last.Bytes));
            t.Outcome = _first == _last ? "単一時点" : growth > 0 ? "増えたまま残存" : peak ? "一時的に増加" : growth < 0 ? "減少" : "増減なし";
            string now = SuspectDeepDiveResult.Number(last.Count) + unit + "・" + last.SizeText;
            string kind = t.ItemType.Length == 0 || t.ItemType == "null" ? "データ" : HeapContentInspector.SimpleName(t.ItemType);
            if (_first == _last)
            {
                t.Headline = last.IsCollection ? to + " の時点で " + kind + " を " + now + " 保持しています。" : to + " の時点で " + last.ValueText + " を保持しています。";
                t.Detail = "比較するダンプがないため、前後の変化は判定していません。";
                return;
            }
            if (!first.IsCollection && !last.IsCollection)
            {
                bool same = first.ValueText == last.ValueText && first.Bytes == last.Bytes;
                t.Headline = !last.HolderExists ? (first.HolderExists ? from + " の " + Shown(first) + "は、" + to + " には残っていません。"
                        : "During の " + Shown(middle) + "は、" + to + " には残っていません。一時的な使用と考えられます。")
                    : !first.HolderExists ? NotYet(t) + to + " では " + Shown(last) + "を保持しています。"
                    : same ? "前後とも同じ大きさの " + last.ValueText + " を保持しています（" + last.SizeText + "）。"
                    : from + " の " + Shown(first) + "が、" + to + " では " + Shown(last) + "になっています。";
                t.Detail = "";
                return;
            }

            long kept = 0, addedMiddle = 0, addedLast = 0;
            foreach (SuspectContentGroup g in last.Groups)
            {
                if (g.Origin == _first) kept = g.Count;
                else if (g.Origin == _last) addedLast = g.Count;
                else addedMiddle = g.Count;
            }
            if (!t.ItemsMatched)
                t.Headline = from + " の " + SuspectDeepDiveResult.Number(first.Count) + unit + "が、" + to + " では " + now + " になっています。";
            else if (last.Count == 0 && middle != null && middle.Count > first.Count)
                t.Headline = "During で " + SuspectDeepDiveResult.Number(middle.Count) + unit + "（" + middle.SizeText + "）まで増えましたが、" + to +
                    (last.HolderExists ? " では空です。" : " には残っていません。") + "一時的な使用と考えられます。";
            else if (last.Count == 0)
                t.Headline = first.Count == 0 ? "前後とも空です。" : from + " の " + SuspectDeepDiveResult.Number(first.Count) + unit + "は、" + to + " ではすべてなくなっています。";
            else if (first.Count == 0)
                t.Headline = (first.HolderExists ? from + " では空でしたが、" : NotYet(t)) + to + " では " + kind + " が " + now + " 入ったままです。";
            else if (last.Count > first.Count)
                t.Headline = (kept == first.Count ? from + " の " + SuspectDeepDiveResult.Number(kept) + unit + "が 1 件も消えずに残り、"
                    : from + " の " + SuspectDeepDiveResult.Number(first.Count) + unit + "のうち " + SuspectDeepDiveResult.Number(kept) + unit + "が残り、") +
                    kind + " が " + SuspectDeepDiveResult.Number(addedMiddle + addedLast) + unit + "加わって、" + to + " は " + now + " です。";
            else if (kept == last.Count && last.Count == first.Count)
                t.Headline = from + " と同じ " + SuspectDeepDiveResult.Number(kept) + unit + "のデータが " + to + " にも残っています（" + last.SizeText + "）。";
            else if (last.Count == first.Count)
                t.Headline = "件数は同じ " + SuspectDeepDiveResult.Number(last.Count) + unit + "ですが、" + SuspectDeepDiveResult.Number(last.Count - kept) + unit + "が入れ替わっています。";
            else
                t.Headline = from + " の " + SuspectDeepDiveResult.Number(first.Count) + unit + "から " + now + " に減っています。残っているのは " + SuspectDeepDiveResult.Number(kept) + unit + "です。";

            List<string> details = new List<string>();
            if (t.ItemsMatched && middle != null && last.Count > 0 && addedMiddle + addedLast > 0)
            {
                string text = "";
                if (middle.Added > 0)
                    text = "During に加わった " + SuspectDeepDiveResult.Number(middle.Added) + unit + (addedMiddle == middle.Added ? "はすべて "
                        : "のうち " + SuspectDeepDiveResult.Number(addedMiddle) + unit + "が ") + to + " にも残っています。";
                details.Add(text + (addedLast > 0 ? to + " で新たに " + SuspectDeepDiveResult.Number(addedLast) + unit + "加わりました。" : to + " で新たに加わったものはありません。"));
            }
            SuspectContentGroup stayed = GroupOf(last, _first);
            if (stayed != null && stayed.ComparedValues > 0)
                details.Add(stayed.ChangedValues == 0
                    ? from + " から残る項目の値は" + (stayed.ComparedValues < kept ? "、照合した " + SuspectDeepDiveResult.Number(stayed.ComparedValues) + unit + "では" : "") + "すべて同じで、更新されていません。"
                    : from + " から残る項目を " + SuspectDeepDiveResult.Number(stayed.ComparedValues) + unit + "照合し、" + SuspectDeepDiveResult.Number(stayed.ChangedValues) + unit + "で値が変わっていました。");
            t.Detail = string.Join(" ", details.ToArray());
        }

        private string NotYet(SuspectTarget t)
        {
            return PhaseName(_first) + (t.Kind == "static" ? " では未ロードでしたが、" : " には存在しませんでしたが、");
        }

        private static string Shown(SuspectSnapshot s)
        {
            return s.ValueText + (s.IsCollection ? " " + SuspectDeepDiveResult.Number(s.Count) + " 件" : "") + "（" + s.SizeText + "）";
        }
    }
}
