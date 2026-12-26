using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace JavaHeapDumpTool
{
    // A collection found in the heap. Object is what the holder refers to; Inner stores the
    // elements (they differ for Collections.synchronizedMap, HashSet, Properties and so on).
    internal sealed class HeapContainer
    {
        public HeapObject Object;
        public HeapObject Inner;
        public HeapShape Shape;
        public bool IsMap;
        public long Count;    // -1: known only after the entries are read
        public long Capacity; // -1: not applicable
    }

    // Lists, sets and arrays keep the element in Key and leave Value at 0.
    internal struct HeapEntry
    {
        public long Key;
        public long Value;
    }

    internal enum HeapStorage { Table, ConcurrentTable, Alternating, Tree, SkipList, Enum, Pair, Array, Linked, Ring, Segments, Delegate }

    internal sealed class HeapShape
    {
        public HeapStorage Storage;
        public bool IsMap;
        public string Data;
        public string Size;
        public string Key;
        public string Value;
    }

    // Identity of a map key or a list element. Object addresses change when the collector moves
    // objects, so two dumps are matched by content: Hash is equal for equal content.
    internal struct HeapLabel
    {
        public string Text;
        public string Pattern;
        public ulong Hash;
    }

    internal sealed class HeapReachable
    {
        public long Objects;
        public long Bytes;
        public bool Truncated;
        // class name -> { objects, bytes }
        public readonly Dictionary<string, long[]> Types = new Dictionary<string, long[]>(StringComparer.Ordinal);

        public long[] TypeOf(string className)
        {
            long[] type;
            if (!Types.TryGetValue(className, out type)) Types.Add(className, type = new long[2]);
            return type;
        }
    }

    // The objects that a walk has found and those that it still has to visit. HotSpot IDs are addresses
    // that are multiples of 8, so that two bits for each address need a fraction of the memory of a hash
    // set. The pages are visited in ascending order: the file is read almost sequentially, and an object
    // that is found further on is visited in the same sweep.
    internal sealed class HeapFrontier
    {
        private sealed class Page
        {
            public ulong Key;
            public bool Queued;
            // For 32,768 addresses: found (even index), not yet visited (odd index)
            public readonly ulong[] Bits = new ulong[1024];
        }

        private const int Recent = 64;
        private readonly Dictionary<ulong, Page> _pages = new Dictionary<ulong, Page>();
        // References jump between a few areas of the heap (nodes, keys, values).
        private readonly Page[] _recent = new Page[Recent];
        private readonly List<Page> _sweep = new List<Page>(); // binary heap, smallest key first
        private readonly List<Page> _later = new List<Page>(); // behind the current page: for the next sweep
        private Page _current;
        private int _word;
        private bool _again;

        // Objects in excluded are remembered, but not visited.
        public void Add(long id, HashSet<long> excluded)
        {
            if (id == 0) return;
            ulong slot = (ulong)id >> 3 | (ulong)id << 61; // rotated: every ID has a bit of its own
            ulong key = slot >> 15;
            Page page = _recent[(int)key & (Recent - 1)];
            if (page == null || page.Key != key)
            {
                if (!_pages.TryGetValue(key, out page)) _pages.Add(key, page = new Page { Key = key });
                _recent[(int)key & (Recent - 1)] = page;
            }
            int word = (int)(slot >> 6) & 511;
            ulong bit = 1UL << (int)(slot & 63);
            if ((page.Bits[2 * word] & bit) != 0) return;
            page.Bits[2 * word] |= bit;
            if (excluded != null && excluded.Contains(id)) return;
            page.Bits[2 * word + 1] |= bit;
            if (page == _current) _again |= word < _word;
            else if (!page.Queued)
            {
                page.Queued = true;
                if (_current == null || key > _current.Key) Push(page); else _later.Add(page);
            }
        }

        // The next object to visit, or 0.
        public long Next()
        {
            while (true)
            {
                if (_current != null)
                {
                    ulong[] bits = _current.Bits;
                    for (; _word < 512; _word++)
                    {
                        ulong open = bits[2 * _word + 1];
                        if (open == 0) continue;
                        ulong lowest = open & (~open + 1);
                        bits[2 * _word + 1] = open ^ lowest;
                        ulong slot = _current.Key << 15 | (ulong)(uint)_word << 6 | (ulong)(uint)BitIndex[(int)(unchecked(lowest * DeBruijn) >> 58)];
                        return (long)(slot << 3 | slot >> 61);
                    }
                    _word = 0;
                    if (_again) { _again = false; continue; }
                    _current.Queued = false;
                    _current = null;
                }
                if (_sweep.Count == 0)
                {
                    foreach (Page page in _later) Push(page);
                    _later.Clear();
                    if (_sweep.Count == 0) return 0;
                }
                _current = Pop();
            }
        }

        private const ulong DeBruijn = 0x03F79D71B4CB0A89UL;
        private static readonly byte[] BitIndex = CreateBitIndex();

        private static byte[] CreateBitIndex()
        {
            byte[] index = new byte[64];
            for (int i = 0; i < 64; i++) index[(int)(unchecked((1UL << i) * DeBruijn) >> 58)] = (byte)i;
            return index;
        }

        private void Push(Page page)
        {
            int at = _sweep.Count;
            _sweep.Add(page);
            while (at > 0 && _sweep[(at - 1) / 2].Key > page.Key) { _sweep[at] = _sweep[(at - 1) / 2]; at = (at - 1) / 2; }
            _sweep[at] = page;
        }

        private Page Pop()
        {
            Page first = _sweep[0], last = _sweep[_sweep.Count - 1];
            _sweep.RemoveAt(_sweep.Count - 1);
            int at = 0, count = _sweep.Count;
            if (count == 0) return first;
            while (2 * at + 1 < count)
            {
                int child = 2 * at + 1;
                if (child + 1 < count && _sweep[child + 1].Key < _sweep[child].Key) child++;
                if (_sweep[child].Key >= last.Key) break;
                _sweep[at] = _sweep[child];
                at = child;
            }
            _sweep[at] = last;
            return first;
        }
    }

    internal struct HeapThreadLocal
    {
        public string ThreadName;
        public long ThreadNameId; // the java.lang.String, so that thread names can serve as map keys
        public long ValueId;
        public string ValueClass;
    }

    // Explains objects read by HeapObjectReader: which collection it is, what is stored in it
    // and how to show a value without printing credentials.
    internal sealed class HeapContentInspector
    {
        private const int MaxText = 40;
        private const int MaxFields = 6;
        private const int NestedContainerLimit = 32;
        private const int CountLimit = 20000;

        private static readonly List<HeapShape> Shapes = new List<HeapShape>();
        private static readonly Dictionary<string, int> ShapeByClass = CreateShapes();

        private readonly HeapObjectReader _heap;
        private readonly bool _hideValues;
        private HashSet<long> _staticTargets;

        public HeapContentInspector(HeapObjectReader heap, bool hideValues)
        {
            _heap = heap;
            _hideValues = hideValues;
        }

        // =====================================================================
        // Collections
        // =====================================================================

        private static Dictionary<string, int> CreateShapes()
        {
            Dictionary<string, int> map = new Dictionary<string, int>(StringComparer.Ordinal);
            Shapes.Add(null); // index 0 = not a collection
            AddShape(map, HeapStorage.Table, true, "table", "size", "key", "value", "java.util.HashMap");
            AddShape(map, HeapStorage.Table, true, "table", "size", "referent", "value", "java.util.WeakHashMap");
            AddShape(map, HeapStorage.Table, true, "table", "count", "key", "value", "java.util.Hashtable");
            AddShape(map, HeapStorage.ConcurrentTable, true, "table", "baseCount", "key", "val", "java.util.concurrent.ConcurrentHashMap");
            AddShape(map, HeapStorage.Alternating, true, "table", "size", null, null,
                "java.util.IdentityHashMap", "java.util.ImmutableCollections$MapN");
            AddShape(map, HeapStorage.Tree, true, "root", "size", "key", "value", "java.util.TreeMap");
            AddShape(map, HeapStorage.SkipList, true, "head", null, "key", null, "java.util.concurrent.ConcurrentSkipListMap");
            AddShape(map, HeapStorage.Enum, true, "vals", "size", null, null, "java.util.EnumMap");
            AddShape(map, HeapStorage.Pair, true, null, null, "k0", "v0", "java.util.ImmutableCollections$Map1");
            AddShape(map, HeapStorage.Pair, true, null, null, "k", "v", "java.util.Collections$SingletonMap");
            AddShape(map, HeapStorage.Pair, false, null, null, "e0", "e1",
                "java.util.ImmutableCollections$List12", "java.util.ImmutableCollections$Set12");
            AddShape(map, HeapStorage.Pair, false, null, null, "element", null,
                "java.util.Collections$SingletonList", "java.util.Collections$SingletonSet");
            AddShape(map, HeapStorage.Array, false, "elementData", "size", null, null, "java.util.ArrayList");
            AddShape(map, HeapStorage.Array, false, "elementData", "elementCount", null, null, "java.util.Vector");
            AddShape(map, HeapStorage.Array, false, "queue", "size", null, null,
                "java.util.PriorityQueue", "java.util.concurrent.PriorityBlockingQueue",
                "java.util.concurrent.ScheduledThreadPoolExecutor$DelayedWorkQueue");
            AddShape(map, HeapStorage.Array, false, "a", null, null, null, "java.util.Arrays$ArrayList");
            AddShape(map, HeapStorage.Array, false, "array", null, null, null, "java.util.concurrent.CopyOnWriteArrayList");
            AddShape(map, HeapStorage.Array, false, "items", null, null, null, "java.util.concurrent.ArrayBlockingQueue");
            AddShape(map, HeapStorage.Array, false, "elements", null, null, null,
                "java.util.ImmutableCollections$ListN", "java.util.ImmutableCollections$SetN");
            AddShape(map, HeapStorage.Linked, false, "first", "size", "item", null, "java.util.LinkedList");
            AddShape(map, HeapStorage.Linked, false, "first", "count", "item", null, "java.util.concurrent.LinkedBlockingDeque");
            AddShape(map, HeapStorage.Linked, false, "head", "count", "item", null, "java.util.concurrent.LinkedBlockingQueue");
            AddShape(map, HeapStorage.Linked, false, "head", null, "item", null,
                "java.util.concurrent.ConcurrentLinkedQueue", "java.util.concurrent.ConcurrentLinkedDeque",
                "java.util.concurrent.LinkedTransferQueue");
            AddShape(map, HeapStorage.Ring, false, "elements", null, null, null, "java.util.ArrayDeque");
            AddShape(map, HeapStorage.Segments, true, "segments", null, "key", "valueReference", "com.google.common.cache.LocalCache");
            AddShape(map, HeapStorage.Delegate, true, "map", null, null, null, "java.util.Properties");
            AddShape(map, HeapStorage.Delegate, true, "m", null, null, null,
                "java.util.Collections$UnmodifiableMap", "java.util.Collections$SynchronizedMap", "java.util.Collections$CheckedMap");
            AddShape(map, HeapStorage.Delegate, false, "c", null, null, null,
                "java.util.Collections$UnmodifiableCollection", "java.util.Collections$SynchronizedCollection",
                "java.util.Collections$CheckedCollection");
            AddShape(map, HeapStorage.Delegate, false, "map", null, null, null,
                "java.util.HashSet", "java.util.concurrent.ConcurrentHashMap$CollectionView");
            AddShape(map, HeapStorage.Delegate, false, "m", null, null, null,
                "java.util.TreeSet", "java.util.concurrent.ConcurrentSkipListSet", "java.util.Collections$SetFromMap");
            AddShape(map, HeapStorage.Delegate, false, "al", null, null, null, "java.util.concurrent.CopyOnWriteArraySet");
            AddShape(map, HeapStorage.Delegate, false, "q", null, null, null, "java.util.concurrent.DelayQueue");
            return map;
        }

        private static void AddShape(Dictionary<string, int> map, HeapStorage storage, bool isMap, string data, string size,
            string key, string value, params string[] classNames)
        {
            Shapes.Add(new HeapShape { Storage = storage, IsMap = isMap, Data = data, Size = size, Key = key, Value = value });
            foreach (string name in classNames) map.Add(name, Shapes.Count - 1);
        }

        private static readonly HeapShape ObjectArrayShape = new HeapShape { Storage = HeapStorage.Array };

        // Subclasses (for example an LRU cache that extends LinkedHashMap) use the shape of their superclass.
        private HeapShape ShapeOf(HeapClass c)
        {
            if (c.ContainerKind < 0)
            {
                int kind = 0;
                HeapClass current = c;
                for (int guard = 0; current != null && kind == 0 && guard < 64; guard++)
                {
                    ShapeByClass.TryGetValue(current.Name, out kind);
                    current = _heap.ClassById(current.SuperId);
                }
                c.ContainerKind = kind;
            }
            return Shapes[c.ContainerKind];
        }

        public HeapContainer Open(HeapObject o)
        {
            HeapObject current = o;
            bool? isMap = null;
            for (int guard = 0; current != null && guard < 8; guard++)
            {
                HeapShape shape = current.Kind == HeapObjectKind.ObjectArray ? ObjectArrayShape
                    : current.Kind == HeapObjectKind.Instance && current.Class != null ? ShapeOf(current.Class) : null;
                if (shape == null) return null;
                if (isMap == null) isMap = shape.IsMap;
                if (shape.Storage == HeapStorage.Delegate)
                {
                    HeapObject target = _heap.Get(_heap.Ref(current, shape.Data));
                    // Properties stored its entries in Hashtable itself up to JDK 8.
                    if (target == null && _heap.IsA(current.Class, "java.util.Hashtable"))
                        shape = Shapes[ShapeByClass["java.util.Hashtable"]];
                    else
                    {
                        current = target;
                        continue;
                    }
                }
                HeapContainer container = new HeapContainer { Object = o, Inner = current, Shape = shape, IsMap = isMap.Value };
                Measure(container);
                return container;
            }
            return null;
        }

        private HeapObject ArrayOf(HeapContainer c)
        {
            HeapObject data = c.Inner.Kind == HeapObjectKind.ObjectArray ? c.Inner : _heap.Get(_heap.Ref(c.Inner, c.Shape.Data));
            return data != null && data.Kind == HeapObjectKind.ObjectArray ? data : null;
        }

        private void Measure(HeapContainer c)
        {
            HeapShape shape = c.Shape;
            c.Capacity = -1;
            c.Count = -1;
            HeapObject array = shape.Storage == HeapStorage.Table || shape.Storage == HeapStorage.ConcurrentTable ||
                shape.Storage == HeapStorage.Array || shape.Storage == HeapStorage.Ring ? ArrayOf(c) : null;
            if (array != null) c.Capacity = array.Length;

            long size;
            if (shape.Storage == HeapStorage.ConcurrentTable)
            {
                _heap.Number(c.Inner, shape.Size, out size);
                HeapObject cells = _heap.Get(_heap.Ref(c.Inner, "counterCells"));
                if (cells != null && cells.Kind == HeapObjectKind.ObjectArray)
                    foreach (long id in _heap.Refs(cells, 0, cells.Length))
                    {
                        long cell;
                        if (_heap.Number(_heap.Get(id), "value", out cell)) size += cell;
                    }
                c.Count = Math.Max(0, size);
            }
            else if (shape.Storage == HeapStorage.Ring)
            {
                long head, tail;
                if (c.Capacity > 0 && _heap.Number(c.Inner, "head", out head) && _heap.Number(c.Inner, "tail", out tail) &&
                    head >= 0 && tail >= 0 && head < c.Capacity && tail < c.Capacity)
                {
                    long diff = tail - head;
                    c.Count = diff >= 0 ? diff : diff + c.Capacity;
                }
                else
                {
                    c.Count = 0;
                }
            }
            else if (shape.Storage == HeapStorage.Pair)
            {
                c.Count = ReadEntries(c, 2).Count;
            }
            else if (shape.Size != null && _heap.Number(c.Inner, shape.Size, out size))
            {
                c.Count = size;
            }
            else if (shape.Size != null && _heap.Number(_heap.Get(_heap.Ref(c.Inner, shape.Size)), "value", out size))
            {
                c.Count = size; // LinkedBlockingQueue counts with an AtomicInteger
            }
            else if (shape.Storage == HeapStorage.Array)
            {
                c.Count = 0;
                if (array != null)
                    foreach (long id in _heap.Refs(array, 0, array.Length)) if (id != 0) c.Count++;
            }
            else if (shape.Storage == HeapStorage.Segments)
            {
                c.Count = 0;
                HeapObject segments = ArrayOf(c);
                if (segments != null)
                    foreach (long id in _heap.Refs(segments, 0, segments.Length))
                        if (_heap.Number(_heap.Get(id), "count", out size)) c.Count += size;
            }
        }

        // Nodes are visited in ascending address order so that the file is read almost sequentially.
        public List<HeapEntry> ReadEntries(HeapContainer c, int limit)
        {
            List<HeapEntry> entries = new List<HeapEntry>();
            HeapShape shape = c.Shape;
            // The stored size also ends the walk of a chain that was linked into a loop.
            if (c.Count >= 0 && shape.Storage != HeapStorage.ConcurrentTable) limit = (int)Math.Min(limit, c.Count);
            if (limit <= 0) return entries;
            switch (shape.Storage)
            {
                case HeapStorage.Table:
                case HeapStorage.ConcurrentTable:
                    {
                        List<long> nodes = new List<long>();
                        AddRefs(nodes, ArrayOf(c));
                        ReadChains(nodes, shape, limit, entries);
                        break;
                    }
                case HeapStorage.Segments:
                    {
                        List<long> nodes = new List<long>();
                        HeapObject segments = ArrayOf(c);
                        if (segments != null)
                            foreach (long id in _heap.Refs(segments, 0, segments.Length))
                                AddRefs(nodes, _heap.Get(_heap.Ref(_heap.Get(_heap.Ref(_heap.Get(id), "table")), "array")));
                        ReadChains(nodes, shape, limit, entries);
                        break;
                    }
                case HeapStorage.Tree:
                    {
                        List<long> layer = new List<long>();
                        layer.Add(_heap.Ref(c.Inner, shape.Data));
                        while (layer.Count > 0 && entries.Count < limit)
                        {
                            layer.Sort();
                            List<long> next = new List<long>();
                            foreach (long id in layer)
                            {
                                HeapObject node = _heap.Get(id);
                                if (node == null || entries.Count >= limit) continue;
                                entries.Add(new HeapEntry { Key = _heap.Ref(node, shape.Key), Value = _heap.Ref(node, shape.Value) });
                                AddRef(next, _heap.Ref(node, "left"));
                                AddRef(next, _heap.Ref(node, "right"));
                            }
                            layer = next;
                        }
                        break;
                    }
                case HeapStorage.SkipList:
                case HeapStorage.Linked:
                    foreach (HeapEntry entry in Chain(c))
                    {
                        entries.Add(entry);
                        if (entries.Count == limit) break;
                    }
                    break;
                case HeapStorage.Alternating:
                    {
                        HeapObject table = ArrayOf(c);
                        if (table == null) break;
                        long[] ids = _heap.Refs(table, 0, table.Length);
                        for (int i = 0; i + 1 < ids.Length && entries.Count < limit; i += 2)
                            if (ids[i] != 0) entries.Add(new HeapEntry { Key = ids[i], Value = ids[i + 1] });
                        break;
                    }
                case HeapStorage.Enum:
                    {
                        HeapObject values = ArrayOf(c), keys = _heap.Get(_heap.Ref(c.Inner, "keyUniverse"));
                        if (values == null || keys == null) break;
                        long[] v = _heap.Refs(values, 0, values.Length), k = _heap.Refs(keys, 0, keys.Length);
                        for (int i = 0; i < v.Length && i < k.Length && entries.Count < limit; i++)
                            if (v[i] != 0) entries.Add(new HeapEntry { Key = k[i], Value = v[i] });
                        break;
                    }
                case HeapStorage.Pair:
                    {
                        long first = _heap.Ref(c.Inner, shape.Key), second = shape.Value == null ? 0 : _heap.Ref(c.Inner, shape.Value);
                        if (shape.IsMap) { entries.Add(new HeapEntry { Key = first, Value = second }); break; }
                        if (first != 0) entries.Add(new HeapEntry { Key = first });
                        HeapObject other = _heap.Get(second);
                        // List12 and Set12 mark an unused second slot with a plain java.lang.Object.
                        if (other != null && other.ClassName != "java.lang.Object" && entries.Count < limit)
                            entries.Add(new HeapEntry { Key = second });
                        break;
                    }
                case HeapStorage.Array:
                    {
                        HeapObject array = ArrayOf(c);
                        if (array == null) break;
                        bool sized = shape.Size != null;
                        foreach (long id in _heap.Refs(array, 0, sized ? limit : array.Length))
                            if ((sized || id != 0) && entries.Count < limit) entries.Add(new HeapEntry { Key = id });
                        break;
                    }
                case HeapStorage.Ring:
                    {
                        HeapObject array = ArrayOf(c);
                        if (array == null || array.Length <= 0) break;
                        long head;
                        if (!_heap.Number(c.Inner, "head", out head) || head < 0 || head >= array.Length) break;
                        long[] ids = _heap.Refs(array, 0, array.Length);
                        if (ids.Length == 0) break;
                        int n = Math.Min(limit, ids.Length);
                        for (int i = 0; i < n; i++) entries.Add(new HeapEntry { Key = ids[(int)((head + i) % ids.Length)] });
                        break;
                    }
            }
            if (c.IsMap || !shape.IsMap) return entries;
            for (int i = 0; i < entries.Count; i++) entries[i] = new HeapEntry { Key = entries[i].Key }; // a set backed by a map
            return entries;
        }

        // A skip list and a linked queue are read node by node.
        private IEnumerable<HeapEntry> Chain(HeapContainer c)
        {
            const long maxSteps = 20000000;
            HeapObject node = _heap.Get(_heap.Ref(c.Inner, c.Shape.Data));
            if (c.Shape.Storage == HeapStorage.SkipList)
            {
                HeapObject index = node;
                int downGuard = 0;
                for (HeapObject down = index; down != null && ++downGuard < 64; )
                {
                    index = down;
                    long downId = _heap.Ref(down, "down");
                    if (downId == 0 || downId == down.Id) break;
                    down = _heap.Get(downId);
                }
                long steps = 0;
                for (node = _heap.Get(_heap.Ref(index, "node")); node != null && ++steps <= maxSteps; )
                {
                    long key = _heap.Ref(node, "key"), value = _heap.Ref(node, _heap.HasRef(node, "val") ? "val" : "value");
                    if (key != 0 && value != 0) yield return new HeapEntry { Key = key, Value = value };
                    long next = _heap.Ref(node, "next");
                    node = next == 0 || next == node.Id ? null : _heap.Get(next);
                }
                yield break;
            }
            long linkedSteps = 0;
            while (node != null && ++linkedSteps <= maxSteps)
            {
                long item = _heap.Ref(node, c.Shape.Key), next = _heap.Ref(node, "next");
                if (item != 0 && item != node.Id) yield return new HeapEntry { Key = item };
                node = next == 0 || next == node.Id ? null : _heap.Get(next);
            }
        }

        // Counts the items of a collection that does not store its size, without keeping them.
        public long CountEntries(HeapContainer c, int limit)
        {
            if (c.Count >= 0) return c.Count;
            if (c.Shape.Storage != HeapStorage.SkipList && c.Shape.Storage != HeapStorage.Linked) return ReadEntries(c, limit).Count;
            int count = 0;
            foreach (HeapEntry entry in Chain(c)) if (++count == limit) break;
            return count;
        }

        private static void AddRef(List<long> list, long id)
        {
            if (id != 0) list.Add(id);
        }

        private void AddRefs(List<long> list, HeapObject array)
        {
            if (array == null || array.Kind != HeapObjectKind.ObjectArray) return;
            foreach (long id in _heap.Refs(array, 0, array.Length)) AddRef(list, id);
        }

        private void ReadChains(List<long> layer, HeapShape shape, int limit, List<HeapEntry> entries)
        {
            HashSet<long> resizeTables = null;
            HashSet<long> seenNodes = null;
            int depth = 0;
            HeapClass cachedClass = null;
            HeapField cachedKey = null, cachedVal = null, cachedNext = null;
            bool cachedIsTreeBin = false, cachedIsReservation = false, cachedIsForwarding = false;
            bool isConcurrent = shape.Storage == HeapStorage.ConcurrentTable;
            bool isSegments = shape.Storage == HeapStorage.Segments;

            while (layer.Count > 0 && entries.Count < limit)
            {
                layer.Sort();
                depth++;
                if (depth == 32 && seenNodes == null) seenNodes = new HashSet<long>();
                List<long> next = new List<long>();
                for (int i = 0; i < layer.Count && entries.Count < limit; i++)
                {
                    long id = layer[i];
                    if (seenNodes != null && !seenNodes.Add(id)) continue;
                    HeapObject node = _heap.Get(id);
                    if (node == null || node.Kind != HeapObjectKind.Instance || node.Class == null) continue;

                    if (node.Class != cachedClass)
                    {
                        cachedClass = node.Class;
                        cachedIsTreeBin = cachedIsReservation = cachedIsForwarding = false;
                        if (isConcurrent)
                        {
                            string name = cachedClass.Name;
                            cachedIsTreeBin = name.EndsWith("$TreeBin", StringComparison.Ordinal);
                            cachedIsReservation = !cachedIsTreeBin && name.EndsWith("$ReservationNode", StringComparison.Ordinal);
                            cachedIsForwarding = !cachedIsTreeBin && !cachedIsReservation && name.EndsWith("$ForwardingNode", StringComparison.Ordinal);
                        }
                        if (!cachedIsTreeBin && !cachedIsReservation && !cachedIsForwarding)
                        {
                            cachedKey = _heap.FindField(cachedClass, shape.Key, true) ?? _heap.FindField(cachedClass, "referent", true);
                            cachedVal = _heap.FindField(cachedClass, shape.Value, true);
                            cachedNext = _heap.FindField(cachedClass, "next", true);
                        }
                    }

                    if (isConcurrent)
                    {
                        if (cachedIsTreeBin) { AddRef(next, _heap.Ref(node, "first")); continue; }
                        if (cachedIsReservation) continue;
                        if (cachedIsForwarding)
                        {
                            // The map was being resized: these buckets have moved to the next table.
                            long table = _heap.Ref(node, "nextTable");
                            if (resizeTables == null) resizeTables = new HashSet<long>();
                            if (resizeTables.Add(table)) AddRefs(next, _heap.Get(table));
                            continue;
                        }
                    }
                    long value = _heap.RefAt(node, cachedVal);
                    if (isSegments) value = _heap.Ref(_heap.Get(value), "referent");
                    entries.Add(new HeapEntry { Key = _heap.RefAt(node, cachedKey), Value = value });
                    long nextId = _heap.RefAt(node, cachedNext);
                    if (nextId != 0 && nextId != id) next.Add(nextId);
                }
                layer = next;
            }
        }

        // =====================================================================
        // Search below a holder
        // =====================================================================

        // Objects that lead away from the data of a holder.
        private bool IsOpaque(HeapObject o)
        {
            if (o.Kind == HeapObjectKind.Class || o.Kind == HeapObjectKind.PrimitiveArray || o.Class == null) return true;
            string n = o.Class.Name;
            return n == "java.lang.String" || n == "java.lang.Module" || n == "java.lang.ThreadGroup" ||
                n.StartsWith("java.lang.reflect.", StringComparison.Ordinal) || n.StartsWith("java.lang.invoke.", StringComparison.Ordinal) ||
                n.StartsWith("java.security.", StringComparison.Ordinal) || n.StartsWith("java.util.logging.", StringComparison.Ordinal) ||
                n.StartsWith("jdk.internal.", StringComparison.Ordinal) || n.StartsWith("sun.", StringComparison.Ordinal) ||
                n.StartsWith("org.slf4j.", StringComparison.Ordinal) || n.StartsWith("org.apache.logging.", StringComparison.Ordinal) ||
                n.StartsWith("ch.qos.logback.", StringComparison.Ordinal) || n.StartsWith("org.jboss.logmanager.", StringComparison.Ordinal) ||
                _heap.IsA(o.Class, "java.lang.ClassLoader") || _heap.IsA(o.Class, "java.lang.Thread");
        }

        // Collections at or below an object, keyed by the path that leads to them. Steps are
        // separated by \n: ".field", "[index]" or "{map key". Large collections are not entered.
        public Dictionary<string, HeapContainer> FindContainers(HeapObject root, int maxObjects, int maxDepth)
        {
            Dictionary<string, HeapContainer> found = new Dictionary<string, HeapContainer>(StringComparer.Ordinal);
            if (root == null) return found;
            HashSet<long> seen = new HashSet<long>();
            Queue<KeyValuePair<HeapObject, string>> queue = new Queue<KeyValuePair<HeapObject, string>>();
            queue.Enqueue(new KeyValuePair<HeapObject, string>(root, ""));
            seen.Add(root.Id);
            while (queue.Count > 0)
            {
                HeapObject o = queue.Peek().Key;
                string path = queue.Dequeue().Value;
                int depth = path.Length == 0 ? 0 : path.Split('\n').Length;
                HeapContainer container = Open(o);
                if (container != null) found[path] = container;
                if (depth >= maxDepth) continue;
                if (container != null)
                {
                    if (container.Count < 0 || container.Count > NestedContainerLimit) continue;
                    List<HeapEntry> entries = ReadEntries(container, NestedContainerLimit);
                    for (int i = 0; i < entries.Count; i++)
                    {
                        string step = container.IsMap ? "{" + PlainKey(entries[i].Key) : "[" + i.ToString(CultureInfo.InvariantCulture) + "]";
                        Enqueue(queue, seen, container.IsMap ? entries[i].Value : entries[i].Key, path, step, maxObjects);
                    }
                }
                else if (o.Kind == HeapObjectKind.Instance && !IsOpaque(o))
                {
                    foreach (HeapField f in _heap.FieldsOf(o.Class))
                        if (f.Type == HeapObjectReader.TypeObject) Enqueue(queue, seen, _heap.RefAt(o, f), path, "." + f.Name, maxObjects);
                }
            }
            return found;
        }

        private void Enqueue(Queue<KeyValuePair<HeapObject, string>> queue, HashSet<long> seen, long id, string path, string step, int maxObjects)
        {
            if (id == 0 || seen.Count >= maxObjects || !seen.Add(id)) return;
            HeapObject child = _heap.Get(id);
            if (child == null || (child.Kind != HeapObjectKind.ObjectArray && IsOpaque(child))) return;
            queue.Enqueue(new KeyValuePair<HeapObject, string>(child, path.Length == 0 ? step : path + "\n" + step));
        }

        public HeapObject Follow(HeapObject root, string path)
        {
            HeapObject current = root;
            if (string.IsNullOrEmpty(path)) return current;
            foreach (string step in path.Split('\n'))
            {
                if (current == null) return null;
                if (step[0] == '.') { current = _heap.Get(_heap.Ref(current, step.Substring(1))); continue; }
                HeapContainer container = Open(current);
                if (container == null) return null;
                List<HeapEntry> entries = ReadEntries(container, NestedContainerLimit);
                current = null;
                for (int i = 0; i < entries.Count; i++)
                {
                    bool match = step[0] == '{' ? "{" + PlainKey(entries[i].Key) == step
                        : "[" + i.ToString(CultureInfo.InvariantCulture) + "]" == step;
                    if (!match) continue;
                    current = _heap.Get(container.IsMap ? entries[i].Value : entries[i].Key);
                    break;
                }
            }
            return current;
        }

        // Only used to follow a path in another dump; shown through ShowPath.
        private string PlainKey(long id)
        {
            string text;
            int length;
            return (_heap.ReadString(_heap.Get(id), 200, out text, out length) ? text : Describe(id, null, 0)).Replace('\n', ' ');
        }

        public string ShowPath(string path)
        {
            if (string.IsNullOrEmpty(path)) return "";
            StringBuilder sb = new StringBuilder();
            foreach (string step in path.Split('\n'))
                sb.Append(step[0] == '{' ? "[" + ShowText(step.Substring(1), null, step.Length - 1) + "]" : step);
            return sb.ToString();
        }

        public List<HeapThreadLocal> ThreadLocals()
        {
            List<HeapThreadLocal> result = new List<HeapThreadLocal>();
            foreach (long threadId in _heap.Threads.Keys)
            {
                HeapObject thread = _heap.Get(threadId);
                if (thread == null) continue;
                string threadName = null;
                long threadNameId = 0;
                bool resolvedName = false;
                foreach (string field in new string[] { "threadLocals", "inheritableThreadLocals" })
                {
                    HeapObject table = _heap.Get(_heap.Ref(_heap.Get(_heap.Ref(thread, field)), "table"));
                    if (table == null || table.Kind != HeapObjectKind.ObjectArray) continue;
                    foreach (long id in _heap.Refs(table, 0, table.Length))
                    {
                        if (id == 0) continue;
                        HeapObject value = _heap.Get(_heap.Ref(_heap.Get(id), "value"));
                        if (value != null)
                        {
                            if (!resolvedName)
                            {
                                threadName = _heap.ThreadName(threadId);
                                threadNameId = _heap.Ref(thread, "name");
                                resolvedName = true;
                            }
                            result.Add(new HeapThreadLocal
                            {
                                ThreadName = threadName, ThreadNameId = threadNameId,
                                ValueId = value.Id, ValueClass = value.ClassName
                            });
                        }
                    }
                }
            }
            return result;
        }

        // =====================================================================
        // Size
        // =====================================================================

        // Shallow sizes of everything that can be reached from an object. Classes, loaders, threads,
        // non-strong references and objects held directly by another static field are left out,
        // because they are shared with the rest of the application.
        public HeapReachable MeasureReachable(IEnumerable<long> roots, int maxObjects)
        {
            if (_staticTargets == null)
            {
                _staticTargets = new HashSet<long>();
                foreach (HeapClass c in _heap.Classes)
                    foreach (HeapStatic s in c.Statics)
                        if (s.Type == HeapObjectReader.TypeObject && s.Bits != 0) _staticTargets.Add(s.Bits);
            }
            HeapReachable result = new HeapReachable();
            HeapFrontier frontier = new HeapFrontier();
            foreach (long id in roots) frontier.Add(id, null);
            HeapVisit visit = new HeapVisit();
            long[][] primitives = new long[HeapObjectReader.TypeLong + 1][];
            for (long id = frontier.Next(); id != 0; id = frontier.Next())
            {
                if (!_heap.Visit(id, ref visit)) continue;
                if (result.Objects >= maxObjects) { result.Truncated = true; break; }
                result.Objects++;
                result.Bytes += visit.Bytes;
                HeapClass c = visit.Class;
                long[] tally = c != null ? c.Tally : primitives[visit.ElementType];
                if (c != null && c.TallyOf != result)
                {
                    c.TallyOf = result;
                    c.Tally = tally = result.TypeOf(c.Name);
                }
                else if (tally == null)
                {
                    primitives[visit.ElementType] = tally = result.TypeOf(visit.ElementType == 0 ? "<unknown>" : HeapObjectReader.PrimitiveName(visit.ElementType) + "[]");
                }
                tally[0]++;
                tally[1] += visit.Bytes;
                do
                {
                    for (int i = 0; i < visit.ReferenceCount; i++) frontier.Add(visit.References[i], _staticTargets);
                }
                while (_heap.MoreReferences(ref visit));
            }
            return result;
        }

        // =====================================================================
        // Values
        // =====================================================================

        public static string SimpleName(string className)
        {
            if (string.IsNullOrEmpty(className)) return "";
            return className.Substring(className.LastIndexOf('.') + 1);
        }

        private static readonly string[] SecretWords =
        {
            "password", "passwd", "passphrase", "passcode", "secret", "token", "credential", "apikey", "privatekey", "accesskey",
            "authorization", "cookie", "sessionid", "cardnumber", "creditcard", "cvv", "mynumber"
        };

        public static bool IsSecretName(string name)
        {
            if (string.IsNullOrEmpty(name)) return false;
            StringBuilder sb = new StringBuilder();
            foreach (char c in name) if (char.IsLetterOrDigit(c)) sb.Append(char.ToLowerInvariant(c));
            string plain = sb.ToString();
            if (plain == "pwd" || plain == "pin" || plain == "pass" || plain == "cvc") return true;
            foreach (string word in SecretWords) if (plain.IndexOf(word, StringComparison.Ordinal) >= 0) return true;
            return false;
        }

        // Session IDs, API keys and similar generated strings: letters and digits alternate,
        // unlike in ORD20240101000012345.
        private static bool LooksGenerated(string text)
        {
            return LooksGenerated(text, 0, text.Length);
        }

        private static bool LooksGenerated(string text, int start, int len)
        {
            if (len < 16) return false;
            int switches = 0, other = 0, longest = 0, run = 0;
            bool digit = false, any = false;
            int end = start + len;
            for (int i = start; i < end; i++)
            {
                char c = text[i];
                bool number = c >= '0' && c <= '9';
                if (number || (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z'))
                {
                    if (any && number != digit) switches++;
                    digit = number;
                    any = true;
                    run++;
                    if (run > longest) longest = run;
                }
                else if (c == '-' || c == '_' || c == '+' || c == '/' || c == '=' || c == '.')
                {
                    other++;
                    run = 0;
                }
                else return false;
            }
            return switches >= 4 && longest >= 16 && other * 4 <= len;
        }

        private static bool IsTokenChar(char c)
        {
            return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') ||
                c == '_' || c == '+' || c == '/' || c == '=' || c == '.' || c == '-';
        }

        // password=..., "token":"...", Cookie: ... inside a longer text, and the password of a URL.
        private static readonly Regex InlineSecretRegex = new Regex(
            "((?:passw|passphrase|passcode|pwd|secret|token|credential|api[_-]?key|private[_-]?key|access[_-]?key|authorization|cookie|session[_-]?id|card[_-]?(?:number|no)|cvv)[a-z0-9_-]*[\"']?\\s*[:=]\\s*[\"']?)" +
            "((?:bearer|basic)\\s+)?[^\"',&;\\s}<>]+", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex UrlPasswordRegex = new Regex(@"(://[^/\s:@]*:)[^/\s@]+@", RegexOptions.Compiled);

        private static string MaskParts(string text)
        {
            // Most keys are short and have no separator.
            if (text.IndexOf(':') >= 0 || text.IndexOf('=') >= 0) text = UrlPasswordRegex.Replace(InlineSecretRegex.Replace(text, "$1***"), "$1***@");
            if (text.Length < 16) return text;
            StringBuilder sb = null;
            int last = 0, i = 0, n = text.Length;
            while (i < n)
            {
                while (i < n && !IsTokenChar(text[i])) i++;
                int start = i;
                while (i < n && IsTokenChar(text[i])) i++;
                int len = i - start;
                if (len >= 16 && LooksGenerated(text, start, len))
                {
                    if (sb == null) sb = new StringBuilder(n);
                    if (start > last) sb.Append(text, last, start - last);
                    sb.Append(text, start, 4).Append("***");
                    last = i;
                }
            }
            if (sb == null) return text;
            if (last < n) sb.Append(text, last, n - last);
            return sb.ToString();
        }

        // The key of a session or a token can be repeated inside its value.
        public string Conceal(string text, long key)
        {
            string plain;
            int length;
            HeapObject o = key == 0 ? null : _heap.Get(key);
            return o != null && _heap.ReadString(o, 256, out plain, out length) && plain.Length >= 4 ? text.Replace(plain, "***") : text;
        }

        private static bool IsAuthHeader(string text)
        {
            return text.StartsWith("Bearer ", StringComparison.OrdinalIgnoreCase) || text.StartsWith("Basic ", StringComparison.OrdinalIgnoreCase) ||
                (text.StartsWith("eyJ", StringComparison.Ordinal) && text.IndexOf('.') > 0);
        }

        private string ShowText(string text, string name, int length)
        {
            if (_hideValues) return "(" + length.ToString("N0", CultureInfo.InvariantCulture) + "文字)";
            bool isSecret = IsSecretName(name);
            bool isAuth = !isSecret && IsAuthHeader(text);
            bool generated = !isSecret && !isAuth && LooksGenerated(text, 0, text.Length);
            return ShowTextCore(text, length, isSecret, isAuth, generated);
        }

        private string ShowTextCore(string text, int length, bool isSecret, bool isAuth, bool generated)
        {
            if (_hideValues) return "(" + length.ToString("N0", CultureInfo.InvariantCulture) + "文字)";
            if (isSecret || isAuth) return "***(" + length.ToString("N0", CultureInfo.InvariantCulture) + "文字)";
            bool more = generated || length > text.Length;
            if (!generated) text = MaskParts(text);
            int keep = Math.Min(text.Length, generated ? 4 : MaxText);
            if (!more && keep == text.Length)
            {
                bool clean = true;
                for (int i = 0; i < keep; i++)
                {
                    char c = text[i];
                    if (c < 0x20 || c == 0x7F || (c >= 0x80 && c <= 0x9F) || (c >= 0xD800 && c <= 0xDFFF) || c >= '\uFFFE')
                    {
                        clean = false;
                        break;
                    }
                }
                if (clean) return text;
            }
            StringBuilder sb = new StringBuilder(keep + 16);
            for (int i = 0; i < keep; i++)
            {
                char c = text[i];
                if (c == '\n') sb.Append("\\n");
                else if (c == '\r') sb.Append("\\r");
                else if (c == '\t') sb.Append("\\t");
                else if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1])) sb.Append(c).Append(text[++i]);
                else if (char.IsControl(c) || char.IsSurrogate(c) || c >= '\uFFFE') sb.Append('·');
                else sb.Append(c);
            }
            if (more || keep < text.Length) sb.Append("…(").Append(length.ToString("N0", CultureInfo.InvariantCulture)).Append("文字)");
            return sb.ToString();
        }

        // One line for a value: "text", 123, byte[8192], ArrayList(10件), Dto{id="A-1", body=byte[4096]}.
        public string Describe(long id, string name, int depth)
        {
            if (id == 0) return "null";
            HeapObject o = _heap.Get(id);
            if (o == null) return "(ダンプに含まれないオブジェクト)";
            string text;
            int length;
            bool secret = IsSecretName(name);
            if (secret) depth = 0; // the names inside passwords or apiKey do not tell that they are secret
            if (o.Kind == HeapObjectKind.Class) return "class " + SimpleName(o.Class.Name);
            if (o.Kind == HeapObjectKind.PrimitiveArray)
                return HeapObjectReader.PrimitiveName(o.ElementType) + "[" + o.Length.ToString("N0", CultureInfo.InvariantCulture) + "]" + FormatOf(o);
            if (o.ClassName == "java.lang.String")
            {
                if (!_heap.ReadString(o, 256, out text, out length)) return "String";
                text = ShowText(text, name, length);
                return _hideValues ? "String" + text : "\"" + text + "\"";
            }
            string scalar = Scalar(o);
            if (scalar != null) return _hideValues ? SimpleName(o.ClassName) : secret && IsNumber(o, name) ? "***" : scalar;
            HeapContainer container = Open(o);
            if (container != null)
            {
                bool more = CountItems(container);
                string count = "(" + container.Count.ToString("N0", CultureInfo.InvariantCulture) + (more ? "件以上)" : "件)");
                string arrName = o.ClassName;
                string elemName = arrName.EndsWith("[]", StringComparison.Ordinal) ? arrName.Substring(0, arrName.Length - 2) : arrName;
                return (o.Kind == HeapObjectKind.ObjectArray ? SimpleName(elemName) +
                    "[" + o.Length.ToString("N0", CultureInfo.InvariantCulture) + "]" : SimpleName(arrName)) + count +
                    (depth > 0 ? Contents(container, depth - 1) : "");
            }
            if (depth <= 0 || o.Class == null) return SimpleName(o.ClassName);
            StringBuilder sb = new StringBuilder();
            int shown = 0, hidden = 0;
            foreach (HeapField f in _heap.FieldsOf(o.Class))
            {
                if (f.Name.StartsWith("this$", StringComparison.Ordinal)) continue;
                if (shown == MaxFields) { hidden++; continue; }
                sb.Append(shown++ == 0 ? "" : ", ").Append(f.Name).Append('=').Append(DescribeField(o, f, depth - 1));
            }
            if (hidden > 0) sb.Append(", 他").Append(hidden.ToString(CultureInfo.InvariantCulture)).Append("項目");
            return SimpleName(o.ClassName) + (sb.Length == 0 ? "" : "{" + sb + "}");
        }

        // A skip list and a linked queue do not store their size. True when there may be more items.
        private bool CountItems(HeapContainer container)
        {
            if (container.Count >= 0) return false;
            container.Count = CountEntries(container, CountLimit);
            return container.Count == CountLimit;
        }

        // Small collections are listed in key order, because the order in the heap differs between dumps.
        private string Contents(HeapContainer container, int depth)
        {
            if (_hideValues || container.Count <= 0 || container.Count > 8) return "";
            List<string> items = new List<string>();
            foreach (HeapEntry entry in ReadEntries(container, 8))
                items.Add(container.IsMap ? Label(entry.Key, null).Text + "=" + Describe(entry.Value, PlainKey(entry.Key), depth)
                    : Describe(entry.Key, null, depth));
            if (container.IsMap) items.Sort(StringComparer.Ordinal);
            int shown = Math.Min(3, items.Count);
            return (container.IsMap ? "{" : "[") + string.Join(", ", items.GetRange(0, shown).ToArray()) +
                (items.Count > shown ? ", 他" + (items.Count - shown).ToString(CultureInfo.InvariantCulture) + "件" : "") + (container.IsMap ? "}" : "]");
        }

        // What a value consists of: { field, value, hash } or { key, value, hash } of a small collection.
        // Empty for text, numbers, arrays and large collections, which Describe shows completely.
        public List<string[]> Parts(long id, int limit)
        {
            List<string[]> rows = new List<string[]>();
            HeapObject o = id == 0 ? null : _heap.Get(id);
            if (o == null || o.Kind != HeapObjectKind.Instance || o.Class == null || o.ClassName == "java.lang.String" || Scalar(o) != null) return rows;
            HeapContainer container = Open(o);
            if (container != null)
            {
                if (!container.IsMap || container.Count > 8) return rows;
                foreach (HeapEntry entry in ReadEntries(container, 8))
                    rows.Add(new string[] { Label(entry.Key, null).Text, Describe(entry.Value, PlainKey(entry.Key), 1), Fingerprint(entry.Value).ToString("x") });
                rows.Sort(delegate(string[] a, string[] b) { return StringComparer.Ordinal.Compare(a[0], b[0]); });
            }
            else
            {
                foreach (HeapField f in _heap.FieldsOf(o.Class))
                    if (!f.Name.StartsWith("this$", StringComparison.Ordinal))
                        rows.Add(new string[] { f.Name, DescribeField(o, f, 1), (f.Type == HeapObjectReader.TypeObject ? Fingerprint(_heap.RefAt(o, f))
                            : (ulong)HeapObjectReader.ReadBits(o.Body, f.Offset, f.Type)).ToString("x") });
            }
            if (rows.Count > limit) rows.RemoveRange(limit, rows.Count - limit);
            return rows;
        }

        // The class in the first line and one field or entry in each further line.
        public string DescribeLines(long id)
        {
            List<string[]> parts = Parts(id, int.MaxValue);
            if (parts.Count == 0) return Describe(id, null, 1);
            StringBuilder sb = new StringBuilder(Describe(id, null, 0));
            for (int i = 0; i < parts.Count && i < MaxFields; i++) sb.Append('\n').Append(parts[i][0]).Append(" = ").Append(parts[i][1]);
            if (parts.Count > MaxFields) sb.Append("\n他 ").Append((parts.Count - MaxFields).ToString(CultureInfo.InvariantCulture)).Append(" 項目");
            return sb.ToString();
        }

        // A map that is keyed by a session ID or a token stores the same text in a field of its values.
        // Returns the name of that field so that the key is masked in the same way.
        public string SecretKeyName(HeapContainer container, List<HeapEntry> entries)
        {
            if (!container.IsMap || entries.Count == 0) return null;
            string key, text;
            int length;
            HeapObject value = _heap.Get(entries[0].Value);
            if (value == null || value.Kind != HeapObjectKind.Instance || value.Class == null ||
                !_heap.ReadString(_heap.Get(entries[0].Key), 256, out key, out length)) return null;
            foreach (HeapField f in _heap.FieldsOf(value.Class))
                if (f.Type == HeapObjectReader.TypeObject && IsSecretName(f.Name) &&
                    _heap.ReadString(_heap.Get(_heap.RefAt(value, f)), 256, out text, out length) && text == key) return f.Name;
            return null;
        }

        public string DescribeField(HeapObject o, HeapField f, int depth)
        {
            if (f.Type == HeapObjectReader.TypeObject) return Describe(_heap.RefAt(o, f), f.Name, depth);
            return DescribePrimitive(HeapObjectReader.ReadBits(o.Body, f.Offset, f.Type), f.Type, f.Name);
        }

        // pin, pwd, cvv: even a small number is the secret itself. tokenCount is not.
        private static bool IsShort(string name) { return name.Length <= 4; }

        private static bool IsNumber(HeapObject o, string name)
        {
            switch (o.ClassName)
            {
                case "java.lang.Long":
                case "java.math.BigInteger":
                case "java.math.BigDecimal":
                case "java.util.UUID": return true;
                default: return IsShort(name);
            }
        }

        public string DescribePrimitive(long bits, byte type, string name)
        {
            if (_hideValues) return HeapObjectReader.PrimitiveName(type);
            if (IsSecretName(name) && (IsShort(name) || type == HeapObjectReader.TypeLong)) return "***";
            switch (type)
            {
                case HeapObjectReader.TypeBoolean: return bits != 0 ? "true" : "false";
                case HeapObjectReader.TypeChar: return "'" + ShowText(((char)bits).ToString(), null, 1) + "'";
                case HeapObjectReader.TypeFloat:
                    return BitConverter.ToSingle(BitConverter.GetBytes((int)bits), 0).ToString("R", CultureInfo.InvariantCulture);
                case HeapObjectReader.TypeDouble: return BitConverter.Int64BitsToDouble(bits).ToString("R", CultureInfo.InvariantCulture);
                default: return bits.ToString(CultureInfo.InvariantCulture);
            }
        }

        // A raw body often shows at a glance what kind of data is kept.
        private string FormatOf(HeapObject array)
        {
            if (array.ElementType != HeapObjectReader.TypeByte || array.Length < 8) return "";
            byte[] b = _heap.Bytes(array, 0, 8);
            if (b[0] == '%' && b[1] == 'P' && b[2] == 'D' && b[3] == 'F') return " PDF";
            if (b[0] == 'P' && b[1] == 'K' && b[2] == 3 && b[3] == 4) return " ZIP/Office";
            if (b[0] == 0x1F && b[1] == 0x8B) return " GZIP";
            if (b[0] == 0x89 && b[1] == 'P' && b[2] == 'N' && b[3] == 'G') return " PNG";
            if (b[0] == 0xFF && b[1] == 0xD8 && b[2] == 0xFF) return " JPEG";
            if (b[0] == 0xAC && b[1] == 0xED) return " Java シリアライズ";
            if (b[0] == '<' && b[1] == '?' && b[2] == 'x' && b[3] == 'm') return " XML";
            if (b[0] == '{' && (b[1] == '"' || b[1] == '\n' || b[1] == '\r')) return " JSON";
            return "";
        }

        private long NumberOf(HeapObject o, string field)
        {
            long value;
            _heap.Number(o, field, out value);
            return value;
        }

        private static string Utc(long epochSeconds)
        {
            if (epochSeconds < -62135596800L || epochSeconds > 253402300799L) return epochSeconds.ToString(CultureInfo.InvariantCulture);
            return new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(epochSeconds).ToString("yyyy-MM-dd HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        }

        // JDK types with one obvious text form; null for anything else.
        private string Scalar(HeapObject o)
        {
            if (o.Kind != HeapObjectKind.Instance || o.Class == null) return null;
            string text;
            int length;
            switch (o.Class.Name)
            {
                case "java.lang.Integer":
                case "java.lang.Long":
                case "java.lang.Short":
                case "java.lang.Byte": return NumberOf(o, "value").ToString(CultureInfo.InvariantCulture);
                case "java.lang.Boolean": return NumberOf(o, "value") != 0 ? "true" : "false";
                case "java.lang.Character": return DescribePrimitive(NumberOf(o, "value"), HeapObjectReader.TypeChar, null);
                case "java.lang.Double": return DescribePrimitive(NumberOf(o, "value"), HeapObjectReader.TypeDouble, null);
                case "java.lang.Float": return DescribePrimitive(NumberOf(o, "value"), HeapObjectReader.TypeFloat, null);
                case "java.util.concurrent.atomic.AtomicInteger":
                case "java.util.concurrent.atomic.AtomicLong":
                case "java.util.concurrent.atomic.AtomicBoolean":
                    return SimpleName(o.Class.Name) + "(" + NumberOf(o, "value").ToString(CultureInfo.InvariantCulture) + ")";
                case "java.util.UUID":
                    {
                        string high = NumberOf(o, "mostSigBits").ToString("x16"), low = NumberOf(o, "leastSigBits").ToString("x16");
                        return high.Substring(0, 8) + "-" + high.Substring(8, 4) + "-" + high.Substring(12) + "-" + low.Substring(0, 4) + "-" + low.Substring(4);
                    }
                case "java.util.Date":
                case "java.sql.Timestamp":
                case "java.sql.Date": return Utc((long)Math.Floor(NumberOf(o, "fastTime") / 1000.0));
                case "java.time.Instant": return Utc(NumberOf(o, "seconds"));
                case "java.time.LocalDate":
                    return string.Format(CultureInfo.InvariantCulture, "{0:0000}-{1:00}-{2:00}", NumberOf(o, "year"), NumberOf(o, "month"), NumberOf(o, "day"));
                case "java.time.LocalTime":
                    return string.Format(CultureInfo.InvariantCulture, "{0:00}:{1:00}:{2:00}", NumberOf(o, "hour"), NumberOf(o, "minute"), NumberOf(o, "second"));
                case "java.time.LocalDateTime":
                case "java.time.OffsetDateTime":
                case "java.time.ZonedDateTime":
                    {
                        HeapObject dateTime = _heap.Get(_heap.Ref(o, "dateTime")) ?? o;
                        HeapObject date = _heap.Get(_heap.Ref(dateTime, "date")), time = _heap.Get(_heap.Ref(dateTime, "time"));
                        if (date == null || time == null) return null;
                        HeapObject offset = _heap.Get(_heap.Ref(o, "offset"));
                        return Scalar(date) + " " + Scalar(time) + (_heap.ReadString(_heap.Get(_heap.Ref(offset, "id")), 20, out text, out length) ? text : "");
                    }
                case "java.time.Duration": return NumberOf(o, "seconds").ToString(CultureInfo.InvariantCulture) + "秒";
                case "java.math.BigDecimal":
                    {
                        long compact = NumberOf(o, "intCompact"), scale = NumberOf(o, "scale");
                        if (compact == long.MinValue || scale < 0 || scale > 18) return "BigDecimal";
                        decimal value = compact;
                        for (long i = 0; i < scale; i++) value /= 10m;
                        return value.ToString("F" + scale.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
                    }
                case "java.math.BigInteger":
                    {
                        HeapObject magnitude = _heap.Get(_heap.Ref(o, "mag"));
                        if (magnitude == null || magnitude.Kind != HeapObjectKind.PrimitiveArray ||
                            magnitude.ElementType != HeapObjectReader.TypeInt || magnitude.Length < 0 || magnitude.Length > 1) return "BigInteger";
                        long value = 0;
                        if (magnitude.Length == 1)
                        {
                            byte[] rawMag = _heap.Bytes(magnitude, 0, 4);
                            long rawBits;
                            if (!HeapObjectReader.TryReadBits(rawMag, 0, HeapObjectReader.TypeInt, out rawBits)) return "BigInteger";
                            value = rawBits & 0xFFFFFFFFL;
                        }
                        return (NumberOf(o, "signum") * value).ToString(CultureInfo.InvariantCulture);
                    }
            }
            if (_heap.IsA(o.Class, "java.lang.Enum"))
                return _heap.ReadString(_heap.Get(_heap.Ref(o, "name")), 100, out text, out length) ? text : SimpleName(o.Class.Name);
            if (_heap.IsA(o.Class, "java.lang.Thread"))
            {
                string threadName = _heap.ThreadName(o.Id);
                return "Thread \"" + ShowText(threadName, null, threadName.Length) + "\"";
            }
            if (_heap.IsA(o.Class, "java.lang.ClassLoader")) return SimpleName(o.Class.Name) + LoaderName(o);
            return null;
        }

        // ClassLoader.name (JDK 9 and later), or the name of a JBoss module.
        private string LoaderName(HeapObject loader)
        {
            string text;
            int length;
            HeapObject module = _heap.Get(_heap.Ref(loader, "module"));
            foreach (HeapObject name in new HeapObject[] { _heap.Get(_heap.Ref(loader, "name")), _heap.Get(_heap.Ref(module, "name")) })
                if (_heap.ReadString(name, 200, out text, out length) && length > 0) return " \"" + ShowText(text, null, length) + "\"";
            return "";
        }

        // =====================================================================
        // Matching between dumps
        // =====================================================================

        private const ulong HashSeed = 14695981039346656037UL;

        private static ulong Mix(ulong hash, ulong value)
        {
            unchecked
            {
                hash = (hash ^ value) * 1099511628211UL;
                return hash ^ (hash >> 32);
            }
        }

        private static ulong HashText(ulong hash, string text)
        {
            foreach (char c in text) hash = Mix(hash, c);
            return Mix(hash, (ulong)text.Length);
        }

        // Equal content gives equal hashes in different dumps. Nothing here depends on an address.
        public ulong Fingerprint(long id)
        {
            int budget = 256;
            return Fingerprint(id, 3, ref budget);
        }

        private ulong Fingerprint(long id, int depth, ref int budget)
        {
            HeapObject o = id == 0 ? null : _heap.Get(id);
            if (o == null || budget-- <= 0) return HashSeed;
            ulong hash = HashText(HashSeed, o.ClassName);
            string text;
            int length;
            if (o.Kind == HeapObjectKind.Class) return hash;
            if (o.Kind == HeapObjectKind.PrimitiveArray)
            {
                hash = Mix(hash, (ulong)o.Length);
                long total = (long)o.Length * _heap.SizeOf(o.ElementType);
                const int part = 65536;
                foreach (byte b in _heap.Bytes(o, 0, part)) hash = Mix(hash, b);
                if (total > part) foreach (byte b in _heap.Bytes(o, Math.Max(part, total - part), part)) hash = Mix(hash, b);
                return hash;
            }
            if (_heap.ReadString(o, 65536, out text, out length)) return Mix(HashText(hash, text), (ulong)length);
            if (o.Class == null || _heap.IsA(o.Class, "java.lang.ClassLoader") || _heap.IsA(o.Class, "java.lang.Thread")) return hash;
            HeapContainer container = Open(o);
            if (container != null)
            {
                CountItems(container);
                hash = Mix(hash, (ulong)container.Count);
                // Tables are read in address order, which differs between dumps. Compare all of the
                // entries or none, and give each entry the same share of the budget.
                bool ordered = container.Shape.Storage == HeapStorage.Array || container.Shape.Storage == HeapStorage.Linked ||
                    container.Shape.Storage == HeapStorage.Ring || container.Shape.Storage == HeapStorage.SkipList;
                if (depth <= 0 || (container.Count > 64 && !ordered)) return hash;
                List<HeapEntry> entries = ReadEntries(container, 64);
                int share = Math.Max(2, budget / Math.Max(1, entries.Count * 2));
                budget -= share * entries.Count * 2;
                ulong sum = 0;
                foreach (HeapEntry entry in entries)
                {
                    int keyBudget = share, valueBudget = share;
                    sum = unchecked(sum + Mix(Fingerprint(entry.Key, depth - 1, ref keyBudget), Fingerprint(entry.Value, depth - 1, ref valueBudget)));
                }
                return Mix(hash, sum);
            }
            if (o.Kind != HeapObjectKind.Instance) return hash;
            foreach (HeapField f in _heap.FieldsOf(o.Class))
            {
                if (f.Type != HeapObjectReader.TypeObject) hash = Mix(hash, (ulong)HeapObjectReader.ReadBits(o.Body, f.Offset, f.Type));
                else if (depth > 0) hash = Mix(hash, Fingerprint(_heap.RefAt(o, f), depth - 1, ref budget));
                else hash = Mix(hash, _heap.RefAt(o, f) == 0 ? 0UL : 1UL);
            }
            return hash;
        }

        public HeapLabel Label(long id, string name)
        {
            HeapLabel label = new HeapLabel();
            if (id == 0)
            {
                label.Text = label.Pattern = "null";
                return label;
            }
            string text;
            int length;
            bool isString;
            if (_heap.TryReadStringById(id, 65536, out text, out length, out isString))
            {
                bool isSecret = IsSecretName(name);
                bool isAuth = IsAuthHeader(text);
                bool generated = !isAuth && LooksGenerated(text, 0, text.Length);
                label.Hash = HashText(HashSeed, text);
                label.Text = ShowTextCore(text, length, isSecret, isAuth, generated);
                label.Pattern = isSecret ? name + " (伏せ字)" : PatternCore(text, isAuth, generated);
                return label;
            }
            HeapObject o = _heap.Get(id);
            if (o == null)
            {
                label.Text = label.Pattern = "null";
                return label;
            }
            if (!isString && o.ClassName == "java.lang.String" && _heap.ReadString(o, 65536, out text, out length))
            {
                bool isSecret = IsSecretName(name);
                bool isAuth = IsAuthHeader(text);
                bool generated = !isAuth && LooksGenerated(text, 0, text.Length);
                label.Hash = HashText(HashSeed, text);
                label.Text = ShowTextCore(text, length, isSecret, isAuth, generated);
                label.Pattern = isSecret ? name + " (伏せ字)" : PatternCore(text, isAuth, generated);
                return label;
            }
            string scalar = Scalar(o);
            HeapField identity = scalar == null ? IdentityField(o) : null;
            if (identity != null)
            {
                label = Label(_heap.RefAt(o, identity), identity.Name);
                label.Hash = Mix(label.Hash, HashText(HashSeed, o.ClassName));
                label.Text = identity.Name + "=" + label.Text;
                return label;
            }
            label.Hash = Fingerprint(id);
            label.Text = Describe(id, name, 1);
            // Numbers, dates and UUIDs differ for each entry, enum constants do not.
            label.Pattern = scalar != null && !_heap.IsA(o.Class, "java.lang.Enum") ? "(" + SimpleName(o.ClassName) + ")" : scalar ?? SimpleName(o.ClassName);
            return label;
        }

        // The business key of a list element, so that a changed element is still the same element.
        private HeapField IdentityField(HeapObject o)
        {
            if (o.Kind != HeapObjectKind.Instance || o.Class == null) return null;
            foreach (HeapField f in o.Class.KeyFields ?? (o.Class.KeyFields = FindKeyFields(o.Class)))
            {
                HeapObject value = _heap.Get(_heap.RefAt(o, f));
                if (value != null && (value.ClassName == "java.lang.String" || Scalar(value) != null)) return f;
            }
            return null;
        }

        // Fields that can identify an object by their name, the most likely ones first.
        private HeapField[] FindKeyFields(HeapClass c)
        {
            List<HeapField> found = new List<HeapField>();
            if (ClassClassifier.IsJdkClass(c.Name)) return found.ToArray();
            string[] suffixes = { "Id", "No", "Key", "Code", "Number" };
            for (int rank = 3; rank > 0; rank--)
                foreach (HeapField f in _heap.FieldsOf(c))
                {
                    if (f.Type != HeapObjectReader.TypeObject) continue;
                    string n = f.Name.ToLowerInvariant();
                    int score = n == "id" || n == "uuid" || n == "key" ? 3
                        : Array.Exists(suffixes, delegate(string s) { return f.Name.EndsWith(s, StringComparison.Ordinal); }) ? 2 : n == "name" ? 1 : 0;
                    if (score == rank) found.Add(f);
                }
            return found.ToArray();
        }

        // ORD-1024 -> ORD-#. Entries created by the same code share a pattern.
        internal string Pattern(string text)
        {
            if (text.Length == 0) return "(空文字)";
            bool isAuth = IsAuthHeader(text);
            bool generated = !isAuth && LooksGenerated(text, 0, text.Length);
            return PatternCore(text, isAuth, generated);
        }

        private string PatternCore(string text, bool isAuth, bool generated)
        {
            if (text.Length == 0) return "(空文字)";
            if (isAuth) return "(認証情報)";
            Guid ignored;
            if (text.Length == 36 && Guid.TryParse(text, out ignored)) return "(UUID)";
            if (generated) return "(生成ID " + text.Length.ToString(CultureInfo.InvariantCulture) + "文字)";
            StringBuilder sb = new StringBuilder(Math.Min(text.Length, MaxText) + 2);
            int limit = Math.Min(text.Length, MaxText);
            for (int i = 0; i < limit; i++)
            {
                char c = text[i];
                if (c >= '0' && c <= '9')
                {
                    if (sb.Length == 0 || sb[sb.Length - 1] != '#') sb.Append('#');
                }
                else if (_hideValues && char.IsLetter(c))
                {
                    if (sb.Length == 0 || sb[sb.Length - 1] != 'A') sb.Append('A');
                }
                else sb.Append(char.IsControl(c) || char.IsSurrogate(c) || c >= '\uFFFE' ? '·' : c);
            }
            if (text.Length > limit) sb.Append('…');
            return sb.ToString();
        }
    }
}
