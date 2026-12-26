using System.Collections.Generic;

namespace JavaHeapDumpTool
{
    // The primitive arrays of the Pruned mode. They are not nodes of the object graph: an array refers to
    // nothing, so it has no influence on who dominates the other objects. The array itself is dominated by
    // the nearest common dominator of its holders. Added to that object, its size leads to the same
    // retained sizes as in the Full mode, at about a quarter of the memory of a node.
    //
    // The arrays are numbered from 1. PagedObjectIdMap returns ~number for the ID of an array.
    internal sealed class LeafArrays
    {
        private const int FirstType = 4, LastType = 11; // boolean and long in HPROF
        private const int None = -1;

        // An object with a strong reference to an array.
        internal struct Holder
        {
            public int Node;     // 0 = a GC root refers to the array itself
            public int Next;     // the holder that was found before this one, or None
            public ushort Field; // as in the edges of the graph
        }

        private readonly ClassMeta[] _classes;        // by element type
        private readonly PagedArray<int> _sizes;      // bytes (a multiple of 8) + element type - FirstType
        private readonly PagedArray<int> _holders;    // the only holder, None, or a position in _shared (see Shared)
        private readonly PagedArray<ushort> _fields;  // of the only holder
        private readonly PagedList<Holder> _shared = new PagedList<Holder>();
        private readonly int _maxShared;
        private readonly int[] _largest = new int[LastType + 1];

        public LeafArrays(int capacity, int maxShared, ClassMeta[] classesByType)
        {
            _classes = classesByType;
            _maxShared = maxShared;
            Capacity = capacity;
            Ids = new PagedArray<long>(capacity + 1);
            _sizes = new PagedArray<int>(capacity + 1);
            _holders = new PagedArray<int>(capacity + 1);
            _holders.Fill(None);
            _fields = new PagedArray<ushort>(capacity + 1);
        }

        public int Capacity { get; private set; }
        public int Count { get; private set; }
        public PagedArray<long> Ids { get; private set; }

        // Arrays that could not be attributed to their holders, because there are too many of them.
        public long Untraced { get; private set; }

        // The node that dominates each array: 0 = no single object, -1 = unreachable. Known after AddRetained.
        public PagedArray<int> Dominators { get; private set; }
        public long ReachableCount { get; private set; }
        public long ReachableBytes { get; private set; }
        public long UnreachableCount { get; private set; }
        public long UnreachableBytes { get; private set; }

        // What an array retains is the array itself.
        public int SizeOf(int array) { return _sizes[array] & ~7; }
        public ClassMeta ClassOf(int array) { return _classes[TypeOf(array)]; }
        private int TypeOf(int array) { return (_sizes[array] & 7) + FirstType; }

        public void NoteUntraced(long count)
        {
            if (count > 0) Untraced += count;
        }

        public void Add(PagedObjectIdMap map, long id, int bytes, byte type)
        {
            if (Count == Capacity)
            {
                Untraced++;
                return;
            }
            Ids[Count + 1] = id;
            if (!map.TryAdd(id, ~(Count + 1))) return; // a repeated object ID: the first record counts
            Count++;
            _sizes[Count] = bytes | (type - FirstType);
        }

        // GC roots first, then one object after the other with all its references.
        public void AddHolder(int array, int node, ushort field)
        {
            int known = _holders[array];
            if (known == 0 || known == node) return; // what a GC root refers to has no other dominator
            if (known == None || node == 0)
            {
                _holders[array] = node;
                _fields[array] = field;
                return;
            }
            if (known < None && _shared[Shared(known)].Node == node) return;
            if (_shared.Count + 2 > _maxShared)
            {
                Untraced++;
                _holders[array] = 0;
                return;
            }
            if (known > 0)
            {
                _shared.Add(new Holder { Node = known, Next = None, Field = _fields[array] });
                known = Shared(_shared.Count - 1);
            }
            _shared.Add(new Holder { Node = node, Next = Shared(known), Field = field });
            _holders[array] = Shared(_shared.Count - 1);
        }

        // Position in _shared -> value in _holders (-2, -3, ...) and back.
        private static int Shared(int value) { return -2 - value; }

        public IEnumerable<Holder> HoldersOf(int array)
        {
            int known = _holders[array];
            if (known >= 0) yield return new Holder { Node = known, Next = None, Field = _fields[array] };
            else for (int at = Shared(known); at >= 0; at = _shared[at].Next) yield return _shared[at];
        }

        // Runs between the dominator tree and the sums over it. The nodes have their numbers from the
        // depth-first search here: 1 = the GC roots, up to reachable.
        public void AddRetained(PagedArray<long> retained, PagedArray<int> dominators, PagedArray<int> nodeOf, int reachable, int nodeCount)
        {
            PagedArray<int> numberOf = new PagedArray<int>(nodeCount + 1); // 0 = unreachable
            for (int n = 1; n <= reachable; n++) numberOf[nodeOf[n]] = n;
            CommonDominators common = null;
            Dominators = new PagedArray<int>(Count + 1);
            for (int array = 1; array <= Count; array++)
            {
                int known = _holders[array];
                int dominator = known >= 0 ? numberOf[known] : 0;
                for (int at = Shared(known); at >= 0 && dominator != 1; at = _shared[at].Next)
                {
                    int holder = numberOf[_shared[at].Node];
                    if (holder == 0 || holder == dominator) continue;
                    if (dominator != 0 && common == null) common = new CommonDominators(dominators, reachable);
                    dominator = dominator == 0 ? holder : common.Find(dominator, holder);
                }

                int size = SizeOf(array);
                if (dominator == 0)
                {
                    Dominators[array] = -1;
                    UnreachableCount++;
                    UnreachableBytes += size;
                    continue;
                }
                Dominators[array] = nodeOf[dominator];
                retained[dominator] += size;
                ReachableCount++;
                ReachableBytes += size;
                int type = TypeOf(array);
                _classes[type].RetainedBytes += size;
                if (_largest[type] == 0 || size > SizeOf(_largest[type])) _largest[type] = array;
            }
        }

        // The largest reachable array of each element type.
        public IEnumerable<int> Largest()
        {
            foreach (int array in _largest) if (array != 0) yield return array;
        }
    }

    // The nearest node that dominates two others. The distance to the GC roots may be millions of nodes
    // (a linked list). With one more link per node, which skips many of them, the number of steps stays
    // logarithmic (E. W. Myers, "An applicative random-access stack", 1983).
    internal sealed class CommonDominators
    {
        private readonly PagedArray<int> _parent, _skip, _depth;

        // Every parent has a lower number than its node. The root is 1.
        public CommonDominators(PagedArray<int> parent, int count)
        {
            _parent = parent;
            _skip = new PagedArray<int>(count + 1);
            _depth = new PagedArray<int>(count + 1);
            _skip[1] = 1;
            for (int n = 2; n <= count; n++)
            {
                int p = parent[n], s = _skip[p];
                _depth[n] = _depth[p] + 1;
                _skip[n] = _depth[p] - _depth[s] == _depth[s] - _depth[_skip[s]] ? _skip[s] : p;
            }
        }

        public int Find(int a, int b)
        {
            if (_depth[a] < _depth[b])
            {
                int deeper = b;
                b = a;
                a = deeper;
            }
            while (_depth[a] > _depth[b]) a = _depth[_skip[a]] >= _depth[b] ? _skip[a] : _parent[a];
            while (a != b)
            {
                // Nodes of the same depth skip to the same depth.
                bool skip = _skip[a] != _skip[b];
                a = skip ? _skip[a] : _parent[a];
                b = skip ? _skip[b] : _parent[b];
            }
            return a;
        }
    }
}
