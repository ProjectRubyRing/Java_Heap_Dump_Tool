using System;
using System.Collections.Generic;
using System.IO;
using System.IO.MemoryMappedFiles;
using System.Text;

namespace JavaHeapDumpTool
{
    // The analysis engine keeps sizes and references only. The classes in this file read what
    // the objects of one HPROF contain, for the few objects that a report has to explain.

    internal sealed class HeapField
    {
        public string Name;
        public byte Type;
        public int Offset;
    }

    internal sealed class HeapStatic
    {
        public string Name;
        public byte Type;
        public long Bits; // the referenced object ID, or the raw bits of a primitive
    }

    internal sealed class HeapClass
    {
        public long Id;
        public long SuperId;
        public long LoaderId;
        public string Name;
        public HeapField[] Declared;
        public HeapField[] Fields; // own fields first, then the superclasses (resolved on demand)
        public Dictionary<string, HeapField> RefFieldMap;
        public Dictionary<string, HeapField> PrimFieldMap;
        public HeapStatic[] Statics;
        public int ContainerKind = -1; // cached by HeapContentInspector; -1 = not examined
        public HeapField[] KeyFields;  // cached by HeapContentInspector; null = not examined
        // For walks over many objects (resolved on demand)
        public int[] StrongOffsets;    // the fields that keep an object alive
        public bool IsLoaderOrThread;
        public long[] Tally;           // { objects, bytes } of the walk TallyOf
        public object TallyOf;
    }

    internal enum HeapObjectKind { Class, Instance, ObjectArray, PrimitiveArray }

    internal sealed class HeapObject
    {
        public long Id;
        public HeapObjectKind Kind;
        public HeapClass Class;     // null for a primitive array
        public byte ElementType;
        public int Length;          // array length
        public byte[] Body;         // instance fields
        public long BodyOffset;     // array elements are read on demand

        public string ClassName
        {
            get
            {
                if (Kind == HeapObjectKind.PrimitiveArray) return HeapObjectReader.PrimitiveName(ElementType) + "[]";
                return Class == null ? "<unknown>" : Class.Name;
            }
        }
    }

    // One object during a walk, without a HeapObject for each of them.
    internal struct HeapVisit
    {
        public HeapClass Class;     // null for a primitive array and for an unknown class
        public byte ElementType;    // of a primitive array, otherwise 0
        public long Bytes;
        public long[] References;   // the next ReferenceCount references; more after MoreReferences
        public int ReferenceCount;
        public long RemainingOffset;
        public int Remaining;
    }

    // Random access to the objects of one uncompressed HPROF.
    // One sequential pass records the file offset of every 16th object. Objects are written in
    // ascending address order within each heap area, so any other object is found by scanning
    // at most 15 record headers. This needs about one byte per object instead of 16.
    internal sealed class HeapObjectReader : IDisposable
    {
        public const byte TypeObject = 2, TypeBoolean = 4, TypeChar = 5, TypeFloat = 6, TypeDouble = 7,
            TypeByte = 8, TypeShort = 9, TypeInt = 10, TypeLong = 11;

        private const int SampleInterval = 16;
        private const int PageBits = 12;
        private const int PageSize = 1 << PageBits;
        private const int PageSlots = 2048;
        private const int MaxHeader = 25;
        private const int ReferenceBatch = 8192;
        private const int MaxCachedObjects = 16384;
        private const int MaxTrackedInstances = 5000;

        // Objects in ascending ID order. A new heap area or a parallel dump thread starts a new run.
        private sealed class Run
        {
            public long Min;
            public long Max;
            public int Samples;
            public long[] Ids = new long[16];
            public long[] Offsets = new long[16];
            // Records that can be scanned from the sample without crossing into other record types.
            public byte[] Counts = new byte[16];

            public void AddSample(long id, long offset)
            {
                if (Samples == Ids.Length)
                {
                    Array.Resize(ref Ids, 2 * Samples);
                    Array.Resize(ref Offsets, 2 * Samples);
                    Array.Resize(ref Counts, 2 * Samples);
                }
                Ids[Samples] = id;
                Offsets[Samples] = offset;
                Counts[Samples++] = 1;
            }
        }

        private struct Record
        {
            public byte Tag;
            public long Id;
            public long ClassId;
            public int Length;
            public byte ElementType;
            public long BodyOffset;
            public long BodyLength;
        }

        private readonly Stream _file;
        private readonly long _fileLength;
        private int _idSize;
        private readonly Dictionary<long, HeapClass> _classes = new Dictionary<long, HeapClass>();
        private readonly Dictionary<string, List<HeapClass>> _classesByName = new Dictionary<string, List<HeapClass>>(StringComparer.Ordinal);
        private readonly List<Run> _runs = new List<Run>();
        private long[] _maxSoFar;

        // Recently used pages of the file; each page has one possible slot.
        private readonly long[] _pageOfSlot = new long[PageSlots];
        private readonly byte[][] _pages = new byte[PageSlots][];
        private readonly byte[] _header = new byte[MaxHeader];
        private byte[] _references;
        private readonly byte[] _strScratch = new byte[4096];
        private char[] _charScratch = new char[256];
        private readonly Dictionary<long, HeapObject> _objects = new Dictionary<long, HeapObject>();

        // Cached java.lang.String class & field offsets for zero-allocation string decoding.
        private HeapClass _stringClass;
        private int _strOffValue = -1;
        private int _strOffCoder = -1;
        private int _strOffOffset = -1;
        private int _strOffCount = -1;
        private byte _strTypeCoder;
        private byte _strTypeOffset;
        private byte _strTypeCount;
        private bool _stringLayoutResolved;

        // Position after the previous lookup. Batches are read in ascending ID order, so the next
        // object is usually a few records further on.
        private Run _cursorRun;
        private int _cursorSample;
        private long _cursorOffset;
        private int _cursorLeft;
        private long _cursorId;

        // Live threads: object ID -> thread serial number of the dump.
        public readonly Dictionary<long, uint> Threads = new Dictionary<long, uint>();
        // Objects referenced by a local variable: object ID, thread serial number.
        public readonly List<KeyValuePair<long, uint>> Locals = new List<KeyValuePair<long, uint>>();
        // Instances of the classes named by the caller.
        public readonly Dictionary<string, List<long>> TrackedInstances = new Dictionary<string, List<long>>(StringComparer.Ordinal);

        public IEnumerable<HeapClass> Classes { get { return _classes.Values; } }

        public HeapObjectReader(string path, IEnumerable<string> trackedClasses)
        {
            if (trackedClasses != null)
                foreach (string name in trackedClasses)
                    if (!string.IsNullOrEmpty(name) && !TrackedInstances.ContainsKey(name)) TrackedInstances.Add(name, new List<long>());
            BuildIndex(path);
            for (int i = 0; i < PageSlots; i++) _pageOfSlot[i] = -1;
            _fileLength = new FileInfo(path).Length;
            _file = OpenView(path, _fileLength);
        }

        // Small pieces of a mapped file are read without a system call for each of them.
        private static Stream OpenView(string path, long length)
        {
            FileStream file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, FileOptions.RandomAccess);
            try
            {
                using (MemoryMappedFile map = MemoryMappedFile.CreateFromFile(file, null, 0, MemoryMappedFileAccess.Read, HandleInheritability.None, true))
                {
                    Stream view = map.CreateViewStream(0, length, MemoryMappedFileAccess.Read);
                    file.Dispose();
                    return view;
                }
            }
            catch (Exception)
            {
                // For example too large for the address space of a 32-bit process.
                return file;
            }
        }

        public void Dispose()
        {
            _file.Dispose();
        }

        // =====================================================================
        // Index
        // =====================================================================

        private void BuildIndex(string path)
        {
            Dictionary<long, string> strings = new Dictionary<long, string>(65536);
            Dictionary<long, long> classNames = new Dictionary<long, long>(16384);
            Dictionary<long, List<long>> tracked = new Dictionary<long, List<long>>();
            using (HprofBinaryReader reader = new HprofBinaryReader(new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 1 << 20), 1 << 20))
            {
                if (!reader.ReadNullTerminatedAscii().StartsWith("JAVA PROFILE 1.0", StringComparison.Ordinal))
                    throw new InvalidDataException("Unsupported HPROF format header.");
                _idSize = reader.ReadInt32();
                if (_idSize != 4 && _idSize != 8) throw new InvalidDataException("Unsupported HPROF idSize: " + _idSize);
                reader.IdSize = _idSize;
                reader.ReadInt64(); // timestamp
                byte tag;
                while (reader.TryReadByte(out tag))
                {
                    reader.ReadUInt32();
                    long length = reader.ReadUInt32();
                    reader.BeginRecord(length);
                    if (tag == 0x01)
                    {
                        long id = reader.ReadId();
                        strings[id] = reader.ReadUtf8String((int)(length - _idSize));
                    }
                    else if (tag == 0x02)
                    {
                        reader.ReadUInt32();
                        long classId = reader.ReadId();
                        reader.ReadUInt32();
                        long nameId = reader.ReadId();
                        classNames[classId] = nameId;
                        string raw;
                        List<long> instances;
                        if (TrackedInstances.Count > 0 && strings.TryGetValue(nameId, out raw) &&
                            TrackedInstances.TryGetValue(ClassClassifier.FormatJvmClassName(raw), out instances))
                            tracked[classId] = instances;
                    }
                    else if (tag == 0x0C || tag == 0x1C)
                    {
                        IndexSegment(reader, reader.Position + length, strings, classNames, tracked);
                    }
                    else
                    {
                        reader.Skip(length);
                    }
                    reader.EndRecord();
                }
            }

            _runs.Sort(delegate(Run a, Run b) { return a.Min.CompareTo(b.Min); });
            _maxSoFar = new long[_runs.Count];
            for (int i = 0; i < _runs.Count; i++)
                _maxSoFar[i] = i == 0 ? _runs[i].Max : Math.Max(_maxSoFar[i - 1], _runs[i].Max);
            foreach (HeapClass c in _classes.Values)
            {
                List<HeapClass> same;
                if (!_classesByName.TryGetValue(c.Name, out same)) _classesByName.Add(c.Name, same = new List<HeapClass>());
                same.Add(c);
            }
            List<HeapClass> strClasses;
            if (_classesByName.TryGetValue("java.lang.String", out strClasses) && strClasses.Count == 1)
                ResolveStringLayout(strClasses[0]);
        }

        private void ResolveStringLayout(HeapClass c)
        {
            if (c == null) return;
            _stringClass = c;
            _strOffValue = _strOffCoder = _strOffOffset = _strOffCount = -1;
            foreach (HeapField f in FieldsOf(c))
            {
                if (f.Type == TypeObject && f.Name == "value" && _strOffValue < 0) _strOffValue = f.Offset;
                else if (f.Type != TypeObject)
                {
                    if (f.Name == "coder" && _strOffCoder < 0) { _strOffCoder = f.Offset; _strTypeCoder = f.Type; }
                    else if (f.Name == "offset" && _strOffOffset < 0) { _strOffOffset = f.Offset; _strTypeOffset = f.Type; }
                    else if (f.Name == "count" && _strOffCount < 0) { _strOffCount = f.Offset; _strTypeCount = f.Type; }
                }
            }
            _stringLayoutResolved = true;
        }

        private void IndexSegment(HprofBinaryReader reader, long end, Dictionary<long, string> strings,
            Dictionary<long, long> classNames, Dictionary<long, List<long>> tracked)
        {
            Run run = _runs.Count == 0 ? null : _runs[_runs.Count - 1];
            bool contiguous = false;
            while (reader.Position < end)
            {
                long offset = reader.Position;
                byte tag = reader.ReadByte();
                long id;
                if (tag == 0x21)
                {
                    long classId;
                    int bytes;
                    reader.ReadInstanceHeader(out id, out classId, out bytes);
                    reader.Skip(bytes);
                    List<long> instances;
                    if (tracked.Count > 0 && tracked.TryGetValue(classId, out instances) && instances.Count < MaxTrackedInstances)
                        instances.Add(id);
                }
                else if (tag == 0x22)
                {
                    long classId;
                    int length;
                    reader.ReadObjArrayHeader(out id, out length, out classId);
                    reader.Skip((long)length * _idSize);
                }
                else if (tag == 0x23)
                {
                    int length;
                    byte type;
                    reader.ReadPrimArrayHeader(out id, out length, out type);
                    reader.Skip((long)length * SizeOf(type));
                }
                else
                {
                    ReadOther(reader, tag, strings, classNames);
                    contiguous = false;
                    continue;
                }

                if (run == null || id <= run.Max)
                {
                    run = new Run { Min = id };
                    _runs.Add(run);
                    contiguous = false;
                }
                run.Max = id;
                if (contiguous && run.Counts[run.Samples - 1] < SampleInterval)
                {
                    run.Counts[run.Samples - 1]++;
                    continue;
                }
                run.AddSample(id, offset);
                contiguous = true;
            }
        }

        private void ReadOther(HprofBinaryReader reader, byte tag, Dictionary<long, string> strings, Dictionary<long, long> classNames)
        {
            switch (tag)
            {
                case 0xFF: // unknown root
                case 0x05: // sticky class
                case 0x07: // monitor
                    reader.ReadId();
                    return;
                case 0x01: // JNI global
                    reader.Skip(2L * _idSize);
                    return;
                case 0x02: // JNI local
                case 0x03: // Java frame
                    {
                        long id = reader.ReadId();
                        uint thread = reader.ReadUInt32();
                        reader.ReadUInt32();
                        if (tag == 0x03) Locals.Add(new KeyValuePair<long, uint>(id, thread));
                        return;
                    }
                case 0x04: // native stack
                case 0x06: // thread block
                    reader.Skip(_idSize + 4);
                    return;
                case 0x08: // thread object
                    {
                        long id = reader.ReadId();
                        Threads[id] = reader.ReadUInt32();
                        reader.ReadUInt32();
                        return;
                    }
                case 0x20:
                    ReadClass(reader, strings, classNames);
                    return;
                default:
                    throw new InvalidDataException(string.Format("Unknown heap sub-record 0x{0:X2}.", tag));
            }
        }

        private void ReadClass(HprofBinaryReader reader, Dictionary<long, string> strings, Dictionary<long, long> classNames)
        {
            HeapClass c = new HeapClass();
            c.Id = reader.ReadId();
            reader.ReadUInt32();
            c.SuperId = reader.ReadId();
            c.LoaderId = reader.ReadId();
            reader.Skip(4L * _idSize + 4); // signers, protection domain, 2 x reserved, instance size
            int constants = reader.ReadUInt16();
            for (int i = 0; i < constants; i++)
            {
                reader.ReadUInt16();
                reader.Skip(SizeOf(reader.ReadByte()));
            }
            c.Statics = new HeapStatic[reader.ReadUInt16()];
            for (int i = 0; i < c.Statics.Length; i++)
            {
                HeapStatic s = new HeapStatic();
                s.Name = NameOf(strings, reader.ReadId(), i);
                s.Type = reader.ReadByte();
                s.Bits = s.Type == TypeObject ? reader.ReadId() : ReadBits(reader.ReadBytes(SizeOf(s.Type)), 0, s.Type);
                c.Statics[i] = s;
            }
            c.Declared = new HeapField[reader.ReadUInt16()];
            for (int i = 0; i < c.Declared.Length; i++)
                c.Declared[i] = new HeapField { Name = NameOf(strings, reader.ReadId(), i), Type = reader.ReadByte() };

            long nameId;
            string raw;
            c.Name = classNames.TryGetValue(c.Id, out nameId) && strings.TryGetValue(nameId, out raw)
                ? ClassClassifier.FormatJvmClassName(raw) : "class@0x" + c.Id.ToString("x");
            _classes[c.Id] = c;
        }

        private static string NameOf(Dictionary<long, string> strings, long id, int index)
        {
            string name;
            return strings.TryGetValue(id, out name) ? name : "field_" + index;
        }

        // =====================================================================
        // Records
        // =====================================================================

        private byte[] Page(long index)
        {
            int slot = (int)index & (PageSlots - 1);
            if (_pageOfSlot[slot] == index) return _pages[slot];
            byte[] page = _pages[slot];
            if (page == null) _pages[slot] = page = new byte[PageSize];
            _pageOfSlot[slot] = -1;
            ReadFile(index << PageBits, page, 0, (int)Math.Min(PageSize, _fileLength - (index << PageBits)));
            _pageOfSlot[slot] = index;
            return page;
        }

        private void ReadFile(long offset, byte[] target, int start, int count)
        {
            _file.Position = offset;
            while (count > 0)
            {
                int read = _file.Read(target, start, count);
                if (read <= 0) throw new EndOfStreamException("Unexpected EOF in HPROF.");
                start += read;
                count -= read;
            }
        }

        private void ReadAt(long offset, byte[] target, int start, int count)
        {
            if (offset < 0 || offset + count > _fileLength) throw new EndOfStreamException("Unexpected EOF in HPROF.");
            if (count >= 2 * PageSize) { ReadFile(offset, target, start, count); return; }
            while (count > 0)
            {
                byte[] page = Page(offset >> PageBits);
                int from = (int)(offset & (PageSize - 1));
                int take = Math.Min(count, PageSize - from);
                Buffer.BlockCopy(page, from, target, start, take);
                offset += take;
                start += take;
                count -= take;
            }
        }

        private long IdAt(byte[] data, int offset)
        {
            long high = ReadInt(data, offset);
            return _idSize == 4 ? high & 0xFFFFFFFFL : (high << 32) | (ReadInt(data, offset + 4) & 0xFFFFFFFFL);
        }

        private static int ReadInt(byte[] data, int offset)
        {
            return (data[offset] << 24) | (data[offset + 1] << 16) | (data[offset + 2] << 8) | data[offset + 3];
        }

        // The data at an offset: in the page itself, or copied when it crosses into the next page.
        private byte[] Peek(long offset, int count, byte[] scratch, out int start)
        {
            start = (int)offset & (PageSize - 1);
            if (start + count <= PageSize && offset + count <= _fileLength) return Page(offset >> PageBits);
            start = 0;
            ReadAt(offset, scratch, 0, (int)Math.Min(count, _fileLength - offset));
            return scratch;
        }

        private void ReadRecord(long offset, ref Record record)
        {
            int at;
            byte[] data = Peek(offset, MaxHeader, _header, out at);
            record.Tag = data[at];
            record.Id = IdAt(data, at + 1);
            int p = at + 1 + _idSize + 4;
            if (record.Tag == 0x21)
            {
                record.ClassId = IdAt(data, p);
                record.BodyLength = ReadInt(data, p + _idSize);
                record.BodyOffset = offset + (p - at) + _idSize + 4;
            }
            else if (record.Tag == 0x22)
            {
                record.Length = ReadInt(data, p);
                record.ClassId = IdAt(data, p + 4);
                record.BodyLength = (long)record.Length * _idSize;
                record.BodyOffset = offset + (p - at) + 4 + _idSize;
            }
            else if (record.Tag == 0x23)
            {
                record.Length = ReadInt(data, p);
                record.ElementType = data[p + 4];
                record.BodyLength = (long)record.Length * SizeOf(record.ElementType);
                record.BodyOffset = offset + (p - at) + 5;
            }
            else throw new InvalidDataException("HPROF index does not point to an object.");
        }

        private bool Locate(long id, ref Record record)
        {
            Run previous = _cursorRun;
            if (previous != null && previous.Min <= id && previous.Max >= id && LocateInRun(previous, id, ref record)) return true;
            int low = 0, high = _runs.Count;
            while (low < high)
            {
                int middle = (low + high) >> 1;
                if (_runs[middle].Min <= id) low = middle + 1; else high = middle;
            }
            for (int r = low - 1; r >= 0 && _maxSoFar[r] >= id; r--)
                if (_runs[r].Max >= id && _runs[r] != previous && LocateInRun(_runs[r], id, ref record)) return true;
            return false;
        }

        private bool LocateInRun(Run run, long id, ref Record record)
        {
            // The last sample that is not above the ID, searched from the cursor in growing steps.
            int sample = 0, above = run.Samples;
            if (_cursorRun == run && run.Ids[_cursorSample] <= id)
            {
                sample = _cursorSample;
                int step = 1;
                while (step < above - sample && run.Ids[sample + step] <= id) { sample += step; step <<= 1; }
                above = Math.Min(above, sample + step);
            }
            while (above - sample > 1)
            {
                int middle = (sample + above) >> 1;
                if (run.Ids[middle] <= id) sample = middle; else above = middle;
            }
            long offset = run.Offsets[sample];
            int left = run.Counts[sample];
            if (_cursorRun == run && _cursorSample == sample && _cursorId < id)
            {
                offset = _cursorOffset;
                left = _cursorLeft;
            }
            while (left > 0)
            {
                ReadRecord(offset, ref record);
                offset = record.BodyOffset + record.BodyLength;
                left--;
                _cursorRun = run;
                _cursorSample = sample;
                _cursorOffset = offset;
                _cursorLeft = left;
                _cursorId = record.Id;
                if (record.Id == id) return true;
                if (record.Id > id) break;
            }
            return false;
        }

        public string ClassNameOf(long id)
        {
            if (id == 0) return "null";
            HeapObject cached;
            if (_objects.TryGetValue(id, out cached)) return cached.ClassName;
            HeapClass c;
            if (_classes.TryGetValue(id, out c)) return c.Name;
            Record record = new Record();
            if (!Locate(id, ref record)) return "null";
            if (record.Tag == 0x23) return PrimitiveName(record.ElementType) + "[]";
            return _classes.TryGetValue(record.ClassId, out c) ? c.Name : "<unknown>";
        }

        // Fast string read by object ID without allocating a HeapObject or evicting _objects cache.
        // Returns true if id is a java.lang.String whose backing array was decoded; sets isString
        // whenever id is a java.lang.String instance.
        public bool TryReadStringById(long id, int maxChars, out string text, out int length, out bool isString)
        {
            text = null;
            length = 0;
            isString = false;
            if (id == 0 || !_stringLayoutResolved || _stringClass == null) return false;
            HeapObject cached;
            if (_objects.TryGetValue(id, out cached))
            {
                if (cached.Kind == HeapObjectKind.Instance && cached.Class == _stringClass)
                {
                    isString = true;
                    return ReadString(cached, maxChars, out text, out length);
                }
                return false;
            }
            if (_classes.ContainsKey(id)) return false;
            Record record = new Record();
            if (!Locate(id, ref record)) return false;
            if (record.Tag != 0x21 || record.ClassId != _stringClass.Id) return false;
            isString = true;
            int bodyLen = (int)record.BodyLength;
            if (_strOffValue < 0 || _strOffValue + _idSize > bodyLen || bodyLen > _strScratch.Length)
                return ReadString(Get(id), maxChars, out text, out length);
            int start;
            byte[] data = Peek(record.BodyOffset, bodyLen, _strScratch, out start);
            long arrId = IdAt(data, start + _strOffValue);
            long coder = 0, offset = 0, count = 0;
            bool hasCount = false;
            if (_strOffCoder >= 0) TryReadBits(data, start + _strOffCoder, _strTypeCoder, out coder);
            if (_strOffOffset >= 0) TryReadBits(data, start + _strOffOffset, _strTypeOffset, out offset);
            if (_strOffCount >= 0) hasCount = TryReadBits(data, start + _strOffCount, _strTypeCount, out count);
            return ReadStringArrayById(arrId, coder, offset, hasCount, count, maxChars, out text, out length);
        }

        public HeapObject Get(long id)
        {
            if (id == 0) return null;
            HeapObject result;
            if (_objects.TryGetValue(id, out result)) return result;
            HeapClass c;
            if (_classes.TryGetValue(id, out c))
            {
                result = new HeapObject { Id = id, Kind = HeapObjectKind.Class, Class = c };
            }
            else
            {
                Record record = new Record();
                if (!Locate(id, ref record)) return null;
                result = new HeapObject { Id = id, Length = record.Length, BodyOffset = record.BodyOffset };
                if (record.Tag == 0x23)
                {
                    result.Kind = HeapObjectKind.PrimitiveArray;
                    result.ElementType = record.ElementType;
                }
                else
                {
                    _classes.TryGetValue(record.ClassId, out c);
                    result.Class = c;
                    result.Kind = record.Tag == 0x22 ? HeapObjectKind.ObjectArray : HeapObjectKind.Instance;
                    if (record.Tag == 0x21)
                    {
                        result.Body = new byte[record.BodyLength];
                        ReadAt(record.BodyOffset, result.Body, 0, result.Body.Length);
                    }
                }
            }
            if (_objects.Count >= MaxCachedObjects) _objects.Clear();
            _objects.Add(id, result);
            return result;
        }

        // The size and the strong references of an object. Classes, loaders and threads lead to the
        // rest of the application: false for them and for IDs that are not in the dump.
        public bool Visit(long id, ref HeapVisit visit)
        {
            Record record = new Record();
            if (!Locate(id, ref record)) return false;
            visit.Class = null;
            visit.ElementType = 0;
            visit.ReferenceCount = 0;
            visit.Remaining = 0;
            if (record.Tag == 0x23)
            {
                visit.ElementType = record.ElementType;
                visit.Bytes = Align(16L + record.BodyLength);
                return true;
            }
            HeapClass c;
            _classes.TryGetValue(record.ClassId, out c);
            if (c != null && c.StrongOffsets == null) FindStrongOffsets(c);
            if (c != null && c.IsLoaderOrThread) return false;
            visit.Class = c;
            int fields = c == null ? 0 : c.StrongOffsets.Length;
            if (visit.References == null || visit.References.Length < fields) visit.References = new long[Math.Max(ReferenceBatch, fields)];
            if (record.Tag == 0x22)
            {
                visit.Bytes = Align(16L + record.Length * 4L);
                visit.RemainingOffset = record.BodyOffset;
                visit.Remaining = record.Length;
                return true;
            }
            visit.Bytes = Align(12L + record.BodyLength);
            if (fields == 0) return true;
            if (_references == null) _references = new byte[ReferenceBatch * _idSize];
            int body = (int)record.BodyLength, start;
            if (_references.Length < body) _references = new byte[body];
            byte[] data = Peek(record.BodyOffset, body, _references, out start);
            foreach (int offset in c.StrongOffsets)
                if (offset + _idSize <= body) visit.References[visit.ReferenceCount++] = IdAt(data, start + offset);
            return true;
        }

        // The next elements of an object array. False after the last one.
        public bool MoreReferences(ref HeapVisit visit)
        {
            if (visit.Remaining == 0) return false;
            if (_references == null) _references = new byte[ReferenceBatch * _idSize];
            int take = Math.Min(visit.Remaining, ReferenceBatch), start;
            byte[] data = Peek(visit.RemainingOffset, take * _idSize, _references, out start);
            for (int i = 0; i < take; i++) visit.References[i] = IdAt(data, start + i * _idSize);
            visit.ReferenceCount = take;
            visit.Remaining -= take;
            visit.RemainingOffset += (long)take * _idSize;
            return true;
        }

        private void FindStrongOffsets(HeapClass c)
        {
            bool weak = IsA(c, "java.lang.ref.WeakReference") || IsA(c, "java.lang.ref.SoftReference") || IsA(c, "java.lang.ref.PhantomReference");
            List<int> offsets = new List<int>();
            foreach (HeapField f in FieldsOf(c))
                if (f.Type == TypeObject && !(weak && f.Name == "referent")) offsets.Add(f.Offset);
            c.IsLoaderOrThread = IsA(c, "java.lang.ClassLoader") || IsA(c, "java.lang.Thread");
            c.StrongOffsets = offsets.ToArray();
        }

        // =====================================================================
        // Classes and fields
        // =====================================================================

        public HeapClass ClassById(long id)
        {
            HeapClass c;
            return _classes.TryGetValue(id, out c) ? c : null;
        }

        public List<HeapClass> ClassesNamed(string name)
        {
            List<HeapClass> found;
            return name != null && _classesByName.TryGetValue(name, out found) ? found : new List<HeapClass>();
        }

        public bool IsA(HeapClass c, string name)
        {
            for (int guard = 0; c != null && guard < 64; guard++)
            {
                if (c.Name == name) return true;
                c = ClassById(c.SuperId);
            }
            return false;
        }

        public HeapField[] FieldsOf(HeapClass c)
        {
            if (c.Fields != null) return c.Fields;
            List<HeapField> all = new List<HeapField>();
            int offset = 0;
            HeapClass current = c;
            for (int guard = 0; current != null && guard < 64; guard++)
            {
                foreach (HeapField f in current.Declared)
                {
                    all.Add(new HeapField { Name = f.Name, Type = f.Type, Offset = offset });
                    offset += SizeOf(f.Type);
                }
                current = ClassById(current.SuperId);
            }
            return c.Fields = all.ToArray();
        }

        internal HeapField FindField(HeapClass c, string name, bool reference)
        {
            if (c == null) return null;
            HeapField[] fields = FieldsOf(c);
            if (fields.Length > 8)
            {
                if (c.RefFieldMap == null)
                {
                    Dictionary<string, HeapField> rm = new Dictionary<string, HeapField>(fields.Length, StringComparer.Ordinal);
                    Dictionary<string, HeapField> pm = new Dictionary<string, HeapField>(fields.Length, StringComparer.Ordinal);
                    for (int i = 0; i < fields.Length; i++)
                    {
                        HeapField fd = fields[i];
                        if (fd.Type == TypeObject) { if (!rm.ContainsKey(fd.Name)) rm.Add(fd.Name, fd); }
                        else { if (!pm.ContainsKey(fd.Name)) pm.Add(fd.Name, fd); }
                    }
                    c.RefFieldMap = rm;
                    c.PrimFieldMap = pm;
                }
                HeapField found;
                return (reference ? c.RefFieldMap : c.PrimFieldMap).TryGetValue(name, out found) ? found : null;
            }
            for (int i = 0; i < fields.Length; i++)
            {
                HeapField f = fields[i];
                if (f.Name == name && (f.Type == TypeObject) == reference) return f;
            }
            return null;
        }

        private HeapField FindField(HeapObject o, string name, bool reference)
        {
            if (o == null || o.Kind != HeapObjectKind.Instance || o.Class == null) return null;
            return FindField(o.Class, name, reference);
        }

        // The object ID held by a field: 0 when it is null or the class has no such field.
        public long Ref(HeapObject o, string name)
        {
            HeapField f = FindField(o, name, true);
            if (f == null || o.Body == null || f.Offset < 0 || f.Offset + _idSize > o.Body.Length) return 0;
            return IdAt(o.Body, f.Offset);
        }

        public bool HasRef(HeapObject o, string name)
        {
            return FindField(o, name, true) != null;
        }

        public long RefAt(HeapObject o, HeapField f)
        {
            if (o == null || f == null || o.Body == null || f.Offset < 0 || f.Offset + _idSize > o.Body.Length) return 0;
            return IdAt(o.Body, f.Offset);
        }

        public bool Number(HeapObject o, string name, out long value)
        {
            HeapField f = FindField(o, name, false);
            if (f == null || o.Body == null || !TryReadBits(o.Body, f.Offset, f.Type, out value))
            {
                value = 0;
                return false;
            }
            return true;
        }

        // Bounds-safe variant of ReadBits for potentially truncated or malformed records.
        public static bool TryReadBits(byte[] data, int offset, byte type, out long value)
        {
            value = 0;
            if (data == null || offset < 0) return false;
            switch (type)
            {
                case TypeBoolean:
                    if (offset + 1 > data.Length) return false;
                    value = data[offset];
                    return true;
                case TypeByte:
                    if (offset + 1 > data.Length) return false;
                    value = (sbyte)data[offset];
                    return true;
                case TypeChar:
                    if (offset + 2 > data.Length) return false;
                    value = (data[offset] << 8) | data[offset + 1];
                    return true;
                case TypeShort:
                    if (offset + 2 > data.Length) return false;
                    value = (short)((data[offset] << 8) | data[offset + 1]);
                    return true;
                case TypeInt:
                case TypeFloat:
                    if (offset + 4 > data.Length) return false;
                    value = ReadInt(data, offset);
                    return true;
                case TypeLong:
                case TypeDouble:
                    if (offset + 8 > data.Length) return false;
                    value = ((long)ReadInt(data, offset) << 32) | (ReadInt(data, offset + 4) & 0xFFFFFFFFL);
                    return true;
                default:
                    throw new InvalidDataException("Unsupported HPROF basic type: " + type);
            }
        }

        // Integers are sign-extended (char and boolean are unsigned); floating point keeps its raw bits.
        public static long ReadBits(byte[] data, int offset, byte type)
        {
            long value;
            if (!TryReadBits(data, offset, type, out value)) return 0;
            return value;
        }

        public int SizeOf(byte type)
        {
            switch (type)
            {
                case TypeObject: return _idSize;
                case TypeBoolean:
                case TypeByte: return 1;
                case TypeChar:
                case TypeShort: return 2;
                case TypeFloat:
                case TypeInt: return 4;
                case TypeDouble:
                case TypeLong: return 8;
                default: throw new InvalidDataException("Unsupported HPROF basic type: " + type);
            }
        }

        public static string PrimitiveName(byte type)
        {
            switch (type)
            {
                case TypeBoolean: return "boolean";
                case TypeChar: return "char";
                case TypeFloat: return "float";
                case TypeDouble: return "double";
                case TypeByte: return "byte";
                case TypeShort: return "short";
                case TypeInt: return "int";
                case TypeLong: return "long";
                default: return "?";
            }
        }

        // The same estimate as HprofAnalyzer: 64-bit with compressed references.
        public long ShallowSize(HeapObject o)
        {
            long size;
            if (o.Kind == HeapObjectKind.Instance) size = 12L + o.Body.Length;
            else if (o.Kind == HeapObjectKind.ObjectArray) size = 16L + o.Length * 4L;
            else if (o.Kind == HeapObjectKind.PrimitiveArray) size = 16L + (long)o.Length * SizeOf(o.ElementType);
            else return 0;
            return Align(size);
        }

        private static long Align(long size)
        {
            return size <= 16 ? 16 : (size + 7L) & ~7L;
        }

        // =====================================================================
        // Arrays and text
        // =====================================================================

        public long[] Refs(HeapObject array, int from, int count)
        {
            if (array == null || from < 0 || count <= 0 || from >= array.Length) return new long[0];
            count = Math.Max(0, Math.Min(count, array.Length - from));
            long[] ids = new long[count];
            byte[] buffer = new byte[Math.Min(count, ReferenceBatch) * _idSize];
            for (int done = 0; done < count; )
            {
                int take = Math.Min(count - done, ReferenceBatch);
                ReadAt(array.BodyOffset + (long)(from + done) * _idSize, buffer, 0, take * _idSize);
                for (int i = 0; i < take; i++) ids[done + i] = IdAt(buffer, i * _idSize);
                done += take;
            }
            return ids;
        }

        public byte[] Bytes(HeapObject array, long from, int count)
        {
            if (array == null || from < 0 || count <= 0) return new byte[0];
            long total = (long)array.Length * SizeOf(array.ElementType);
            if (from >= total) return new byte[0];
            byte[] data = new byte[(int)Math.Max(0, Math.Min(count, total - from))];
            ReadAt(array.BodyOffset + from, data, 0, data.Length);
            return data;
        }

        private bool ReadStringArrayById(long arrId, long coder, long start, bool hasCount, long count, int maxChars, out string text, out int length)
        {
            text = null;
            length = 0;
            if (arrId == 0) return false;
            Record arrRec = new Record();
            if (!Locate(arrId, ref arrRec) || arrRec.Tag != 0x23) return false;
            if (arrRec.ElementType != TypeChar && arrRec.ElementType != TypeByte) return false;
            return DecodeStringData(arrRec.ElementType, arrRec.Length, arrRec.BodyOffset, coder, start, hasCount, count, maxChars, out text, out length);
        }

        private bool DecodeStringData(byte elemType, int arrayLength, long bodyOffset, long coder, long start, bool hasCount, long count, int maxChars, out string text, out int length)
        {
            text = null;
            length = 0;
            if (arrayLength < 0) return false;
            bool wide = elemType == TypeChar || coder == 1;
            int rawLength = elemType == TypeByte && wide ? arrayLength / 2 : arrayLength;
            if (start < 0 || start > rawLength) return false;
            if (hasCount)
            {
                if (count < 0 || start + count > rawLength) return false;
                length = (int)count;
            }
            else
            {
                length = rawLength - (int)start;
            }
            int take = Math.Min(length, Math.Max(0, maxChars));
            if (take == 0)
            {
                text = "";
                return true;
            }
            int stride = wide ? 2 : 1;
            int byteCount = take * stride;
            long readOffset = bodyOffset + start * stride;
            int at;
            byte[] data;
            if (byteCount <= _strScratch.Length)
            {
                data = Peek(readOffset, byteCount, _strScratch, out at);
                if (readOffset + byteCount > _fileLength)
                    byteCount = (int)Math.Max(0, _fileLength - readOffset);
            }
            else
            {
                long avail = Math.Max(0, Math.Min(byteCount, _fileLength - readOffset));
                data = new byte[(int)avail];
                ReadAt(readOffset, data, 0, data.Length);
                at = 0;
                byteCount = data.Length;
            }
            if (elemType == TypeChar) text = Encoding.BigEndianUnicode.GetString(data, at, byteCount);
            else if (wide) text = Encoding.Unicode.GetString(data, at, byteCount);
            else
            {
                if (_charScratch.Length < byteCount) _charScratch = new char[Math.Max(byteCount, _charScratch.Length * 2)];
                for (int i = 0; i < byteCount; i++) _charScratch[i] = (char)data[at + i];
                text = new string(_charScratch, 0, byteCount);
            }
            return true;
        }

        // Handles the char[] of JDK 8 and the byte[] + coder (0 = Latin-1, 1 = UTF-16) of JDK 9 and later.
        public bool ReadString(HeapObject o, int maxChars, out string text, out int length)
        {
            text = null;
            length = 0;
            if (o == null) return false;
            if (o.Kind == HeapObjectKind.Instance)
            {
                if (o.Class == null || o.Class.Name != "java.lang.String") return false;
                if (o.Class == _stringClass && _stringLayoutResolved)
                {
                    if (_strOffValue < 0 || o.Body == null || _strOffValue + _idSize > o.Body.Length) return false;
                    long arrId = IdAt(o.Body, _strOffValue);
                    long coder = 0, start = 0, count = 0;
                    bool hasCount = false;
                    if (_strOffCoder >= 0) TryReadBits(o.Body, _strOffCoder, _strTypeCoder, out coder);
                    if (_strOffOffset >= 0) TryReadBits(o.Body, _strOffOffset, _strTypeOffset, out start);
                    if (_strOffCount >= 0) hasCount = TryReadBits(o.Body, _strOffCount, _strTypeCount, out count);
                    return ReadStringArrayById(arrId, coder, start, hasCount, count, maxChars, out text, out length);
                }
                long valId = Ref(o, "value");
                long coder2 = 0, start2 = 0, count2 = 0;
                Number(o, "coder", out coder2);
                Number(o, "offset", out start2);
                bool hasCount2 = Number(o, "count", out count2);
                return ReadStringArrayById(valId, coder2, start2, hasCount2, count2, maxChars, out text, out length);
            }
            if (o.Kind != HeapObjectKind.PrimitiveArray || o.ElementType != TypeChar) return false;
            return DecodeStringData(o.ElementType, o.Length, o.BodyOffset, 0, 0, false, 0, maxChars, out text, out length);
        }

        public string ThreadName(long threadId)
        {
            HeapObject thread = Get(threadId);
            string name;
            int length;
            return thread != null && ReadString(Get(Ref(thread, "name")), 200, out name, out length) ? name : "";
        }
    }
}
