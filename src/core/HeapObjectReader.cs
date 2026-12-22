using System;
using System.Collections.Generic;
using System.IO;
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
        public HeapStatic[] Statics;
        public int ContainerKind = -1; // cached by HeapContentInspector; -1 = not examined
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

    // Random access to the objects of one uncompressed HPROF.
    // One sequential pass records the file offset of every 64th object. Objects are written in
    // ascending address order within each heap area, so any other object is found by scanning
    // at most 63 record headers. This needs about 0.3 bytes per object instead of 16.
    internal sealed class HeapObjectReader : IDisposable
    {
        public const byte TypeObject = 2, TypeBoolean = 4, TypeChar = 5, TypeFloat = 6, TypeDouble = 7,
            TypeByte = 8, TypeShort = 9, TypeInt = 10, TypeLong = 11;

        private const int SampleInterval = 64;
        private const int PageBits = 16;
        private const int PageSize = 1 << PageBits;
        private const int MaxPages = 512;
        private const int MaxCachedObjects = 16384;
        private const int MaxTrackedInstances = 5000;

        // Objects in ascending ID order. A new heap area or a parallel dump thread starts a new run.
        private sealed class Run
        {
            public long Min;
            public long Max;
            public readonly List<long> Ids = new List<long>();
            public readonly List<long> Offsets = new List<long>();
            // Records that can be scanned from the sample without crossing into other record types.
            public readonly List<byte> Counts = new List<byte>();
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

        private readonly FileStream _file;
        private readonly long _fileLength;
        private int _idSize;
        private readonly Dictionary<long, HeapClass> _classes = new Dictionary<long, HeapClass>();
        private readonly Dictionary<string, List<HeapClass>> _classesByName = new Dictionary<string, List<HeapClass>>(StringComparer.Ordinal);
        private readonly List<Run> _runs = new List<Run>();
        private long[] _maxSoFar;

        private readonly Dictionary<long, byte[]> _pages = new Dictionary<long, byte[]>();
        private readonly Queue<long> _pageOrder = new Queue<long>();
        private long _lastPageIndex = -1;
        private byte[] _lastPage;
        private readonly byte[] _header = new byte[25];
        private readonly Dictionary<long, HeapObject> _objects = new Dictionary<long, HeapObject>();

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
            _file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, FileOptions.RandomAccess);
            _fileLength = _file.Length;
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
                int last = run.Ids.Count - 1;
                if (contiguous && run.Counts[last] < SampleInterval)
                {
                    run.Counts[last]++;
                    continue;
                }
                run.Ids.Add(id);
                run.Offsets.Add(offset);
                run.Counts.Add(1);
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
            if (index == _lastPageIndex) return _lastPage;
            byte[] page;
            if (!_pages.TryGetValue(index, out page))
            {
                if (_pages.Count >= MaxPages) { long old = _pageOrder.Dequeue(); page = _pages[old]; _pages.Remove(old); }
                else page = new byte[PageSize];
                _file.Seek(index << PageBits, SeekOrigin.Begin);
                int filled = 0;
                while (filled < PageSize)
                {
                    int read = _file.Read(page, filled, PageSize - filled);
                    if (read <= 0) break;
                    filled += read;
                }
                _pages.Add(index, page);
                _pageOrder.Enqueue(index);
            }
            _lastPageIndex = index;
            _lastPage = page;
            return page;
        }

        private void ReadAt(long offset, byte[] target, int start, int count)
        {
            if (offset < 0 || offset + count > _fileLength) throw new EndOfStreamException("Unexpected EOF in HPROF.");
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

        private void ReadRecord(long offset, ref Record record)
        {
            int available = (int)Math.Min(_header.Length, _fileLength - offset);
            ReadAt(offset, _header, 0, available);
            record.Tag = _header[0];
            record.Id = IdAt(_header, 1);
            int p = 1 + _idSize + 4;
            if (record.Tag == 0x21)
            {
                record.ClassId = IdAt(_header, p);
                record.BodyLength = ReadInt(_header, p + _idSize);
                record.BodyOffset = offset + p + _idSize + 4;
            }
            else if (record.Tag == 0x22)
            {
                record.Length = ReadInt(_header, p);
                record.ClassId = IdAt(_header, p + 4);
                record.BodyLength = (long)record.Length * _idSize;
                record.BodyOffset = offset + p + 4 + _idSize;
            }
            else if (record.Tag == 0x23)
            {
                record.Length = ReadInt(_header, p);
                record.ElementType = _header[p + 4];
                record.BodyLength = (long)record.Length * SizeOf(record.ElementType);
                record.BodyOffset = offset + p + 5;
            }
            else throw new InvalidDataException("HPROF index does not point to an object.");
        }

        private bool Locate(long id, ref Record record)
        {
            int low = 0, high = _runs.Count;
            while (low < high)
            {
                int middle = (low + high) >> 1;
                if (_runs[middle].Min <= id) low = middle + 1; else high = middle;
            }
            for (int r = low - 1; r >= 0 && _maxSoFar[r] >= id; r--)
                if (_runs[r].Max >= id && LocateInRun(_runs[r], id, ref record)) return true;
            return false;
        }

        private bool LocateInRun(Run run, long id, ref Record record)
        {
            int sample = run.Ids.BinarySearch(id);
            if (sample < 0) sample = ~sample - 1;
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

        private HeapField FindField(HeapObject o, string name, bool reference)
        {
            if (o == null || o.Kind != HeapObjectKind.Instance || o.Class == null) return null;
            foreach (HeapField f in FieldsOf(o.Class))
                if (f.Name == name && (f.Type == TypeObject) == reference) return f;
            return null;
        }

        // The object ID held by a field: 0 when it is null or the class has no such field.
        public long Ref(HeapObject o, string name)
        {
            HeapField f = FindField(o, name, true);
            return f == null ? 0 : IdAt(o.Body, f.Offset);
        }

        public bool HasRef(HeapObject o, string name)
        {
            return FindField(o, name, true) != null;
        }

        public long RefAt(HeapObject o, HeapField f)
        {
            return IdAt(o.Body, f.Offset);
        }

        public bool Number(HeapObject o, string name, out long value)
        {
            HeapField f = FindField(o, name, false);
            value = f == null ? 0 : ReadBits(o.Body, f.Offset, f.Type);
            return f != null;
        }

        // Integers are sign-extended (char and boolean are unsigned); floating point keeps its raw bits.
        public static long ReadBits(byte[] data, int offset, byte type)
        {
            switch (type)
            {
                case TypeBoolean: return data[offset];
                case TypeByte: return (sbyte)data[offset];
                case TypeChar: return (data[offset] << 8) | data[offset + 1];
                case TypeShort: return (short)((data[offset] << 8) | data[offset + 1]);
                case TypeInt:
                case TypeFloat: return ReadInt(data, offset);
                case TypeLong:
                case TypeDouble: return ((long)ReadInt(data, offset) << 32) | (ReadInt(data, offset + 4) & 0xFFFFFFFFL);
                default: throw new InvalidDataException("Unsupported HPROF basic type: " + type);
            }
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
            return size <= 16 ? 16 : (size + 7L) & ~7L;
        }

        // =====================================================================
        // Arrays and text
        // =====================================================================

        public long[] Refs(HeapObject array, int from, int count)
        {
            count = Math.Max(0, Math.Min(count, array.Length - from));
            long[] ids = new long[count];
            byte[] buffer = new byte[Math.Min(count, 8192) * _idSize];
            for (int done = 0; done < count; )
            {
                int take = Math.Min(count - done, 8192);
                ReadAt(array.BodyOffset + (long)(from + done) * _idSize, buffer, 0, take * _idSize);
                for (int i = 0; i < take; i++) ids[done + i] = IdAt(buffer, i * _idSize);
                done += take;
            }
            return ids;
        }

        public byte[] Bytes(HeapObject array, long from, int count)
        {
            long total = (long)array.Length * SizeOf(array.ElementType);
            byte[] data = new byte[(int)Math.Max(0, Math.Min(count, total - from))];
            ReadAt(array.BodyOffset + from, data, 0, data.Length);
            return data;
        }

        // Handles the char[] of JDK 8 and the byte[] + coder (0 = Latin-1, 1 = UTF-16) of JDK 9 and later.
        public bool ReadString(HeapObject o, int maxChars, out string text, out int length)
        {
            text = null;
            length = 0;
            if (o == null) return false;
            HeapObject value = o;
            long coder = 0, start = 0, count;
            if (o.Kind == HeapObjectKind.Instance)
            {
                if (o.Class == null || o.Class.Name != "java.lang.String") return false;
                value = Get(Ref(o, "value"));
                Number(o, "coder", out coder);
                Number(o, "offset", out start);
            }
            if (value == null || value.Kind != HeapObjectKind.PrimitiveArray ||
                (value.ElementType != TypeChar && (value == o || value.ElementType != TypeByte))) return false;
            bool wide = value.ElementType == TypeChar || coder == 1;
            length = value.ElementType == TypeByte && wide ? value.Length / 2 : value.Length;
            if (value != o && Number(o, "count", out count)) length = (int)count; // JDK 6 substring
            int take = Math.Min(length, maxChars);
            byte[] data = Bytes(value, start * (wide ? 2 : 1), take * (wide ? 2 : 1));
            if (value.ElementType == TypeChar) text = Encoding.BigEndianUnicode.GetString(data);
            else if (wide) text = Encoding.Unicode.GetString(data);
            else
            {
                char[] chars = new char[data.Length];
                for (int i = 0; i < data.Length; i++) chars[i] = (char)data[i];
                text = new string(chars);
            }
            return true;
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
