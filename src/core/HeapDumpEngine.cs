using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.CompilerServices;
using System.Text;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Configuration & Classification
    // =========================================================================

    public class AnalysisOptions
    {
        public string Mode { get; set; } // "Auto", "Full", "Pruned", "Streaming"
        public int MaxGraphObjects { get; set; }
        public int TopDominators { get; set; }
        public int TopStaticHolders { get; set; }
        public int TopCollections { get; set; }
        public int MinCollectionElements { get; set; }
        public int MaxGcRootPathDepth { get; set; }
        public string[] AppPackagePrefixes { get; set; }
        public string[] JBossPackagePrefixes { get; set; }
        public string[] ThirdPartyPackagePrefixes { get; set; }

        public AnalysisOptions()
        {
            Mode = "Auto";
            MaxGraphObjects = 22000000;
            TopDominators = 100;
            TopStaticHolders = 100;
            TopCollections = 100;
            MinCollectionElements = 500;
            MaxGcRootPathDepth = 25;
            AppPackagePrefixes = new string[0];
            JBossPackagePrefixes = new string[]
            {
                "org.jboss.", "org.wildfly.", "io.undertow.", "org.hibernate.",
                "org.infinispan.", "org.picketbox.", "org.xnio.", "org.jgroups.",
                "org.apache.activemq.", "jakarta.", "io.smallrye.", "org.resteasy."
            };
            ThirdPartyPackagePrefixes = new string[]
            {
                "org.apache.", "com.fasterxml.", "org.slf4j.", "ch.qos.",
                "com.google.", "io.netty.", "software.amazon.", "com.amazonaws.",
                "org.postgresql.", "com.mysql.", "oracle.jdbc.", "com.microsoft.sqlserver.",
                "org.springframework.", "com.zaxxer.", "io.micrometer.", "io.opentelemetry.",
                "org.yaml.", "org.codehaus.", "net.bytebuddy."
            };
        }
    }

    public static class ClassClassifier
    {
        private static bool IsHexDigit(char c)
        {
            return (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F');
        }

        // Lambda / hidden class names carry a per-JVM-run address suffix, e.g.
        // "com.example.Foo$$Lambda$0x0000000800123abc" or "java.lang.invoke.LambdaForm$MH/0x0000000800123abc".
        // The address differs between JVM runs, so without normalization the same logical class
        // appears as a vanished class plus a brand-new class when Before/After snapshots were
        // captured from different tasks (JVM runs). Strip the address part for a stable name.
        public static string NormalizeHiddenClassSuffix(string formatted)
        {
            if (string.IsNullOrEmpty(formatted)) return formatted;
            // jcmd prints /0x..., HPROF uses +0x..., and newer lambdas can use $0x....
            // Only a terminal hexadecimal address is disposable. Keep numbered lambda IDs.
            int address = formatted.LastIndexOf("0x", StringComparison.Ordinal);
            if (address <= 0 || address + 2 == formatted.Length) return formatted;
            char separator = formatted[address - 1];
            const string marker = "$$Lambda";
            int start = address - 1 - marker.Length;
            bool lambda = start >= 0 && string.CompareOrdinal(formatted, start, marker, 0, marker.Length) == 0;
            if (separator != '/' && separator != '+' && !(lambda && separator == '$')) return formatted;
            for (int i = address + 2; i < formatted.Length; i++)
                if (!IsHexDigit(formatted[i])) return formatted;
            return formatted.Substring(0, address - 1) + (lambda ? "$" : "");
        }

        public static string FormatJvmClassName(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "<unknown>";
            // Strip the address before converting JVM package separators.
            if (raw[0] != '[') return NormalizeHiddenClassSuffix(raw).Replace('/', '.');
            string s = raw;

            int dims = 0;
            while (dims < s.Length && s[dims] == '[') dims++;
            string rest = s.Substring(dims);
            string baseName;
            if (rest == "B") baseName = "byte";
            else if (rest == "C") baseName = "char";
            else if (rest == "D") baseName = "double";
            else if (rest == "F") baseName = "float";
            else if (rest == "I") baseName = "int";
            else if (rest == "J") baseName = "long";
            else if (rest == "S") baseName = "short";
            else if (rest == "Z") baseName = "boolean";
            else if (rest.StartsWith("L", StringComparison.Ordinal) && rest.EndsWith(";", StringComparison.Ordinal))
                baseName = rest.Substring(1, rest.Length - 2);
            else
                baseName = rest;
            baseName = NormalizeHiddenClassSuffix(baseName).Replace('/', '.');

            StringBuilder sb = new StringBuilder(baseName.Length + dims * 2);
            sb.Append(baseName);
            for (int i = 0; i < dims; i++) sb.Append("[]");
            return sb.ToString();
        }

        public static string ExtractBaseClassName(string formattedName)
        {
            if (string.IsNullOrEmpty(formattedName)) return "";
            string s = formattedName;
            while (s.EndsWith("[]", StringComparison.Ordinal)) s = s.Substring(0, s.Length - 2);
            return s;
        }

        public static string ExtractPackagePrefix(string formattedName, int maxSegments)
        {
            string baseName = ExtractBaseClassName(formattedName);
            int lastDot = baseName.LastIndexOf('.');
            if (lastDot <= 0) return "(default/primitive)";
            string pkg = baseName.Substring(0, lastDot);
            string[] parts = pkg.Split('.');
            if (parts.Length <= maxSegments) return pkg;
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < maxSegments; i++)
            {
                if (i > 0) sb.Append('.');
                sb.Append(parts[i]);
            }
            return sb.ToString();
        }

        public static string ClassifyLayer(string formattedClassName, string classLoaderName, AnalysisOptions opts)
        {
            string baseName = ExtractBaseClassName(formattedClassName);

            // Primitive arrays and standard JDK types are always JDK even if referenced inside a WAR
            if (IsJdkClass(baseName)) return "JDK";

            // Auto-detected JBoss EAP 8.1 WAR deployment via ModuleClassLoader
            if (!string.IsNullOrEmpty(classLoaderName))
            {
                if (classLoaderName.StartsWith("deployment.", StringComparison.OrdinalIgnoreCase))
                {
                    string depName = classLoaderName.Substring("deployment.".Length);
                    // Strip module slot suffix if present (e.g. "app.war:main")
                    int colon = depName.IndexOf(':');
                    if (colon > 0) depName = depName.Substring(0, colon);

                    // If user configured explicit app prefixes and this matches, or if it is not 3rd-party/JBoss
                    if (opts != null && MatchesAnyPrefix(baseName, opts.AppPackagePrefixes))
                        return "WAR:" + depName;
                    if (opts != null && MatchesAnyPrefix(baseName, opts.JBossPackagePrefixes))
                        return "JBOSS_EAP";
                    if (opts != null && MatchesAnyPrefix(baseName, opts.ThirdPartyPackagePrefixes))
                        return "3RD_PARTY(" + depName + ")";
                    return "WAR:" + depName;
                }
            }

            if (opts != null && MatchesAnyPrefix(baseName, opts.AppPackagePrefixes))
                return "APP";
            if (opts != null && MatchesAnyPrefix(baseName, opts.JBossPackagePrefixes))
                return "JBOSS_EAP";
            if (opts != null && MatchesAnyPrefix(baseName, opts.ThirdPartyPackagePrefixes))
                return "3RD_PARTY";

            // Heuristic fallback: non-JDK, non-JBoss, non-common-3rd-party classes in an app dump
            if (baseName.IndexOf('.') > 0)
            {
                if (baseName.StartsWith("org.eclipse.", StringComparison.Ordinal) || baseName.StartsWith("org.antlr.", StringComparison.Ordinal) ||
                    baseName.StartsWith("org.objectweb.", StringComparison.Ordinal) || baseName.StartsWith("io.grpc.", StringComparison.Ordinal) ||
                    baseName.StartsWith("com.github.", StringComparison.Ordinal) || baseName.StartsWith("org.bouncycastle.", StringComparison.Ordinal))
                    return "3RD_PARTY";
                return "APP_CANDIDATE";
            }

            return "JDK";
        }

        public static bool IsActionableAppLayer(string layer)
        {
            if (string.IsNullOrEmpty(layer)) return false;
            return layer.StartsWith("WAR:", StringComparison.Ordinal) || layer == "APP" || layer == "APP_CANDIDATE";
        }

        public static bool IsJdkClass(string baseName)
        {
            if (string.IsNullOrEmpty(baseName)) return true;
            if (baseName == "byte" || baseName == "char" || baseName == "short" ||
                baseName == "int" || baseName == "long" || baseName == "float" ||
                baseName == "double" || baseName == "boolean")
                return true;

            return baseName.StartsWith("java.", StringComparison.Ordinal) ||
                   baseName.StartsWith("javax.", StringComparison.Ordinal) ||
                   baseName.StartsWith("jdk.", StringComparison.Ordinal) ||
                   baseName.StartsWith("sun.", StringComparison.Ordinal) ||
                   baseName.StartsWith("com.sun.", StringComparison.Ordinal) ||
                   baseName.StartsWith("org.w3c.", StringComparison.Ordinal) ||
                   baseName.StartsWith("org.xml.", StringComparison.Ordinal) ||
                   baseName.StartsWith("org.ietf.", StringComparison.Ordinal);
        }

        private static bool MatchesAnyPrefix(string name, string[] prefixes)
        {
            if (prefixes == null || prefixes.Length == 0) return false;
            for (int i = 0; i < prefixes.Length; i++)
            {
                string p = prefixes[i];
                if (!string.IsNullOrEmpty(p) && name.StartsWith(p, StringComparison.Ordinal))
                    return true;
            }
            return false;
        }
    }

    // =========================================================================
    // Compact Paged Arrays (No 2GB Single-Array Limit on .NET Framework 4.x)
    // =========================================================================

    internal sealed class PagedIntArray
    {
        internal const int Shift = 22; // 4,194,304 ints = 16 MB max per chunk (exact-sized when smaller)
        internal const int ChunkSize = 1 << Shift;
        internal const int Mask = ChunkSize - 1;
        internal readonly int[][] Chunks;
        private readonly int _length;

        public PagedIntArray(int length)
        {
            _length = length;
            int chunkCount = (int)(((long)length + ChunkSize - 1) >> Shift);
            if (chunkCount == 0) chunkCount = 1;
            Chunks = new int[chunkCount][];
            for (int i = 0; i < chunkCount; i++)
            {
                int sz = (i == chunkCount - 1) ? (length - (i << Shift)) : ChunkSize;
                if (sz <= 0) sz = 1;
                Chunks[i] = new int[sz];
            }
        }

        public int Length { get { return _length; } }

        public int this[int index]
        {
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            get { return Chunks[index >> Shift][index & Mask]; }
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            set { Chunks[index >> Shift][index & Mask] = value; }
        }

        public void Fill(int value)
        {
            for (int c = 0; c < Chunks.Length; c++)
            {
                int[] chunk = Chunks[c];
                for (int i = 0; i < chunk.Length; i++) chunk[i] = value;
            }
        }
    }

    internal sealed class PagedUShortArray
    {
        internal const int Shift = 23; // 8,388,608 ushorts = 16 MB max per chunk
        internal const int ChunkSize = 1 << Shift;
        internal const int Mask = ChunkSize - 1;
        internal readonly ushort[][] Chunks;

        public PagedUShortArray(int length)
        {
            int chunkCount = (int)(((long)length + ChunkSize - 1) >> Shift);
            if (chunkCount == 0) chunkCount = 1;
            Chunks = new ushort[chunkCount][];
            for (int i = 0; i < chunkCount; i++)
            {
                int sz = (i == chunkCount - 1) ? (length - (i << Shift)) : ChunkSize;
                if (sz <= 0) sz = 1;
                Chunks[i] = new ushort[sz];
            }
        }

        public ushort this[int index]
        {
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            get { return Chunks[index >> Shift][index & Mask]; }
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            set { Chunks[index >> Shift][index & Mask] = value; }
        }
    }

    internal sealed class PagedLongArray
    {
        internal const int Shift = 21; // 2,097,152 longs = 16 MB max per chunk
        internal const int ChunkSize = 1 << Shift;
        internal const int Mask = ChunkSize - 1;
        internal readonly long[][] Chunks;
        private readonly int _length;

        public PagedLongArray(int length)
        {
            _length = length;
            int chunkCount = (int)(((long)length + ChunkSize - 1) >> Shift);
            if (chunkCount == 0) chunkCount = 1;
            Chunks = new long[chunkCount][];
            for (int i = 0; i < chunkCount; i++)
            {
                int sz = (i == chunkCount - 1) ? (length - (i << Shift)) : ChunkSize;
                if (sz <= 0) sz = 1;
                Chunks[i] = new long[sz];
            }
        }

        public int Length { get { return _length; } }

        public long this[int index]
        {
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            get { return Chunks[index >> Shift][index & Mask]; }
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            set { Chunks[index >> Shift][index & Mask] = value; }
        }
    }

    internal sealed class PagedByteArray
    {
        internal const int Shift = 24; // 16 MB max per chunk
        internal const int ChunkSize = 1 << Shift;
        internal const int Mask = ChunkSize - 1;
        internal readonly byte[][] Chunks;

        public PagedByteArray(int length)
        {
            int chunkCount = (int)(((long)length + ChunkSize - 1) >> Shift);
            if (chunkCount == 0) chunkCount = 1;
            Chunks = new byte[chunkCount][];
            for (int i = 0; i < chunkCount; i++)
            {
                int sz = (i == chunkCount - 1) ? (length - (i << Shift)) : ChunkSize;
                if (sz <= 0) sz = 1;
                Chunks[i] = new byte[sz];
            }
        }

        public byte this[int index]
        {
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            get { return Chunks[index >> Shift][index & Mask]; }
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            set { Chunks[index >> Shift][index & Mask] = value; }
        }
    }

    // Memory-efficient open-addressed hash table: long objectId -> int nodeIdx (1..N)
    // Stores only 4 bytes per slot by referencing external PagedLongArray of keys.
    internal sealed class PagedObjectIdMap
    {
        private readonly long[][] _keyChunks;
        private readonly int[][] _slotChunks;
        private readonly int _mask;

        public PagedObjectIdMap(PagedLongArray keys, int expectedCount)
        {
            _keyChunks = keys.Chunks;
            long cap = 16;
            long minCap = (long)expectedCount * 10L / 6L + 16L;
            while (cap < minCap && cap < (1L << 30)) cap <<= 1;
            if (cap > (1L << 30)) cap = (1L << 30);
            PagedIntArray slots = new PagedIntArray((int)cap);
            _slotChunks = slots.Chunks;
            _mask = (int)(cap - 1);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private int Hash(long id)
        {
            ulong x = (ulong)id;
            x ^= x >> 33;
            x *= 0xff51afd7ed558ccdUL;
            x ^= x >> 33;
            x *= 0xc4ceb9fe1a85ec53UL;
            x ^= x >> 33;
            return (int)(x & (ulong)_mask);
        }

        public void Insert(long objectId, int nodeIdx)
        {
            TryAdd(objectId, nodeIdx);
        }

        // Single probe sequence for "insert unless the object ID already exists".
        // The caller must already have stored objectId at _keys[nodeIdx].
        public bool TryAdd(long objectId, int nodeIdx)
        {
            int pos = Hash(objectId);
            int[][] slotChunks = _slotChunks;
            long[][] keyChunks = _keyChunks;
            int mask = _mask;
            while (true)
            {
                int[] sChunk = slotChunks[pos >> PagedIntArray.Shift];
                int sOff = pos & PagedIntArray.Mask;
                int existing = sChunk[sOff];
                if (existing == 0)
                {
                    sChunk[sOff] = nodeIdx;
                    return true;
                }
                if (keyChunks[existing >> PagedLongArray.Shift][existing & PagedLongArray.Mask] == objectId)
                {
                    return false; // Duplicate object ID guard
                }
                pos = (pos + 1) & mask;
            }
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public int Lookup(long objectId)
        {
            if (objectId == 0) return -1;
            int pos = Hash(objectId);
            int[][] slotChunks = _slotChunks;
            long[][] keyChunks = _keyChunks;
            int mask = _mask;
            while (true)
            {
                int existing = slotChunks[pos >> PagedIntArray.Shift][pos & PagedIntArray.Mask];
                if (existing == 0) return -1;
                if (keyChunks[existing >> PagedLongArray.Shift][existing & PagedLongArray.Mask] == objectId) return existing;
                pos = (pos + 1) & mask;
            }
        }
    }

    // Dynamic paged int list for streaming edge collection without 2GB array limit
    internal sealed class PagedIntList
    {
        internal const int Shift = 20;
        internal const int ChunkSize = 1 << Shift;
        internal const int Mask = ChunkSize - 1;
        internal readonly List<int[]> Chunks = new List<int[]>();
        private int[] _curChunk;
        private int _curOff = ChunkSize;
        private int _count;

        public int Count { get { return _count; } }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public void Add(int value)
        {
            if (_curOff == ChunkSize)
            {
                _curChunk = new int[ChunkSize];
                Chunks.Add(_curChunk);
                _curOff = 0;
            }
            _curChunk[_curOff++] = value;
            _count++;
        }

        public int this[int index]
        {
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            get { return Chunks[index >> Shift][index & Mask]; }
        }
    }

    internal sealed class PagedUShortList
    {
        internal const int Shift = 20; // Matches PagedIntList.Shift so edge chunks align 1:1 in CSR packing
        internal const int ChunkSize = 1 << Shift;
        internal const int Mask = ChunkSize - 1;
        internal readonly List<ushort[]> Chunks = new List<ushort[]>();
        private ushort[] _curChunk;
        private int _curOff = ChunkSize;
        private int _count;

        public int Count { get { return _count; } }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public void Add(ushort value)
        {
            if (_curOff == ChunkSize)
            {
                _curChunk = new ushort[ChunkSize];
                Chunks.Add(_curChunk);
                _curOff = 0;
            }
            _curChunk[_curOff++] = value;
            _count++;
        }

        public ushort this[int index]
        {
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            get { return Chunks[index >> Shift][index & Mask]; }
        }
    }

    // =========================================================================
    // Fast Buffered Big-Endian HPROF Reader
    // =========================================================================


    // Validate the final trailer independently: some GZipStream runtimes
    // return EOF when the decompressed payload is complete but the trailer is missing.
    // Uses Slicing-by-4 IEEE 802.3 CRC32 for ~3-4x higher throughput on multi-GB .hprof.gz.
    internal sealed class HprofGzipVerifier
    {
        private static readonly uint[] CrcTable0;
        private static readonly uint[] CrcTable1;
        private static readonly uint[] CrcTable2;
        private static readonly uint[] CrcTable3;
        private readonly uint _size;
        private readonly uint _expectedCrc;
        private readonly byte[] _tail;
        private int _tailPosition;
        private long _bytes;
        private uint _crc = 0xffffffffU;

        static HprofGzipVerifier()
        {
            CrcTable0 = new uint[256];
            CrcTable1 = new uint[256];
            CrcTable2 = new uint[256];
            CrcTable3 = new uint[256];
            for (int i = 0; i < 256; i++)
            {
                uint c = (uint)i;
                for (int bit = 0; bit < 8; bit++)
                    c = (c >> 1) ^ ((c & 1) != 0 ? 0xedb88320U : 0);
                CrcTable0[i] = c;
            }
            for (int i = 0; i < 256; i++)
            {
                uint c = CrcTable0[i];
                c = (c >> 8) ^ CrcTable0[c & 255];
                CrcTable1[i] = c;
                c = (c >> 8) ^ CrcTable0[c & 255];
                CrcTable2[i] = c;
                c = (c >> 8) ^ CrcTable0[c & 255];
                CrcTable3[i] = c;
            }
        }

        internal HprofGzipVerifier(FileStream stream)
        {
            using (BinaryReader reader = new BinaryReader(stream, Encoding.ASCII, true))
            {
                if (stream.Length < 20) throw new InvalidDataException("Incomplete HPROF gzip header/trailer.");
                stream.Seek(-8, SeekOrigin.End);
                _expectedCrc = reader.ReadUInt32();
                _size = reader.ReadUInt32();
                stream.Position = 0;
                byte[] header = reader.ReadBytes(10);
                int flags = header[3];
                if (header[0] != 0x1f || header[1] != 0x8b || header[2] != 8 || (flags & 0xe0) != 0)
                    throw new InvalidDataException("Invalid HPROF gzip header.");

                if ((flags & 16) != 0)
                {
                    if ((flags & 4) != 0) stream.Seek(reader.ReadUInt16(), SeekOrigin.Current);
                    if ((flags & 8) != 0) ReadHeaderText(reader);
                    string comment = ReadHeaderText(reader);
                    const string marker = "HPROF BLOCKSIZE=";
                    // HotSpot -gz writes independent members. Current runtimes can
                    // inflate concatenated members; the last ISIZE covers one member.
                    if (comment.StartsWith(marker, StringComparison.Ordinal))
                    {
                        uint blockSize;
                        if (!uint.TryParse(comment.Substring(marker.Length), NumberStyles.None, CultureInfo.InvariantCulture, out blockSize) ||
                            blockSize == 0 || _size == 0 || _size > 64U * 1024 * 1024)
                            throw new InvalidDataException("Invalid HPROF gzip block size.");
                        _tail = new byte[(int)_size];
                    }
                }
            }
            stream.Position = 0;
        }

        private static string ReadHeaderText(BinaryReader reader)
        {
            StringBuilder text = new StringBuilder();
            byte value;
            while ((value = reader.ReadByte()) != 0)
            {
                if (text.Length >= 4096) throw new InvalidDataException("HPROF gzip header text is too long.");
                text.Append((char)value);
            }
            return text.ToString();
        }

        private static uint ComputeCrcSlice4(uint crc, byte[] buffer, int offset, int end)
        {
            uint[] t0 = CrcTable0;
            uint[] t1 = CrcTable1;
            uint[] t2 = CrcTable2;
            uint[] t3 = CrcTable3;
            int i = offset;
            int limit4 = end - 3;
            while (i < limit4)
            {
                crc ^= (uint)buffer[i] | ((uint)buffer[i + 1] << 8) | ((uint)buffer[i + 2] << 16) | ((uint)buffer[i + 3] << 24);
                crc = t3[crc & 255] ^ t2[(crc >> 8) & 255] ^ t1[(crc >> 16) & 255] ^ t0[crc >> 24];
                i += 4;
            }
            while (i < end)
            {
                crc = (crc >> 8) ^ t0[(crc ^ buffer[i]) & 255];
                i++;
            }
            return crc;
        }

        internal void Update(byte[] buffer, int offset, int count)
        {
            _bytes += count;
            int end = offset + count;
            if (_tail == null)
            {
                _crc = ComputeCrcSlice4(_crc, buffer, offset, end);
                return;
            }
            // Keep only the last member's expanded data, even with multi-GB dumps.
            offset = Math.Max(offset, end - _tail.Length);
            while (offset < end)
            {
                int n = Math.Min(end - offset, _tail.Length - _tailPosition);
                Buffer.BlockCopy(buffer, offset, _tail, _tailPosition, n);
                _tailPosition = (_tailPosition + n) % _tail.Length;
                offset += n;
            }
        }

        internal void Verify()
        {
            uint crc = _crc;
            if (_tail == null)
            {
                if (unchecked((uint)_bytes) != _size)
                    throw new InvalidDataException("HPROF gzip trailer size mismatch. For multi-member gzip, use a runtime that supports it or verify and decompress externally.");
            }
            else
            {
                if (_bytes < _tail.Length) throw new InvalidDataException("Incomplete final HPROF gzip block.");
                crc = ComputeCrcSlice4(crc, _tail, _tailPosition, _tail.Length);
                crc = ComputeCrcSlice4(crc, _tail, 0, _tailPosition);
            }
            if ((crc ^ 0xffffffffU) != _expectedCrc)
                throw new InvalidDataException("HPROF gzip trailer CRC mismatch.");
        }
    }

    internal sealed class HprofBinaryReader : IDisposable
    {
        private readonly Stream _stream;
        private readonly byte[] _buf;
        private int _pos;
        private int _len;
        private long _totalBytesRead;
        private bool _eof;
        private readonly HprofGzipVerifier _gzip;
        private long _recordEnd = long.MaxValue;
        private byte[] _utf8Scratch;

        internal void BeginRecord(long length)
        {
            _recordEnd = checked(Position + length);
            if (_stream.CanSeek && _recordEnd > _stream.Length)
                throw new EndOfStreamException("Unexpected EOF inside HPROF record.");
        }

        internal void EndRecord()
        {
            if (Position != _recordEnd)
                throw new InvalidDataException("HPROF record length does not match its contents.");
            _recordEnd = long.MaxValue;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private void Require(long count)
        {
            if (_recordEnd != long.MaxValue && (count < 0 || count > _recordEnd - (_totalBytesRead + _pos)))
                throw new InvalidDataException("Invalid HPROF record field length.");
        }

        public int IdSize { get; set; }
        public long Position { get { return _totalBytesRead + _pos; } }

        public HprofBinaryReader(Stream stream, int bufferSize, HprofGzipVerifier gzip = null)
        {
            _stream = stream;
            _gzip = gzip;
            _buf = new byte[bufferSize];
            _pos = 0;
            _len = 0;
            _totalBytesRead = 0;
            IdSize = 8;
        }

        public void Dispose()
        {
            if (_stream != null) _stream.Dispose();
        }

        private bool FillBuffer(int minBytes)
        {
            int remaining = _len - _pos;
            if (remaining >= minBytes) return true;

            if (remaining > 0 && _pos > 0)
            {
                Buffer.BlockCopy(_buf, _pos, _buf, 0, remaining);
            }
            _totalBytesRead += _pos;
            _pos = 0;
            _len = remaining;

            while (_len < minBytes)
            {
                int read = _stream.Read(_buf, _len, _buf.Length - _len);
                if (read <= 0)
                {
                    _eof = true;
                    return false;
                }
                if (_gzip != null) _gzip.Update(_buf, _len, read);
                _len += read;
            }
            return true;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public bool TryReadByte(out byte value)
        {
            if (_pos < _len)
            {
                value = _buf[_pos++];
                return true;
            }
            if (!FillBuffer(1))
            {
                value = 0;
                return false;
            }
            value = _buf[_pos++];
            return true;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public byte ReadByte()
        {
            Require(1);
            if (_pos < _len) return _buf[_pos++];
            if (!FillBuffer(1)) throw new EndOfStreamException("Unexpected EOF in HPROF.");
            return _buf[_pos++];
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public ushort ReadUInt16()
        {
            Require(2);
            if (_len - _pos < 2 && !FillBuffer(2)) throw new EndOfStreamException("Unexpected EOF reading UInt16.");
            int v = (_buf[_pos] << 8) | _buf[_pos + 1];
            _pos += 2;
            return (ushort)v;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public int ReadInt32()
        {
            Require(4);
            if (_len - _pos < 4 && !FillBuffer(4)) throw new EndOfStreamException("Unexpected EOF reading Int32.");
            int v = (_buf[_pos] << 24) | (_buf[_pos + 1] << 16) | (_buf[_pos + 2] << 8) | _buf[_pos + 3];
            _pos += 4;
            return v;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public uint ReadUInt32()
        {
            return (uint)ReadInt32();
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public long ReadInt64()
        {
            Require(8);
            if (_len - _pos < 8 && !FillBuffer(8)) throw new EndOfStreamException("Unexpected EOF reading Int64.");
            uint hi = (uint)((_buf[_pos] << 24) | (_buf[_pos + 1] << 16) | (_buf[_pos + 2] << 8) | _buf[_pos + 3]);
            uint lo = (uint)((_buf[_pos + 4] << 24) | (_buf[_pos + 5] << 16) | (_buf[_pos + 6] << 8) | _buf[_pos + 7]);
            _pos += 8;
            return ((long)hi << 32) | (long)lo;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public long ReadId()
        {
            if (IdSize == 8) return ReadInt64();
            return (long)ReadUInt32();
        }

        // Fast batched headers for hot Pass 1 / Pass 2 loops (single buffer + bounds check per object)
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public void ReadInstanceHeader(out long objId, out long clsId, out int numBytes)
        {
            int hdr = IdSize == 8 ? 24 : 16;
            Require(hdr);
            if (_len - _pos < hdr && !FillBuffer(hdr)) throw new EndOfStreamException("Unexpected EOF in HPROF instance.");
            byte[] b = _buf;
            int p = _pos;
            if (IdSize == 8)
            {
                objId = ((long)(uint)((b[p] << 24) | (b[p + 1] << 16) | (b[p + 2] << 8) | b[p + 3]) << 32) |
                        (uint)((b[p + 4] << 24) | (b[p + 5] << 16) | (b[p + 6] << 8) | b[p + 7]);
                clsId = ((long)(uint)((b[p + 12] << 24) | (b[p + 13] << 16) | (b[p + 14] << 8) | b[p + 15]) << 32) |
                        (uint)((b[p + 16] << 24) | (b[p + 17] << 16) | (b[p + 18] << 8) | b[p + 19]);
                numBytes = (b[p + 20] << 24) | (b[p + 21] << 16) | (b[p + 22] << 8) | b[p + 23];
                _pos = p + 24;
            }
            else
            {
                objId = (long)(uint)((b[p] << 24) | (b[p + 1] << 16) | (b[p + 2] << 8) | b[p + 3]);
                clsId = (long)(uint)((b[p + 8] << 24) | (b[p + 9] << 16) | (b[p + 10] << 8) | b[p + 11]);
                numBytes = (b[p + 12] << 24) | (b[p + 13] << 16) | (b[p + 14] << 8) | b[p + 15];
                _pos = p + 16;
            }
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public void ReadObjArrayHeader(out long arrId, out int numElems, out long arrClsId)
        {
            int hdr = IdSize == 8 ? 24 : 16;
            Require(hdr);
            if (_len - _pos < hdr && !FillBuffer(hdr)) throw new EndOfStreamException("Unexpected EOF in HPROF object array.");
            byte[] b = _buf;
            int p = _pos;
            if (IdSize == 8)
            {
                arrId = ((long)(uint)((b[p] << 24) | (b[p + 1] << 16) | (b[p + 2] << 8) | b[p + 3]) << 32) |
                        (uint)((b[p + 4] << 24) | (b[p + 5] << 16) | (b[p + 6] << 8) | b[p + 7]);
                numElems = (b[p + 12] << 24) | (b[p + 13] << 16) | (b[p + 14] << 8) | b[p + 15];
                arrClsId = ((long)(uint)((b[p + 16] << 24) | (b[p + 17] << 16) | (b[p + 18] << 8) | b[p + 19]) << 32) |
                           (uint)((b[p + 20] << 24) | (b[p + 21] << 16) | (b[p + 22] << 8) | b[p + 23]);
                _pos = p + 24;
            }
            else
            {
                arrId = (long)(uint)((b[p] << 24) | (b[p + 1] << 16) | (b[p + 2] << 8) | b[p + 3]);
                numElems = (b[p + 8] << 24) | (b[p + 9] << 16) | (b[p + 10] << 8) | b[p + 11];
                arrClsId = (long)(uint)((b[p + 12] << 24) | (b[p + 13] << 16) | (b[p + 14] << 8) | b[p + 15]);
                _pos = p + 16;
            }
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public void ReadPrimArrayHeader(out long arrId, out int numElems, out byte elemType)
        {
            int hdr = IdSize == 8 ? 17 : 13;
            Require(hdr);
            if (_len - _pos < hdr && !FillBuffer(hdr)) throw new EndOfStreamException("Unexpected EOF in HPROF primitive array.");
            byte[] b = _buf;
            int p = _pos;
            if (IdSize == 8)
            {
                arrId = ((long)(uint)((b[p] << 24) | (b[p + 1] << 16) | (b[p + 2] << 8) | b[p + 3]) << 32) |
                        (uint)((b[p + 4] << 24) | (b[p + 5] << 16) | (b[p + 6] << 8) | b[p + 7]);
                numElems = (b[p + 12] << 24) | (b[p + 13] << 16) | (b[p + 14] << 8) | b[p + 15];
                elemType = b[p + 16];
                _pos = p + 17;
            }
            else
            {
                arrId = (long)(uint)((b[p] << 24) | (b[p + 1] << 16) | (b[p + 2] << 8) | b[p + 3]);
                numElems = (b[p + 8] << 24) | (b[p + 9] << 16) | (b[p + 10] << 8) | b[p + 11];
                elemType = b[p + 12];
                _pos = p + 13;
            }
        }

        public string ReadUtf8String(int count)
        {
            Require(count);
            if (count == 0) return "";
            if (_len - _pos >= count)
            {
                string s = Encoding.UTF8.GetString(_buf, _pos, count);
                _pos += count;
                return s;
            }
            if (_utf8Scratch == null || _utf8Scratch.Length < count)
                _utf8Scratch = new byte[Math.Max(count, 4096)];
            ReadBytesInto(_utf8Scratch, count);
            return Encoding.UTF8.GetString(_utf8Scratch, 0, count);
        }

        public string ReadNullTerminatedAscii()
        {
            StringBuilder sb = new StringBuilder();
            while (true)
            {
                byte b = ReadByte();
                if (b == 0) break;
                if (sb.Length >= 32) throw new InvalidDataException("Invalid HPROF format header.");
                sb.Append((char)b);
            }
            return sb.ToString();
        }

        public byte[] ReadBytes(int count)
        {
            Require(count);
            byte[] result = new byte[count];
            int offset = 0;
            while (offset < count)
            {
                int avail = _len - _pos;
                if (avail <= 0)
                {
                    if (!FillBuffer(1)) throw new EndOfStreamException("Unexpected EOF reading bytes.");
                    avail = _len - _pos;
                }
                int take = Math.Min(avail, count - offset);
                Buffer.BlockCopy(_buf, _pos, result, offset, take);
                _pos += take;
                offset += take;
            }
            return result;
        }

        public void ReadBytesInto(byte[] dest, int count)
        {
            Require(count);
            int offset = 0;
            while (offset < count)
            {
                int avail = _len - _pos;
                if (avail <= 0)
                {
                    if (!FillBuffer(1)) throw new EndOfStreamException("Unexpected EOF reading bytes.");
                    avail = _len - _pos;
                }
                int take = Math.Min(avail, count - offset);
                Buffer.BlockCopy(_buf, _pos, dest, offset, take);
                _pos += take;
                offset += take;
            }
        }

        public void Skip(long count)
        {
            Require(count);
            if (count <= 0) return;
            long avail = _len - _pos;
            if (count <= avail)
            {
                _pos += (int)count;
                return;
            }
            count -= avail;
            _totalBytesRead += _len;
            _pos = 0;
            _len = 0;

            if (_stream.CanSeek)
            {
                if (count > _stream.Length - _stream.Position)
                    throw new EndOfStreamException("Unexpected EOF while skipping HPROF bytes.");
                _stream.Seek(count, SeekOrigin.Current);
                _totalBytesRead += count;
                return;
            }

            while (count > 0)
            {
                int toRead = (int)Math.Min(count, (long)_buf.Length);
                int r = _stream.Read(_buf, 0, toRead);
                if (r <= 0)
                {
                    _eof = true;
                    throw new EndOfStreamException("Unexpected EOF while skipping.");
                }
                if (_gzip != null) _gzip.Update(_buf, 0, r);
                _totalBytesRead += r;
                count -= r;
            }
        }

        public bool IsEof { get { return _eof && _pos >= _len; } }
    }

    // =========================================================================
    // Result Data Transfer Objects (Consumed by PowerShell & Excel Builders)
    // =========================================================================

    public class HprofClassStat
    {
        public long ClassObjectId { get; set; }
        public string RawName { get; set; }
        public string ClassName { get; set; }
        public string PackagePrefix { get; set; }
        public string Layer { get; set; }
        public long ClassLoaderId { get; set; }
        public string ClassLoaderName { get; set; }
        public long InstanceCount { get; set; }
        public long ShallowBytes { get; set; }
        public long RetainedBytes { get; set; }
        // A class may be loaded more than once. Only the union is additive by display name.
        internal long SameNameOverlapBytes;
        internal long RetainedContribution { get { return RetainedBytes - SameNameOverlapBytes; } }
    }

    public class DominatorSuspect
    {
        public int Rank { get; set; }
        public long ObjectId { get; set; }
        public string ObjectIdHex { get; set; }
        public string ClassName { get; set; }
        public string Layer { get; set; }
        public string ClassLoaderName { get; set; }
        public long ShallowBytes { get; set; }
        public long RetainedBytes { get; set; }
        public double RetainedPercent { get; set; }
        public string AccumulationPointClass { get; set; }
        public long AccumulationPointObjectId { get; set; }
        public long AccumulationPointRetainedBytes { get; set; }
        public int DominatedChildCount { get; set; }
        public string TopDominatedSummary { get; set; }
        public string GcRootType { get; set; }
        public string GcRootDetail { get; set; }
        public string ShortestPathToGcRoot { get; set; }
        public string DiagnosisHint { get; set; }
    }

    public class ClassLoaderDiagnostic
    {
        public long ClassLoaderObjectId { get; set; }
        public string ClassLoaderObjectIdHex { get; set; }
        public string ClassLoaderClassName { get; set; }
        public string ModuleName { get; set; }
        public bool IsWarDeployment { get; set; }
        public int DuplicateCountForSameModule { get; set; }
        public int LoadedClassCount { get; set; }
        public long TotalInstances { get; set; }
        public long TotalShallowBytes { get; set; }
        public long RetainedBytes { get; set; }
        public double RetainedPercent { get; set; }
        public string GcRootPath { get; set; }
        public string Warning { get; set; }
    }

    public class StaticHolderDiagnostic
    {
        public int Rank { get; set; }
        public string OwnerClassName { get; set; }
        public string Layer { get; set; }
        public string ClassLoaderName { get; set; }
        public string FieldName { get; set; }
        public string TargetClassName { get; set; }
        public long TargetObjectId { get; set; }
        public string TargetObjectIdHex { get; set; }
        public long TargetShallowBytes { get; set; }
        public long TargetRetainedBytes { get; set; }
        public double RetainedPercent { get; set; }
        public string Detail { get; set; }
    }

    public class CollectionDiagnostic
    {
        public int Rank { get; set; }
        public long ObjectId { get; set; }
        public string ObjectIdHex { get; set; }
        public string CollectionClassName { get; set; }
        // Only collections with a known element count are listed.
        public int ElementCount { get; set; }
        // Read BackingCapacity / EmptySlotRatio / RetainedBytes only when the matching flag is
        // set. The values are 0 otherwise and must be shown as N/A, not as a measured 0:
        // a LinkedList has no slot array, an array length may not have been recorded, and
        // Streaming mode does not compute retained sizes.
        public int BackingCapacity { get; set; }
        public bool HasBackingCapacity { get; set; }
        public double EmptySlotRatio { get; set; }
        public bool HasEmptySlotRatio { get; set; }
        public long ShallowBytes { get; set; }
        public long RetainedBytes { get; set; }
        public double RetainedPercent { get; set; }
        public bool HasRetainedBytes { get; set; }
        public string OwnerClassName { get; set; }
        public string OwnerHolderClassName { get; set; }
        public string OwnerLayer { get; set; }
        public string OwnerGcRootPath { get; set; }
        public string SampleContentTypes { get; set; }
    }

    public class ThreadLocalDiagnostic
    {
        public string ThreadName { get; set; }
        public bool IsUndertowOrWorkerThread { get; set; }
        public string ThreadTopFrame { get; set; }
        public string ThreadLocalKeyClass { get; set; }
        public string ValueClassName { get; set; }
        public string ValueLayer { get; set; }
        public long ValueShallowBytes { get; set; }
        public long ValueRetainedBytes { get; set; }
        public string RiskLevel { get; set; }
        public string Note { get; set; }
    }

    public class JBossResourceDiagnostic
    {
        public string Category { get; set; } // "HTTP_SESSION", "WELD_CDI", "HIBERNATE_JPA", "JDBC_POOL", "OFFHEAP_NATIVE", "CLASSLOADER_LEAK"
        public string ClassName { get; set; }
        public long InstanceCount { get; set; }
        public long ShallowBytes { get; set; }
        public long RetainedBytes { get; set; }
        public long ExtraMetricBytes { get; set; } // e.g., observed DirectByteBuffer logical capacity (not native memory used)
        public string RiskLevel { get; set; }
        public string Detail { get; set; }
        public string Remediation { get; set; }
    }

    public class LayerSummary
    {
        public string Layer { get; set; }
        public int ClassCount { get; set; }
        public long InstanceCount { get; set; }
        public long ShallowBytes { get; set; }
        public double ShallowPercent { get; set; }
        public long RetainedBytes { get; set; }
    }

    public class PackageSummary
    {
        public string PackagePrefix { get; set; }
        public string Layer { get; set; }
        public int ClassCount { get; set; }
        public long InstanceCount { get; set; }
        public long ShallowBytes { get; set; }
        public double ShallowPercent { get; set; }
        public long RetainedBytes { get; set; }
    }

    public class HprofAnalysisResult
    {
        public string FilePath { get; set; }
        public string FileName { get; set; }
        public string SnapshotId { get; set; }
        public string Phase { get; set; }
        public long FileSizeBytes { get; set; }
        public string FormatHeader { get; set; }
        public int IdSize { get; set; }
        public DateTime TimestampUtc { get; set; }
        public string AnalysisModeUsed { get; set; }
        internal bool IsPrunedGraph
        {
            get { return (AnalysisModeUsed ?? "").StartsWith("Pruned-Leaf-Graph", StringComparison.Ordinal); }
        }
        public bool HasComputedRetained
        {
            get { return AnalysisModeUsed == "Full-Graph" || IsPrunedGraph; }
        }
        public double ParseSeconds { get; set; }

        public long TotalObjects { get; set; }
        public long ReachableObjects { get; set; }
        public long UnreachableObjects { get; set; }
        public long TotalShallowBytes { get; set; }
        public long ReachableShallowBytes { get; set; }
        public long UnreachableShallowBytes { get; set; }
        public int LoadedClassCount { get; set; }
        public int ThreadCount { get; set; }
        public int GcRootCount { get; set; }
        public long DirectBufferTotalCapacityBytes { get; set; }
        public int HttpSessionCount { get; set; }
        public long HttpSessionTotalRetainedBytes { get; set; }

        public List<string> DetectedWars { get; set; }
        public List<string> Warnings { get; set; }
        public List<HprofClassStat> ClassStats { get; set; }
        public List<DominatorSuspect> TopDominators { get; set; }
        public List<ClassLoaderDiagnostic> ClassLoaders { get; set; }
        public List<StaticHolderDiagnostic> StaticHolders { get; set; }
        public List<CollectionDiagnostic> OversizedCollections { get; set; }
        public List<ThreadLocalDiagnostic> ThreadLocals { get; set; }
        public List<JBossResourceDiagnostic> JBossDiagnostics { get; set; }
        public List<LayerSummary> LayerSummaries { get; set; }
        public List<PackageSummary> PackageSummaries { get; set; }

        // Map of className -> sample GC root path of heaviest instance (for cross-referencing with time-series histogram!)
        public Dictionary<string, string> ClassSampleGcRootPaths { get; set; }
        public Dictionary<string, string> ClassSampleHolders { get; set; }

        public HprofAnalysisResult()
        {
            DetectedWars = new List<string>();
            Warnings = new List<string>();
            ClassStats = new List<HprofClassStat>();
            TopDominators = new List<DominatorSuspect>();
            ClassLoaders = new List<ClassLoaderDiagnostic>();
            StaticHolders = new List<StaticHolderDiagnostic>();
            OversizedCollections = new List<CollectionDiagnostic>();
            ThreadLocals = new List<ThreadLocalDiagnostic>();
            JBossDiagnostics = new List<JBossResourceDiagnostic>();
            LayerSummaries = new List<LayerSummary>();
            PackageSummaries = new List<PackageSummary>();
            ClassSampleGcRootPaths = new Dictionary<string, string>(StringComparer.Ordinal);
            ClassSampleHolders = new Dictionary<string, string>(StringComparer.Ordinal);
        }
    }

    // =========================================================================
    // Internal HPROF Metadata Models
    // =========================================================================

    internal struct FieldDef
    {
        public string Name;
        public byte Type;
        public int Offset;
        public int Size;
    }

    internal struct StaticFieldVal
    {
        public string Name;
        public byte Type;
        public long RefId;
    }

    internal sealed class ClassMeta
    {
        public int Index;
        public long ClassObjectId;
        public long SuperClassId;
        public long ClassLoaderId;
        public int InstanceSize;
        public string RawName;
        public string FormattedName;
        public string Layer;
        public string ClassLoaderName;
        public FieldDef[] DeclaredFields;
        public FieldDef[] AllFields; // Subclass fields first, then superclass up to java.lang.Object
        public string[] RefFieldNames;
        public int[] RefFieldOffsets;
        // Index within RefFieldOffsets, not the field's byte offset. Metadata readers
        // still see the field (e.g. ThreadLocalMap.Entry); only strong graph walks skip it.
        public int NonStrongReferentFieldIndex = -1;
        public StaticFieldVal[] StaticRefFields;
        public long InstanceCount;
        public long ShallowBytes;
        public long RetainedBytes;
        public long SameNameOverlapBytes;
        public bool HasClassDump;
        public bool FieldsResolved;
        public bool IsCollectionClass;
        public int CollectionKind; // 1=HashMap/LinkedHashMap/WeakHashMap, 2=ConcurrentHashMap, 3=ArrayList/Vector, 4=LinkedList, 5=HashSet, 6=Hashtable, 7=ArrayDeque, 8=CopyOnWriteArrayList
        public int FieldOffSize;
        public int FieldOffTableOrElements;
        public int FieldOffMap; // HashSet.map
        public int FieldOffFirst; // LinkedList.first
        public int FieldOffHead; // ArrayDeque.head
        public int FieldOffTail; // ArrayDeque.tail
        public int FieldOffCounterCells; // ConcurrentHashMap.counterCells

        // Precomputed Pass 2A/2B hot-path caches (eliminates per-instance superclass walks & linear field scans)
        public byte SpecialKind;      // 0=None, 1=String, 2=ModuleCl, 3=Module, 4=ModuleId, 5=Thread, 6=ThreadLocalMap, 7=ThreadLocalEntry, 8=DirectByteBuffer, 9=HttpSession, 10=HashMapNode, 11=ChmNode, 12=Collection, 13=ChmCounterCell
        public byte ArraySpecialKind; // 0=None, 1=ThreadLocalMap$Entry[], 2=Object[]/MapNode[], 3=ConcurrentHashMap$CounterCell[]
        public int ClassNodeIdx;      // Graph node index of this class object (cached in Pass 2A for Pass 2B)
        public int SpOff1 = -1;       // Primary special field offset
        public int SpOff2 = -1;       // Secondary special field offset
        public int SpOff3 = -1;       // Tertiary special field offset
        public bool SpFlag;           // DirectByteBuffer: true when capacity is long (8 bytes) instead of int (4 bytes)
    }

    internal struct GcRootRecord
    {
        public long ObjectId;
        public byte RootType;
        public uint ThreadSerial;
        public uint FrameNumber;
    }

    internal struct StackFrameInfo
    {
        public string MethodName;
        public string SourceFile;
        public uint ClassSerial;
        public int LineNumber;
    }

    internal struct StackTraceInfo
    {
        public uint ThreadSerial;
        public long[] FrameIds;
    }

    internal sealed class ThreadRecord
    {
        public long ThreadObjId;
        public uint ThreadSerial;
        public uint StackTraceSerial;
        public long NameStrId;
        public long ThreadLocalsId;
        public long ContextClassLoaderId;
        public string ResolvedName;
        public string TopFrame;
        // Resolved stack frames (index = HPROF frame number). A JAVA_FRAME / JNI_LOCAL
        // root names the frame that holds the local, which is not always the top frame.
        public string[] Frames;
    }

    internal sealed class CollectionCandidate
    {
        public int NodeIdx;
        public long ObjectId;
        public int ClassIdx;
        public int Kind;              // ClassMeta.CollectionKind
        public int Size;              // element count; -1 while unknown
        public int Head;
        public int Tail;
        public bool IsMapDelegate;
        public long BackingArrayId;   // table / elementData / elements / array, or a HashSet's map
        public long ShallowBytes;
        // ConcurrentHashMap: size() is baseCount plus the CounterCell values.
        public bool HasBaseCount;
        public long BaseCount;
        public long CounterCellsId;
        public bool CounterCellsAdded;
        // HashSet: the backing map's table, taken when the map is read so that the set does not
        // depend on the map itself staying among the candidates.
        public long DelegateTableId;
        // Length of the backing array when it was read while resolving the size (ArrayDeque, CopyOnWriteArrayList).
        public int KnownCapacity;
        // Selection among the candidates: the best element count known so far, and the
        // encounter order (earlier wins a tie, as before).
        public long RankSize;
        public int Order;
        public CollectionCandidate PendingNext;
    }

    // What is known about a collection's size. Reports read ElementCount / Capacity only when
    // the matching flag is set; an unknown value is never shown as 0.
    internal struct CollectionSizeInfo
    {
        public bool HasElementCount;
        public int ElementCount;
        public bool HasCapacity;
        public int Capacity;
        public long BackingArrayId;
    }

    // Keeps at most Capacity collection candidates, the ones with the most elements, instead of
    // the first ones in heap-dump order (small collections dumped first used to fill the limit and
    // hide a large cache dumped later). A size that depends on an object not read yet (a HashSet's
    // map, a CopyOnWriteArrayList / ArrayDeque array) is resolved when that object is read.
    internal sealed class CollectionCandidateCollector
    {
        public const int Capacity = 50000;
        private const int PendingCapacity = 100000;
        private const int MinElements = 100; // same admission size as before for sized collections

        private readonly List<CollectionCandidate> _heap = new List<CollectionCandidate>(4096);
        private readonly Dictionary<long, CollectionCandidate> _pending = new Dictionary<long, CollectionCandidate>();
        private Queue<long> _pendingOrder = new Queue<long>();
        // HashMaps with at least MinElements entries: id -> (size, table), for a HashSet read after its map.
        private readonly Dictionary<long, KeyValuePair<int, long>> _largeMaps = new Dictionary<long, KeyValuePair<int, long>>();
        private readonly Dictionary<long, int> _arrayLengths;
        private int _order;

        public readonly Dictionary<long, long> CounterCellValues = new Dictionary<long, long>();
        public readonly Dictionary<long, long[]> CounterCellArrays = new Dictionary<long, long[]>();
        public long DroppedBySize;
        public long DroppedPending;

        public CollectionCandidateCollector(Dictionary<long, int> arrayLengths)
        {
            _arrayLengths = arrayLengths;
        }

        public bool HasPending { get { return _pending.Count > 0; } }

        public void Offer(CollectionCandidate cc)
        {
            cc.Order = _order++;
            switch (cc.Kind)
            {
                case 2: // ConcurrentHashMap
                    cc.Size = cc.HasBaseCount ? ClampCount(cc.BaseCount) : -1;
                    if (cc.CounterCellsId != 0)
                    {
                        // Contended maps are few; keep them all and add the cells after the pass.
                        cc.RankSize = long.MaxValue;
                        Rank(cc);
                    }
                    else if (cc.BackingArrayId != 0 || cc.Size >= MinElements)
                    {
                        if (cc.Size < 0) return; // no baseCount: the element count is unknown
                        cc.RankSize = cc.Size;
                        Rank(cc);
                    }
                    return;
                case 5: // HashSet / LinkedHashSet: the size of the backing map
                    if (cc.BackingArrayId == 0) return;
                    KeyValuePair<int, long> map;
                    if (_largeMaps.TryGetValue(cc.BackingArrayId, out map)) { ResolveSet(cc, map.Key, map.Value); return; }
                    AddPending(cc.BackingArrayId, cc);
                    return;
                case 7: // ArrayDeque
                    if (cc.Head >= 0 && cc.Tail >= cc.Head)
                    {
                        cc.Size = cc.Tail - cc.Head; // no wrap-around: the array length is not needed
                        cc.RankSize = cc.Size;
                        Rank(cc);
                        return;
                    }
                    ResolveOrWaitForArray(cc);
                    return;
                case 8: // CopyOnWriteArrayList: the array length is the size
                    if (cc.BackingArrayId == 0) { cc.Size = 0; cc.RankSize = 0; Rank(cc); return; }
                    ResolveOrWaitForArray(cc);
                    return;
                default:
                    if (cc.Size < MinElements) return;
                    cc.RankSize = cc.Size;
                    Rank(cc);
                    if (cc.Kind == 1)
                        _largeMaps[cc.ObjectId] = new KeyValuePair<int, long>(cc.Size, cc.BackingArrayId);
                    return;
            }
        }

        // Called for every HashMap / LinkedHashMap / WeakHashMap instance (also small ones):
        // a HashSet read earlier may be waiting for its size.
        public void OnMapInstance(long objId, int size, long tableId)
        {
            CollectionCandidate waiting = TakePending(objId);
            for (CollectionCandidate cc = waiting; cc != null; )
            {
                CollectionCandidate next = cc.PendingNext;
                cc.PendingNext = null;
                if (size >= 0) ResolveSet(cc, size, tableId);
                cc = next;
            }
        }

        public void OnObjectArray(long arrId, int length)
        {
            CollectionCandidate waiting = TakePending(arrId);
            for (CollectionCandidate cc = waiting; cc != null; )
            {
                CollectionCandidate next = cc.PendingNext;
                cc.PendingNext = null;
                ResolveFromArray(cc, length);
                cc = next;
            }
        }

        // Adds the CounterCell values to the contended ConcurrentHashMaps and returns the
        // selected candidates in heap-dump order. Collections whose size could not be resolved
        // are left out (they used to be listed with the array length or -1 as their size).
        public List<CollectionCandidate> Finish(List<string> warnings)
        {
            int baseCountOnly = 0;
            for (int i = 0; i < _heap.Count; i++)
            {
                CollectionCandidate cc = _heap[i];
                if (cc.Kind != 2 || cc.CounterCellsId == 0) continue;
                long[] cells;
                bool complete = CounterCellArrays.TryGetValue(cc.CounterCellsId, out cells);
                long sum = cc.BaseCount;
                for (int c = 0; complete && c < cells.Length; c++)
                {
                    if (cells[c] == 0) continue;
                    long value;
                    if (CounterCellValues.TryGetValue(cells[c], out value)) sum += value;
                    else complete = false;
                }
                if (complete && cc.HasBaseCount)
                {
                    cc.Size = ClampCount(sum);
                    cc.CounterCellsAdded = true;
                }
                else if (cc.HasBaseCount) baseCountOnly++;
            }
            List<CollectionCandidate> result = new List<CollectionCandidate>(_heap);
            result.Sort(delegate(CollectionCandidate a, CollectionCandidate b) { return a.Order.CompareTo(b.Order); });

            if (DroppedBySize > 0)
                warnings.Add(string.Format(
                    "肥大化コレクションの候補が上限 {0:N0} 件を超えたため、要素数の少ない {1:N0} 件を集計から除外しました (要素数の多い順に {0:N0} 件を残しています)。",
                    Capacity, DroppedBySize));
            if (DroppedPending > 0)
                warnings.Add(string.Format(
                    "格納先の配列または Map を読み取る前に保留数の上限に達したため、要素数を確認できないコレクション {0:N0} 件を集計から除外しました。",
                    DroppedPending));
            if (baseCountOnly > 0)
                warnings.Add(string.Format(
                    "ConcurrentHashMap {0:N0} 件は CounterCell を読み取れなかったため、要素数が baseCount だけの値です (実際より少ない可能性があります)。",
                    baseCountOnly));
            return result;
        }

        private void ResolveOrWaitForArray(CollectionCandidate cc)
        {
            int length;
            if (cc.BackingArrayId != 0 && _arrayLengths.TryGetValue(cc.BackingArrayId, out length))
            {
                ResolveFromArray(cc, length);
                return;
            }
            if (cc.BackingArrayId == 0) return;
            AddPending(cc.BackingArrayId, cc);
        }

        private void ResolveFromArray(CollectionCandidate cc, int length)
        {
            if (length < 0) return;
            cc.KnownCapacity = length;
            if (cc.Kind == 8)
            {
                cc.Size = length;
            }
            else if (cc.Kind == 7)
            {
                // ArrayDeque keeps head (first element) and tail (next free slot) within the array.
                if (cc.Head < 0 || cc.Tail < 0 || cc.Head >= length || cc.Tail >= length) return;
                int diff = cc.Tail - cc.Head;
                cc.Size = diff >= 0 ? diff : diff + length;
            }
            else return;
            cc.RankSize = cc.Size;
            Rank(cc);
        }

        private void ResolveSet(CollectionCandidate cc, int mapSize, long tableId)
        {
            // As before, a set is listed when its backing map has at least MinElements entries.
            if (mapSize < MinElements) return;
            cc.Size = mapSize;
            cc.DelegateTableId = tableId;
            cc.RankSize = mapSize;
            Rank(cc);
        }

        private void AddPending(long key, CollectionCandidate cc)
        {
            CollectionCandidate existing;
            if (_pending.TryGetValue(key, out existing))
            {
                cc.PendingNext = existing; // shared backing object (e.g. a cloned CopyOnWriteArrayList)
                _pending[key] = cc;
                return;
            }
            _pending[key] = cc;
            _pendingOrder.Enqueue(key);
            // Keys resolved since they were queued are skipped; drop them before the queue grows.
            if (_pendingOrder.Count > 2 * PendingCapacity)
            {
                Queue<long> kept = new Queue<long>(_pending.Count + 16);
                foreach (long k in _pendingOrder) if (_pending.ContainsKey(k)) kept.Enqueue(k);
                _pendingOrder = kept;
            }
            // A backing object normally follows its owner closely in the dump. The oldest waiting
            // entries are the ones whose object was read before them (a small map or array).
            while (_pending.Count > PendingCapacity && _pendingOrder.Count > 0)
            {
                CollectionCandidate dropped = TakePending(_pendingOrder.Dequeue());
                for (CollectionCandidate d = dropped; d != null; d = d.PendingNext) DroppedPending++;
            }
        }

        private CollectionCandidate TakePending(long key)
        {
            CollectionCandidate cc;
            if (_pending.Count == 0 || !_pending.TryGetValue(key, out cc)) return null;
            _pending.Remove(key);
            return cc;
        }

        private void Rank(CollectionCandidate cc)
        {
            if (_heap.Count < Capacity)
            {
                _heap.Add(cc);
                SiftUp(_heap.Count - 1);
                return;
            }
            DroppedBySize++;
            if (Compare(cc, _heap[0]) <= 0) return;
            _heap[0] = cc;
            SiftDown(0);
        }

        // Min-heap order: fewer elements first; among equal sizes the later candidate goes first.
        private static int Compare(CollectionCandidate a, CollectionCandidate b)
        {
            int c = a.RankSize.CompareTo(b.RankSize);
            return c != 0 ? c : b.Order.CompareTo(a.Order);
        }

        private void SiftUp(int i)
        {
            while (i > 0)
            {
                int parent = (i - 1) / 2;
                if (Compare(_heap[i], _heap[parent]) >= 0) break;
                CollectionCandidate t = _heap[i]; _heap[i] = _heap[parent]; _heap[parent] = t;
                i = parent;
            }
        }

        private void SiftDown(int i)
        {
            int n = _heap.Count;
            while (true)
            {
                int l = 2 * i + 1, r = l + 1, m = i;
                if (l < n && Compare(_heap[l], _heap[m]) < 0) m = l;
                if (r < n && Compare(_heap[r], _heap[m]) < 0) m = r;
                if (m == i) break;
                CollectionCandidate t = _heap[i]; _heap[i] = _heap[m]; _heap[m] = t;
                i = m;
            }
        }

        private static int ClampCount(long n)
        {
            return n < 0 ? 0 : (n > int.MaxValue ? int.MaxValue : (int)n);
        }
    }

    internal sealed class ModuleObjInfo
    {
        public long ModuleObjId;
        public long NameStrId;
        public long IdentifierObjId;
    }

    internal sealed class StringRefInfo
    {
        public long ArrayId;
        public byte Coder; // 0=Latin1, 1=UTF16, 2=char[]
    }

    // Keeps just enough String / byte[] / char[] content to decode ModuleClassLoader module
    // names (WAR detection) and thread names. General caching stops at fixed caps, but the
    // strings referenced by Module / ModuleIdentifier / Thread objects and their value arrays
    // are always kept once those objects have been seen. Previously a large heap filled the
    // caps with unrelated strings first and silently lost WAR detection.
    internal sealed class NameResolutionCache
    {
        private const int MaxStrings = 300000;
        private const int MaxByteArrays = 200000;
        private const int MaxCharArrays = 16384;
        private const int MaxGeneralLength = 256;
        private const int MaxWantedLength = 4096;
        private static readonly byte[] EmptyBytes = new byte[0];
        private static readonly char[] EmptyChars = new char[0];

        private readonly Dictionary<long, StringRefInfo> _strings = new Dictionary<long, StringRefInfo>(65536);
        private readonly Dictionary<long, byte[]> _bytes = new Dictionary<long, byte[]>(65536);
        private readonly Dictionary<long, char[]> _chars = new Dictionary<long, char[]>(4096);
        private readonly HashSet<long> _wantedStrings = new HashSet<long>();
        private readonly HashSet<long> _wantedArrays = new HashSet<long>();

        public bool Capped { get; private set; }

        public void WantString(long strObjId)
        {
            if (strObjId == 0) return;
            _wantedStrings.Add(strObjId);
            StringRefInfo sri;
            if (_strings.TryGetValue(strObjId, out sri)) _wantedArrays.Add(sri.ArrayId);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public bool ShouldInspectString(long strObjId)
        {
            if (_strings.Count < MaxStrings) return true;
            if (_wantedStrings.Count > 0 && _wantedStrings.Contains(strObjId)) return true;
            Capped = true;
            return false;
        }

        public void AddString(long strObjId, long arrayId, byte coder)
        {
            if (arrayId == 0) return;
            bool wanted = _wantedStrings.Count > 0 && _wantedStrings.Contains(strObjId);
            if (!wanted && _strings.Count >= MaxStrings)
            {
                Capped = true;
                return;
            }
            _strings[strObjId] = new StringRefInfo { ArrayId = arrayId, Coder = coder };
            if (wanted) _wantedArrays.Add(arrayId);
        }

        public bool IsWantedString(long strObjId)
        {
            return _wantedStrings.Contains(strObjId);
        }

        public bool IsWantedArray(long arrayId, int length)
        {
            return length >= 0 && length <= MaxWantedLength && _wantedArrays.Contains(arrayId);
        }

        public bool HasString(long strObjId)
        {
            return _strings.ContainsKey(strObjId);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public bool ShouldCacheArray(long arrayId, int length, bool isChar)
        {
            if (length < 0 || length > MaxWantedLength) return false;
            if (_wantedArrays.Count > 0 && _wantedArrays.Contains(arrayId)) return true;
            if (length == 0 || length > MaxGeneralLength) return false;
            if ((isChar ? _chars.Count >= MaxCharArrays : _bytes.Count >= MaxByteArrays))
            {
                Capped = true;
                return false;
            }
            return true;
        }

        public void AddBytes(long arrayId, byte[] bytes) { _bytes[arrayId] = bytes ?? EmptyBytes; }
        public void AddChars(long arrayId, char[] chars) { _chars[arrayId] = chars ?? EmptyChars; }
        public void AddEmptyBytes(long arrayId) { _bytes[arrayId] = EmptyBytes; }
        public void AddEmptyChars(long arrayId) { _chars[arrayId] = EmptyChars; }

        public string Decode(long strObjId)
        {
            if (strObjId == 0) return null;
            StringRefInfo sri;
            if (!_strings.TryGetValue(strObjId, out sri)) return null;
            byte[] bytes;
            if (_bytes.TryGetValue(sri.ArrayId, out bytes))
            {
                if (sri.Coder == 0)
                {
                    // OpenJDK 9+ Latin-1 compact string
                    char[] chars = new char[bytes.Length];
                    for (int i = 0; i < bytes.Length; i++) chars[i] = (char)bytes[i];
                    return new string(chars);
                }
                // UTF-16 coder: HotSpot on x86_64 / arm64 stores the byte[] in little-endian order.
                return Encoding.Unicode.GetString(bytes);
            }
            char[] chArr;
            if (_chars.TryGetValue(sri.ArrayId, out chArr)) return new string(chArr);
            return null;
        }

        public void Clear()
        {
            _strings.Clear();
            _bytes.Clear();
            _chars.Clear();
            _wantedStrings.Clear();
            _wantedArrays.Clear();
        }
    }

    // =========================================================================
    // Main HPROF Analyzer Engine
    // =========================================================================

    public sealed class HprofAnalyzer
    {
        // HPROF top-level record tags
        private const byte TAG_UTF8 = 0x01;
        private const byte TAG_LOAD_CLASS = 0x02;
        private const byte TAG_UNLOAD_CLASS = 0x03;
        private const byte TAG_STACK_FRAME = 0x04;
        private const byte TAG_STACK_TRACE = 0x05;
        private const byte TAG_HEAP_DUMP = 0x0C;
        private const byte TAG_HEAP_DUMP_SEGMENT = 0x1C;
        private const byte TAG_HEAP_DUMP_END = 0x2C;

        // HPROF heap dump sub-record tags
        private const byte SUB_ROOT_UNKNOWN = 0xFF;
        private const byte SUB_ROOT_JNI_GLOBAL = 0x01;
        private const byte SUB_ROOT_JNI_LOCAL = 0x02;
        private const byte SUB_ROOT_JAVA_FRAME = 0x03;
        private const byte SUB_ROOT_NATIVE_STACK = 0x04;
        private const byte SUB_ROOT_STICKY_CLASS = 0x05;
        private const byte SUB_ROOT_THREAD_BLOCK = 0x06;
        private const byte SUB_ROOT_MONITOR_USED = 0x07;
        private const byte SUB_ROOT_THREAD_OBJ = 0x08;
        private const byte SUB_CLASS_DUMP = 0x20;
        private const byte SUB_INSTANCE_DUMP = 0x21;
        private const byte SUB_OBJ_ARRAY_DUMP = 0x22;
        private const byte SUB_PRIM_ARRAY_DUMP = 0x23;

        // HPROF basic types
        private const byte TYPE_OBJECT = 2;
        private const byte TYPE_BOOLEAN = 4;
        private const byte TYPE_CHAR = 5;
        private const byte TYPE_FLOAT = 6;
        private const byte TYPE_DOUBLE = 7;
        private const byte TYPE_BYTE = 8;
        private const byte TYPE_SHORT = 9;
        private const byte TYPE_INT = 10;
        private const byte TYPE_LONG = 11;

        // Synthetic edge labels. Field / static / element indices are always < 65000.
        private const ushort FIELD_IDX_LOADER_TO_CLASS = 0xFFFB;
        private const ushort FIELD_IDX_CLASS_TO_LOADER = 0xFFFC;
        private const ushort FIELD_IDX_CLASS = 0xFFFD;
        private const ushort FIELD_IDX_ARRAY_ELEMENT_OVERFLOW = 0xFFFE;
        private const ushort FIELD_IDX_UNKNOWN = 0xFFFF;

        private const byte NODE_KIND_CLASS = 1;
        private const byte NODE_KIND_INSTANCE = 2;
        private const byte NODE_KIND_OBJ_ARRAY = 3;
        private const byte NODE_KIND_PRIM_ARRAY = 4;

        // Precomputed ClassMeta.SpecialKind values
        private const byte SPECIAL_NONE = 0;
        private const byte SPECIAL_STRING = 1;
        private const byte SPECIAL_MODULE_CL = 2;
        private const byte SPECIAL_MODULE = 3;
        private const byte SPECIAL_MODULE_ID = 4;
        private const byte SPECIAL_THREAD = 5;
        private const byte SPECIAL_THREAD_LOCAL_MAP = 6;
        private const byte SPECIAL_THREAD_LOCAL_ENTRY = 7;
        private const byte SPECIAL_DIRECT_BYTE_BUFFER = 8;
        private const byte SPECIAL_HTTP_SESSION = 9;
        private const byte SPECIAL_HASH_MAP_NODE = 10;
        private const byte SPECIAL_CHM_NODE = 11;
        private const byte SPECIAL_COLLECTION = 12;
        private const byte SPECIAL_CHM_COUNTER_CELL = 13;

        // Precomputed ClassMeta.ArraySpecialKind values
        private const byte ARR_SPECIAL_NONE = 0;
        private const byte ARR_SPECIAL_TL_ENTRY = 1;
        private const byte ARR_SPECIAL_MAP_OR_OBJ = 2;
        private const byte ARR_SPECIAL_CHM_COUNTER_CELLS = 3;

        private readonly AnalysisOptions _opts;

        public HprofAnalyzer(AnalysisOptions options)
        {
            _opts = options ?? new AnalysisOptions();
        }

        private static Stream OpenInputStream(string filePath)
        {
            HprofGzipVerifier ignored;
            return OpenInputStream(filePath, false, out ignored);
        }

        private static Stream OpenInputStream(string filePath, bool verifyGzip, out HprofGzipVerifier gzip)
        {
            gzip = null;
            FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read, 1 << 20);
            if (!filePath.EndsWith(".gz", StringComparison.OrdinalIgnoreCase)) return fs;
            try
            {
                if (verifyGzip) gzip = new HprofGzipVerifier(fs);
                return new GZipStream(fs, CompressionMode.Decompress, false);
            }
            catch
            {
                fs.Dispose();
                throw;
            }
        }

        private static int GetTypeSize(byte basicType, int idSize)
        {
            switch (basicType)
            {
                case TYPE_OBJECT: return idSize;
                case TYPE_BOOLEAN:
                case TYPE_BYTE: return 1;
                case TYPE_CHAR:
                case TYPE_SHORT: return 2;
                case TYPE_FLOAT:
                case TYPE_INT: return 4;
                case TYPE_DOUBLE:
                case TYPE_LONG: return 8;
                default: throw new InvalidDataException("Unsupported HPROF basic type: " + basicType);
            }
        }

        private static string GetPrimArrayRawName(byte elemType)
        {
            switch (elemType)
            {
                case TYPE_BOOLEAN: return "[Z";
                case TYPE_CHAR: return "[C";
                case TYPE_FLOAT: return "[F";
                case TYPE_DOUBLE: return "[D";
                case TYPE_BYTE: return "[B";
                case TYPE_SHORT: return "[S";
                case TYPE_INT: return "[I";
                case TYPE_LONG: return "[J";
                default: return "[?";
            }
        }

        private static int PrimTypeFromRawName(string rawName)
        {
            if (rawName == null || rawName.Length != 2 || rawName[0] != '[') return 0;
            switch (rawName[1])
            {
                case 'Z': return TYPE_BOOLEAN;
                case 'C': return TYPE_CHAR;
                case 'F': return TYPE_FLOAT;
                case 'D': return TYPE_DOUBLE;
                case 'B': return TYPE_BYTE;
                case 'S': return TYPE_SHORT;
                case 'I': return TYPE_INT;
                case 'J': return TYPE_LONG;
                default: return 0;
            }
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static long Align8(long size)
        {
            if (size <= 16) return 16L;
            return (size + 7L) & ~7L;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static int Align8Int(long size)
        {
            long aligned = Align8(size);
            return aligned > int.MaxValue ? int.MaxValue : (int)aligned;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static long ReadId64FromBuffer(byte[] buf, int offset)
        {
            uint hi = (uint)((buf[offset] << 24) | (buf[offset + 1] << 16) | (buf[offset + 2] << 8) | buf[offset + 3]);
            uint lo = (uint)((buf[offset + 4] << 24) | (buf[offset + 5] << 16) | (buf[offset + 6] << 8) | buf[offset + 7]);
            return ((long)hi << 32) | (long)lo;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static long ReadIdFromBuffer(byte[] buf, int offset, int idSize)
        {
            if (idSize == 8) return ReadId64FromBuffer(buf, offset);
            return (long)(uint)((buf[offset] << 24) | (buf[offset + 1] << 16) | (buf[offset + 2] << 8) | buf[offset + 3]);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static int ReadInt32FromBuffer(byte[] buf, int offset)
        {
            return (buf[offset] << 24) | (buf[offset + 1] << 16) | (buf[offset + 2] << 8) | buf[offset + 3];
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static long ReadInt64FromBuffer(byte[] buf, int offset)
        {
            return ReadId64FromBuffer(buf, offset);
        }

        private static string GetRootTypeName(byte rootType)
        {
            switch (rootType)
            {
                case SUB_ROOT_JNI_GLOBAL: return "JNI_GLOBAL";
                case SUB_ROOT_JNI_LOCAL: return "JNI_LOCAL";
                case SUB_ROOT_JAVA_FRAME: return "JAVA_STACK_FRAME";
                case SUB_ROOT_NATIVE_STACK: return "NATIVE_STACK";
                case SUB_ROOT_STICKY_CLASS: return "SYSTEM_STATIC_CLASS";
                case SUB_ROOT_THREAD_BLOCK: return "THREAD_BLOCK";
                case SUB_ROOT_MONITOR_USED: return "MONITOR_USED";
                case SUB_ROOT_THREAD_OBJ: return "THREAD";
                default: return "GC_ROOT";
            }
        }

        public HprofAnalysisResult Analyze(string filePath, string phase, string snapshotId)
        {
            Stopwatch sw = Stopwatch.StartNew();
            HprofAnalysisResult result = new HprofAnalysisResult();
            result.FilePath = filePath;
            result.FileName = Path.GetFileName(filePath);
            result.Phase = string.IsNullOrEmpty(phase) ? "Unknown" : phase;
            result.SnapshotId = string.IsNullOrEmpty(snapshotId) ? Path.GetFileNameWithoutExtension(filePath) : snapshotId;

            FileInfo fi = new FileInfo(filePath);
            if (!fi.Exists) throw new FileNotFoundException("HPROF file not found.", filePath);
            result.FileSizeBytes = fi.Length;

            // Pass 1 metadata containers
            Dictionary<long, string> utf8Strings = new Dictionary<long, string>(65536);
            Dictionary<long, long> classIdToNameStrId = new Dictionary<long, long>(16384);
            Dictionary<uint, long> classSerialToClassId = new Dictionary<uint, long>(16384);
            Dictionary<long, StackFrameInfo> stackFrames = new Dictionary<long, StackFrameInfo>(4096);
            Dictionary<uint, StackTraceInfo> stackTraces = new Dictionary<uint, StackTraceInfo>(1024);
            Dictionary<long, ClassMeta> classById = new Dictionary<long, ClassMeta>(16384);
            List<ClassMeta> classList = new List<ClassMeta>(16384);
            Dictionary<string, ClassMeta> primArrayClasses = new Dictionary<string, ClassMeta>(16);
            // Same mapping indexed by the HPROF basic type code: avoids hashing a string for
            // every primitive array record (often the most numerous record type).
            ClassMeta[] primArrayByType = new ClassMeta[TYPE_LONG + 1];
            List<GcRootRecord> gcRoots = new List<GcRootRecord>(65536);
            Dictionary<uint, ThreadRecord> threadsBySerial = new Dictionary<uint, ThreadRecord>(256);
            Dictionary<long, ThreadRecord> threadsByObjId = new Dictionary<long, ThreadRecord>(256);

            long classDumpCount = 0;
            long instanceDumpCount = 0;
            long objArrayDumpCount = 0;
            long primArrayDumpCount = 0;
            int idSize = 8;

            // =================================================================
            // PASS 1: Stream Metadata, Class Definitions, GC Roots, Counts
            // =================================================================
            HprofGzipVerifier gzip;
            using (Stream rawStream = OpenInputStream(filePath, true, out gzip))
            using (HprofBinaryReader reader = new HprofBinaryReader(rawStream, 1 << 20, gzip))
            {
                result.FormatHeader = reader.ReadNullTerminatedAscii();
                if (result.FormatHeader != "JAVA PROFILE 1.0" && result.FormatHeader != "JAVA PROFILE 1.0.1" &&
                    result.FormatHeader != "JAVA PROFILE 1.0.2")
                    throw new InvalidDataException("Unsupported HPROF format header.");
                idSize = reader.ReadInt32();
                if (idSize != 4 && idSize != 8)
                    throw new InvalidDataException("Unsupported HPROF idSize: " + idSize);
                reader.IdSize = idSize;
                result.IdSize = idSize;

                uint tsHi = reader.ReadUInt32();
                uint tsLo = reader.ReadUInt32();
                long epochMs = ((long)tsHi << 32) | (long)tsLo;
                DateTime epoch = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc);
                // An out-of-range header value is "time unknown" (callers treat 1970 as unreliable),
                // not a reason to abort with an ArgumentOutOfRangeException.
                result.TimestampUtc = (epochMs > 0 && epochMs <= (long)(DateTime.MaxValue - epoch).TotalMilliseconds)
                    ? epoch.AddMilliseconds(epochMs) : epoch;

                bool segmented = false;
                bool monolithic = false;
                bool ended = false;
                // Consecutive records usually share a class; skip the dictionary lookup then.
                long lastInstClsId = 0, lastArrClsId = 0;
                ClassMeta lastInstCm = null, lastArrCm = null;
                byte tag;
                while (reader.TryReadByte(out tag))
                {
                    if (ended) throw new InvalidDataException("Unexpected data after HPROF heap dump end record.");
                    reader.ReadUInt32(); // timeMicros
                    long recLen = (long)reader.ReadUInt32();
                    reader.BeginRecord(recLen);

                    if (tag == TAG_HEAP_DUMP_END)
                    {
                        if (!segmented || recLen != 0)
                            throw new InvalidDataException("Invalid HPROF heap dump end record.");
                        ended = true;
                    }
                    else if (tag == TAG_UTF8)
                    {
                        long strId = reader.ReadId();
                        if (recLen - idSize > 16L * 1024 * 1024)
                            throw new InvalidDataException("HPROF UTF-8 record is too long.");
                        int byteLen = (int)(recLen - idSize);
                        utf8Strings[strId] = byteLen > 0 ? reader.ReadUtf8String(byteLen) : "";
                    }
                    else if (tag == TAG_LOAD_CLASS)
                    {
                        uint classSerial = reader.ReadUInt32();
                        long classObjId = reader.ReadId();
                        reader.ReadUInt32(); // stackTraceSerial
                        long classNameStrId = reader.ReadId();
                        classIdToNameStrId[classObjId] = classNameStrId;
                        classSerialToClassId[classSerial] = classObjId;
                    }
                    else if (tag == TAG_STACK_FRAME)
                    {
                        long frameId = reader.ReadId();
                        long methodNameId = reader.ReadId();
                        reader.ReadId(); // methodSigId
                        long sourceFileId = reader.ReadId();
                        uint classSerial = reader.ReadUInt32();
                        int lineNo = reader.ReadInt32();

                        StackFrameInfo sf = new StackFrameInfo();
                        string mn;
                        sf.MethodName = utf8Strings.TryGetValue(methodNameId, out mn) ? mn : "<method>";
                        string src;
                        sf.SourceFile = utf8Strings.TryGetValue(sourceFileId, out src) ? src : "";
                        sf.ClassSerial = classSerial;
                        sf.LineNumber = lineNo;
                        stackFrames[frameId] = sf;
                    }
                    else if (tag == TAG_STACK_TRACE)
                    {
                        uint traceSerial = reader.ReadUInt32();
                        uint threadSerial = reader.ReadUInt32();
                        uint numFrames = reader.ReadUInt32();
                        if (recLen != 12 + (long)numFrames * idSize || numFrames > 1048576)
                            throw new InvalidDataException("Invalid HPROF stack trace length.");
                        long[] fids = new long[numFrames];
                        for (uint i = 0; i < numFrames; i++) fids[i] = reader.ReadId();
                        StackTraceInfo st = new StackTraceInfo();
                        st.ThreadSerial = threadSerial;
                        st.FrameIds = fids;
                        stackTraces[traceSerial] = st;
                    }
                    else if (tag == TAG_HEAP_DUMP || tag == TAG_HEAP_DUMP_SEGMENT)
                    {
                        if (monolithic)
                            throw new InvalidDataException("Multiple heap snapshots in one HPROF are not supported.");
                        if (tag == TAG_HEAP_DUMP)
                        {
                            if (segmented) throw new InvalidDataException("Mixed HPROF heap dump record types.");
                            monolithic = true;
                        }
                        else segmented = true;

                        long endPos = reader.Position + recLen;
                        while (reader.Position < endPos)
                        {
                            byte subTag = reader.ReadByte();
                            switch (subTag)
                            {
                                case SUB_ROOT_UNKNOWN:
                                    gcRoots.Add(new GcRootRecord { ObjectId = reader.ReadId(), RootType = subTag });
                                    break;
                                case SUB_ROOT_JNI_GLOBAL:
                                    {
                                        long oid = reader.ReadId();
                                        reader.ReadId(); // jniRefId
                                        gcRoots.Add(new GcRootRecord { ObjectId = oid, RootType = subTag });
                                    }
                                    break;
                                case SUB_ROOT_JNI_LOCAL:
                                case SUB_ROOT_JAVA_FRAME:
                                    {
                                        long oid = reader.ReadId();
                                        uint tSer = reader.ReadUInt32();
                                        uint frameNo = reader.ReadUInt32();
                                        gcRoots.Add(new GcRootRecord { ObjectId = oid, RootType = subTag, ThreadSerial = tSer, FrameNumber = frameNo });
                                    }
                                    break;
                                case SUB_ROOT_NATIVE_STACK:
                                case SUB_ROOT_THREAD_BLOCK:
                                    {
                                        long oid = reader.ReadId();
                                        uint tSer = reader.ReadUInt32();
                                        gcRoots.Add(new GcRootRecord { ObjectId = oid, RootType = subTag, ThreadSerial = tSer });
                                    }
                                    break;
                                case SUB_ROOT_STICKY_CLASS:
                                case SUB_ROOT_MONITOR_USED:
                                    gcRoots.Add(new GcRootRecord { ObjectId = reader.ReadId(), RootType = subTag });
                                    break;
                                case SUB_ROOT_THREAD_OBJ:
                                    {
                                        long threadObjId = reader.ReadId();
                                        uint tSer = reader.ReadUInt32();
                                        uint stSer = reader.ReadUInt32();
                                        gcRoots.Add(new GcRootRecord { ObjectId = threadObjId, RootType = subTag, ThreadSerial = tSer });
                                        ThreadRecord tr = new ThreadRecord();
                                        tr.ThreadObjId = threadObjId;
                                        tr.ThreadSerial = tSer;
                                        tr.StackTraceSerial = stSer;
                                        threadsBySerial[tSer] = tr;
                                        threadsByObjId[threadObjId] = tr;
                                    }
                                    break;
                                case SUB_CLASS_DUMP:
                                    {
                                        classDumpCount++;
                                        ClassMeta cm = ReadClassDump(reader, idSize, utf8Strings, classIdToNameStrId, classList.Count);
                                        cm.HasClassDump = true;
                                        ClassMeta existing;
                                        if (!classById.TryGetValue(cm.ClassObjectId, out existing))
                                        {
                                            classById[cm.ClassObjectId] = cm;
                                            classList.Add(cm);
                                            existing = cm;
                                            existing.ShallowBytes += Align8(16L + (long)cm.StaticRefFields.Length * 8L);
                                        }
                                        else if (!existing.HasClassDump)
                                        {
                                            existing.SuperClassId = cm.SuperClassId;
                                            existing.ClassLoaderId = cm.ClassLoaderId;
                                            existing.InstanceSize = cm.InstanceSize;
                                            existing.DeclaredFields = cm.DeclaredFields;
                                            existing.StaticRefFields = cm.StaticRefFields;
                                            if (!string.IsNullOrEmpty(cm.RawName)) existing.RawName = cm.RawName;
                                            if (!string.IsNullOrEmpty(cm.FormattedName)) existing.FormattedName = cm.FormattedName;
                                            existing.HasClassDump = true;
                                            existing.ShallowBytes += Align8(16L + (long)cm.StaticRefFields.Length * 8L);
                                        }
                                        if (existing.RawName != null && existing.RawName.Length == 2 && existing.RawName[0] == '[' &&
                                            !primArrayClasses.ContainsKey(existing.RawName))
                                        {
                                            primArrayClasses[existing.RawName] = existing;
                                            int primType = PrimTypeFromRawName(existing.RawName);
                                            if (primType > 0 && primArrayByType[primType] == null) primArrayByType[primType] = existing;
                                        }
                                    }
                                    break;
                                case SUB_INSTANCE_DUMP:
                                    {
                                        instanceDumpCount++;
                                        long ignoredObjId, clsId;
                                        int numBytes;
                                        reader.ReadInstanceHeader(out ignoredObjId, out clsId, out numBytes);
                                        reader.Skip(numBytes);

                                        ClassMeta cm = (lastInstCm != null && clsId == lastInstClsId) ? lastInstCm
                                            : GetOrCreateClassMeta(clsId, classById, classList, utf8Strings, classIdToNameStrId);
                                        lastInstClsId = clsId;
                                        lastInstCm = cm;
                                        cm.InstanceCount++;
                                        cm.ShallowBytes += Align8(12L + numBytes);
                                    }
                                    break;
                                case SUB_OBJ_ARRAY_DUMP:
                                    {
                                        objArrayDumpCount++;
                                        long ignoredArrId, arrClsId;
                                        int numElems;
                                        reader.ReadObjArrayHeader(out ignoredArrId, out numElems, out arrClsId);
                                        if (numElems < 0) throw new InvalidDataException("Invalid HPROF array length.");
                                        reader.Skip((long)numElems * idSize);

                                        ClassMeta cm = (lastArrCm != null && arrClsId == lastArrClsId) ? lastArrCm
                                            : GetOrCreateClassMeta(arrClsId, classById, classList, utf8Strings, classIdToNameStrId);
                                        lastArrClsId = arrClsId;
                                        lastArrCm = cm;
                                        cm.InstanceCount++;
                                        // 64-bit CompressedOops object array: 16B header + 4B per ref
                                        cm.ShallowBytes += Align8(16L + (long)numElems * 4L);
                                    }
                                    break;
                                case SUB_PRIM_ARRAY_DUMP:
                                    {
                                        primArrayDumpCount++;
                                        long ignoredArrId;
                                        int numElems;
                                        byte elemType;
                                        reader.ReadPrimArrayHeader(out ignoredArrId, out numElems, out elemType);
                                        if (numElems < 0) throw new InvalidDataException("Invalid HPROF array length.");
                                        int elemSz = GetTypeSize(elemType, idSize);
                                        if (elemSz <= 0 || elemType == TYPE_OBJECT)
                                            throw new InvalidDataException("Invalid HPROF primitive array type.");
                                        long dataBytes = (long)numElems * elemSz;
                                        reader.Skip(dataBytes);

                                        ClassMeta cm = primArrayByType[elemType];
                                        if (cm == null)
                                        {
                                            string rawArr = GetPrimArrayRawName(elemType);
                                            cm = new ClassMeta();
                                            cm.Index = classList.Count;
                                            cm.ClassObjectId = -(primArrayClasses.Count + 1);
                                            cm.RawName = rawArr;
                                            cm.FormattedName = ClassClassifier.FormatJvmClassName(rawArr);
                                            cm.DeclaredFields = new FieldDef[0];
                                            cm.StaticRefFields = new StaticFieldVal[0];
                                            cm.AllFields = new FieldDef[0];
                                            cm.RefFieldNames = new string[0];
                                            cm.RefFieldOffsets = new int[0];
                                            cm.FieldsResolved = true;
                                            primArrayClasses[rawArr] = cm;
                                            primArrayByType[elemType] = cm;
                                            classList.Add(cm);
                                        }
                                        cm.InstanceCount++;
                                        cm.ShallowBytes += Align8(16L + dataBytes);
                                    }
                                    break;
                                default:
                                    // The next boundary is unknown. A partial histogram would
                                    // misreport omitted objects as released or newly allocated.
                                    throw new InvalidDataException(string.Format(
                                        "Unknown heap sub-record 0x{0:X2} at offset {1}.", subTag, reader.Position - 1));
                            }
                        }
                    }
                    else
                    {
                        reader.Skip(recLen);
                    }
                    reader.EndRecord();
                }
                if (segmented && !ended)
                    throw new EndOfStreamException(gzip != null
                        ? "Unexpected EOF: HPROF heap dump end record (0x2C) is missing. For .gz input this can also mean the runtime inflated only the first member of a multi-member gzip (e.g. a jcmd -gz dump), which .NET Framework cannot chain; decompress externally or re-capture without -gz."
                        : "Unexpected EOF: HPROF heap dump end record (0x2C) is missing.");
                if ((!segmented && !monolithic) || classDumpCount + instanceDumpCount + objArrayDumpCount + primArrayDumpCount == 0)
                    throw new InvalidDataException("HPROF does not contain heap objects.");
                if (gzip != null) gzip.Verify();
            }

            // Resolve class names for any class meta created before/after LOAD_CLASS
            for (int i = 0; i < classList.Count; i++)
            {
                ClassMeta cm = classList[i];
                if (string.IsNullOrEmpty(cm.RawName) && cm.ClassObjectId > 0)
                {
                    long strId;
                    string rn;
                    if (classIdToNameStrId.TryGetValue(cm.ClassObjectId, out strId) && utf8Strings.TryGetValue(strId, out rn))
                    {
                        cm.RawName = rn;
                        cm.FormattedName = ClassClassifier.FormatJvmClassName(rn);
                    }
                    else
                    {
                        cm.RawName = "class@0x" + cm.ClassObjectId.ToString("X");
                        cm.FormattedName = cm.RawName;
                    }
                }
            }

            // Resolve inherited field layouts & collection metadata for every class
            for (int i = 0; i < classList.Count; i++)
            {
                ResolveInheritedFields(classList[i], classById, idSize);
                ConfigureCollectionMeta(classList[i]);
            }

            // Resolve thread stack frames (frame 0 is the top frame). Java-frame and JNI-local
            // roots refer to a frame number, which is shown instead of the top frame.
            foreach (KeyValuePair<uint, ThreadRecord> kv in threadsBySerial)
            {
                ThreadRecord tr = kv.Value;
                StackTraceInfo st;
                if (stackTraces.TryGetValue(tr.StackTraceSerial, out st) && st.FrameIds != null && st.FrameIds.Length > 0)
                {
                    string[] frames = new string[Math.Min(st.FrameIds.Length, 1024)];
                    for (int f = 0; f < frames.Length; f++)
                    {
                        StackFrameInfo sf;
                        if (!stackFrames.TryGetValue(st.FrameIds[f], out sf)) continue;
                        string clsName = "";
                        long cid;
                        ClassMeta cmeta;
                        if (classSerialToClassId.TryGetValue(sf.ClassSerial, out cid) && classById.TryGetValue(cid, out cmeta))
                            clsName = cmeta.FormattedName;
                        frames[f] = string.IsNullOrEmpty(clsName)
                            ? sf.MethodName
                            : (clsName + "." + sf.MethodName + (sf.LineNumber > 0 ? (":" + sf.LineNumber) : ""));
                    }
                    tr.Frames = frames;
                    tr.TopFrame = frames[0];
                }
            }

            // Free large UTF8 table now that class names, field names, and stack frames are resolved
            utf8Strings.Clear();
            utf8Strings = null;

            long totalObjs = classDumpCount + instanceDumpCount + objArrayDumpCount + primArrayDumpCount;
            long nonPrimObjs = classDumpCount + instanceDumpCount + objArrayDumpCount;
            long totalShallow = 0;
            for (int i = 0; i < classList.Count; i++) totalShallow += classList[i].ShallowBytes;

            result.TotalObjects = totalObjs;
            result.TotalShallowBytes = totalShallow;
            result.LoadedClassCount = classById.Count;
            result.ThreadCount = threadsByObjId.Count;
            result.GcRootCount = gcRoots.Count;

            // Decide Pass 2 Graph Strategy automatically based on object count & config
            string effectiveMode = _opts.Mode ?? "Auto";
            bool includePrimArraysInGraph = true;
            bool buildDominatorGraph = true;

            if (string.Equals(effectiveMode, "Streaming", StringComparison.OrdinalIgnoreCase))
            {
                buildDominatorGraph = false;
                result.AnalysisModeUsed = "Streaming";
            }
            else if (string.Equals(effectiveMode, "Pruned", StringComparison.OrdinalIgnoreCase))
            {
                includePrimArraysInGraph = false;
                buildDominatorGraph = (nonPrimObjs + 16 <= _opts.MaxGraphObjects);
                result.AnalysisModeUsed = buildDominatorGraph ? "Pruned-Leaf-Graph" : "Streaming(AutoFallback)";
                // An explicitly requested graph mode must not silently lose Retained Size / GC Root paths.
                if (!buildDominatorGraph)
                    result.Warnings.Add(string.Format(
                        "プリミティブ配列以外のオブジェクト数 ({0:N0}) が MaxGraphObjects ({1:N0}) を超えたため、Pruned ではなく Streaming モードで解析しました。Retained Size と GC Root 経路は算出していません。",
                        nonPrimObjs, _opts.MaxGraphObjects));
            }
            else if (string.Equals(effectiveMode, "Full", StringComparison.OrdinalIgnoreCase))
            {
                if (totalObjs + 16 <= _opts.MaxGraphObjects)
                {
                    includePrimArraysInGraph = true;
                    buildDominatorGraph = true;
                    result.AnalysisModeUsed = "Full-Graph";
                }
                else
                {
                    includePrimArraysInGraph = false;
                    buildDominatorGraph = (nonPrimObjs + 16 <= _opts.MaxGraphObjects);
                    result.AnalysisModeUsed = buildDominatorGraph ? "Pruned-Leaf-Graph(Auto)" : "Streaming(AutoFallback)";
                    result.Warnings.Add(string.Format(
                        "総オブジェクト数 ({0:N0}) が MaxGraphObjects ({1:N0}) を超えたため、Full ではなく {2} で解析しました。{3}",
                        totalObjs, _opts.MaxGraphObjects, result.AnalysisModeUsed,
                        buildDominatorGraph ? "Retained Size は下限推計です。" : "Retained Size と GC Root 経路は算出していません。"));
                }
            }
            else // Auto
            {
                if (totalObjs + 16 <= _opts.MaxGraphObjects)
                {
                    includePrimArraysInGraph = true;
                    buildDominatorGraph = true;
                    result.AnalysisModeUsed = "Full-Graph";
                }
                else if (nonPrimObjs + 16 <= _opts.MaxGraphObjects)
                {
                    includePrimArraysInGraph = false;
                    buildDominatorGraph = true;
                    result.AnalysisModeUsed = "Pruned-Leaf-Graph(Auto)";
                    result.Warnings.Add(string.Format(
                        "大規模ヒープ (総オブジェクト数 {0:N0}、うちプリミティブ配列以外 {1:N0}) のため、メモリを節約する Pruned-Leaf-Graph (葉配列集約) モードで解析しました。Retained Size は下限推計です。",
                        totalObjs, nonPrimObjs));
                }
                else
                {
                    buildDominatorGraph = false;
                    result.AnalysisModeUsed = "Streaming(Auto)";
                    result.Warnings.Add(string.Format(
                        "超大規模ヒープ (総オブジェクト数 {0:N0}) のため、Dominator Tree を構築しない Streaming モードで解析しました。Retained Size と GC Root 経路は算出していません (メモリに余裕がある PC では MaxGraphObjects を増やすと算出できます)。",
                        totalObjs));
                }
            }

            // Identify key well-known class indices for JBoss/WAR/JDK inspection
            int idxString = FindClassIdx(classList, "java.lang.String");
            int idxThread = FindClassIdx(classList, "java.lang.Thread");
            int idxModuleCl = FindClassIdx(classList, "org.jboss.modules.ModuleClassLoader");
            int idxModule = FindClassIdx(classList, "org.jboss.modules.Module");
            int idxModuleId = FindClassIdx(classList, "org.jboss.modules.ModuleIdentifier");
            int idxThreadLocalMap = FindClassIdx(classList, "java.lang.ThreadLocal$ThreadLocalMap");
            int idxThreadLocalEntry = FindClassIdx(classList, "java.lang.ThreadLocal$ThreadLocalMap$Entry");
            int idxDirectByteBuffer = FindClassIdx(classList, "java.nio.DirectByteBuffer");
            int idxUndertowSession = FindClassIdx(classList, "io.undertow.server.session.InMemorySessionManager$SessionImpl");
            int idxHashMapNode = FindClassIdx(classList, "java.util.HashMap$Node");
            int idxChmNode = FindClassIdx(classList, "java.util.concurrent.ConcurrentHashMap$Node");

            // Precompute per-class special flags & field offsets once (O(classes) instead of O(objects))
            for (int ci = 0; ci < classList.Count; ci++)
            {
                ClassMeta cm = classList[ci];
                string fn = cm.FormattedName;
                if (fn == "java.lang.ThreadLocal$ThreadLocalMap$Entry[]")
                    cm.ArraySpecialKind = ARR_SPECIAL_TL_ENTRY;
                else if (fn == "java.util.concurrent.ConcurrentHashMap$CounterCell[]")
                    cm.ArraySpecialKind = ARR_SPECIAL_CHM_COUNTER_CELLS;
                else if (fn == "java.lang.Object[]" ||
                         fn == "java.util.HashMap$Node[]" ||
                         fn == "java.util.concurrent.ConcurrentHashMap$Node[]" ||
                         fn == "java.util.Hashtable$Entry[]")
                    cm.ArraySpecialKind = ARR_SPECIAL_MAP_OR_OBJ;

                if (ci == idxString)
                {
                    cm.SpecialKind = SPECIAL_STRING;
                    cm.SpOff1 = FindFieldOffset(cm, "value", TYPE_OBJECT);
                    cm.SpOff2 = FindFieldOffset(cm, "coder", TYPE_BYTE);
                }
                else if (ci == idxModuleCl || IsSubclassOf(cm, idxModuleCl, classById))
                {
                    cm.SpecialKind = SPECIAL_MODULE_CL;
                    cm.SpOff1 = FindFieldOffset(cm, "module", TYPE_OBJECT);
                }
                else if (ci == idxModule)
                {
                    cm.SpecialKind = SPECIAL_MODULE;
                    cm.SpOff1 = FindFieldOffset(cm, "name", TYPE_OBJECT);
                    cm.SpOff2 = FindFieldOffset(cm, "identifier", TYPE_OBJECT);
                }
                else if (ci == idxModuleId)
                {
                    cm.SpecialKind = SPECIAL_MODULE_ID;
                    cm.SpOff1 = FindFieldOffset(cm, "name", TYPE_OBJECT);
                }
                else if (ci == idxThread || IsSubclassOf(cm, idxThread, classById))
                {
                    cm.SpecialKind = SPECIAL_THREAD;
                    cm.SpOff1 = FindFieldOffset(cm, "name", TYPE_OBJECT);
                    cm.SpOff2 = FindFieldOffset(cm, "threadLocals", TYPE_OBJECT);
                    cm.SpOff3 = FindFieldOffset(cm, "contextClassLoader", TYPE_OBJECT);
                }
                else if (ci == idxThreadLocalMap)
                {
                    cm.SpecialKind = SPECIAL_THREAD_LOCAL_MAP;
                    cm.SpOff1 = FindFieldOffset(cm, "table", TYPE_OBJECT);
                }
                else if (ci == idxThreadLocalEntry)
                {
                    cm.SpecialKind = SPECIAL_THREAD_LOCAL_ENTRY;
                    cm.SpOff1 = FindFieldOffset(cm, "referent", TYPE_OBJECT);
                    cm.SpOff2 = FindFieldOffset(cm, "value", TYPE_OBJECT);
                }
                else if (ci == idxDirectByteBuffer || IsSubclassOf(cm, idxDirectByteBuffer, classById))
                {
                    cm.SpecialKind = SPECIAL_DIRECT_BYTE_BUFFER;
                    cm.SpOff1 = FindFieldOffset(cm, "att", TYPE_OBJECT);
                    int offCap = FindFieldOffset(cm, "capacity", TYPE_INT);
                    if (offCap >= 0) { cm.SpOff2 = offCap; cm.SpFlag = false; }
                    else { cm.SpOff2 = FindFieldOffset(cm, "capacity", TYPE_LONG); cm.SpFlag = true; }
                }
                else if (IsHttpSessionClass(cm, idxUndertowSession))
                {
                    cm.SpecialKind = SPECIAL_HTTP_SESSION;
                }
                else if (ci == idxHashMapNode || IsSubclassOf(cm, idxHashMapNode, classById))
                {
                    cm.SpecialKind = SPECIAL_HASH_MAP_NODE;
                    cm.SpOff1 = FindFieldOffset(cm, "key", TYPE_OBJECT);
                    cm.SpOff2 = FindFieldOffset(cm, "value", TYPE_OBJECT);
                }
                else if (ci == idxChmNode || IsSubclassOf(cm, idxChmNode, classById))
                {
                    cm.SpecialKind = SPECIAL_CHM_NODE;
                    cm.SpOff1 = FindFieldOffset(cm, "key", TYPE_OBJECT);
                    cm.SpOff2 = FindFieldOffset(cm, "val", TYPE_OBJECT);
                }
                else if (fn == "java.util.concurrent.ConcurrentHashMap$CounterCell")
                {
                    // ConcurrentHashMap.size() adds these values to baseCount.
                    cm.SpecialKind = SPECIAL_CHM_COUNTER_CELL;
                    cm.SpOff1 = FindFieldOffset(cm, "value", TYPE_LONG);
                }
                else if (cm.IsCollectionClass)
                {
                    cm.SpecialKind = SPECIAL_COLLECTION;
                }
            }

            // =================================================================
            // PASS 2: Build Compact Graph Nodes & Special Metadata Extraction
            // =================================================================
            // Special trackers collected in Pass 2
            Dictionary<long, long> moduleClToModuleId = new Dictionary<long, long>(256);
            Dictionary<long, ModuleObjInfo> moduleObjs = new Dictionary<long, ModuleObjInfo>(256);
            Dictionary<long, long> moduleIdentToNameStrId = new Dictionary<long, long>(256);
            // String contents for module / thread names (WAR detection). Unresolved names are
            // reported as a result warning after Pass 2A.
            NameResolutionCache names = new NameResolutionCache();

            Dictionary<long, long> threadLocalMapToTableId = new Dictionary<long, long>(512);
            Dictionary<long, KeyValuePair<long, long>> tlEntryKeyVal = new Dictionary<long, KeyValuePair<long, long>>(4096);
            Dictionary<long, long[]> tlTableElements = new Dictionary<long, long[]>(512);

            Dictionary<long, int> arrayLengths = new Dictionary<long, int>(16384);
            CollectionCandidateCollector collections = new CollectionCandidateCollector(arrayLengths);
            Dictionary<long, long[]> sampledArrayElems = new Dictionary<long, long[]>(4096);
            Dictionary<long, KeyValuePair<long, long>> sampledMapNodes = new Dictionary<long, KeyValuePair<long, long>>(8192);
            Dictionary<long, PrunedPrimitive> prunedPrimitives = buildDominatorGraph && !includePrimArraysInGraph
                ? new Dictionary<long, PrunedPrimitive>((int)Math.Min(primArrayDumpCount, 1048576L)) : null;

            long directBufferTotalCap = 0;
            int httpSessionCount = 0;
            List<long> httpSessionIds = new List<long>(1024);

            int graphNodeCapacity = buildDominatorGraph
                ? (int)((includePrimArraysInGraph ? totalObjs : nonPrimObjs) + 16)
                : 1;

            PagedLongArray nodeObjIds = buildDominatorGraph ? new PagedLongArray(graphNodeCapacity) : null;
            PagedIntArray nodeClassIdx = buildDominatorGraph ? new PagedIntArray(graphNodeCapacity) : null;
            PagedIntArray nodeShallow = buildDominatorGraph ? new PagedIntArray(graphNodeCapacity) : null;
            PagedByteArray nodeKind = buildDominatorGraph ? new PagedByteArray(graphNodeCapacity) : null;
            PagedObjectIdMap idMap = buildDominatorGraph ? new PagedObjectIdMap(nodeObjIds, graphNodeCapacity) : null;

            int nextNodeIdx = 1; // 0 is SUPER_ROOT

            // Pass 2A: assign graph node indices to every object (so Pass 2B can resolve all edges)
            // and extract the special metadata (module / thread names, collections, ThreadLocals).
            byte[] scratchBuf = new byte[65536];
            HashSet<long> unseenPass1Threads = threadsByObjId.Count > 0 ? new HashSet<long>(threadsByObjId.Keys) : null;
            long minThreadObjId = long.MaxValue;
            long maxThreadObjId = long.MinValue;
            if (unseenPass1Threads != null)
            {
                foreach (long tid in unseenPass1Threads)
                {
                    if (tid < minThreadObjId) minThreadObjId = tid;
                    if (tid > maxThreadObjId) maxThreadObjId = tid;
                }
            }

            using (Stream rawStream = OpenInputStream(filePath))
            using (HprofBinaryReader reader = new HprofBinaryReader(rawStream, 1 << 20))
            {
                reader.ReadNullTerminatedAscii();
                reader.IdSize = reader.ReadInt32();
                reader.ReadUInt32();
                reader.ReadUInt32();

                long lastInstClsId = 0, lastArrClsId = 0;
                ClassMeta lastInstCm = null, lastArrCm = null;
                byte tag;
                while (reader.TryReadByte(out tag))
                {
                    reader.ReadUInt32();
                    long recLen = (long)reader.ReadUInt32();
                    if (tag != TAG_HEAP_DUMP && tag != TAG_HEAP_DUMP_SEGMENT)
                    {
                        reader.Skip(recLen);
                        continue;
                    }

                    long endPos = reader.Position + recLen;
                    while (reader.Position < endPos)
                    {
                        byte subTag = reader.ReadByte();
                        switch (subTag)
                        {
                            case SUB_ROOT_UNKNOWN:
                            case SUB_ROOT_STICKY_CLASS:
                            case SUB_ROOT_MONITOR_USED:
                                reader.Skip(idSize);
                                break;
                            case SUB_ROOT_JNI_GLOBAL:
                                reader.Skip(idSize * 2);
                                break;
                            case SUB_ROOT_JNI_LOCAL:
                            case SUB_ROOT_JAVA_FRAME:
                            case SUB_ROOT_THREAD_OBJ:
                                reader.Skip(idSize + 8);
                                break;
                            case SUB_ROOT_NATIVE_STACK:
                            case SUB_ROOT_THREAD_BLOCK:
                                reader.Skip(idSize + 4);
                                break;
                            case SUB_CLASS_DUMP:
                                {
                                    long clsId = reader.ReadId();
                                    SkipClassDumpBody(reader, idSize);
                                    ClassMeta cm;
                                    if (buildDominatorGraph && nextNodeIdx < graphNodeCapacity && classById.TryGetValue(clsId, out cm))
                                    {
                                        int ni = nextNodeIdx;
                                        nodeObjIds[ni] = clsId;
                                        if (idMap.TryAdd(clsId, ni))
                                        {
                                            nextNodeIdx++;
                                            nodeClassIdx[ni] = cm.Index;
                                            nodeShallow[ni] = Align8Int(16L + (long)cm.StaticRefFields.Length * 8L);
                                            nodeKind[ni] = NODE_KIND_CLASS;
                                            cm.ClassNodeIdx = ni;
                                        }
                                    }
                                }
                                break;
                            case SUB_INSTANCE_DUMP:
                                {
                                    long objId;
                                    long clsId;
                                    int numBytes;
                                    reader.ReadInstanceHeader(out objId, out clsId, out numBytes);

                                    ClassMeta cm;
                                    if (lastInstCm != null && clsId == lastInstClsId) cm = lastInstCm;
                                    else if (classById.TryGetValue(clsId, out cm)) { lastInstClsId = clsId; lastInstCm = cm; }
                                    int shallow = Align8Int(12L + numBytes);
                                    int ni = -1;
                                    if (buildDominatorGraph && cm != null && nextNodeIdx < graphNodeCapacity)
                                    {
                                        nodeObjIds[nextNodeIdx] = objId;
                                        if (idMap.TryAdd(objId, nextNodeIdx))
                                        {
                                            ni = nextNodeIdx++;
                                            nodeClassIdx[ni] = cm.Index;
                                            nodeShallow[ni] = shallow;
                                            nodeKind[ni] = NODE_KIND_INSTANCE;
                                        }
                                    }

                                    // Inspect special classes directly in Pass 2A using O(1) precomputed flags
                                    byte spKind = cm != null ? cm.SpecialKind : SPECIAL_NONE;
                                    if (spKind == SPECIAL_HTTP_SESSION)
                                    {
                                        httpSessionCount++;
                                        if (httpSessionIds.Count < 100000) httpSessionIds.Add(objId);
                                        reader.Skip(numBytes);
                                    }
                                    else
                                    {
                                        bool needPayload = false;
                                        if (spKind != SPECIAL_NONE)
                                        {
                                            if (spKind == SPECIAL_STRING)
                                                needPayload = names.ShouldInspectString(objId);
                                            else if (spKind == SPECIAL_HASH_MAP_NODE || spKind == SPECIAL_CHM_NODE)
                                                needPayload = (sampledMapNodes.Count < 60000);
                                            else
                                            {
                                                needPayload = true;
                                                if (spKind == SPECIAL_THREAD && unseenPass1Threads != null && unseenPass1Threads.Count > 0)
                                                    unseenPass1Threads.Remove(objId);
                                            }
                                        }
                                        else if (cm != null && unseenPass1Threads != null && unseenPass1Threads.Count > 0 &&
                                                 objId >= minThreadObjId && objId <= maxThreadObjId &&
                                                 unseenPass1Threads.Remove(objId))
                                        {
                                            needPayload = true;
                                        }

                                        if (needPayload && numBytes > 0)
                                        {
                                            if (scratchBuf.Length < numBytes) scratchBuf = new byte[Math.Max(numBytes, scratchBuf.Length * 2)];
                                            reader.ReadBytesInto(scratchBuf, numBytes);

                                            InspectSpecialInstance(
                                                objId, ni, cm, spKind, scratchBuf, numBytes, idSize,
                                                threadsByObjId, moduleClToModuleId, moduleObjs, moduleIdentToNameStrId,
                                                names, threadLocalMapToTableId, tlEntryKeyVal,
                                                collections, sampledMapNodes,
                                                ref directBufferTotalCap);
                                        }
                                        else
                                        {
                                            reader.Skip(numBytes);
                                        }
                                    }
                                }
                                break;
                            case SUB_OBJ_ARRAY_DUMP:
                                {
                                    long arrId;
                                    int numElems;
                                    long arrClsId;
                                    reader.ReadObjArrayHeader(out arrId, out numElems, out arrClsId);

                                    ClassMeta cm;
                                    if (lastArrCm != null && arrClsId == lastArrClsId) cm = lastArrCm;
                                    else if (classById.TryGetValue(arrClsId, out cm)) { lastArrClsId = arrClsId; lastArrCm = cm; }
                                    if (buildDominatorGraph && cm != null && nextNodeIdx < graphNodeCapacity)
                                    {
                                        int ni = nextNodeIdx;
                                        nodeObjIds[ni] = arrId;
                                        if (idMap.TryAdd(arrId, ni))
                                        {
                                            nextNodeIdx++;
                                            nodeClassIdx[ni] = cm.Index;
                                            nodeShallow[ni] = Align8Int(16L + (long)numElems * 4L);
                                            nodeKind[ni] = NODE_KIND_OBJ_ARRAY;
                                        }
                                    }

                                    byte arrSp = cm != null ? cm.ArraySpecialKind : ARR_SPECIAL_NONE;
                                    bool isTlEntryArray = (arrSp == ARR_SPECIAL_TL_ENTRY);
                                    bool isMapOrObjArray = (numElems >= 64 && arrSp == ARR_SPECIAL_MAP_OR_OBJ);
                                    // A CopyOnWriteArrayList / ArrayDeque read earlier may be waiting for this length.
                                    if (collections.HasPending) collections.OnObjectArray(arrId, numElems);

                                    if (isTlEntryArray)
                                    {
                                        long[] elems = new long[numElems];
                                        for (int i = 0; i < numElems; i++) elems[i] = reader.ReadId();
                                        tlTableElements[arrId] = elems;
                                    }
                                    else if (arrSp == ARR_SPECIAL_CHM_COUNTER_CELLS)
                                    {
                                        // Small (at most one cell per CPU); summed into ConcurrentHashMap sizes.
                                        long[] cells = new long[numElems];
                                        for (int i = 0; i < numElems; i++) cells[i] = reader.ReadId();
                                        collections.CounterCellArrays[arrId] = cells;
                                    }
                                    else if (isMapOrObjArray)
                                    {
                                        arrayLengths[arrId] = numElems;
                                        if (sampledArrayElems.Count < 8000)
                                        {
                                            List<long> sample = new List<long>(24);
                                            for (int i = 0; i < numElems; i++)
                                            {
                                                long eid = reader.ReadId();
                                                if (eid != 0)
                                                {
                                                    sample.Add(eid);
                                                    if (sample.Count == 24)
                                                    {
                                                        int rem = numElems - i - 1;
                                                        if (rem > 0) reader.Skip((long)rem * idSize);
                                                        break;
                                                    }
                                                }
                                            }
                                            sampledArrayElems[arrId] = sample.ToArray();
                                        }
                                        else
                                        {
                                            reader.Skip((long)numElems * idSize);
                                        }
                                    }
                                    else
                                    {
                                        if (numElems > 0 && arrayLengths.Count < 200000) arrayLengths[arrId] = numElems;
                                        reader.Skip((long)numElems * idSize);
                                    }
                                }
                                break;
                            case SUB_PRIM_ARRAY_DUMP:
                                {
                                    long arrId;
                                    int numElems;
                                    byte elemType;
                                    reader.ReadPrimArrayHeader(out arrId, out numElems, out elemType);
                                    int elemSz = GetTypeSize(elemType, idSize);
                                    long dataBytes = (long)numElems * elemSz;
                                    int shallow = Align8Int(16L + dataBytes);

                                    if (buildDominatorGraph && includePrimArraysInGraph)
                                    {
                                        ClassMeta cm = primArrayByType[elemType];
                                        if (nextNodeIdx < graphNodeCapacity)
                                        {
                                            int ni = nextNodeIdx;
                                            nodeObjIds[ni] = arrId;
                                            if (idMap.TryAdd(arrId, ni))
                                            {
                                                nextNodeIdx++;
                                                nodeClassIdx[ni] = cm.Index;
                                                nodeShallow[ni] = shallow;
                                                nodeKind[ni] = NODE_KIND_PRIM_ARRAY;
                                            }
                                        }
                                    }
                                    else if (prunedPrimitives != null && prunedPrimitives.Count < 15000000)
                                    {
                                        prunedPrimitives[arrId] = new PrunedPrimitive { Bytes = shallow, Owner = PrimitiveNoOwner };
                                    }

                                    // Cache byte[] / char[] contents needed to decode module and thread names
                                    if (elemType == TYPE_BYTE && names.ShouldCacheArray(arrId, numElems, false))
                                    {
                                        if (numElems == 0) names.AddEmptyBytes(arrId);
                                        else names.AddBytes(arrId, reader.ReadBytes(numElems));
                                    }
                                    else if (elemType == TYPE_CHAR && names.ShouldCacheArray(arrId, numElems, true))
                                    {
                                        if (numElems == 0)
                                        {
                                            names.AddEmptyChars(arrId);
                                        }
                                        else
                                        {
                                            byte[] raw = reader.ReadBytes(numElems * 2);
                                            char[] ch = new char[numElems];
                                            for (int i = 0; i < numElems; i++)
                                                ch[i] = (char)((raw[i * 2] << 8) | raw[i * 2 + 1]);
                                            names.AddChars(arrId, ch);
                                        }
                                    }
                                    else
                                    {
                                        reader.Skip(dataBytes);
                                    }
                                }
                                break;
                            default:
                                if (endPos > reader.Position) reader.Skip(endPos - reader.Position);
                                break;
                        }
                    }
                }
            }

            int nodeCount = nextNodeIdx - 1; // Valid nodes are 1..nodeCount
            result.DirectBufferTotalCapacityBytes = directBufferTotalCap;
            result.HttpSessionCount = httpSessionCount;
            List<CollectionCandidate> collectionCandidates = collections.Finish(result.Warnings);
            collections = null;

            // A String seen before the object naming it (Module / Thread) may have been dropped
            // once the general caches were full. WAR detection depends on these names, so read
            // just the missing ones in an extra pass, which is skipped when nothing is missing.
            ResolveMissingNames(filePath, idSize, classById, names, moduleClToModuleId, moduleObjs,
                moduleIdentToNameStrId, threadsByObjId);

            // Resolve ModuleClassLoader names (e.g. "deployment.order-app.war") and thread names
            Dictionary<long, string> classLoaderNames = new Dictionary<long, string>(256);
            classLoaderNames[0] = "Bootstrap";
            HashSet<string> detectedWarSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int unresolvedModuleLoaders = 0;

            foreach (KeyValuePair<long, long> kv in moduleClToModuleId)
            {
                long clObjId = kv.Key;
                long modObjId = kv.Value;
                string modName = null;
                ModuleObjInfo mi;
                if (moduleObjs.TryGetValue(modObjId, out mi))
                {
                    modName = names.Decode(mi.NameStrId);
                    if (string.IsNullOrEmpty(modName) && mi.IdentifierObjId != 0)
                    {
                        long idStrId;
                        if (moduleIdentToNameStrId.TryGetValue(mi.IdentifierObjId, out idStrId))
                            modName = names.Decode(idStrId);
                    }
                }
                if (string.IsNullOrEmpty(modName))
                {
                    unresolvedModuleLoaders++;
                    continue;
                }
                classLoaderNames[clObjId] = modName;
                if (modName.StartsWith("deployment.", StringComparison.OrdinalIgnoreCase))
                {
                    string w = modName.Substring("deployment.".Length);
                    int colon = w.IndexOf(':');
                    if (colon > 0) w = w.Substring(0, colon);
                    detectedWarSet.Add(w);
                }
            }

            // Only names of threads holding ThreadLocals feed a diagnosis (worker-thread
            // detection); other threads just show "Thread#0x..." in GC root paths.
            int unresolvedThreads = 0;
            foreach (ThreadRecord tr in threadsByObjId.Values)
            {
                tr.ResolvedName = names.Decode(tr.NameStrId);
                if (string.IsNullOrEmpty(tr.ResolvedName))
                {
                    tr.ResolvedName = "Thread#0x" + tr.ThreadObjId.ToString("X");
                    if (tr.NameStrId != 0 && tr.ThreadLocalsId != 0) unresolvedThreads++;
                }
            }
            if (unresolvedModuleLoaders > 0 || unresolvedThreads > 0)
            {
                string capNote = names.Capped ? " (名前解決用キャッシュの上限に到達)" : "";
                if (unresolvedThreads == 0)
                    result.Warnings.Add(string.Format(
                        "モジュール名を解決できない ModuleClassLoader が {0:N0} 件ありました{1}。WAR の自動判別と ClassLoader 重複検出が不完全な可能性があります。",
                        unresolvedModuleLoaders, capNote));
                else if (unresolvedModuleLoaders == 0)
                    result.Warnings.Add(string.Format(
                        "スレッド名を解決できない ThreadLocal 保持スレッドが {0:N0} 件ありました{1}。ThreadLocal 診断のワーカースレッド判定が不完全な可能性があります。",
                        unresolvedThreads, capNote));
                else
                    result.Warnings.Add(string.Format(
                        "モジュール名を解決できない ModuleClassLoader が {0:N0} 件、スレッド名を解決できない ThreadLocal 保持スレッドが {1:N0} 件ありました{2}。WAR の自動判別・ClassLoader 重複検出・ワーカースレッド判定が不完全な可能性があります。",
                        unresolvedModuleLoaders, unresolvedThreads, capNote));
            }

            // Free string decoding caches before graph construction
            names.Clear();

            // Assign ClassLoader names and Layer classifications to all classes
            for (int i = 0; i < classList.Count; i++)
            {
                ClassMeta cm = classList[i];
                string clName;
                if (cm.ClassLoaderId == 0)
                {
                    clName = "Bootstrap";
                }
                else if (classLoaderNames.TryGetValue(cm.ClassLoaderId, out clName))
                {
                    // resolved via ModuleClassLoader
                }
                else
                {
                    // Check the class of the classLoader object itself if available
                    if (buildDominatorGraph)
                    {
                        int clNode = idMap.Lookup(cm.ClassLoaderId);
                        if (clNode > 0)
                        {
                            string clCls = classList[nodeClassIdx[clNode]].FormattedName;
                            clName = clCls + "@0x" + cm.ClassLoaderId.ToString("X");
                            classLoaderNames[cm.ClassLoaderId] = clName;
                        }
                        else
                        {
                            clName = "ClassLoader@0x" + cm.ClassLoaderId.ToString("X");
                        }
                    }
                    else
                    {
                        clName = "ClassLoader@0x" + cm.ClassLoaderId.ToString("X");
                    }
                }
                cm.ClassLoaderName = clName;
                cm.Layer = ClassClassifier.ClassifyLayer(cm.FormattedName, clName, _opts);
            }

            result.DetectedWars.AddRange(detectedWarSet);
            result.DetectedWars.Sort(StringComparer.OrdinalIgnoreCase);

            // =================================================================
            // PASS 2B: Extract Outgoing Edges -> Dominator Tree -> GC Root Paths
            // =================================================================
            PagedLongArray retainedBytes = null;
            PagedIntArray idom = null;
            PagedIntArray outOffsets = null;
            PagedIntArray outTargets = null;
            PagedUShortArray outFieldIdx = null;
            Dictionary<int, GcRootRecord> nodeToRoot = null;
            int reachableCount = 0;

            Dictionary<string, long> layerRetainedMap = null;
            Dictionary<string, long> pkgRetainedMap = null;
            if (buildDominatorGraph && nodeCount > 0)
            {
                // First collect edges in CSR format:
                // We stream Pass 2B collecting (fromNode, toNode, fieldIdx) or directly counting out-degrees + building!
                // Using PagedIntList for (src, dst) + PagedUShortList for fieldIdx avoids a 3rd file pass!
                PagedIntList edgeSrc = new PagedIntList();
                PagedIntList edgeDst = new PagedIntList();
                PagedUShortList edgeFld = new PagedUShortList();
                PagedIntArray outDeg = new PagedIntArray(nodeCount + 1);

                // Super-root edges to all GC roots
                nodeToRoot = new Dictionary<int, GcRootRecord>(gcRoots.Count);
                HashSet<int> rootNodesAdded = new HashSet<int>();
                for (int i = 0; i < gcRoots.Count; i++)
                {
                    GcRootRecord gr = gcRoots[i];
                    int ni = idMap.Lookup(gr.ObjectId);
                    if (ni > 0)
                    {
                        if (!nodeToRoot.ContainsKey(ni)) nodeToRoot[ni] = gr;
                        if (rootNodesAdded.Add(ni))
                        {
                            edgeSrc.Add(0);
                            edgeDst.Add(ni);
                            edgeFld.Add(FIELD_IDX_UNKNOWN);
                            outDeg[0]++;
                        }
                    }
                    else
                    {
                        NotePrunedPrimitiveReference(prunedPrimitives, gr.ObjectId, 0);
                    }
                }

                // Also add Bootstrap-loaded classes as roots if they were not listed in ROOT_STICKY_CLASS
                for (int i = 0; i < classList.Count; i++)
                {
                    ClassMeta cm = classList[i];
                    if (cm.ClassObjectId > 0 && cm.ClassLoaderId == 0)
                    {
                        int ni = idMap.Lookup(cm.ClassObjectId);
                        if (ni > 0 && rootNodesAdded.Add(ni))
                        {
                            if (!nodeToRoot.ContainsKey(ni))
                                nodeToRoot[ni] = new GcRootRecord { ObjectId = cm.ClassObjectId, RootType = SUB_ROOT_STICKY_CLASS };
                            edgeSrc.Add(0);
                            edgeDst.Add(ni);
                            edgeFld.Add(FIELD_IDX_UNKNOWN);
                            outDeg[0]++;
                        }
                    }
                }

                // Add static field edges from CLASS_DUMP metadata we already have in memory
                for (int i = 0; i < classList.Count; i++)
                {
                    ClassMeta cm = classList[i];
                    if (cm.ClassObjectId <= 0) continue;
                    int clsNode = idMap.Lookup(cm.ClassObjectId);
                    if (clsNode <= 0) continue;

                    // Class <-> ClassLoader: a class keeps its loader alive, and a loader keeps
                    // every class it defined alive (labelled separately in GC Root paths).
                    if (cm.ClassLoaderId != 0)
                    {
                        int clNode = idMap.Lookup(cm.ClassLoaderId);
                        if (clNode > 0)
                        {
                            edgeSrc.Add(clsNode);
                            edgeDst.Add(clNode);
                            edgeFld.Add(FIELD_IDX_CLASS_TO_LOADER);
                            outDeg[clsNode]++;

                            edgeSrc.Add(clNode);
                            edgeDst.Add(clsNode);
                            edgeFld.Add(FIELD_IDX_LOADER_TO_CLASS);
                            outDeg[clNode]++;
                        }
                    }

                    for (int s = 0; s < cm.StaticRefFields.Length; s++)
                    {
                        long targetId = cm.StaticRefFields[s].RefId;
                        if (targetId == 0) continue;
                        int targetNode = idMap.Lookup(targetId);
                        if (targetNode > 0)
                        {
                            edgeSrc.Add(clsNode);
                            edgeDst.Add(targetNode);
                            edgeFld.Add((ushort)(s < 65000 ? s : FIELD_IDX_UNKNOWN));
                            outDeg[clsNode]++;
                        }
                        else if (targetNode < 0)
                        {
                            NotePrunedPrimitiveReference(prunedPrimitives, targetId, clsNode);
                        }
                    }
                }

                // Stream Pass 2B over INSTANCE_DUMP and OBJ_ARRAY_DUMP to collect object references
                using (Stream rawStream = OpenInputStream(filePath))
                using (HprofBinaryReader reader = new HprofBinaryReader(rawStream, 1 << 20))
                {
                    reader.ReadNullTerminatedAscii();
                    reader.IdSize = reader.ReadInt32();
                    reader.ReadUInt32();
                    reader.ReadUInt32();

                    // Pass 2A numbered the graph nodes in file order, so the object being read
                    // is normally node seqNode. The stored object ID confirms it; anything else
                    // (duplicate IDs, objects without a node) falls back to the hash lookup.
                    int seqNode = 1;
                    long lastInstClsId = 0, lastArrClsId = 0;
                    ClassMeta lastInstCm = null, lastArrCm = null;
                    bool isId64 = (idSize == 8);
                    byte tag;
                    while (reader.TryReadByte(out tag))
                    {
                        reader.ReadUInt32();
                        long recLen = (long)reader.ReadUInt32();
                        if (tag != TAG_HEAP_DUMP && tag != TAG_HEAP_DUMP_SEGMENT)
                        {
                            reader.Skip(recLen);
                            continue;
                        }

                        long endPos = reader.Position + recLen;
                        while (reader.Position < endPos)
                        {
                            byte subTag = reader.ReadByte();
                            switch (subTag)
                            {
                                case SUB_ROOT_UNKNOWN:
                                case SUB_ROOT_STICKY_CLASS:
                                case SUB_ROOT_MONITOR_USED:
                                    reader.Skip(idSize);
                                    break;
                                case SUB_ROOT_JNI_GLOBAL:
                                    reader.Skip(idSize * 2);
                                    break;
                                case SUB_ROOT_JNI_LOCAL:
                                case SUB_ROOT_JAVA_FRAME:
                                case SUB_ROOT_THREAD_OBJ:
                                    reader.Skip(idSize + 8);
                                    break;
                                case SUB_ROOT_NATIVE_STACK:
                                case SUB_ROOT_THREAD_BLOCK:
                                    reader.Skip(idSize + 4);
                                    break;
                                case SUB_CLASS_DUMP:
                                    {
                                        long clsObjId = reader.ReadId();
                                        SkipClassDumpBody(reader, idSize);
                                        if (seqNode < nextNodeIdx && nodeObjIds[seqNode] == clsObjId) seqNode++;
                                    }
                                    break;
                                case SUB_INSTANCE_DUMP:
                                    {
                                        long objId;
                                        long clsId;
                                        int numBytes;
                                        reader.ReadInstanceHeader(out objId, out clsId, out numBytes);

                                        ClassMeta cm;
                                        if (lastInstCm != null && clsId == lastInstClsId) cm = lastInstCm;
                                        else if (classById.TryGetValue(clsId, out cm)) { lastInstClsId = clsId; lastInstCm = cm; }
                                        if (cm != null)
                                        {
                                            int srcNode;
                                            if (seqNode < nextNodeIdx && nodeObjIds[seqNode] == objId) srcNode = seqNode++;
                                            else srcNode = idMap.Lookup(objId);
                                            if (srcNode > 0 && cm.ClassLoaderId != 0)
                                            {
                                                int clsNode = cm.ClassNodeIdx;
                                                if (clsNode > 0 && clsNode != srcNode)
                                                {
                                                    edgeSrc.Add(srcNode);
                                                    edgeDst.Add(clsNode);
                                                    edgeFld.Add(FIELD_IDX_CLASS);
                                                    outDeg[srcNode]++;
                                                }
                                            }
                                            if (srcNode > 0 && cm.RefFieldOffsets.Length > 0 && numBytes > 0)
                                            {
                                                if (scratchBuf.Length < numBytes) scratchBuf = new byte[Math.Max(numBytes, scratchBuf.Length * 2)];
                                                reader.ReadBytesInto(scratchBuf, numBytes);

                                                int[] offsets = cm.RefFieldOffsets;
                                                int nonStrongIdx = cm.NonStrongReferentFieldIndex;
                                                int addedEdges = 0;
                                                if (isId64)
                                                {
                                                    for (int f = 0; f < offsets.Length; f++)
                                                    {
                                                        if (f == nonStrongIdx) continue;
                                                        int off = offsets[f];
                                                        if (off + 8 > numBytes) continue;
                                                        long refId = ReadId64FromBuffer(scratchBuf, off);
                                                        if (refId == 0) continue;

                                                        int dstNode = idMap.Lookup(refId);
                                                        if (dstNode > 0 && dstNode != srcNode)
                                                        {
                                                            edgeSrc.Add(srcNode);
                                                            edgeDst.Add(dstNode);
                                                            edgeFld.Add((ushort)(f < 65000 ? f : FIELD_IDX_UNKNOWN));
                                                            addedEdges++;
                                                        }
                                                        else if (dstNode < 0)
                                                        {
                                                            NotePrunedPrimitiveReference(prunedPrimitives, refId, srcNode);
                                                        }
                                                    }
                                                }
                                                else
                                                {
                                                    for (int f = 0; f < offsets.Length; f++)
                                                    {
                                                        if (f == nonStrongIdx) continue;
                                                        int off = offsets[f];
                                                        if (off + idSize > numBytes) continue;
                                                        long refId = ReadIdFromBuffer(scratchBuf, off, idSize);
                                                        if (refId == 0) continue;

                                                        int dstNode = idMap.Lookup(refId);
                                                        if (dstNode > 0 && dstNode != srcNode)
                                                        {
                                                            edgeSrc.Add(srcNode);
                                                            edgeDst.Add(dstNode);
                                                            edgeFld.Add((ushort)(f < 65000 ? f : FIELD_IDX_UNKNOWN));
                                                            addedEdges++;
                                                        }
                                                        else if (dstNode < 0)
                                                        {
                                                            NotePrunedPrimitiveReference(prunedPrimitives, refId, srcNode);
                                                        }
                                                    }
                                                }
                                                if (addedEdges > 0) outDeg[srcNode] += addedEdges;
                                            }
                                            else
                                            {
                                                reader.Skip(numBytes);
                                            }
                                        }
                                        else
                                        {
                                            reader.Skip(numBytes);
                                        }
                                    }
                                    break;
                                case SUB_OBJ_ARRAY_DUMP:
                                    {
                                        long arrId;
                                        int numElems;
                                        long arrClsId;
                                        reader.ReadObjArrayHeader(out arrId, out numElems, out arrClsId);

                                        int srcNode;
                                        if (seqNode < nextNodeIdx && nodeObjIds[seqNode] == arrId) srcNode = seqNode++;
                                        else srcNode = idMap.Lookup(arrId);
                                        ClassMeta arrCm;
                                        if (lastArrCm != null && arrClsId == lastArrClsId) arrCm = lastArrCm;
                                        else if (classById.TryGetValue(arrClsId, out arrCm)) { lastArrClsId = arrClsId; lastArrCm = arrCm; }
                                        if (srcNode > 0 && arrCm != null && arrCm.ClassLoaderId != 0)
                                        {
                                            int arrClsNode = arrCm.ClassNodeIdx;
                                            if (arrClsNode > 0 && arrClsNode != srcNode)
                                            {
                                                edgeSrc.Add(srcNode);
                                                edgeDst.Add(arrClsNode);
                                                edgeFld.Add(FIELD_IDX_CLASS);
                                                outDeg[srcNode]++;
                                            }
                                        }
                                        if (srcNode > 0 && numElems > 0)
                                        {
                                            int chunkMaxElems = scratchBuf.Length / idSize;
                                            int elemIdx = 0;
                                            int addedEdges = 0;
                                            while (elemIdx < numElems)
                                            {
                                                int batch = numElems - elemIdx;
                                                if (batch > chunkMaxElems) batch = chunkMaxElems;
                                                int byteLen = batch * idSize;
                                                reader.ReadBytesInto(scratchBuf, byteLen);
                                                if (isId64)
                                                {
                                                    for (int b = 0, off = 0; b < batch; b++, off += 8, elemIdx++)
                                                    {
                                                        long refId = ReadId64FromBuffer(scratchBuf, off);
                                                        if (refId == 0) continue;
                                                        int dstNode = idMap.Lookup(refId);
                                                        if (dstNode > 0 && dstNode != srcNode)
                                                        {
                                                            edgeSrc.Add(srcNode);
                                                            edgeDst.Add(dstNode);
                                                            edgeFld.Add((ushort)(elemIdx < 65000 ? elemIdx : FIELD_IDX_ARRAY_ELEMENT_OVERFLOW));
                                                            addedEdges++;
                                                        }
                                                        else if (dstNode < 0)
                                                        {
                                                            NotePrunedPrimitiveReference(prunedPrimitives, refId, srcNode);
                                                        }
                                                    }
                                                }
                                                else
                                                {
                                                    for (int b = 0, off = 0; b < batch; b++, off += idSize, elemIdx++)
                                                    {
                                                        long refId = ReadIdFromBuffer(scratchBuf, off, idSize);
                                                        if (refId == 0) continue;
                                                        int dstNode = idMap.Lookup(refId);
                                                        if (dstNode > 0 && dstNode != srcNode)
                                                        {
                                                            edgeSrc.Add(srcNode);
                                                            edgeDst.Add(dstNode);
                                                            edgeFld.Add((ushort)(elemIdx < 65000 ? elemIdx : FIELD_IDX_ARRAY_ELEMENT_OVERFLOW));
                                                            addedEdges++;
                                                        }
                                                        else if (dstNode < 0)
                                                        {
                                                            NotePrunedPrimitiveReference(prunedPrimitives, refId, srcNode);
                                                        }
                                                    }
                                                }
                                            }
                                            if (addedEdges > 0) outDeg[srcNode] += addedEdges;
                                        }
                                        else
                                        {
                                            reader.Skip((long)numElems * idSize);
                                        }
                                    }
                                    break;
                                case SUB_PRIM_ARRAY_DUMP:
                                    {
                                        long primId;
                                        int numElems;
                                        byte elemType;
                                        reader.ReadPrimArrayHeader(out primId, out numElems, out elemType);
                                        reader.Skip((long)numElems * GetTypeSize(elemType, idSize));
                                        if (seqNode < nextNodeIdx && nodeObjIds[seqNode] == primId) seqNode++;
                                    }
                                    break;
                                default:
                                    if (endPos > reader.Position) reader.Skip(endPos - reader.Position);
                                    break;
                            }
                        }
                    }
                }

                // Fold a primitive array only when all strong edges point to it from
                // the same owner. A second distinct owner (including a static/array
                // reference) invalidates attribution. Direct roots are accounted separately.
                // Keep ownership intact when an owner has too many arrays for its 32-bit
                // node weight: count such leaves for reachability, but report retained as
                // approximate instead of allowing a wrapped negative weight.
                List<KeyValuePair<int, int>> unfoldedOwnedPrimitives = null;
                if (prunedPrimitives != null)
                {
                    foreach (PrunedPrimitive entry in prunedPrimitives.Values)
                    {
                        if (entry.Owner <= 0) continue;
                        if ((long)nodeShallow[entry.Owner] + entry.Bytes <= int.MaxValue)
                        {
                            nodeShallow[entry.Owner] += entry.Bytes;
                        }
                        else
                        {
                            if (unfoldedOwnedPrimitives == null) unfoldedOwnedPrimitives = new List<KeyValuePair<int, int>>();
                            unfoldedOwnedPrimitives.Add(new KeyValuePair<int, int>(entry.Owner, entry.Bytes));
                        }
                    }
                }

                // Pack CSR outgoing adjacency lists (chunk-wise over aligned edge buffers)
                int totalEdges = edgeSrc.Count;
                outOffsets = new PagedIntArray(nodeCount + 2);
                int runOff = 0;
                for (int i = 0; i <= nodeCount; i++)
                {
                    outOffsets[i] = runOff;
                    runOff += outDeg[i];
                }
                outOffsets[nodeCount + 1] = runOff;

                outTargets = new PagedIntArray(Math.Max(1, totalEdges));
                outFieldIdx = new PagedUShortArray(Math.Max(1, totalEdges));
                PagedIntArray writeCursor = new PagedIntArray(nodeCount + 1);
                for (int i = 0; i <= nodeCount; i++) writeCursor[i] = outOffsets[i];

                int edgeChunkCount = edgeSrc.Chunks.Count;
                if (nodeCount + 1 <= PagedIntArray.ChunkSize &&
                    totalEdges <= PagedIntArray.ChunkSize &&
                    totalEdges <= PagedUShortArray.ChunkSize)
                {
                    int[] wCur = writeCursor.Chunks[0];
                    int[] dstArr = outTargets.Chunks[0];
                    ushort[] fldArr = outFieldIdx.Chunks[0];
                    int remaining = totalEdges;
                    for (int c = 0; c < edgeChunkCount && remaining > 0; c++)
                    {
                        int[] srcChunk = edgeSrc.Chunks[c];
                        int[] dstChunk = edgeDst.Chunks[c];
                        ushort[] fldChunk = edgeFld.Chunks[c];
                        int len = remaining < PagedIntList.ChunkSize ? remaining : PagedIntList.ChunkSize;
                        for (int i = 0; i < len; i++)
                        {
                            int s = srcChunk[i];
                            int pos = wCur[s]++;
                            dstArr[pos] = dstChunk[i];
                            fldArr[pos] = fldChunk[i];
                        }
                        remaining -= len;
                    }
                }
                else
                {
                    int remaining = totalEdges;
                    for (int c = 0; c < edgeChunkCount && remaining > 0; c++)
                    {
                        int[] srcChunk = edgeSrc.Chunks[c];
                        int[] dstChunk = edgeDst.Chunks[c];
                        ushort[] fldChunk = edgeFld.Chunks[c];
                        int len = remaining < PagedIntList.ChunkSize ? remaining : PagedIntList.ChunkSize;
                        for (int i = 0; i < len; i++)
                        {
                            int s = srcChunk[i];
                            int pos = writeCursor[s];
                            outTargets[pos] = dstChunk[i];
                            outFieldIdx[pos] = fldChunk[i];
                            writeCursor[s] = pos + 1;
                        }
                        remaining -= len;
                    }
                }

                // Release temporary edge lists immediately
                edgeSrc = null;
                edgeDst = null;
                edgeFld = null;
                outDeg = null;
                writeCursor = null;

                // =============================================================
                // Compute Iterative Lengauer-Tarjan Dominator Tree
                // =============================================================
                ComputeDominatorTree(
                    nodeCount, outOffsets, outTargets, nodeShallow,
                    out idom, out retainedBytes, out reachableCount);

                // Compute reachable/unreachable totals
                long reachBytes = 0;
                long unreachObjs = 0;
                long unreachBytes = 0;
                for (int i = 1; i <= nodeCount; i++)
                {
                    if (idom[i] >= 0)
                        reachBytes += nodeShallow[i];
                    else
                    {
                        unreachObjs++;
                        unreachBytes += nodeShallow[i];
                    }
                }
                long reachableObjects = reachableCount;
                if (prunedPrimitives != null)
                {
                    long ambiguous = primArrayDumpCount - prunedPrimitives.Count;
                    long sharedBytes = 0;
                    foreach (PrunedPrimitive entry in prunedPrimitives.Values)
                    {
                        if (entry.Owner == 0)
                        {
                            reachableObjects++;
                            reachBytes += entry.Bytes;
                        }
                        else if (entry.Owner == PrimitiveNoOwner)
                        {
                            unreachObjs++;
                            unreachBytes += entry.Bytes;
                        }
                        else if (entry.Owner == PrimitiveShared)
                        {
                            ambiguous++;
                            sharedBytes += entry.Bytes;
                        }
                        else if (idom[entry.Owner] >= 0)
                            reachableObjects++; // Folded bytes are already in nodeShallow.
                        else
                            unreachObjs++;
                    }
                    int unfoldedCount = 0;
                    if (unfoldedOwnedPrimitives != null)
                    {
                        unfoldedCount = unfoldedOwnedPrimitives.Count;
                        foreach (KeyValuePair<int, int> entry in unfoldedOwnedPrimitives)
                        {
                            // These leaves were counted above but not folded into nodeShallow.
                            if (idom[entry.Key] >= 0) reachBytes += entry.Value;
                            else unreachBytes += entry.Value;
                        }
                        unfoldedOwnedPrimitives = null;
                    }
                    if (ambiguous > 0 || unfoldedCount > 0)
                        result.Warnings.Add(string.Format(
                            "Pruned-Leaf-Graph: Retained Size は下限推計です。複数のオブジェクトから参照される、または追跡上限を超えたプリミティブ配列 {0:N0} 件 (判明分 {1:N0} バイト) は、保持元と到達可能量の集計から除外しています。保持元ノードの重みに収まらなかった専有配列 {2:N0} 件は Retained Size にだけ含めていません。正確な保持量が必要な場合は Full モードで解析してください。",
                            ambiguous, sharedBytes, unfoldedCount));
                    prunedPrimitives = null;
                }
                result.ReachableObjects = reachableObjects;
                result.ReachableShallowBytes = reachBytes;
                result.UnreachableObjects = unreachObjs;
                result.UnreachableShallowBytes = unreachBytes;
                // In Pruned mode the known-reachable bytes can be only a lower bound; do
                // not inflate retained percentages by dividing by an incomplete denominator.
                long retainedHeapReference = includePrimArraysInGraph && reachBytes > 0 ? reachBytes : totalShallow;

                // Build dominator-tree child linked lists ONCE and share across exact retained-size DFS & Top Dominator suspects
                PagedIntArray domHead = new PagedIntArray(nodeCount + 1);
                PagedIntArray domNext = new PagedIntArray(nodeCount + 1);
                for (int v = 1; v <= nodeCount; v++)
                {
                    int p = idom[v];
                    if (p >= 0)
                    {
                        domNext[v] = domHead[p];
                        domHead[p] = v;
                    }
                }

                // Compute class, class-loader, layer, and package retained sizes over the selected graph.
                Dictionary<long, long> clRetainedMap;
                ComputeExactClassAndLoaderRetainedSizes(
                    domHead, domNext, retainedBytes, nodeClassIdx, classList,
                    out clRetainedMap,
                    out layerRetainedMap,
                    out pkgRetainedMap);

                // One multi-source BFS from every GC root gives each reachable object a
                // shortest root path. It replaces a reverse BFS per query, which stopped at
                // 200,000 visited nodes and could not get past a class with many instances
                // (e.g. the static field of a WAR class), reporting "path not found".
                GcRootPathFinder paths = GcRootPathFinder.Build(
                    nodeCount, reachableCount, outOffsets, outTargets, outFieldIdx,
                    nodeObjIds, nodeClassIdx, classList, nodeToRoot, threadsBySerial,
                    _opts.MaxGcRootPathDepth > 0 ? _opts.MaxGcRootPathDepth : 25);

                // =============================================================
                // Extract Top Dominator Suspects + Accumulation Points + GC Root Paths
                // =============================================================
                BuildTopDominatorSuspects(
                    result, nodeCount, idom, domHead, domNext, retainedBytes, nodeObjIds, nodeClassIdx, nodeShallow,
                    paths, classList, retainedHeapReference);
                domHead = null;
                domNext = null;

                // Build ClassLoader Diagnostics (WAR attribution + Duplicate ClassLoader Leak detection)
                BuildClassLoaderDiagnostics(
                    result, classList, classLoaderNames, clRetainedMap, idMap, idom, nodeClassIdx,
                    paths, retainedHeapReference);

                // Build Static Field Holders
                BuildStaticHolderDiagnostics(
                    result, classList, idMap, idom, retainedBytes, nodeShallow, nodeClassIdx,
                    retainedHeapReference);

                // Build Oversized Collections
                BuildCollectionDiagnostics(
                    result, collectionCandidates, arrayLengths, sampledArrayElems, sampledMapNodes,
                    idMap, idom, retainedBytes, nodeClassIdx, paths, classList, retainedHeapReference);

                // Build ThreadLocal Diagnostics
                BuildThreadLocalDiagnostics(
                    result, threadsByObjId, threadLocalMapToTableId, tlTableElements, tlEntryKeyVal,
                    idMap, idom, retainedBytes, nodeShallow, nodeClassIdx, classList);

                // Populate sample GC root paths for top classes (for cross-referencing with time-series histogram!)
                PopulateClassSampleGcRoots(
                    result, nodeCount, idom, retainedBytes, nodeShallow, nodeClassIdx, nodeKind, paths, classList);
                paths = null;

                // HTTP Session total retained bytes
                long sessRet = 0;
                for (int i = 0; i < httpSessionIds.Count; i++)
                {
                    int sn = idMap.Lookup(httpSessionIds[i]);
                    if (sn > 0 && idom[sn] >= 0) sessRet += retainedBytes[sn];
                }
                result.HttpSessionTotalRetainedBytes = sessRet;
            }
            else
            {
                // Streaming fallback mode: still produce Static Holders, Collections, ThreadLocals, ClassLoaders!
                BuildStreamingDiagnostics(
                    result, classList, classLoaderNames, collectionCandidates, arrayLengths,
                    threadsByObjId, threadLocalMapToTableId, tlTableElements, tlEntryKeyVal);
            }

            // Build Class Stats, Layer Summaries, Package Summaries, and JBoss EAP 8.1 Resource Diagnostics
            BuildClassAndLayerSummaries(result, classList, totalShallow, layerRetainedMap, pkgRetainedMap);
            BuildJBossResourceDiagnostics(result, classList, directBufferTotalCap);

            sw.Stop();
            result.ParseSeconds = Math.Round(sw.Elapsed.TotalSeconds, 2);
            return result;
        }

        // =====================================================================
        // HPROF Parsing Helpers
        // =====================================================================

        private static ClassMeta GetOrCreateClassMeta(
            long classObjId,
            Dictionary<long, ClassMeta> classById,
            List<ClassMeta> classList,
            Dictionary<long, string> utf8Strings,
            Dictionary<long, long> classIdToNameStrId)
        {
            ClassMeta cm;
            if (classById.TryGetValue(classObjId, out cm)) return cm;

            cm = new ClassMeta();
            cm.Index = classList.Count;
            cm.ClassObjectId = classObjId;
            cm.DeclaredFields = new FieldDef[0];
            cm.StaticRefFields = new StaticFieldVal[0];

            long strId;
            string rn;
            if (classIdToNameStrId.TryGetValue(classObjId, out strId) && utf8Strings.TryGetValue(strId, out rn))
            {
                cm.RawName = rn;
                cm.FormattedName = ClassClassifier.FormatJvmClassName(rn);
            }
            classById[classObjId] = cm;
            classList.Add(cm);
            return cm;
        }

        private static ClassMeta ReadClassDump(
            HprofBinaryReader reader,
            int idSize,
            Dictionary<long, string> utf8Strings,
            Dictionary<long, long> classIdToNameStrId,
            int nextIndex)
        {
            ClassMeta cm = new ClassMeta();
            cm.Index = nextIndex;
            cm.ClassObjectId = reader.ReadId();
            reader.ReadUInt32(); // stackTraceSerial
            cm.SuperClassId = reader.ReadId();
            cm.ClassLoaderId = reader.ReadId();
            reader.ReadId(); // signers
            reader.ReadId(); // protectionDomain
            reader.ReadId(); // reserved1
            reader.ReadId(); // reserved2
            cm.InstanceSize = reader.ReadInt32();

            long strId;
            string rn;
            if (classIdToNameStrId.TryGetValue(cm.ClassObjectId, out strId) && utf8Strings.TryGetValue(strId, out rn))
            {
                cm.RawName = rn;
                cm.FormattedName = ClassClassifier.FormatJvmClassName(rn);
            }

            // Constant pool
            ushort cpCount = reader.ReadUInt16();
            for (int i = 0; i < cpCount; i++)
            {
                reader.ReadUInt16(); // cpIndex
                byte t = reader.ReadByte();
                reader.Skip(GetTypeSize(t, idSize));
            }

            // Static fields
            ushort sfCount = reader.ReadUInt16();
            List<StaticFieldVal> staticRefs = new List<StaticFieldVal>();
            for (int i = 0; i < sfCount; i++)
            {
                long nameId = reader.ReadId();
                byte t = reader.ReadByte();
                if (t == TYPE_OBJECT)
                {
                    long refId = reader.ReadId();
                    if (refId != 0)
                    {
                        string fname;
                        if (!utf8Strings.TryGetValue(nameId, out fname)) fname = "static_" + i;
                        staticRefs.Add(new StaticFieldVal { Name = fname, Type = t, RefId = refId });
                    }
                }
                else
                {
                    reader.Skip(GetTypeSize(t, idSize));
                }
            }
            cm.StaticRefFields = staticRefs.ToArray();

            // Instance field descriptors
            ushort ifCount = reader.ReadUInt16();
            FieldDef[] fields = new FieldDef[ifCount];
            for (int i = 0; i < ifCount; i++)
            {
                long nameId = reader.ReadId();
                byte t = reader.ReadByte();
                string fname;
                if (!utf8Strings.TryGetValue(nameId, out fname)) fname = "field_" + i;
                fields[i] = new FieldDef { Name = fname, Type = t, Size = GetTypeSize(t, idSize) };
            }
            cm.DeclaredFields = fields;
            return cm;
        }

        private static void SkipClassDumpBody(HprofBinaryReader reader, int idSize)
        {
            // stackTrace(4) + 6 IDs + instanceSize(4)
            reader.Skip(4 + idSize * 6 + 4);
            ushort cpCount = reader.ReadUInt16();
            for (int i = 0; i < cpCount; i++)
            {
                reader.ReadUInt16();
                byte t = reader.ReadByte();
                reader.Skip(GetTypeSize(t, idSize));
            }
            ushort sfCount = reader.ReadUInt16();
            for (int i = 0; i < sfCount; i++)
            {
                reader.Skip(idSize);
                byte t = reader.ReadByte();
                reader.Skip(GetTypeSize(t, idSize));
            }
            ushort ifCount = reader.ReadUInt16();
            reader.Skip((long)ifCount * (idSize + 1));
        }

        private const int PrimitiveNoOwner = -1;
        private const int PrimitiveShared = -2;

        private struct PrunedPrimitive
        {
            public int Bytes;
            // 0 means a direct GC root; > 0 is the sole owning graph node.
            public int Owner;
        }

        private static void NotePrunedPrimitiveReference(Dictionary<long, PrunedPrimitive> arrays, long id, int owner)
        {
            PrunedPrimitive entry;
            if (arrays == null || !arrays.TryGetValue(id, out entry) ||
                entry.Owner == 0 || entry.Owner == owner) return;
            // Direct roots are independently live, whether or not anyone else refers to them.
            if (owner == 0 || entry.Owner == PrimitiveNoOwner)
                entry.Owner = owner;
            else if (entry.Owner == PrimitiveShared)
                return;
            else
                entry.Owner = PrimitiveShared;
            arrays[id] = entry;
        }

        private static void ResolveInheritedFields(ClassMeta cm, Dictionary<long, ClassMeta> classById, int idSize)
        {
            if (cm.FieldsResolved) return;
            List<FieldDef> all = new List<FieldDef>();
            List<string> refNames = new List<string>();
            List<int> refOffsets = new List<int>();

            int offset = 0;
            ClassMeta cur = cm;
            int guard = 0;
            while (cur != null && guard < 64)
            {
                guard++;
                if (cur.DeclaredFields != null)
                {
                    for (int i = 0; i < cur.DeclaredFields.Length; i++)
                    {
                        FieldDef fd = cur.DeclaredFields[i];
                        fd.Offset = offset;
                        all.Add(fd);
                        if (fd.Type == TYPE_OBJECT)
                        {
                            if (cur.ClassLoaderId == 0 && cur.FormattedName == "java.lang.ref.Reference" &&
                                fd.Name == "referent" && IsNonStrongReferenceSubclass(cm, classById))
                                cm.NonStrongReferentFieldIndex = refOffsets.Count;
                            refNames.Add(fd.Name);
                            refOffsets.Add(offset);
                        }
                        offset += fd.Size;
                    }
                }
                if (cur.SuperClassId == 0) break;
                ClassMeta sup;
                if (!classById.TryGetValue(cur.SuperClassId, out sup)) break;
                cur = sup;
            }

            cm.AllFields = all.ToArray();
            cm.RefFieldNames = refNames.ToArray();
            cm.RefFieldOffsets = refOffsets.ToArray();
            cm.FieldsResolved = true;
        }

        private static bool IsNonStrongReferenceSubclass(ClassMeta cm, Dictionary<long, ClassMeta> classById)
        {
            ClassMeta cur = cm;
            int guard = 0;
            while (cur != null && guard++ < 64)
            {
                if (cur.ClassLoaderId == 0)
                {
                    string n = cur.FormattedName;
                    if (n == "java.lang.ref.SoftReference" ||
                        n == "java.lang.ref.WeakReference" ||
                        n == "java.lang.ref.PhantomReference")
                        return true;
                    if (n == "java.lang.ref.FinalReference" || n == "java.lang.ref.Finalizer")
                        return false;
                }
                if (cur.SuperClassId == 0) break;
                ClassMeta sup;
                if (!classById.TryGetValue(cur.SuperClassId, out sup)) break;
                cur = sup;
            }
            return false;
        }

        private static void ConfigureCollectionMeta(ClassMeta cm)
        {
            cm.FieldOffSize = -1;
            cm.FieldOffTableOrElements = -1;
            cm.FieldOffMap = -1;
            cm.FieldOffFirst = -1;
            cm.FieldOffHead = -1;
            cm.FieldOffTail = -1;
            cm.FieldOffCounterCells = -1;

            string n = cm.FormattedName;
            if (n == "java.util.HashMap" || n == "java.util.LinkedHashMap" || n == "java.util.WeakHashMap")
            {
                cm.IsCollectionClass = true;
                cm.CollectionKind = 1;
                cm.FieldOffSize = FindFieldOffset(cm, "size", TYPE_INT);
                cm.FieldOffTableOrElements = FindFieldOffset(cm, "table", TYPE_OBJECT);
            }
            else if (n == "java.util.concurrent.ConcurrentHashMap")
            {
                cm.IsCollectionClass = true;
                cm.CollectionKind = 2;
                cm.FieldOffSize = FindFieldOffset(cm, "baseCount", TYPE_LONG);
                cm.FieldOffTableOrElements = FindFieldOffset(cm, "table", TYPE_OBJECT);
                cm.FieldOffCounterCells = FindFieldOffset(cm, "counterCells", TYPE_OBJECT);
            }
            else if (n == "java.util.ArrayList" || n == "java.util.Vector")
            {
                cm.IsCollectionClass = true;
                cm.CollectionKind = 3;
                cm.FieldOffSize = FindFieldOffset(cm, n == "java.util.Vector" ? "elementCount" : "size", TYPE_INT);
                cm.FieldOffTableOrElements = FindFieldOffset(cm, "elementData", TYPE_OBJECT);
            }
            else if (n == "java.util.LinkedList")
            {
                cm.IsCollectionClass = true;
                cm.CollectionKind = 4;
                cm.FieldOffSize = FindFieldOffset(cm, "size", TYPE_INT);
                cm.FieldOffFirst = FindFieldOffset(cm, "first", TYPE_OBJECT);
            }
            else if (n == "java.util.HashSet" || n == "java.util.LinkedHashSet")
            {
                cm.IsCollectionClass = true;
                cm.CollectionKind = 5;
                cm.FieldOffMap = FindFieldOffset(cm, "map", TYPE_OBJECT);
            }
            else if (n == "java.util.Hashtable")
            {
                cm.IsCollectionClass = true;
                cm.CollectionKind = 6;
                cm.FieldOffSize = FindFieldOffset(cm, "count", TYPE_INT);
                cm.FieldOffTableOrElements = FindFieldOffset(cm, "table", TYPE_OBJECT);
            }
            else if (n == "java.util.ArrayDeque")
            {
                cm.IsCollectionClass = true;
                cm.CollectionKind = 7;
                cm.FieldOffTableOrElements = FindFieldOffset(cm, "elements", TYPE_OBJECT);
                cm.FieldOffHead = FindFieldOffset(cm, "head", TYPE_INT);
                cm.FieldOffTail = FindFieldOffset(cm, "tail", TYPE_INT);
            }
            else if (n == "java.util.concurrent.CopyOnWriteArrayList")
            {
                cm.IsCollectionClass = true;
                cm.CollectionKind = 8;
                cm.FieldOffTableOrElements = FindFieldOffset(cm, "array", TYPE_OBJECT);
            }
        }

        private static int FindFieldOffset(ClassMeta cm, string fieldName, byte expectedType)
        {
            if (cm == null || cm.AllFields == null) return -1;
            for (int i = 0; i < cm.AllFields.Length; i++)
            {
                if (cm.AllFields[i].Name == fieldName && (expectedType == 0 || cm.AllFields[i].Type == expectedType))
                    return cm.AllFields[i].Offset;
            }
            return -1;
        }

        private static int FindClassIdx(List<ClassMeta> classList, string formattedName)
        {
            for (int i = 0; i < classList.Count; i++)
            {
                if (classList[i].FormattedName == formattedName) return i;
            }
            return -1;
        }

        private static bool IsSubclassOf(ClassMeta cm, int targetIdx, Dictionary<long, ClassMeta> classById)
        {
            if (targetIdx < 0 || cm == null) return false;
            ClassMeta cur = cm;
            int guard = 0;
            while (cur != null && guard < 32)
            {
                guard++;
                if (cur.Index == targetIdx) return true;
                if (cur.SuperClassId == 0) return false;
                ClassMeta sup;
                if (!classById.TryGetValue(cur.SuperClassId, out sup)) return false;
                cur = sup;
            }
            return false;
        }

        // The single definition of an HTTP session class, shared by the session count
        // (HttpSessionCount) and the HTTP_SESSION diagnostic rows. Previously the diagnostic
        // matched whole packages, so e.g. clustering factories or the per-request
        // io.undertow.servlet.spec.HttpSessionImpl facade (which would double count) were
        // reported as "sessions" while the headline count ignored them.
        private static bool IsHttpSessionClass(ClassMeta cm, int idxUndertowSession)
        {
            if (cm == null) return false;
            if (cm.Index == idxUndertowSession) return true;
            return IsHttpSessionClassName(cm.FormattedName);
        }

        internal static bool IsHttpSessionClassName(string n)
        {
            if (string.IsNullOrEmpty(n)) return false;
            if (n.StartsWith("io.undertow.server.session.", StringComparison.Ordinal))
                return n.IndexOf("SessionImpl", StringComparison.Ordinal) >= 0;
            // WildFly / JBoss EAP distributable (Infinispan) sessions; the package layout
            // differs between versions, so match the session package and a session-type name.
            if (n.StartsWith("org.wildfly.clustering.", StringComparison.Ordinal) &&
                n.IndexOf(".session.", StringComparison.Ordinal) >= 0)
            {
                string simple = n.Substring(n.LastIndexOf('.') + 1);
                return simple.EndsWith("Session", StringComparison.Ordinal) ||
                       simple.IndexOf("SessionImpl", StringComparison.Ordinal) >= 0;
            }
            return false;
        }

        private static void ResolveMissingNames(
            string filePath, int idSize, Dictionary<long, ClassMeta> classById, NameResolutionCache names,
            Dictionary<long, long> moduleClToModuleId, Dictionary<long, ModuleObjInfo> moduleObjs,
            Dictionary<long, long> moduleIdentToNameStrId, Dictionary<long, ThreadRecord> threadsByObjId)
        {
            List<long> missing = new List<long>();
            bool worthAnotherPass = false;
            foreach (long modObjId in moduleClToModuleId.Values)
            {
                ModuleObjInfo mi;
                if (!moduleObjs.TryGetValue(modObjId, out mi) || names.Decode(mi.NameStrId) != null) continue;
                long identName = 0;
                if (mi.IdentifierObjId != 0) moduleIdentToNameStrId.TryGetValue(mi.IdentifierObjId, out identName);
                if (identName != 0 && names.Decode(identName) != null) continue;
                if (mi.NameStrId != 0) { missing.Add(mi.NameStrId); worthAnotherPass = true; }
                if (identName != 0) { missing.Add(identName); worthAnotherPass = true; }
            }
            foreach (ThreadRecord tr in threadsByObjId.Values)
            {
                if (tr.NameStrId == 0 || names.Decode(tr.NameStrId) != null) continue;
                missing.Add(tr.NameStrId);
                // Worker-thread detection matters only for threads that hold ThreadLocals.
                if (tr.ThreadLocalsId != 0) worthAnotherPass = true;
            }
            if (!worthAnotherPass) return;

            foreach (long id in missing) names.WantString(id);
            // Round 1 finds the String objects (and arrays stored after them); round 2 finds
            // value arrays that precede their String in the file.
            for (int round = 0; round < 2; round++)
            {
                int stringsFound = 0;
                using (Stream rawStream = OpenInputStream(filePath))
                using (HprofBinaryReader reader = new HprofBinaryReader(rawStream, 1 << 20))
                {
                    reader.ReadNullTerminatedAscii();
                    reader.IdSize = reader.ReadInt32();
                    reader.ReadUInt32();
                    reader.ReadUInt32();
                    byte tag;
                    while (reader.TryReadByte(out tag))
                    {
                        reader.ReadUInt32();
                        long recLen = (long)reader.ReadUInt32();
                        if (tag != TAG_HEAP_DUMP && tag != TAG_HEAP_DUMP_SEGMENT)
                        {
                            reader.Skip(recLen);
                            continue;
                        }
                        long endPos = reader.Position + recLen;
                        while (reader.Position < endPos)
                        {
                            byte subTag = reader.ReadByte();
                            switch (subTag)
                            {
                                case SUB_ROOT_UNKNOWN:
                                case SUB_ROOT_STICKY_CLASS:
                                case SUB_ROOT_MONITOR_USED:
                                    reader.Skip(idSize);
                                    break;
                                case SUB_ROOT_JNI_GLOBAL:
                                    reader.Skip(idSize * 2);
                                    break;
                                case SUB_ROOT_JNI_LOCAL:
                                case SUB_ROOT_JAVA_FRAME:
                                case SUB_ROOT_THREAD_OBJ:
                                    reader.Skip(idSize + 8);
                                    break;
                                case SUB_ROOT_NATIVE_STACK:
                                case SUB_ROOT_THREAD_BLOCK:
                                    reader.Skip(idSize + 4);
                                    break;
                                case SUB_CLASS_DUMP:
                                    reader.ReadId();
                                    SkipClassDumpBody(reader, idSize);
                                    break;
                                case SUB_INSTANCE_DUMP:
                                    {
                                        long objId;
                                        long clsId;
                                        int numBytes;
                                        reader.ReadInstanceHeader(out objId, out clsId, out numBytes);
                                        ClassMeta cm;
                                        if (numBytes > 0 && numBytes <= 4096 && names.IsWantedString(objId) && !names.HasString(objId) &&
                                            classById.TryGetValue(clsId, out cm) && cm.SpecialKind == SPECIAL_STRING)
                                        {
                                            byte[] payload = reader.ReadBytes(numBytes);
                                            if (cm.SpOff1 >= 0 && cm.SpOff1 + idSize <= numBytes)
                                            {
                                                long arrId = ReadIdFromBuffer(payload, cm.SpOff1, idSize);
                                                byte coder = (cm.SpOff2 >= 0 && cm.SpOff2 < numBytes) ? payload[cm.SpOff2] : (byte)2;
                                                names.AddString(objId, arrId, coder);
                                                stringsFound++;
                                            }
                                        }
                                        else
                                        {
                                            reader.Skip(numBytes);
                                        }
                                    }
                                    break;
                                case SUB_OBJ_ARRAY_DUMP:
                                    {
                                        long arrId;
                                        int numElems;
                                        long arrClsId;
                                        reader.ReadObjArrayHeader(out arrId, out numElems, out arrClsId);
                                        reader.Skip((long)numElems * idSize);
                                    }
                                    break;
                                case SUB_PRIM_ARRAY_DUMP:
                                    {
                                        long arrId;
                                        int numElems;
                                        byte elemType;
                                        reader.ReadPrimArrayHeader(out arrId, out numElems, out elemType);
                                        long dataBytes = (long)numElems * GetTypeSize(elemType, idSize);
                                        if (elemType == TYPE_BYTE && names.IsWantedArray(arrId, numElems))
                                        {
                                            if (numElems == 0) names.AddEmptyBytes(arrId);
                                            else names.AddBytes(arrId, reader.ReadBytes(numElems));
                                        }
                                        else if (elemType == TYPE_CHAR && names.IsWantedArray(arrId, numElems))
                                        {
                                            if (numElems == 0)
                                            {
                                                names.AddEmptyChars(arrId);
                                            }
                                            else
                                            {
                                                byte[] raw = reader.ReadBytes(numElems * 2);
                                                char[] ch = new char[numElems];
                                                for (int i = 0; i < numElems; i++)
                                                    ch[i] = (char)((raw[i * 2] << 8) | raw[i * 2 + 1]);
                                                names.AddChars(arrId, ch);
                                            }
                                        }
                                        else
                                        {
                                            reader.Skip(dataBytes);
                                        }
                                    }
                                    break;
                                default:
                                    if (endPos > reader.Position) reader.Skip(endPos - reader.Position);
                                    break;
                            }
                        }
                    }
                }

                bool allResolved = true;
                foreach (long id in missing)
                {
                    if (names.Decode(id) == null) { allResolved = false; break; }
                }
                if (allResolved || stringsFound == 0) break;
            }
        }

        private static void InspectSpecialInstance(
            long objId, int nodeIdx, ClassMeta cm, byte spKind, byte[] buf, int numBytes, int idSize,
            Dictionary<long, ThreadRecord> threadsByObjId,
            Dictionary<long, long> moduleClToModuleId,
            Dictionary<long, ModuleObjInfo> moduleObjs,
            Dictionary<long, long> moduleIdentToNameStrId,
            NameResolutionCache names,
            Dictionary<long, long> threadLocalMapToTableId,
            Dictionary<long, KeyValuePair<long, long>> tlEntryKeyVal,
            CollectionCandidateCollector collections,
            Dictionary<long, KeyValuePair<long, long>> sampledMapNodes,
            ref long directBufferTotalCap)
        {
            int ci = cm.Index;

            if (spKind == SPECIAL_CHM_COUNTER_CELL)
            {
                if (cm.SpOff1 >= 0 && cm.SpOff1 + 8 <= numBytes)
                    collections.CounterCellValues[objId] = ReadInt64FromBuffer(buf, cm.SpOff1);
                return;
            }

            if (spKind == SPECIAL_STRING)
            {
                int offVal = cm.SpOff1;
                int offCoder = cm.SpOff2;
                if (offVal >= 0 && offVal + idSize <= numBytes)
                {
                    long arrId = ReadIdFromBuffer(buf, offVal, idSize);
                    byte coder = (offCoder >= 0 && offCoder < numBytes) ? buf[offCoder] : (byte)2; // 2 = char[] fallback
                    names.AddString(objId, arrId, coder);
                }
                return;
            }

            if (spKind == SPECIAL_MODULE_CL)
            {
                int offMod = cm.SpOff1;
                if (offMod >= 0 && offMod + idSize <= numBytes)
                {
                    long modId = ReadIdFromBuffer(buf, offMod, idSize);
                    if (modId != 0) moduleClToModuleId[objId] = modId;
                }
                return;
            }

            if (spKind == SPECIAL_MODULE)
            {
                ModuleObjInfo mi = new ModuleObjInfo { ModuleObjId = objId };
                int offName = cm.SpOff1;
                if (offName >= 0 && offName + idSize <= numBytes)
                    mi.NameStrId = ReadIdFromBuffer(buf, offName, idSize);
                int offIdent = cm.SpOff2;
                if (offIdent >= 0 && offIdent + idSize <= numBytes)
                    mi.IdentifierObjId = ReadIdFromBuffer(buf, offIdent, idSize);
                moduleObjs[objId] = mi;
                names.WantString(mi.NameStrId);
                return;
            }

            if (spKind == SPECIAL_MODULE_ID)
            {
                int offName = cm.SpOff1;
                if (offName >= 0 && offName + idSize <= numBytes)
                {
                    long nameStrId = ReadIdFromBuffer(buf, offName, idSize);
                    moduleIdentToNameStrId[objId] = nameStrId;
                    names.WantString(nameStrId);
                }
                return;
            }

            if (spKind == SPECIAL_THREAD || spKind == SPECIAL_NONE)
            {
                ThreadRecord tr;
                if (!threadsByObjId.TryGetValue(objId, out tr))
                {
                    tr = new ThreadRecord { ThreadObjId = objId };
                    threadsByObjId[objId] = tr;
                }
                int offName = spKind == SPECIAL_THREAD ? cm.SpOff1 : FindFieldOffset(cm, "name", TYPE_OBJECT);
                if (offName >= 0 && offName + idSize <= numBytes)
                {
                    tr.NameStrId = ReadIdFromBuffer(buf, offName, idSize);
                    names.WantString(tr.NameStrId);
                }
                int offTl = spKind == SPECIAL_THREAD ? cm.SpOff2 : FindFieldOffset(cm, "threadLocals", TYPE_OBJECT);
                if (offTl >= 0 && offTl + idSize <= numBytes)
                    tr.ThreadLocalsId = ReadIdFromBuffer(buf, offTl, idSize);
                int offCcl = spKind == SPECIAL_THREAD ? cm.SpOff3 : FindFieldOffset(cm, "contextClassLoader", TYPE_OBJECT);
                if (offCcl >= 0 && offCcl + idSize <= numBytes)
                    tr.ContextClassLoaderId = ReadIdFromBuffer(buf, offCcl, idSize);
                return;
            }

            if (spKind == SPECIAL_THREAD_LOCAL_MAP)
            {
                int offTbl = cm.SpOff1;
                if (offTbl >= 0 && offTbl + idSize <= numBytes)
                    threadLocalMapToTableId[objId] = ReadIdFromBuffer(buf, offTbl, idSize);
                return;
            }

            if (spKind == SPECIAL_THREAD_LOCAL_ENTRY)
            {
                int offRef = cm.SpOff1;
                int offVal = cm.SpOff2;
                long k = (offRef >= 0 && offRef + idSize <= numBytes) ? ReadIdFromBuffer(buf, offRef, idSize) : 0;
                long v = (offVal >= 0 && offVal + idSize <= numBytes) ? ReadIdFromBuffer(buf, offVal, idSize) : 0;
                if (v != 0) tlEntryKeyVal[objId] = new KeyValuePair<long, long>(k, v);
                return;
            }

            if (spKind == SPECIAL_DIRECT_BYTE_BUFFER)
            {
                // Skip sliced/duplicate views (att != null) so native memory is not double-counted
                int offAtt = cm.SpOff1;
                if (offAtt >= 0 && offAtt + idSize <= numBytes && ReadIdFromBuffer(buf, offAtt, idSize) != 0)
                    return;

                int offCap = cm.SpOff2;
                if (!cm.SpFlag)
                {
                    if (offCap >= 0 && offCap + 4 <= numBytes)
                    {
                        int cap = ReadInt32FromBuffer(buf, offCap);
                        if (cap > 0) directBufferTotalCap += cap;
                    }
                }
                else
                {
                    if (offCap >= 0 && offCap + 8 <= numBytes)
                    {
                        long cap = ReadInt64FromBuffer(buf, offCap);
                        if (cap > 0) directBufferTotalCap += cap;
                    }
                }
                return;
            }

            if (spKind == SPECIAL_HASH_MAP_NODE || spKind == SPECIAL_CHM_NODE)
            {
                int offK = cm.SpOff1;
                int offV = cm.SpOff2;
                if (offK >= 0 && offK + idSize <= numBytes && offV >= 0 && offV + idSize <= numBytes)
                {
                    long k = ReadIdFromBuffer(buf, offK, idSize);
                    long v = ReadIdFromBuffer(buf, offV, idSize);
                    sampledMapNodes[objId] = new KeyValuePair<long, long>(k, v);
                }
                return;
            }

            if (spKind == SPECIAL_COLLECTION)
            {
                CollectionCandidate cc = new CollectionCandidate
                {
                    NodeIdx = nodeIdx,
                    ObjectId = objId,
                    ClassIdx = ci,
                    Kind = cm.CollectionKind,
                    Size = -1,
                    Head = -1,
                    Tail = -1,
                    // Same shallow model as the graph node for this instance.
                    ShallowBytes = Align8(12L + numBytes)
                };

                if (cm.CollectionKind == 2) // ConcurrentHashMap: baseCount (long) plus the CounterCell values
                {
                    if (cm.FieldOffSize >= 0 && cm.FieldOffSize + 8 <= numBytes)
                    {
                        cc.BaseCount = ReadInt64FromBuffer(buf, cm.FieldOffSize);
                        cc.HasBaseCount = true;
                    }
                    if (cm.FieldOffTableOrElements >= 0 && cm.FieldOffTableOrElements + idSize <= numBytes)
                        cc.BackingArrayId = ReadIdFromBuffer(buf, cm.FieldOffTableOrElements, idSize);
                    if (cm.FieldOffCounterCells >= 0 && cm.FieldOffCounterCells + idSize <= numBytes)
                        cc.CounterCellsId = ReadIdFromBuffer(buf, cm.FieldOffCounterCells, idSize);
                }
                else if (cm.CollectionKind == 5) // HashSet: delegates to map
                {
                    cc.IsMapDelegate = true;
                    if (cm.FieldOffMap >= 0 && cm.FieldOffMap + idSize <= numBytes)
                        cc.BackingArrayId = ReadIdFromBuffer(buf, cm.FieldOffMap, idSize);
                }
                else if (cm.CollectionKind == 7) // ArrayDeque: elements + head/tail
                {
                    if (cm.FieldOffTableOrElements >= 0 && cm.FieldOffTableOrElements + idSize <= numBytes)
                        cc.BackingArrayId = ReadIdFromBuffer(buf, cm.FieldOffTableOrElements, idSize);
                    if (cm.FieldOffHead >= 0 && cm.FieldOffHead + 4 <= numBytes)
                        cc.Head = ReadInt32FromBuffer(buf, cm.FieldOffHead);
                    if (cm.FieldOffTail >= 0 && cm.FieldOffTail + 4 <= numBytes)
                        cc.Tail = ReadInt32FromBuffer(buf, cm.FieldOffTail);
                }
                else
                {
                    if (cm.FieldOffSize >= 0 && cm.FieldOffSize + 4 <= numBytes)
                        cc.Size = ReadInt32FromBuffer(buf, cm.FieldOffSize);
                    if (cm.FieldOffTableOrElements >= 0 && cm.FieldOffTableOrElements + idSize <= numBytes)
                        cc.BackingArrayId = ReadIdFromBuffer(buf, cm.FieldOffTableOrElements, idSize);
                }

                // A HashSet read earlier may wait for this map's size, small maps included.
                if (cm.CollectionKind == 1 && collections.HasPending)
                    collections.OnMapInstance(objId, cc.Size, cc.BackingArrayId);
                collections.Offer(cc);
            }
        }

        // =====================================================================
        // Iterative Lengauer-Tarjan Dominator Tree (Zero Recursion!)
        // =====================================================================

        private static void ComputeDominatorTree(
            int nodeCount,
            PagedIntArray outOffsets,
            PagedIntArray outTargets,
            PagedIntArray nodeShallow,
            out PagedIntArray idomNodeOut,
            out PagedLongArray retainedOut,
            out int reachableCountOut)
        {
            // Step 1: Iterative DFS from node 0 (SUPER_ROOT)
            PagedIntArray dfsNum = new PagedIntArray(nodeCount + 1); // 0 = unvisited; 1 = SUPER_ROOT; 2..M = reachable objects
            PagedIntArray vertex = new PagedIntArray(nodeCount + 2); // dfsIdx -> nodeIdx
            PagedIntArray parent = new PagedIntArray(nodeCount + 2); // dfsIdx -> parent dfsIdx

            int[] stackNode = new int[Math.Min(nodeCount + 2, 1024 * 64)];
            int[] stackEdge = new int[stackNode.Length];
            int sp = 0;

            int timer = 1;
            dfsNum[0] = 1;
            vertex[1] = 0;
            parent[1] = 0;

            stackNode[sp] = 0;
            stackEdge[sp] = outOffsets[0];
            sp++;

            while (sp > 0)
            {
                int u = stackNode[sp - 1];
                int edgeIdx = stackEdge[sp - 1];
                int edgeEnd = outOffsets[u + 1];

                if (edgeIdx < edgeEnd)
                {
                    stackEdge[sp - 1] = edgeIdx + 1;
                    int v = outTargets[edgeIdx];
                    if (dfsNum[v] == 0)
                    {
                        timer++;
                        dfsNum[v] = timer;
                        vertex[timer] = v;
                        parent[timer] = dfsNum[u];

                        if (sp >= stackNode.Length)
                        {
                            int newCap = Math.Min(nodeCount + 2, stackNode.Length * 2);
                            if (newCap <= sp) newCap = sp + 65536;
                            Array.Resize(ref stackNode, newCap);
                            Array.Resize(ref stackEdge, newCap);
                        }
                        stackNode[sp] = v;
                        stackEdge[sp] = outOffsets[v];
                        sp++;
                    }
                }
                else
                {
                    sp--;
                }
            }

            stackNode = null;
            stackEdge = null;

            int M = timer; // Total reachable including SUPER_ROOT (1..M)
            reachableCountOut = M - 1;

            // Step 2: Build reverse adjacency (predecessors) in DFS index space for Lengauer-Tarjan.
            // (GC Root paths no longer need a node-space copy: see GcRootPathFinder.)
            PagedIntArray predCountDfs = new PagedIntArray(M + 1);
            int reachableEdgeCount = 0;

            for (int d = 1; d <= M; d++)
            {
                int u = vertex[d];
                int start = outOffsets[u];
                int end = outOffsets[u + 1];
                for (int e = start; e < end; e++)
                {
                    int dv = dfsNum[outTargets[e]];
                    if (dv > 0)
                    {
                        predCountDfs[dv]++;
                        reachableEdgeCount++;
                    }
                }
            }

            PagedIntArray predDfsOff = new PagedIntArray(M + 2);
            int dOff = 0;
            for (int i = 0; i <= M; i++)
            {
                predDfsOff[i] = dOff;
                dOff += predCountDfs[i];
            }
            predDfsOff[M + 1] = dOff;
            PagedIntArray predDfsSrc = new PagedIntArray(Math.Max(1, reachableEdgeCount));

            PagedIntArray dfsCur = new PagedIntArray(M + 1);
            for (int i = 0; i <= M; i++) dfsCur[i] = predDfsOff[i];

            for (int d = 1; d <= M; d++)
            {
                int u = vertex[d];
                int start = outOffsets[u];
                int end = outOffsets[u + 1];
                for (int e = start; e < end; e++)
                {
                    int dv = dfsNum[outTargets[e]];
                    if (dv > 0)
                    {
                        int dp = dfsCur[dv];
                        predDfsSrc[dp] = d;
                        dfsCur[dv] = dp + 1;
                    }
                }
            }

            predCountDfs = null;
            dfsCur = null;

            // Step 3: Lengauer-Tarjan Semidominators & Immediate Dominators (DFS index space 1..M)
            PagedIntArray semi = new PagedIntArray(M + 1);
            PagedIntArray ancestor = new PagedIntArray(M + 1);
            PagedIntArray label = new PagedIntArray(M + 1);
            PagedIntArray idomDfs = new PagedIntArray(M + 1);
            // Linked-list bucket per semidominator (zero List<int> object overhead!)
            PagedIntArray bucketHead = new PagedIntArray(M + 1);
            PagedIntArray bucketNext = new PagedIntArray(M + 1);

            for (int i = 1; i <= M; i++)
            {
                semi[i] = i;
                label[i] = i;
            }

            int[] compressStack = new int[4096];

            if (M + 2 <= PagedIntArray.ChunkSize && reachableEdgeCount <= PagedIntArray.ChunkSize)
            {
                int[] semiArr = semi.Chunks[0];
                int[] ancArr = ancestor.Chunks[0];
                int[] lblArr = label.Chunks[0];
                int[] idomArr = idomDfs.Chunks[0];
                int[] bHeadArr = bucketHead.Chunks[0];
                int[] bNextArr = bucketNext.Chunks[0];
                int[] parArr = parent.Chunks[0];
                int[] predOffArr = predDfsOff.Chunks[0];
                int[] predSrcArr = predDfsSrc.Chunks[0];

                for (int w = M; w >= 2; w--)
                {
                    int pStart = predOffArr[w];
                    int pEnd = predOffArr[w + 1];
                    int sw = semiArr[w];
                    for (int pe = pStart; pe < pEnd; pe++)
                    {
                        int v = predSrcArr[pe];
                        int u = EvalSingleChunk(v, ancArr, lblArr, semiArr, ref compressStack);
                        int su = semiArr[u];
                        if (su < sw) sw = su;
                    }
                    semiArr[w] = sw;

                    bNextArr[w] = bHeadArr[sw];
                    bHeadArr[sw] = w;

                    int pw = parArr[w];
                    ancArr[w] = pw;

                    int vNode = bHeadArr[pw];
                    bHeadArr[pw] = 0;
                    while (vNode != 0)
                    {
                        int nextV = bNextArr[vNode];
                        int u = EvalSingleChunk(vNode, ancArr, lblArr, semiArr, ref compressStack);
                        idomArr[vNode] = (semiArr[u] < semiArr[vNode]) ? u : pw;
                        vNode = nextV;
                    }
                }

                for (int w = 2; w <= M; w++)
                {
                    if (idomArr[w] != semiArr[w])
                        idomArr[w] = idomArr[idomArr[w]];
                }
                idomArr[1] = 0;
            }
            else
            {
                for (int w = M; w >= 2; w--)
                {
                    int pStart = predDfsOff[w];
                    int pEnd = predDfsOff[w + 1];
                    for (int pe = pStart; pe < pEnd; pe++)
                    {
                        int v = predDfsSrc[pe];
                        int u = Eval(v, ancestor, label, semi, ref compressStack);
                        if (semi[u] < semi[w]) semi[w] = semi[u];
                    }

                    // Add w to bucket[semi[w]]
                    int s = semi[w];
                    bucketNext[w] = bucketHead[s];
                    bucketHead[s] = w;

                    int pw = parent[w];
                    ancestor[w] = pw;

                    // Process bucket[pw]
                    int vNode = bucketHead[pw];
                    bucketHead[pw] = 0;
                    while (vNode != 0)
                    {
                        int nextV = bucketNext[vNode];
                        int u = Eval(vNode, ancestor, label, semi, ref compressStack);
                        idomDfs[vNode] = (semi[u] < semi[vNode]) ? u : pw;
                        vNode = nextV;
                    }
                }

                for (int w = 2; w <= M; w++)
                {
                    if (idomDfs[w] != semi[w])
                        idomDfs[w] = idomDfs[idomDfs[w]];
                }
                idomDfs[1] = 0;
            }

            // Step 4: Bottom-up Retained Size accumulation in reverse DFS order
            PagedLongArray retainedDfs = new PagedLongArray(M + 1);
            for (int w = 2; w <= M; w++)
                retainedDfs[w] = nodeShallow[vertex[w]];

            for (int w = M; w >= 2; w--)
            {
                int domW = idomDfs[w];
                if (domW >= 1) retainedDfs[domW] += retainedDfs[w];
            }

            // Convert back to node index space
            idomNodeOut = new PagedIntArray(nodeCount + 1);
            idomNodeOut.Fill(-1); // -1 means unreachable
            idomNodeOut[0] = 0;
            retainedOut = new PagedLongArray(nodeCount + 1);
            retainedOut[0] = retainedDfs[1];

            for (int w = 2; w <= M; w++)
            {
                int v = vertex[w];
                int domDfs = idomDfs[w];
                idomNodeOut[v] = (domDfs >= 1) ? vertex[domDfs] : 0;
                retainedOut[v] = retainedDfs[w];
            }
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static int EvalSingleChunk(
            int v,
            int[] ancestor,
            int[] label,
            int[] semi,
            ref int[] stack)
        {
            if (ancestor[v] == 0) return v;

            int top = 0;
            int cur = v;
            while (ancestor[ancestor[cur]] != 0)
            {
                if (top >= stack.Length) Array.Resize(ref stack, stack.Length * 2);
                stack[top++] = cur;
                cur = ancestor[cur];
            }
            while (top > 0)
            {
                int x = stack[--top];
                int ax = ancestor[x];
                int lax = label[ax];
                if (semi[lax] < semi[label[x]])
                    label[x] = lax;
                ancestor[x] = ancestor[ax];
            }
            return label[v];
        }

        private static int Eval(
            int v,
            PagedIntArray ancestor,
            PagedIntArray label,
            PagedIntArray semi,
            ref int[] stack)
        {
            if (ancestor[v] == 0) return v;

            // Iterative path compression
            int top = 0;
            int cur = v;
            while (ancestor[ancestor[cur]] != 0)
            {
                if (top >= stack.Length) Array.Resize(ref stack, stack.Length * 2);
                stack[top++] = cur;
                cur = ancestor[cur];
            }
            while (top > 0)
            {
                int x = stack[--top];
                int ax = ancestor[x];
                if (semi[label[ax]] < semi[label[x]])
                    label[x] = label[ax];
                ancestor[x] = ancestor[ax];
            }
            return label[v];
        }

        private static void ComputeExactClassAndLoaderRetainedSizes(
            PagedIntArray domHead,
            PagedIntArray domNext,
            PagedLongArray retainedBytes,
            PagedIntArray nodeClassIdx,
            List<ClassMeta> classList,
            out Dictionary<long, long> clRetainedMap,
            out Dictionary<string, long> layerRetainedMap,
            out Dictionary<string, long> pkgRetainedMap)
        {
            clRetainedMap = new Dictionary<long, long>(256);
            layerRetainedMap = new Dictionary<string, long>(32);
            pkgRetainedMap = new Dictionary<string, long>(256);

            // Map unique classLoaderIds, layers, and packages to dense indices for O(1) ancestor tracking
            Dictionary<long, int> clToDense = new Dictionary<long, int>(256);
            List<long> denseToCl = new List<long>(256);
            int[] classToClDense = new int[classList.Count];

            // Only distinct class IDs sharing a display name need an additional depth counter.
            Dictionary<string, int> firstByName = new Dictionary<string, int>(classList.Count, StringComparer.Ordinal);
            int[] sharedName = new int[classList.Count];
            int[] nameDepth = new int[classList.Count + 1];

            Dictionary<string, int> layerToDense = new Dictionary<string, int>(32);
            List<string> denseToLayer = new List<string>(32);
            int[] classToLayerDense = new int[classList.Count];

            Dictionary<string, int> pkgToDense = new Dictionary<string, int>(256);
            List<string> denseToPkg = new List<string>(256);
            int[] classToPkgDense = new int[classList.Count];

            for (int i = 0; i < classList.Count; i++)
            {
                ClassMeta cm = classList[i];
                int first;
                if (firstByName.TryGetValue(cm.FormattedName, out first))
                    sharedName[i] = sharedName[first] = first + 1;
                else
                    firstByName.Add(cm.FormattedName, i);

                long clId = cm.ClassLoaderId;
                int d;
                if (!clToDense.TryGetValue(clId, out d))
                {
                    d = denseToCl.Count;
                    clToDense[clId] = d;
                    denseToCl.Add(clId);
                }
                classToClDense[i] = d;

                string layer = cm.Layer ?? "UNKNOWN";
                int ld;
                if (!layerToDense.TryGetValue(layer, out ld))
                {
                    ld = denseToLayer.Count;
                    layerToDense[layer] = ld;
                    denseToLayer.Add(layer);
                }
                classToLayerDense[i] = ld;

                string pkgKey = layer + "|" + ClassClassifier.ExtractPackagePrefix(cm.FormattedName, 3);
                int pd;
                if (!pkgToDense.TryGetValue(pkgKey, out pd))
                {
                    pd = denseToPkg.Count;
                    pkgToDense[pkgKey] = pd;
                    denseToPkg.Add(pkgKey);
                }
                classToPkgDense[i] = pd;
            }

            int[] classDepthCount = new int[classList.Count];
            int[] clDepthCount = new int[denseToCl.Count];
            long[] clRetained = new long[denseToCl.Count];
            int[] layerDepthCount = new int[denseToLayer.Count];
            long[] layerRetained = new long[denseToLayer.Count];
            int[] pkgDepthCount = new int[denseToPkg.Count];
            long[] pkgRetained = new long[denseToPkg.Count];

            // Iterative DFS on dominator tree rooted at 0 (SUPER_ROOT)
            int[] stackNode = new int[4096];
            int[] stackChild = new int[4096];
            int sp = 0;
            stackNode[0] = 0;
            stackChild[0] = domHead[0];
            sp = 1;

            while (sp > 0)
            {
                int child = stackChild[sp - 1];
                if (child != 0)
                {
                    stackChild[sp - 1] = domNext[child];

                    // Enter 'child'
                    int cIdx = nodeClassIdx[child];
                    if (cIdx >= 0 && cIdx < classList.Count)
                    {
                        if (classDepthCount[cIdx]++ == 0)
                        {
                            classList[cIdx].RetainedBytes += retainedBytes[child];
                            int group = sharedName[cIdx];
                            if (group != 0 && nameDepth[group]++ > 0)
                                classList[cIdx].SameNameOverlapBytes += retainedBytes[child];
                        }

                        int clD = classToClDense[cIdx];
                        if (clDepthCount[clD] == 0)
                            clRetained[clD] += retainedBytes[child];
                        clDepthCount[clD]++;

                        int lD = classToLayerDense[cIdx];
                        if (layerDepthCount[lD] == 0)
                            layerRetained[lD] += retainedBytes[child];
                        layerDepthCount[lD]++;

                        int pD = classToPkgDense[cIdx];
                        if (pkgDepthCount[pD] == 0)
                            pkgRetained[pD] += retainedBytes[child];
                        pkgDepthCount[pD]++;
                    }

                    if (sp >= stackNode.Length)
                    {
                        int newCap = stackNode.Length * 2;
                        Array.Resize(ref stackNode, newCap);
                        Array.Resize(ref stackChild, newCap);
                    }
                    stackNode[sp] = child;
                    stackChild[sp] = domHead[child];
                    sp++;
                }
                else
                {
                    int leaving = stackNode[--sp];
                    if (leaving > 0)
                    {
                        int cIdx = nodeClassIdx[leaving];
                        if (cIdx >= 0 && cIdx < classList.Count)
                        {
                            if (--classDepthCount[cIdx] == 0 && sharedName[cIdx] != 0)
                                nameDepth[sharedName[cIdx]]--;
                            clDepthCount[classToClDense[cIdx]]--;
                            layerDepthCount[classToLayerDense[cIdx]]--;
                            pkgDepthCount[classToPkgDense[cIdx]]--;
                        }
                    }
                }
            }

            for (int i = 0; i < denseToCl.Count; i++)
                clRetainedMap[denseToCl[i]] = clRetained[i];
            for (int i = 0; i < denseToLayer.Count; i++)
                layerRetainedMap[denseToLayer[i]] = layerRetained[i];
            for (int i = 0; i < denseToPkg.Count; i++)
                pkgRetainedMap[denseToPkg[i]] = pkgRetained[i];
        }

        // =====================================================================
        // Shortest Path to GC Root
        // =====================================================================

        private static string FormatRootDetail(
            GcRootRecord gr, int nodeIdx, PagedIntArray nodeClassIdx, List<ClassMeta> classList,
            Dictionary<uint, ThreadRecord> threadsBySerial)
        {
            string cls = classList[nodeClassIdx[nodeIdx]].FormattedName;
            if (gr.RootType == SUB_ROOT_JAVA_FRAME || gr.RootType == SUB_ROOT_JNI_LOCAL || gr.RootType == SUB_ROOT_THREAD_OBJ || gr.RootType == SUB_ROOT_THREAD_BLOCK)
            {
                ThreadRecord tr;
                if (threadsBySerial.TryGetValue(gr.ThreadSerial, out tr))
                {
                    // A local variable root belongs to a specific frame of the thread's stack.
                    string frame = tr.TopFrame;
                    if ((gr.RootType == SUB_ROOT_JAVA_FRAME || gr.RootType == SUB_ROOT_JNI_LOCAL) &&
                        tr.Frames != null && gr.FrameNumber < (uint)tr.Frames.Length &&
                        !string.IsNullOrEmpty(tr.Frames[gr.FrameNumber]))
                    {
                        frame = tr.Frames[gr.FrameNumber];
                    }
                    string extra = string.IsNullOrEmpty(frame) ? "" : (" @ " + frame);
                    return string.Format("Thread \"{0}\" ({1}){2}", tr.ResolvedName, cls, extra);
                }
            }
            return cls;
        }

        private sealed class GcRootPath
        {
            public string Path = "";
            public string RootType = "UNKNOWN";
            public string RootDetail = "";
            public string Holder = "";
            // Class index of the holder (for its real WAR / JBoss / JDK layer); -1 if unknown.
            public int HolderClassIdx = -1;
        }

        // Shortest GC Root path for every reachable object, from one multi-source BFS over the
        // same strong edges used for the dominator tree. Each node remembers the CSR position
        // of the edge it was reached through: that gives the field label directly, and the
        // edge's source node is found by binary search over the CSR offsets.
        private sealed class GcRootPathFinder
        {
            private readonly int _nodeCount;
            private readonly PagedIntArray _parentEdge; // -1 = unreachable
            private readonly PagedIntArray _outOffsets;
            private readonly PagedIntArray _outTargets;
            private readonly PagedUShortArray _outFieldIdx;
            private readonly PagedLongArray _nodeObjIds;
            private readonly PagedIntArray _nodeClassIdx;
            private readonly List<ClassMeta> _classList;
            private readonly Dictionary<int, GcRootRecord> _nodeToRoot;
            private readonly Dictionary<uint, ThreadRecord> _threadsBySerial;
            private readonly int _maxDepth;

            private GcRootPathFinder(
                int nodeCount, PagedIntArray parentEdge, PagedIntArray outOffsets, PagedIntArray outTargets,
                PagedUShortArray outFieldIdx, PagedLongArray nodeObjIds, PagedIntArray nodeClassIdx,
                List<ClassMeta> classList, Dictionary<int, GcRootRecord> nodeToRoot,
                Dictionary<uint, ThreadRecord> threadsBySerial, int maxDepth)
            {
                _nodeCount = nodeCount;
                _parentEdge = parentEdge;
                _outOffsets = outOffsets;
                _outTargets = outTargets;
                _outFieldIdx = outFieldIdx;
                _nodeObjIds = nodeObjIds;
                _nodeClassIdx = nodeClassIdx;
                _classList = classList;
                _nodeToRoot = nodeToRoot;
                _threadsBySerial = threadsBySerial;
                _maxDepth = Math.Max(2, maxDepth);
            }

            public static GcRootPathFinder Build(
                int nodeCount, int reachableCount, PagedIntArray outOffsets, PagedIntArray outTargets,
                PagedUShortArray outFieldIdx, PagedLongArray nodeObjIds, PagedIntArray nodeClassIdx,
                List<ClassMeta> classList, Dictionary<int, GcRootRecord> nodeToRoot,
                Dictionary<uint, ThreadRecord> threadsBySerial, int maxDepth)
            {
                PagedIntArray parentEdge = new PagedIntArray(nodeCount + 1);
                parentEdge.Fill(-1);
                // Every reachable node is enqueued exactly once.
                PagedIntArray queue = new PagedIntArray(Math.Max(1, reachableCount + 1));
                int head = 0, tail = 0;
                // The super root's children are the GC roots (distance 0).
                for (int e = outOffsets[0], end = outOffsets[1]; e < end; e++)
                {
                    int r = outTargets[e];
                    if (parentEdge[r] < 0) { parentEdge[r] = e; queue[tail++] = r; }
                }
                while (head < tail)
                {
                    int u = queue[head++];
                    for (int e = outOffsets[u], end = outOffsets[u + 1]; e < end; e++)
                    {
                        int v = outTargets[e];
                        if (parentEdge[v] < 0) { parentEdge[v] = e; queue[tail++] = v; }
                    }
                }
                return new GcRootPathFinder(nodeCount, parentEdge, outOffsets, outTargets, outFieldIdx,
                    nodeObjIds, nodeClassIdx, classList, nodeToRoot, threadsBySerial, maxDepth);
            }

            private int SourceOf(int edge)
            {
                // Largest u with outOffsets[u] <= edge (nodes without edges share an offset).
                int lo = 0, hi = _nodeCount;
                while (lo < hi)
                {
                    int mid = (lo + hi + 1) >> 1;
                    if (_outOffsets[mid] <= edge) lo = mid; else hi = mid - 1;
                }
                return lo;
            }

            private string EdgeLabel(int edge, int src)
            {
                ushort fidx = _outFieldIdx[edge];
                if (fidx == FIELD_IDX_CLASS) return "<class>";
                if (fidx == FIELD_IDX_CLASS_TO_LOADER) return "<classloader>";
                if (fidx == FIELD_IDX_LOADER_TO_CLASS) return "<loaded class>";
                ClassMeta cm = _classList[_nodeClassIdx[src]];
                if (cm.ClassObjectId == _nodeObjIds[src])
                {
                    if (fidx < cm.StaticRefFields.Length) return "static " + cm.StaticRefFields[fidx].Name;
                    return "<class-ref>";
                }
                if (cm.FormattedName.EndsWith("[]", StringComparison.Ordinal))
                {
                    if (fidx == FIELD_IDX_ARRAY_ELEMENT_OVERFLOW || fidx == FIELD_IDX_UNKNOWN) return "[element]";
                    return "[" + fidx + "]";
                }
                if (fidx < cm.RefFieldNames.Length) return cm.RefFieldNames[fidx];
                return "<ref>";
            }

            private static string JoinLabel(string owner, string label)
            {
                return owner + (label.StartsWith("[", StringComparison.Ordinal) ? label : ("." + label));
            }

            private void AppendHop(StringBuilder sb, string label, int next)
            {
                sb.Append(" -> ");
                if (label.StartsWith("[", StringComparison.Ordinal)) sb.Append(label);
                else sb.Append('.').Append(label);
                sb.Append(" (").Append(_classList[_nodeClassIdx[next]].FormattedName).Append(')');
            }

            public GcRootPath Describe(int target)
            {
                GcRootPath result = new GcRootPath();
                if (target <= 0 || target > _nodeCount) return result;
                if (_parentEdge[target] < 0)
                {
                    result.Path = "(GC Root から到達できないオブジェクトです)";
                    return result;
                }

                // Edges from the target back to its GC root (target side first).
                List<int> edges = new List<int>(16);
                int node = target;
                while (true)
                {
                    int e = _parentEdge[node];
                    int src = SourceOf(e);
                    if (src == 0) break;
                    edges.Add(e);
                    node = src;
                    if (edges.Count > _nodeCount) break; // defensive: a BFS tree has no cycles
                }
                int root = node;

                GcRootRecord rootRec;
                if (!_nodeToRoot.TryGetValue(root, out rootRec))
                    rootRec = new GcRootRecord { ObjectId = _nodeObjIds[root], RootType = SUB_ROOT_UNKNOWN };
                result.RootType = GetRootTypeName(rootRec.RootType);
                result.RootDetail = FormatRootDetail(rootRec, root, _nodeClassIdx, _classList, _threadsBySerial);
                result.Holder = result.RootDetail;
                result.HolderClassIdx = _nodeClassIdx[root];

                int hops = edges.Count;
                int[] nodes = new int[hops + 1];
                string[] labels = new string[hops];
                nodes[0] = root;
                for (int i = 0; i < hops; i++)
                {
                    int e = edges[hops - 1 - i];
                    labels[i] = EdgeLabel(e, nodes[i]);
                    nodes[i + 1] = _outTargets[e];
                }

                // Prefer the last WAR / APP holder on the path; otherwise the last non-array holder.
                bool foundAppHolder = false;
                for (int i = 0; i < hops; i++)
                {
                    ClassMeta w = _classList[_nodeClassIdx[nodes[i]]];
                    if (ClassClassifier.IsActionableAppLayer(w.Layer))
                    {
                        result.Holder = JoinLabel(w.FormattedName, labels[i]);
                        result.HolderClassIdx = w.Index;
                        foundAppHolder = true;
                    }
                    else if (!foundAppHolder && !w.FormattedName.EndsWith("[]", StringComparison.Ordinal))
                    {
                        result.Holder = JoinLabel(w.FormattedName, labels[i]);
                        result.HolderClassIdx = w.Index;
                    }
                }

                StringBuilder sb = new StringBuilder(64 + hops * 48);
                sb.Append('[').Append(result.RootType).Append("] ").Append(result.RootDetail);
                if (hops <= _maxDepth)
                {
                    for (int i = 0; i < hops; i++) AppendHop(sb, labels[i], nodes[i + 1]);
                }
                else
                {
                    // Keep both ends: the root side shows who holds the chain, the target
                    // side shows the immediate container.
                    int headHops = Math.Min(3, _maxDepth / 2);
                    int tailHops = _maxDepth - headHops;
                    for (int i = 0; i < headHops; i++) AppendHop(sb, labels[i], nodes[i + 1]);
                    sb.Append(" -> ...(").Append(hops - headHops - tailHops).Append(" 段省略)...");
                    for (int i = hops - tailHops; i < hops; i++) AppendHop(sb, labels[i], nodes[i + 1]);
                }
                result.Path = sb.ToString();
                return result;
            }
        }

        // =====================================================================
        // Diagnostic Builders
        // =====================================================================

        private void BuildTopDominatorSuspects(
            HprofAnalysisResult result,
            int nodeCount,
            PagedIntArray idom,
            PagedIntArray domHead,
            PagedIntArray domNext,
            PagedLongArray retainedBytes,
            PagedLongArray nodeObjIds,
            PagedIntArray nodeClassIdx,
            PagedIntArray nodeShallow,
            GcRootPathFinder paths,
            List<ClassMeta> classList,
            long heapDenominator)
        {
            // Collect top retained nodes (both top-level dominated by SUPER_ROOT and significant sub-dominators)
            int limit = Math.Max(20, _opts.TopDominators);
            List<KeyValuePair<int, long>> topCandidates = new List<KeyValuePair<int, long>>(limit * 4);
            long minThreshold = Math.Max(64 * 1024L, heapDenominator / 2000L); // >= 64KB or >= 0.05% heap

            for (int v = 1; v <= nodeCount; v++)
            {
                if (idom[v] < 0) continue;
                long ret = retainedBytes[v];
                if (ret < minThreshold) continue;

                // Prioritize root-level dominators, WAR/APP objects, and objects holding a big jump over parent or >1% heap
                int p = idom[v];
                ClassMeta cm = classList[nodeClassIdx[v]];
                bool isTopLevel = (p == 0);
                bool isInteresting = isTopLevel || ClassClassifier.IsActionableAppLayer(cm.Layer) ||
                    (p > 0 && ret >= heapDenominator / 100L && ret < retainedBytes[p] * 95L / 100L);

                if (isInteresting)
                    topCandidates.Add(new KeyValuePair<int, long>(v, ret));
            }

            topCandidates.Sort(delegate(KeyValuePair<int, long> a, KeyValuePair<int, long> b)
            {
                return b.Value.CompareTo(a.Value);
            });

            // Deduplicate chains where child has virtually same retained size as already selected parent
            HashSet<int> selectedSet = new HashSet<int>();
            int rank = 0;
            for (int i = 0; i < topCandidates.Count && rank < limit; i++)
            {
                int v = topCandidates[i].Key;
                long ret = topCandidates[i].Value;

                // Skip trivial wrapper whose immediate dominator is already selected with nearly identical retained size
                int p = idom[v];
                if (p > 0 && selectedSet.Contains(p) && retainedBytes[p] > 0 &&
                    (double)ret / (double)retainedBytes[p] > 0.96 &&
                    !ClassClassifier.IsActionableAppLayer(classList[nodeClassIdx[v]].Layer))
                {
                    continue;
                }
                selectedSet.Add(v);
                rank++;

                ClassMeta cm = classList[nodeClassIdx[v]];

                // Walk down dominator tree to find Accumulation Point (where retained size fans out across many children!)
                int accNode = v;
                int walkGuard = 0;
                while (walkGuard < 20)
                {
                    walkGuard++;
                    int heaviestChild = 0;
                    long heaviestRet = 0;
                    int childCount = 0;
                    int c = domHead[accNode];
                    while (c != 0)
                    {
                        childCount++;
                        if (retainedBytes[c] > heaviestRet)
                        {
                            heaviestRet = retainedBytes[c];
                            heaviestChild = c;
                        }
                        c = domNext[c];
                    }
                    // If one child holds >75% of current node's retained size, continue walking toward the actual collection/buffer
                    if (heaviestChild > 0 && retainedBytes[accNode] > 0 &&
                        (double)heaviestRet / (double)retainedBytes[accNode] >= 0.75 &&
                        childCount <= 10)
                    {
                        accNode = heaviestChild;
                    }
                    else
                    {
                        break;
                    }
                }

                // Summarize dominated children of the accumulation point
                Dictionary<string, int> childClsCounts = new Dictionary<string, int>();
                int accChildTotal = 0;
                int dc = domHead[accNode];
                while (dc != 0)
                {
                    accChildTotal++;
                    if (accChildTotal <= 5000)
                    {
                        string cn = classList[nodeClassIdx[dc]].FormattedName;
                        int cnt;
                        childClsCounts[cn] = childClsCounts.TryGetValue(cn, out cnt) ? (cnt + 1) : 1;
                    }
                    dc = domNext[dc];
                }
                string childSummary = FormatTopCounts(childClsCounts, 3);

                GcRootPath rootPath = paths.Describe(v);

                DominatorSuspect ds = new DominatorSuspect();
                ds.Rank = rank;
                ds.ObjectId = nodeObjIds[v];
                ds.ObjectIdHex = "0x" + ds.ObjectId.ToString("X");
                ds.ClassName = cm.FormattedName;
                ds.Layer = cm.Layer;
                ds.ClassLoaderName = cm.ClassLoaderName;
                ds.ShallowBytes = nodeShallow[v];
                ds.RetainedBytes = ret;
                ds.RetainedPercent = heapDenominator > 0 ? Math.Round(100.0 * ret / heapDenominator, 2) : 0.0;
                ds.AccumulationPointClass = classList[nodeClassIdx[accNode]].FormattedName;
                ds.AccumulationPointObjectId = nodeObjIds[accNode];
                ds.AccumulationPointRetainedBytes = retainedBytes[accNode];
                ds.DominatedChildCount = accChildTotal;
                ds.TopDominatedSummary = childSummary;
                ds.GcRootType = rootPath.RootType;
                ds.GcRootDetail = rootPath.RootDetail;
                ds.ShortestPathToGcRoot = rootPath.Path;
                ds.DiagnosisHint = GenerateDominatorDiagnosis(ds);
                result.TopDominators.Add(ds);
            }
        }

        private static string GenerateDominatorDiagnosis(DominatorSuspect ds)
        {
            if (ds.GcRootType == "SYSTEM_STATIC_CLASS" || (ds.ShortestPathToGcRoot != null && ds.ShortestPathToGcRoot.Contains("static ")))
                return "Static フィールド経由で大きなオブジェクトを保持しています。キャッシュの上限 / TTL、または解放処理の漏れを確認してください。";
            if (ds.ClassName.Contains("ModuleClassLoader") || ds.ClassName.Contains("ClassLoader"))
                return "ClassLoader が大量のヒープを保持しています。再デプロイ後に古い ClassLoader が残っていないか (ClassLoader リーク) を確認してください。";
            if (ds.GcRootType == "THREAD" || ds.GcRootType == "JAVA_STACK_FRAME" || (ds.ShortestPathToGcRoot != null && ds.ShortestPathToGcRoot.Contains("ThreadLocal")))
                return "スレッド (ThreadLocal またはスタックフレーム) から参照されています。Undertow ワーカースレッドでの ThreadLocal.remove() 漏れや、処理中のまま終わらないリクエストがないか確認してください。";
            if (ds.ClassName.Contains("SessionImpl") || ds.AccumulationPointClass.Contains("Session"))
                return "HTTP セッションが大量のメモリを保持しています。セッションに格納するオブジェクトのサイズとタイムアウト設定を確認してください。";
            if (ds.AccumulationPointClass.Contains("Map") || ds.AccumulationPointClass.Contains("List") || ds.AccumulationPointClass.Contains("Object[]"))
                return string.Format("蓄積点 [{0}] に大量の要素 ({1:N0} 件) が滞留しています。要素の削除漏れや上限のないキャッシュを確認してください。", ds.AccumulationPointClass, ds.DominatedChildCount);
            if (ClassClassifier.IsActionableAppLayer(ds.Layer))
                return "WAR アプリ固有のクラスがヒープの大部分を占有しています。GC Root 経路上の保持元フィールドを確認してください。";
            return "GC Root 経路をたどり、保持元の WAR クラスやフレームワークの設定を確認してください。";
        }

        private void BuildClassLoaderDiagnostics(
            HprofAnalysisResult result,
            List<ClassMeta> classList,
            Dictionary<long, string> classLoaderNames,
            Dictionary<long, long> clRetainedMap,
            PagedObjectIdMap idMap,
            PagedIntArray idom,
            PagedIntArray nodeClassIdx,
            GcRootPathFinder paths,
            long heapDenominator)
        {
            // idMap / idom / nodeClassIdx / paths are null in Streaming mode (no object graph).
            Dictionary<long, ClassLoaderDiagnostic> map = new Dictionary<long, ClassLoaderDiagnostic>();
            for (int i = 0; i < classList.Count; i++)
            {
                ClassMeta cm = classList[i];
                long clId = cm.ClassLoaderId;
                ClassLoaderDiagnostic cld;
                if (!map.TryGetValue(clId, out cld))
                {
                    cld = new ClassLoaderDiagnostic();
                    cld.ClassLoaderObjectId = clId;
                    cld.ClassLoaderObjectIdHex = clId == 0 ? "0x0" : ("0x" + clId.ToString("X"));
                    cld.ModuleName = cm.ClassLoaderName;
                    cld.IsWarDeployment = cld.ModuleName != null && cld.ModuleName.StartsWith("deployment.", StringComparison.OrdinalIgnoreCase);

                    if (clId == 0)
                    {
                        cld.ClassLoaderClassName = "<Bootstrap ClassLoader>";
                    }
                    else if (idMap != null)
                    {
                        int ni = idMap.Lookup(clId);
                        cld.ClassLoaderClassName = ni > 0 ? classList[nodeClassIdx[ni]].FormattedName : "ClassLoader";
                    }
                    else
                    {
                        cld.ClassLoaderClassName = "ClassLoader";
                    }
                    map[clId] = cld;
                }
                cld.LoadedClassCount++;
                cld.TotalInstances += cm.InstanceCount;
                cld.TotalShallowBytes += cm.ShallowBytes;
            }

            // Count duplicates per module name (detects duplicate deployment.<app>.war ModuleClassLoaders!)
            Dictionary<string, int> modCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (ClassLoaderDiagnostic cld in map.Values)
            {
                if (!string.IsNullOrEmpty(cld.ModuleName) && cld.ModuleName != "Bootstrap")
                {
                    int c;
                    modCounts[cld.ModuleName] = modCounts.TryGetValue(cld.ModuleName, out c) ? (c + 1) : 1;
                }
            }

            foreach (ClassLoaderDiagnostic cld in map.Values)
            {
                // The exact per-ClassLoader retained size exists only with an object graph.
                // Without one it stays 0 (unknown); shallow bytes are never relabelled as retained.
                long ret;
                if (clRetainedMap != null && clRetainedMap.TryGetValue(cld.ClassLoaderObjectId, out ret))
                    cld.RetainedBytes = ret;
                cld.RetainedPercent = heapDenominator > 0 ? Math.Round(100.0 * cld.RetainedBytes / heapDenominator, 2) : 0.0;

                int dup;
                if (modCounts.TryGetValue(cld.ModuleName ?? "", out dup))
                    cld.DuplicateCountForSameModule = dup;
                else
                    cld.DuplicateCountForSameModule = 1;

                if (cld.IsWarDeployment && cld.DuplicateCountForSameModule > 1)
                {
                    cld.Warning = string.Format("CRITICAL: 同一 WAR [{0}] の ModuleClassLoader が {1} 個あります。再デプロイ後に古い ClassLoader が解放されていない (ClassLoader リーク) 可能性が高い状態です。", cld.ModuleName, cld.DuplicateCountForSameModule);
                    if (idMap != null && paths != null)
                    {
                        int clNode = idMap.Lookup(cld.ClassLoaderObjectId);
                        if (clNode > 0) cld.GcRootPath = paths.Describe(clNode).Path;
                    }
                }
                else if (cld.IsWarDeployment)
                {
                    cld.Warning = "WAR デプロイメント (重複なし)";
                }
                else
                {
                    cld.Warning = "";
                }

                result.ClassLoaders.Add(cld);
            }

            result.ClassLoaders.Sort(delegate(ClassLoaderDiagnostic a, ClassLoaderDiagnostic b)
            {
                int cmp = b.IsWarDeployment.CompareTo(a.IsWarDeployment);
                if (cmp != 0) return cmp;
                cmp = b.RetainedBytes.CompareTo(a.RetainedBytes);
                if (cmp != 0) return cmp;
                return b.TotalShallowBytes.CompareTo(a.TotalShallowBytes);
            });
        }

        private void BuildStaticHolderDiagnostics(
            HprofAnalysisResult result,
            List<ClassMeta> classList,
            PagedObjectIdMap idMap,
            PagedIntArray idom,
            PagedLongArray retainedBytes,
            PagedIntArray nodeShallow,
            PagedIntArray nodeClassIdx,
            long heapDenominator)
        {
            List<StaticHolderDiagnostic> list = new List<StaticHolderDiagnostic>(512);
            long minRetained = Math.Max(16 * 1024L, heapDenominator / 5000L);

            for (int i = 0; i < classList.Count; i++)
            {
                ClassMeta cm = classList[i];
                if (cm.StaticRefFields == null || cm.StaticRefFields.Length == 0) continue;

                for (int s = 0; s < cm.StaticRefFields.Length; s++)
                {
                    StaticFieldVal sf = cm.StaticRefFields[s];
                    if (sf.RefId == 0) continue;
                    int targetNode = idMap.Lookup(sf.RefId);
                    if (targetNode <= 0 || idom[targetNode] < 0) continue;

                    long ret = retainedBytes[targetNode];
                    bool isApp = ClassClassifier.IsActionableAppLayer(cm.Layer);
                    if (!isApp && ret < minRetained) continue;
                    if (isApp && ret < 1024) continue;

                    ClassMeta targetCls = classList[nodeClassIdx[targetNode]];
                    StaticHolderDiagnostic sh = new StaticHolderDiagnostic();
                    sh.OwnerClassName = cm.FormattedName;
                    sh.Layer = cm.Layer;
                    sh.ClassLoaderName = cm.ClassLoaderName;
                    sh.FieldName = sf.Name;
                    sh.TargetClassName = targetCls.FormattedName;
                    sh.TargetObjectId = sf.RefId;
                    sh.TargetObjectIdHex = "0x" + sf.RefId.ToString("X");
                    sh.TargetShallowBytes = nodeShallow[targetNode];
                    sh.TargetRetainedBytes = ret;
                    sh.RetainedPercent = heapDenominator > 0 ? Math.Round(100.0 * ret / heapDenominator, 2) : 0.0;
                    sh.Detail = isApp
                        ? "WAR/APP クラスの Static フィールドです。解放条件・件数の上限・キャッシュの TTL を確認してください。"
                        : "フレームワーク / JDK の Static フィールドが保持しています。アプリからの登録解除漏れ (Listener / MBean / キャッシュ等) を確認してください。";
                    list.Add(sh);
                }
            }

            list.Sort(delegate(StaticHolderDiagnostic a, StaticHolderDiagnostic b)
            {
                return b.TargetRetainedBytes.CompareTo(a.TargetRetainedBytes);
            });

            int max = Math.Max(20, _opts.TopStaticHolders);
            for (int i = 0; i < list.Count && i < max; i++)
            {
                list[i].Rank = i + 1;
                result.StaticHolders.Add(list[i]);
            }
        }

        // Element count and backing capacity of a collection candidate, shared by the graph and
        // Streaming builders. A HashSet uses its backing map's size and table. An unknown count is
        // reported as unknown: the array length stands in for it only for CopyOnWriteArrayList,
        // whose array always holds exactly its elements (a HashMap's table, a ConcurrentHashMap
        // without baseCount or an ArrayDeque without head/tail would otherwise look full).
        internal static CollectionSizeInfo ResolveCollectionSize(
            CollectionCandidate cc,
            Dictionary<long, CollectionCandidate> candByObjId,
            Dictionary<long, int> arrayLengths)
        {
            CollectionSizeInfo info = new CollectionSizeInfo();
            int count = cc.Size;
            long backing = cc.BackingArrayId;
            if (cc.IsMapDelegate)
            {
                CollectionCandidate backingMap;
                if (cc.Size >= 0) backing = cc.DelegateTableId;
                else if (cc.BackingArrayId != 0 && candByObjId.TryGetValue(cc.BackingArrayId, out backingMap))
                {
                    count = backingMap.Size;
                    backing = backingMap.BackingArrayId;
                }
                else backing = 0;
            }
            info.BackingArrayId = backing;
            int capacity = cc.KnownCapacity;
            if (capacity <= 0 && backing != 0 && !arrayLengths.TryGetValue(backing, out capacity)) capacity = 0;
            // No backing array (LinkedList) or a length that was not recorded: capacity unknown.
            info.HasCapacity = capacity > 0;
            info.Capacity = info.HasCapacity ? capacity : 0;
            if (count < 0 && cc.Kind == 7 && info.HasCapacity && cc.Head >= 0 && cc.Tail >= 0 &&
                cc.Head < capacity && cc.Tail < capacity)
            {
                // ArrayDeque: head is the first element and tail the next free slot; one slot
                // always stays empty, so the count is below the array length.
                int diff = cc.Tail - cc.Head;
                count = diff >= 0 ? diff : diff + capacity;
            }
            else if (count < 0 && cc.Kind == 8 && info.HasCapacity)
            {
                count = capacity;
            }
            info.HasElementCount = count >= 0;
            info.ElementCount = info.HasElementCount ? count : 0;
            return info;
        }

        private static void ApplyCollectionSize(CollectionDiagnostic cd, CollectionSizeInfo size)
        {
            cd.ElementCount = size.ElementCount;
            cd.HasBackingCapacity = size.HasCapacity;
            cd.BackingCapacity = size.Capacity;
            cd.HasEmptySlotRatio = size.HasCapacity && size.ElementCount <= size.Capacity;
            cd.EmptySlotRatio = cd.HasEmptySlotRatio
                ? Math.Round(100.0 * (size.Capacity - size.ElementCount) / size.Capacity, 1) : 0.0;
        }

        private void BuildCollectionDiagnostics(
            HprofAnalysisResult result,
            List<CollectionCandidate> candidates,
            Dictionary<long, int> arrayLengths,
            Dictionary<long, long[]> sampledArrayElems,
            Dictionary<long, KeyValuePair<long, long>> sampledMapNodes,
            PagedObjectIdMap idMap,
            PagedIntArray idom,
            PagedLongArray retainedBytes,
            PagedIntArray nodeClassIdx,
            GcRootPathFinder paths,
            List<ClassMeta> classList,
            long heapDenominator)
        {
            List<CollectionDiagnostic> diags = new List<CollectionDiagnostic>(256);
            Dictionary<long, CollectionCandidate> candByObjId = new Dictionary<long, CollectionCandidate>(candidates.Count);
            for (int i = 0; i < candidates.Count; i++)
                candByObjId[candidates[i].ObjectId] = candidates[i];

            // A HashSet / LinkedHashSet is reported with its backing map's size. Do not list
            // that internal map again as a second "oversized collection" of almost the same size.
            HashSet<long> reportedThroughSet = new HashSet<long>();
            for (int i = 0; i < candidates.Count; i++)
            {
                CollectionCandidate cc = candidates[i];
                if (cc.IsMapDelegate && cc.BackingArrayId != 0 && cc.NodeIdx > 0 && idom[cc.NodeIdx] >= 0 &&
                    candByObjId.ContainsKey(cc.BackingArrayId))
                    reportedThroughSet.Add(cc.BackingArrayId);
            }

            for (int i = 0; i < candidates.Count; i++)
            {
                CollectionCandidate cc = candidates[i];
                if (cc.NodeIdx <= 0 || idom[cc.NodeIdx] < 0) continue;
                if (reportedThroughSet.Contains(cc.ObjectId)) continue;

                CollectionSizeInfo size = ResolveCollectionSize(cc, candByObjId, arrayLengths);
                if (!size.HasElementCount) continue;
                long effectiveBackingId = size.BackingArrayId;

                long ret = retainedBytes[cc.NodeIdx];
                if (size.ElementCount < _opts.MinCollectionElements && ret < Math.Max(256 * 1024L, heapDenominator / 200L))
                    continue;

                CollectionDiagnostic cd = new CollectionDiagnostic();
                cd.ObjectId = cc.ObjectId;
                cd.ObjectIdHex = "0x" + cc.ObjectId.ToString("X");
                cd.CollectionClassName = classList[cc.ClassIdx].FormattedName;
                ApplyCollectionSize(cd, size);
                cd.ShallowBytes = cc.ShallowBytes;
                cd.RetainedBytes = ret;
                cd.HasRetainedBytes = true;
                cd.RetainedPercent = heapDenominator > 0 ? Math.Round(100.0 * ret / heapDenominator, 2) : 0.0;

                // Sample entry content types
                long[] sampleIds;
                if (effectiveBackingId != 0 && sampledArrayElems.TryGetValue(effectiveBackingId, out sampleIds) && sampleIds.Length > 0)
                {
                    Dictionary<string, int> contentTypes = new Dictionary<string, int>();
                    for (int s = 0; s < sampleIds.Length; s++)
                    {
                        KeyValuePair<long, long> kv;
                        if (sampledMapNodes.TryGetValue(sampleIds[s], out kv))
                        {
                            string kType = ResolveObjClassName(kv.Key, idMap, nodeClassIdx, classList);
                            string vType = ResolveObjClassName(kv.Value, idMap, nodeClassIdx, classList);
                            string pair = kType + " => " + vType;
                            int cnt;
                            contentTypes[pair] = contentTypes.TryGetValue(pair, out cnt) ? (cnt + 1) : 1;
                        }
                        else
                        {
                            string eType = ResolveObjClassName(sampleIds[s], idMap, nodeClassIdx, classList);
                            int cnt;
                            contentTypes[eType] = contentTypes.TryGetValue(eType, out cnt) ? (cnt + 1) : 1;
                        }
                    }
                    cd.SampleContentTypes = FormatTopCounts(contentTypes, 2);
                }
                else
                {
                    cd.SampleContentTypes = "-";
                }

                diags.Add(cd);
            }

            diags.Sort(delegate(CollectionDiagnostic a, CollectionDiagnostic b)
            {
                return b.RetainedBytes.CompareTo(a.RetainedBytes);
            });

            int max = Math.Max(20, _opts.TopCollections);
            for (int i = 0; i < diags.Count && i < max; i++)
            {
                CollectionDiagnostic cd = diags[i];
                cd.Rank = i + 1;
                int ni = idMap.Lookup(cd.ObjectId);
                if (ni > 0)
                {
                    GcRootPath rootPath = paths.Describe(ni);
                    cd.OwnerGcRootPath = rootPath.Path;
                    cd.OwnerClassName = rootPath.Holder;
                    // Bare holding class name (without .fieldName) so time-series suspect scoring
                    // can match CollectionOwnerPoints against real HPROF results.
                    cd.OwnerHolderClassName = rootPath.HolderClassIdx >= 0 ? classList[rootPath.HolderClassIdx].FormattedName : "";
                    // The holder's own layer (WAR:<app>, JBOSS_EAP, ...), not a guess from its name
                    // without the ClassLoader (which classified many WAR classes as APP_CANDIDATE).
                    cd.OwnerLayer = rootPath.HolderClassIdx >= 0 ? classList[rootPath.HolderClassIdx].Layer : "";
                }
                result.OversizedCollections.Add(cd);
            }
        }

        private static string ResolveObjClassName(long objId, PagedObjectIdMap idMap, PagedIntArray nodeClassIdx, List<ClassMeta> classList)
        {
            if (objId == 0) return "null";
            int ni = idMap.Lookup(objId);
            if (ni <= 0) return "Object";
            return ShortClassName(classList[nodeClassIdx[ni]].FormattedName);
        }

        private static string ShortClassName(string fullName)
        {
            if (string.IsNullOrEmpty(fullName)) return "?";
            int idx = fullName.LastIndexOf('.');
            return (idx >= 0 && idx < fullName.Length - 1) ? fullName.Substring(idx + 1) : fullName;
        }

        private void BuildThreadLocalDiagnostics(
            HprofAnalysisResult result,
            Dictionary<long, ThreadRecord> threadsByObjId,
            Dictionary<long, long> threadLocalMapToTableId,
            Dictionary<long, long[]> tlTableElements,
            Dictionary<long, KeyValuePair<long, long>> tlEntryKeyVal,
            PagedObjectIdMap idMap,
            PagedIntArray idom,
            PagedLongArray retainedBytes,
            PagedIntArray nodeShallow,
            PagedIntArray nodeClassIdx,
            List<ClassMeta> classList)
        {
            List<ThreadLocalDiagnostic> list = new List<ThreadLocalDiagnostic>();

            foreach (ThreadRecord tr in threadsByObjId.Values)
            {
                if (tr.ThreadLocalsId == 0) continue;
                if (idom != null && idMap != null)
                {
                    int tn = idMap.Lookup(tr.ThreadObjId);
                    if (tn <= 0 || idom[tn] < 0) continue;
                }
                long tblId;
                if (!threadLocalMapToTableId.TryGetValue(tr.ThreadLocalsId, out tblId)) continue;
                long[] entryIds;
                if (!tlTableElements.TryGetValue(tblId, out entryIds) || entryIds == null) continue;

                string tName = tr.ResolvedName ?? "";
                bool isWorker = tName.StartsWith("default task-", StringComparison.OrdinalIgnoreCase) ||
                                tName.StartsWith("default I/O-", StringComparison.OrdinalIgnoreCase) ||
                                tName.StartsWith("XNIO-", StringComparison.OrdinalIgnoreCase) ||
                                tName.Contains("ManagedExecutor") ||
                                tName.Contains("EJB default") ||
                                tName.Contains("Worker") ||
                                tName.Contains("pool-");

                for (int i = 0; i < entryIds.Length; i++)
                {
                    long eid = entryIds[i];
                    if (eid == 0) continue;
                    KeyValuePair<long, long> kv;
                    if (!tlEntryKeyVal.TryGetValue(eid, out kv)) continue;

                    long keyId = kv.Key;
                    long valId = kv.Value;
                    if (valId == 0) continue;

                    string keyCls = "<GC 済み ThreadLocal (Stale エントリ)>";
                    string keyLayer = "JDK";
                    if (keyId != 0 && idMap != null)
                    {
                        int kn = idMap.Lookup(keyId);
                        if (kn > 0)
                        {
                            keyCls = classList[nodeClassIdx[kn]].FormattedName;
                            keyLayer = classList[nodeClassIdx[kn]].Layer;
                        }
                    }

                    string valCls = "Object";
                    string valLayer = "JDK";
                    long valShallow = 0;
                    long valRetained = 0;
                    if (idMap != null)
                    {
                        int vn = idMap.Lookup(valId);
                        if (vn > 0)
                        {
                            ClassMeta vcm = classList[nodeClassIdx[vn]];
                            valCls = vcm.FormattedName;
                            valLayer = vcm.Layer;
                            valShallow = nodeShallow[vn];
                            valRetained = retainedBytes != null ? retainedBytes[vn] : valShallow;
                        }
                    }

                    bool isStale = (keyId == 0);
                    bool isAppRelated = ClassClassifier.IsActionableAppLayer(valLayer) || ClassClassifier.IsActionableAppLayer(keyLayer);
                    bool isHeavy = valRetained >= 64 * 1024L;

                    // Report all WAR/APP ThreadLocals, stale entries with non-trivial values, or heavy entries
                    if (!isAppRelated && !isHeavy && !(isStale && valRetained >= 4096)) continue;

                    ThreadLocalDiagnostic tld = new ThreadLocalDiagnostic();
                    tld.ThreadName = tName;
                    tld.IsUndertowOrWorkerThread = isWorker;
                    tld.ThreadTopFrame = tr.TopFrame ?? "";
                    tld.ThreadLocalKeyClass = keyCls;
                    tld.ValueClassName = valCls;
                    tld.ValueLayer = valLayer;
                    tld.ValueShallowBytes = valShallow;
                    tld.ValueRetainedBytes = valRetained;

                    if (isWorker && (isAppRelated || isStale || valRetained >= 1024 * 1024L))
                    {
                        tld.RiskLevel = "CRITICAL";
                        // The message states the condition that actually triggered CRITICAL.
                        if (isStale)
                            tld.Note = "プールスレッドに、キーが GC 済みの Stale ThreadLocal エントリが残っています。remove() 漏れによるメモリ / ClassLoader リークの可能性があります。";
                        else if (isAppRelated)
                            tld.Note = "ワーカースレッドの ThreadLocal がアプリに関連付いています。処理終了時に finally で ThreadLocal.remove() を呼んでいるか確認してください。";
                        else
                            tld.Note = "ワーカースレッドに 1 MB 以上の ThreadLocal 値が残っています。スレッドの再利用で解放されないため、remove() の呼び出しを確認してください。";
                    }
                    else if (isAppRelated || valRetained >= 256 * 1024L)
                    {
                        tld.RiskLevel = "HIGH";
                        tld.Note = "ThreadLocal にアプリのオブジェクトまたは大きなデータが保持されています。ライフサイクルと remove() の呼び出しを確認してください。";
                    }
                    else
                    {
                        tld.RiskLevel = "MEDIUM";
                        tld.Note = "ThreadLocal エントリを検出しました。スレッドの再利用時に肥大化しないか確認してください。";
                    }
                    list.Add(tld);
                }
            }

            list.Sort(delegate(ThreadLocalDiagnostic a, ThreadLocalDiagnostic b)
            {
                int cmp = b.ValueRetainedBytes.CompareTo(a.ValueRetainedBytes);
                if (cmp != 0) return cmp;
                return b.IsUndertowOrWorkerThread.CompareTo(a.IsUndertowOrWorkerThread);
            });

            int max = Math.Min(list.Count, 200);
            for (int i = 0; i < max; i++) result.ThreadLocals.Add(list[i]);
        }

        private void PopulateClassSampleGcRoots(
            HprofAnalysisResult result,
            int nodeCount,
            PagedIntArray idom,
            PagedLongArray retainedBytes,
            PagedIntArray nodeShallow,
            PagedIntArray nodeClassIdx,
            PagedByteArray nodeKind,
            GcRootPathFinder paths,
            List<ClassMeta> classList)
        {
            // Find the single heaviest reachable instance for the top 150 classes by Retained or Shallow size
            List<ClassMeta> sorted = new List<ClassMeta>(classList);
            sorted.Sort(delegate(ClassMeta a, ClassMeta b)
            {
                long va = Math.Max(a.RetainedBytes, a.ShallowBytes);
                long vb = Math.Max(b.RetainedBytes, b.ShallowBytes);
                return vb.CompareTo(va);
            });

            // Indexed by class index: the node loop below runs once per object.
            bool[] isTarget = new bool[classList.Count];
            int maxClasses = Math.Min(sorted.Count, 150);
            for (int i = 0; i < maxClasses; i++) isTarget[sorted[i].Index] = true;
            // Also include all WAR/APP classes with >10KB shallow or retained (covers 0-instance static holders)
            for (int i = 0; i < classList.Count; i++)
            {
                if (ClassClassifier.IsActionableAppLayer(classList[i].Layer) &&
                    Math.Max(classList[i].ShallowBytes, classList[i].RetainedBytes) >= 10240)
                    isTarget[i] = true;
            }

            int[] bestNode = new int[classList.Count];
            long[] bestSize = new long[classList.Count];
            // Fallback for 0-instance static-holder classes whose Class object retains external objects via static fields.
            int[] bestClassNode = new int[classList.Count];
            long[] bestClassSize = new long[classList.Count];
            for (int v = 1; v <= nodeCount; v++)
            {
                int ci = nodeClassIdx[v];
                if (!isTarget[ci] || idom[v] < 0) continue;
                long sz = retainedBytes[v];
                if (nodeKind[v] == NODE_KIND_CLASS)
                {
                    ClassMeta cm = classList[ci];
                    if (cm.StaticRefFields != null && cm.StaticRefFields.Length > 0 && sz > nodeShallow[v] &&
                        (bestClassNode[ci] == 0 || sz > bestClassSize[ci]))
                    {
                        bestClassSize[ci] = sz;
                        bestClassNode[ci] = v;
                    }
                    continue;
                }
                if (bestNode[ci] == 0 || sz > bestSize[ci])
                {
                    bestSize[ci] = sz;
                    bestNode[ci] = v;
                }
            }

            // The same class name can be defined by several ClassLoaders: keep the heaviest instance sample.
            Dictionary<string, long> sampleSize = new Dictionary<string, long>(StringComparer.Ordinal);
            for (int ci = 0; ci < classList.Count; ci++)
            {
                if (bestNode[ci] == 0) continue;
                string clsName = classList[ci].FormattedName;
                long previous;
                if (sampleSize.TryGetValue(clsName, out previous) && previous >= bestSize[ci]) continue;
                sampleSize[clsName] = bestSize[ci];
                GcRootPath rootPath = paths.Describe(bestNode[ci]);
                result.ClassSampleGcRootPaths[clsName] = rootPath.Path;
                result.ClassSampleHolders[clsName] = rootPath.Holder;
            }

            // Only when a class has no reachable instance at all, fall back to its static-holder Class object.
            Dictionary<string, long> classSampleSize = new Dictionary<string, long>(StringComparer.Ordinal);
            for (int ci = 0; ci < classList.Count; ci++)
            {
                if (bestClassNode[ci] == 0) continue;
                string clsName = classList[ci].FormattedName;
                if (sampleSize.ContainsKey(clsName)) continue;
                long previous;
                if (classSampleSize.TryGetValue(clsName, out previous) && previous >= bestClassSize[ci]) continue;
                classSampleSize[clsName] = bestClassSize[ci];
                GcRootPath rootPath = paths.Describe(bestClassNode[ci]);
                result.ClassSampleGcRootPaths[clsName] = rootPath.Path;
                result.ClassSampleHolders[clsName] = rootPath.Holder;
            }
        }

        private void BuildStreamingDiagnostics(
            HprofAnalysisResult result,
            List<ClassMeta> classList,
            Dictionary<long, string> classLoaderNames,
            List<CollectionCandidate> candidates,
            Dictionary<long, int> arrayLengths,
            Dictionary<long, ThreadRecord> threadsByObjId,
            Dictionary<long, long> threadLocalMapToTableId,
            Dictionary<long, long[]> tlTableElements,
            Dictionary<long, KeyValuePair<long, long>> tlEntryKeyVal)
        {
            BuildClassLoaderDiagnostics(result, classList, classLoaderNames, null, null, null, null, null, result.TotalShallowBytes);

            // Top collections by element count (no object graph: retained size is unknown).
            // Sizes are resolved like the graph builder: a HashSet reports its backing map's size
            // and that internal map is not listed twice; collections of unknown size are skipped
            // instead of showing -1.
            Dictionary<long, CollectionCandidate> candByObjId = new Dictionary<long, CollectionCandidate>(candidates.Count);
            for (int i = 0; i < candidates.Count; i++) candByObjId[candidates[i].ObjectId] = candidates[i];
            HashSet<long> reportedThroughSet = new HashSet<long>();
            for (int i = 0; i < candidates.Count; i++)
            {
                if (candidates[i].IsMapDelegate && candByObjId.ContainsKey(candidates[i].BackingArrayId))
                    reportedThroughSet.Add(candidates[i].BackingArrayId);
            }
            List<CollectionDiagnostic> streamed = new List<CollectionDiagnostic>();
            for (int i = 0; i < candidates.Count; i++)
            {
                CollectionCandidate cc = candidates[i];
                if (reportedThroughSet.Contains(cc.ObjectId)) continue;
                CollectionSizeInfo size = ResolveCollectionSize(cc, candByObjId, arrayLengths);
                if (!size.HasElementCount) continue;
                CollectionDiagnostic cd = new CollectionDiagnostic
                {
                    ObjectId = cc.ObjectId,
                    ObjectIdHex = "0x" + cc.ObjectId.ToString("X"),
                    CollectionClassName = classList[cc.ClassIdx].FormattedName,
                    ShallowBytes = cc.ShallowBytes,
                    // No object graph: retained size is not computed (HasRetainedBytes = false).
                    OwnerClassName = "(Streaming モードのため未解決)",
                    OwnerLayer = "N/A",
                    OwnerGcRootPath = "(Streaming モードのため GC Root 経路は算出していません)",
                    SampleContentTypes = "-"
                };
                ApplyCollectionSize(cd, size);
                streamed.Add(cd);
            }
            streamed.Sort(delegate(CollectionDiagnostic a, CollectionDiagnostic b) { return b.ElementCount.CompareTo(a.ElementCount); });
            int maxC = Math.Min(streamed.Count, Math.Max(20, _opts.TopCollections));
            for (int i = 0; i < maxC; i++)
            {
                streamed[i].Rank = i + 1;
                result.OversizedCollections.Add(streamed[i]);
            }

            // ThreadLocal entries per thread. Streaming Mode has no object graph, so key/value
            // class names and sizes cannot be resolved; report per-thread entry counts
            // (including stale entries whose key was GC'd) with placeholder class names,
            // mirroring the placeholder convention used for collections/statics above.
            // Previously these parameters were accepted but never used, so the ThreadLocal
            // sheet was silently empty in Streaming Mode.
            List<ThreadLocalDiagnostic> tlList = new List<ThreadLocalDiagnostic>();
            foreach (ThreadRecord tr in threadsByObjId.Values)
            {
                if (tr.ThreadLocalsId == 0) continue;
                long tblId;
                if (!threadLocalMapToTableId.TryGetValue(tr.ThreadLocalsId, out tblId)) continue;
                long[] entryIds;
                if (!tlTableElements.TryGetValue(tblId, out entryIds) || entryIds == null) continue;

                int live = 0;
                int stale = 0;
                for (int i = 0; i < entryIds.Length; i++)
                {
                    long eid = entryIds[i];
                    if (eid == 0) continue;
                    KeyValuePair<long, long> kv;
                    if (!tlEntryKeyVal.TryGetValue(eid, out kv)) continue;
                    if (kv.Value == 0) continue;
                    if (kv.Key == 0) stale++;
                    else live++;
                }
                if (live + stale == 0) continue;

                string tName = tr.ResolvedName ?? "";
                bool isWorker = tName.StartsWith("default task-", StringComparison.OrdinalIgnoreCase) ||
                                tName.StartsWith("default I/O-", StringComparison.OrdinalIgnoreCase) ||
                                tName.StartsWith("XNIO-", StringComparison.OrdinalIgnoreCase) ||
                                tName.Contains("ManagedExecutor") ||
                                tName.Contains("EJB default") ||
                                tName.Contains("Worker") ||
                                tName.Contains("pool-");

                ThreadLocalDiagnostic tld = new ThreadLocalDiagnostic();
                tld.ThreadName = tName;
                tld.IsUndertowOrWorkerThread = isWorker;
                tld.ThreadTopFrame = tr.TopFrame ?? "";
                tld.ThreadLocalKeyClass = "(Streaming モードのため未解決)";
                tld.ValueClassName = string.Format("値あり {0} 件（うちキー解放済み {1} 件）", live + stale, stale);
                tld.ValueLayer = "N/A";
                tld.ValueShallowBytes = 0;
                tld.ValueRetainedBytes = 0;
                if (isWorker && stale > 0)
                {
                    tld.RiskLevel = "HIGH";
                    tld.Note = "プールスレッドに、キーが GC 済みの Stale ThreadLocal エントリが残っています。remove() 漏れの可能性があります (Streaming モードのためクラス名とサイズは未解決です。Full / Pruned モードで再解析してください)。";
                }
                else if (isWorker)
                {
                    tld.RiskLevel = "MEDIUM";
                    tld.Note = "プールスレッドに ThreadLocal エントリが残っています (Streaming モードのためクラス名とサイズは未解決です。Full / Pruned モードで再解析してください)。";
                }
                else
                {
                    tld.RiskLevel = "MEDIUM";
                    tld.Note = "ThreadLocal エントリを検出しました (Streaming モードのためクラス名とサイズは未解決です。Full / Pruned モードで再解析してください)。";
                }
                tlList.Add(tld);
            }
            tlList.Sort(delegate(ThreadLocalDiagnostic a, ThreadLocalDiagnostic b)
            {
                return b.IsUndertowOrWorkerThread.CompareTo(a.IsUndertowOrWorkerThread);
            });
            int maxTl = Math.Min(tlList.Count, 200);
            for (int i = 0; i < maxTl; i++) result.ThreadLocals.Add(tlList[i]);

            // Static fields on WAR/APP classes
            int rank = 0;
            for (int i = 0; i < classList.Count && rank < _opts.TopStaticHolders; i++)
            {
                ClassMeta cm = classList[i];
                if (!ClassClassifier.IsActionableAppLayer(cm.Layer)) continue;
                for (int s = 0; s < cm.StaticRefFields.Length && rank < _opts.TopStaticHolders; s++)
                {
                    rank++;
                    result.StaticHolders.Add(new StaticHolderDiagnostic
                    {
                        Rank = rank,
                        OwnerClassName = cm.FormattedName,
                        Layer = cm.Layer,
                        ClassLoaderName = cm.ClassLoaderName,
                        FieldName = cm.StaticRefFields[s].Name,
                        TargetClassName = "(Streaming モードのため未解決)",
                        TargetObjectId = cm.StaticRefFields[s].RefId,
                        TargetObjectIdHex = "0x" + cm.StaticRefFields[s].RefId.ToString("X"),
                        Detail = "WAR/APP クラスの null 以外の Static 参照フィールド (Streaming モードのため保持量は未算出)"
                    });
                }
            }
        }

        private void BuildClassAndLayerSummaries(HprofAnalysisResult result, List<ClassMeta> classList, long totalShallow, Dictionary<string, long> layerRetainedMap, Dictionary<string, long> pkgRetainedMap)
        {
            Dictionary<string, LayerSummary> layerMap = new Dictionary<string, LayerSummary>(StringComparer.Ordinal);
            Dictionary<string, PackageSummary> pkgMap = new Dictionary<string, PackageSummary>(StringComparer.Ordinal);

            for (int i = 0; i < classList.Count; i++)
            {
                ClassMeta cm = classList[i];
                if (cm.InstanceCount == 0 && cm.ShallowBytes == 0 && cm.RetainedBytes == 0) continue;

                string pkg = ClassClassifier.ExtractPackagePrefix(cm.FormattedName, 3);
                HprofClassStat st = new HprofClassStat
                {
                    ClassObjectId = cm.ClassObjectId,
                    RawName = cm.RawName,
                    ClassName = cm.FormattedName,
                    PackagePrefix = pkg,
                    Layer = cm.Layer,
                    ClassLoaderId = cm.ClassLoaderId,
                    ClassLoaderName = cm.ClassLoaderName,
                    InstanceCount = cm.InstanceCount,
                    ShallowBytes = cm.ShallowBytes,
                    RetainedBytes = cm.RetainedBytes,
                    SameNameOverlapBytes = cm.SameNameOverlapBytes
                };
                result.ClassStats.Add(st);

                LayerSummary ls;
                if (!layerMap.TryGetValue(cm.Layer, out ls))
                {
                    ls = new LayerSummary { Layer = cm.Layer };
                    layerMap[cm.Layer] = ls;
                }
                ls.ClassCount++;
                ls.InstanceCount += cm.InstanceCount;
                ls.ShallowBytes += cm.ShallowBytes;
                ls.RetainedBytes += cm.RetainedBytes;

                string pkgKey = cm.Layer + "|" + pkg;
                PackageSummary ps;
                if (!pkgMap.TryGetValue(pkgKey, out ps))
                {
                    ps = new PackageSummary { PackagePrefix = pkg, Layer = cm.Layer };
                    pkgMap[pkgKey] = ps;
                }
                ps.ClassCount++;
                ps.InstanceCount += cm.InstanceCount;
                ps.ShallowBytes += cm.ShallowBytes;
                ps.RetainedBytes += cm.RetainedBytes;
            }

            result.ClassStats.Sort(delegate(HprofClassStat a, HprofClassStat b)
            {
                int c = b.ShallowBytes.CompareTo(a.ShallowBytes);
                return c != 0 ? c : b.RetainedBytes.CompareTo(a.RetainedBytes);
            });

            foreach (LayerSummary ls in layerMap.Values)
            {
                long exactRet;
                if (layerRetainedMap != null && layerRetainedMap.TryGetValue(ls.Layer, out exactRet))
                    ls.RetainedBytes = exactRet;
                ls.ShallowPercent = totalShallow > 0 ? Math.Round(100.0 * ls.ShallowBytes / totalShallow, 2) : 0.0;
                result.LayerSummaries.Add(ls);
            }
            result.LayerSummaries.Sort(delegate(LayerSummary a, LayerSummary b) { return b.ShallowBytes.CompareTo(a.ShallowBytes); });

            List<PackageSummary> pkgs = new List<PackageSummary>(pkgMap.Values);
            foreach (PackageSummary ps in pkgs)
            {
                long exactRet;
                if (pkgRetainedMap != null && pkgRetainedMap.TryGetValue(ps.Layer + "|" + ps.PackagePrefix, out exactRet))
                    ps.RetainedBytes = exactRet;
                ps.ShallowPercent = totalShallow > 0 ? Math.Round(100.0 * ps.ShallowBytes / totalShallow, 2) : 0.0;
            }
            pkgs.Sort(delegate(PackageSummary a, PackageSummary b)
            {
                int c = b.ShallowBytes.CompareTo(a.ShallowBytes);
                return c != 0 ? c : b.RetainedBytes.CompareTo(a.RetainedBytes);
            });
            int maxPkg = Math.Min(pkgs.Count, 150);
            for (int i = 0; i < maxPkg; i++) result.PackageSummaries.Add(pkgs[i]);
        }

        private static string DescribeResource(HprofAnalysisResult result, string label, ClassMeta cm)
        {
            string retained = result.HasComputedRetained
                ? string.Format("{0:N2} MB", cm.RetainedBytes / (1024.0 * 1024.0)) : "N/A";
            return string.Format("{0} {1:N0} 件（Retained {2}）", label, cm.InstanceCount, retained);
        }

        private void BuildJBossResourceDiagnostics(HprofAnalysisResult result, List<ClassMeta> classList, long directBufferCap)
        {
            // Duplicate WAR ClassLoader check
            HashSet<string> reportedDupModules = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < result.ClassLoaders.Count; i++)
            {
                ClassLoaderDiagnostic cld = result.ClassLoaders[i];
                // Populate JBoss resource diagnostics with clean Japanese descriptions
                if (cld.IsWarDeployment && cld.DuplicateCountForSameModule > 1 && reportedDupModules.Add(cld.ModuleName ?? ""))
                {
                    result.JBossDiagnostics.Add(new JBossResourceDiagnostic
                    {
                        Category = "CLASSLOADER_LEAK",
                        ClassName = cld.ModuleName,
                        InstanceCount = cld.DuplicateCountForSameModule,
                        ShallowBytes = cld.TotalShallowBytes,
                        RetainedBytes = cld.RetainedBytes,
                        RiskLevel = "CRITICAL",
                        Detail = string.Format("同一 WAR ({0}) の ModuleClassLoader が {1} 個存在します。", cld.ModuleName, cld.DuplicateCountForSameModule),
                        Remediation = "再デプロイ時の JDBC ドライバ登録・ThreadLocal・Logger・MBean・Timer スレッドの停止漏れを確認してください。"
                    });
                }
            }

            // Scan classes for JBoss EAP 8.1 / Undertow / Weld CDI / Hibernate / JDBC / Native Off-Heap risk patterns
            for (int i = 0; i < classList.Count; i++)
            {
                ClassMeta cm = classList[i];
                if (cm.InstanceCount == 0) continue;
                string n = cm.FormattedName;

                // 1. HTTP Sessions (Undertow in-memory / distributable), same rule as HttpSessionCount
                if (IsHttpSessionClassName(n))
                {
                    string risk = (cm.RetainedBytes >= 50L * 1024 * 1024 || cm.InstanceCount >= 5000) ? "HIGH"
                                : (cm.RetainedBytes >= 10L * 1024 * 1024 || cm.InstanceCount >= 1000) ? "MEDIUM" : "INFO";
                    result.JBossDiagnostics.Add(new JBossResourceDiagnostic
                    {
                        Category = "HTTP_SESSION",
                        ClassName = n,
                        InstanceCount = cm.InstanceCount,
                        ShallowBytes = cm.ShallowBytes,
                        RetainedBytes = cm.RetainedBytes,
                        RiskLevel = risk,
                        Detail = DescribeResource(result, "HTTP セッション", cm),
                        Remediation = "session-timeout の設定値、不要なセッション属性の削除、session.invalidate() の呼び忘れ、ステートレス化の余地を確認してください。"
                    });
                }
                // 2. Weld CDI contexts / beans
                else if (n.StartsWith("org.jboss.weld.contexts.") && (n.Contains("ContextualInstance") || n.Contains("ApplicationContext") || n.Contains("SessionContext") || n.Contains("ConversationContext")))
                {
                    if (cm.RetainedBytes >= 5L * 1024 * 1024 || cm.InstanceCount >= 5000)
                    {
                        result.JBossDiagnostics.Add(new JBossResourceDiagnostic
                        {
                            Category = "WELD_CDI",
                            ClassName = n,
                            InstanceCount = cm.InstanceCount,
                            ShallowBytes = cm.ShallowBytes,
                            RetainedBytes = cm.RetainedBytes,
                            RiskLevel = cm.RetainedBytes >= 50L * 1024 * 1024 ? "HIGH" : "MEDIUM",
                            Detail = DescribeResource(result, "Weld CDI のスコープ管理オブジェクト", cm),
                            Remediation = "@ApplicationScoped / @SessionScoped / @ConversationScoped Bean 内のコレクション蓄積や @Dependent リークを確認してください。"
                        });
                    }
                }
                // 3. Hibernate / JPA PersistenceContext / Session
                else if (n == "org.hibernate.internal.SessionImpl" || n == "org.hibernate.engine.internal.StatefulPersistenceContext" || n.Contains("EntityManagerImpl") || n.Contains("TransactionScopedEntityManager"))
                {
                    if (cm.InstanceCount >= 50 || cm.RetainedBytes >= 10L * 1024 * 1024)
                    {
                        result.JBossDiagnostics.Add(new JBossResourceDiagnostic
                        {
                            Category = "HIBERNATE_JPA",
                            ClassName = n,
                            InstanceCount = cm.InstanceCount,
                            ShallowBytes = cm.ShallowBytes,
                            RetainedBytes = cm.RetainedBytes,
                            RiskLevel = (cm.RetainedBytes >= 50L * 1024 * 1024 || cm.InstanceCount >= 500) ? "HIGH" : "MEDIUM",
                            Detail = DescribeResource(result, "JPA / Hibernate の永続化コンテキスト", cm),
                            Remediation = "バッチ処理中の EntityManager.flush() / clear() 不足、未クローズの EntityManager、長時間トランザクションを確認してください。"
                        });
                    }
                }
                // 4. JDBC / IronJacamar Connection & Statement Pools
                else if (n.StartsWith("org.jboss.jca.adapters.jdbc.Wrapped") || n.Contains("PreparedStatement") || n.Contains("ResultSet"))
                {
                    if (cm.InstanceCount >= 200 || cm.RetainedBytes >= 10L * 1024 * 1024)
                    {
                        result.JBossDiagnostics.Add(new JBossResourceDiagnostic
                        {
                            Category = "JDBC_POOL",
                            ClassName = n,
                            InstanceCount = cm.InstanceCount,
                            ShallowBytes = cm.ShallowBytes,
                            RetainedBytes = cm.RetainedBytes,
                            RiskLevel = cm.InstanceCount >= 1000 ? "HIGH" : "MEDIUM",
                            Detail = DescribeResource(result, "JDBC / JCA リソース", cm),
                            Remediation = "try-with-resources による Connection / PreparedStatement / ResultSet のクローズ漏れや、IronJacamar のプール設定を確認してください。"
                        });
                    }
                }
                // 5. Off-Heap / Native / ECS Container OOMKill Risk
                else if (n == "java.nio.DirectByteBuffer" || n == "java.util.zip.Inflater" || n == "java.util.zip.Deflater" || n == "java.util.zip.ZipFile" || n == "java.io.FileInputStream" || n == "java.net.Socket")
                {
                    long extra = (n == "java.nio.DirectByteBuffer") ? directBufferCap : 0;
                    bool flag = (n == "java.nio.DirectByteBuffer" && (extra >= 32L * 1024 * 1024 || cm.InstanceCount >= 500)) ||
                                (cm.InstanceCount >= 500);
                    if (flag)
                    {
                        result.JBossDiagnostics.Add(new JBossResourceDiagnostic
                        {
                            Category = "OFFHEAP_NATIVE",
                            ClassName = n,
                            InstanceCount = cm.InstanceCount,
                            ShallowBytes = cm.ShallowBytes,
                            RetainedBytes = cm.RetainedBytes,
                            ExtraMetricBytes = extra,
                            RiskLevel = n == "java.nio.DirectByteBuffer" ? "INFO" : (cm.InstanceCount >= 2000 ? "HIGH" : "MEDIUM"),
                            Detail = n == "java.nio.DirectByteBuffer"
                                ? string.Format("DirectByteBuffer {0:N0} 件 / 観測した論理容量の合計 {1:N2} MiB（ネイティブ実使用量は未測定）", cm.InstanceCount, extra / (1024.0 * 1024.0))
                                : string.Format("ネイティブリソース保持クラス {0:N0} 件（ECS コンテナ OOMKill / FD 枯渇リスク）", cm.InstanceCount),
                            Remediation = n == "java.nio.DirectByteBuffer"
                                ? "BufferPoolMXBean の direct / mapped の MemoryUsed とコンテナ実メモリ使用量を同じ時間帯で確認してください。"
                                : "Stream / Zip / Inflater / Deflater の close() 漏れや、ECS コンテナメモリの余裕を確認してください。"
                        });
                    }
                }
            }

            result.JBossDiagnostics.Sort(delegate(JBossResourceDiagnostic a, JBossResourceDiagnostic b)
            {
                int ra = RiskOrder(a.RiskLevel);
                int rb = RiskOrder(b.RiskLevel);
                if (ra != rb) return ra.CompareTo(rb);
                return b.RetainedBytes.CompareTo(a.RetainedBytes);
            });
        }

        private static int RiskOrder(string risk)
        {
            if (risk == "CRITICAL") return 0;
            if (risk == "HIGH") return 1;
            if (risk == "MEDIUM") return 2;
            return 3;
        }

        private static string FormatTopCounts(Dictionary<string, int> counts, int maxItems)
        {
            if (counts == null || counts.Count == 0) return "-";
            List<KeyValuePair<string, int>> list = new List<KeyValuePair<string, int>>(counts);
            list.Sort(delegate(KeyValuePair<string, int> a, KeyValuePair<string, int> b) { return b.Value.CompareTo(a.Value); });
            StringBuilder sb = new StringBuilder();
            int n = Math.Min(list.Count, maxItems);
            for (int i = 0; i < n; i++)
            {
                if (i > 0) sb.Append(", ");
                sb.Append(ShortClassName(list[i].Key)).Append(" x").Append(list[i].Value);
            }
            return sb.ToString();
        }
    }
}
