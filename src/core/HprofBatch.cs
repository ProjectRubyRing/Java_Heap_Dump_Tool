using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Threading;

namespace JavaHeapDumpTool
{
    // Analyzes the dumps of a comparison at the same time, as far as the free memory allows.
    // Results and errors are the same as with one Analyze call after another.
    public sealed class HprofBatch : IDisposable
    {
        private sealed class Job
        {
            public string FilePath, Phase, SnapshotId;
            public long Memory;
            public Thread Thread;
            public HprofAnalysisResult Result;
            public ExceptionDispatchInfo Error;
        }

        private readonly AnalysisOptions _options;
        private readonly List<Job> _jobs = new List<Job>();
        private readonly CancellationTokenSource _stop = new CancellationTokenSource();
        private readonly object _gate = new object();
        private long _freeMemory;
        private int _next;
        private int _running;
        private bool _disposed;

        public HprofBatch(AnalysisOptions options)
        {
            _options = options;
        }

        // How many dumps can be analyzed at the same time. Known after Start.
        public int MaxParallel { get; private set; }

        public void Add(string filePath, string phase, string snapshotId)
        {
            long size = new FileInfo(filePath).Length;
            // The object graph needs up to three times the size of the dump, and compression
            // usually saves about four fifths of it.
            if (filePath.EndsWith(".gz", StringComparison.OrdinalIgnoreCase)) size *= 5;
            _jobs.Add(new Job { FilePath = filePath, Phase = phase, SnapshotId = snapshotId, Memory = 3 * size + (100L << 20) });
        }

        public void Start()
        {
            Start(FreePhysicalMemory() / 10 * 7);
        }

        // Without a known amount of free memory, one dump is analyzed after the other.
        internal void Start(long memoryLimit)
        {
            _freeMemory = memoryLimit;
            long needed = 0;
            foreach (Job job in _jobs)
            {
                needed += job.Memory;
                if (MaxParallel == Environment.ProcessorCount || (MaxParallel > 0 && needed > memoryLimit)) break;
                MaxParallel++;
            }
            CultureInfo culture = Thread.CurrentThread.CurrentCulture, uiCulture = Thread.CurrentThread.CurrentUICulture;
            for (int i = 0; i < _jobs.Count; i++)
            {
                int index = i;
                Thread thread = new Thread(delegate() { Run(index); }) { IsBackground = true, Name = "HPROF " + (i + 1) };
                thread.CurrentCulture = culture;
                thread.CurrentUICulture = uiCulture;
                _jobs[i].Thread = thread;
            }
            foreach (Job job in _jobs) job.Thread.Start();
        }

        private void Run(int index)
        {
            Job job = _jobs[index];
            lock (_gate)
            {
                // In the given order: a small dump does not overtake a large one that waits for memory.
                while (index != _next || (_running > 0 && (_freeMemory < job.Memory || _running == Environment.ProcessorCount)))
                    Monitor.Wait(_gate);
                _next++;
                _running++;
                _freeMemory -= job.Memory;
                Monitor.PulseAll(_gate);
            }
            try
            {
                _stop.Token.ThrowIfCancellationRequested();
                job.Result = new HprofAnalyzer(_options, _stop.Token).Analyze(job.FilePath, job.Phase, job.SnapshotId);
            }
            catch (Exception ex)
            {
                job.Error = ExceptionDispatchInfo.Capture(ex);
            }
            lock (_gate)
            {
                _running--;
                _freeMemory += job.Memory;
                Monitor.PulseAll(_gate);
            }
        }

        // False after the timeout, so that a script can be stopped with Ctrl+C while it waits.
        public bool Wait(int index, int milliseconds)
        {
            return _jobs[index].Thread.Join(milliseconds);
        }

        public HprofAnalysisResult GetResult(int index)
        {
            Job job = _jobs[index];
            job.Thread.Join();
            if (job.Error != null) job.Error.Throw();
            return job.Result;
        }

        // Stops what is still running, for example after an error in another dump, and waits
        // until the files are closed.
        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _stop.Cancel();
            lock (_gate) Monitor.PulseAll(_gate);
            foreach (Job job in _jobs)
                if (job.Thread != null) job.Thread.Join();
            _stop.Dispose();
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct MemoryStatus
        {
            public uint Length, MemoryLoad;
            public ulong TotalPhysical, AvailablePhysical, TotalPageFile, AvailablePageFile, TotalVirtual, AvailableVirtual, AvailableExtendedVirtual;
        }

        [DllImport("kernel32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GlobalMemoryStatusEx(ref MemoryStatus status);

        // 0 when it is not known.
        private static long FreePhysicalMemory()
        {
            try
            {
                if (Environment.OSVersion.Platform == PlatformID.Win32NT)
                {
                    MemoryStatus status = new MemoryStatus();
                    status.Length = (uint)Marshal.SizeOf(typeof(MemoryStatus));
                    return GlobalMemoryStatusEx(ref status) ? (long)Math.Min(status.AvailablePhysical, (ulong)long.MaxValue) : 0;
                }
                foreach (string line in File.ReadLines("/proc/meminfo"))
                {
                    if (!line.StartsWith("MemAvailable:", StringComparison.Ordinal)) continue;
                    string kilobytes = line.Substring(13).Replace("kB", "").Trim();
                    return long.Parse(kilobytes, CultureInfo.InvariantCulture) * 1024;
                }
            }
            catch (Exception) { }
            return 0;
        }
    }
}
