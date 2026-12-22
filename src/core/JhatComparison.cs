using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace JavaHeapDumpTool
{
    public sealed class JhatSnapshot
    {
        internal struct Stats
        {
            public long Count, Bytes, Largest;
        }

        // By the class name as the rest of the report shows it. jhat writes JVM names ("[B", "[Ljava.lang.String;"),
        // and the names of lambda classes carry an address that differs from run to run.
        internal readonly Dictionary<string, Stats> Classes = new Dictionary<string, Stats>(StringComparer.Ordinal);
        public string FileName { get; private set; }
        public string Phase { get; private set; }
        public long RootCount { get; private set; }
        public long ClassDefinitions { get; private set; }
        public long Objects { get; private set; }
        public long Bytes { get; private set; }
        public int ClassCount { get { return Classes.Count; } }

        // Zero for a class without instances.
        internal Stats StatsOf(string className)
        {
            Stats found;
            Classes.TryGetValue(className, out found);
            return found;
        }

        private static long Number(string value)
        {
            return long.Parse(value, NumberStyles.None, CultureInfo.InvariantCulture);
        }

        public static JhatSnapshot Read(string path, SnapshotData source)
        {
            JhatSnapshot snapshot = new JhatSnapshot { FileName = source.FileName, Phase = source.Phase };
            using (StreamReader reader = new StreamReader(path, new UTF8Encoding(false, true)))
            {
                string[] header = (reader.ReadLine() ?? "").Split('\t');
                if (header.Length != 4 || header[0] != "JHAT1")
                    throw new InvalidDataException("jhat の集計形式を認識できません。");
                snapshot.RootCount = Number(header[1]);
                snapshot.ClassDefinitions = Number(header[2]);
                long rows = Number(header[3]);
                HashSet<string> jvmNames = new HashSet<string>(StringComparer.Ordinal);
                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    string[] fields = line.Split('\t');
                    if (fields.Length != 4 || string.IsNullOrWhiteSpace(fields[0]) || !jvmNames.Add(fields[0]))
                        throw new InvalidDataException("jhat のクラス行が不正です。");
                    Stats stats = new Stats { Count = Number(fields[1]), Bytes = Number(fields[2]), Largest = Number(fields[3]) };
                    if (stats.Count == 0 || stats.Largest > stats.Bytes || stats.Largest == 0 ||
                        (stats.Bytes - 1) / stats.Largest >= stats.Count)
                        throw new InvalidDataException("jhat のクラス集計値が不正です。");
                    checked
                    {
                        snapshot.Objects += stats.Count;
                        snapshot.Bytes += stats.Bytes;
                    }
                    string name = ClassClassifier.FormatJvmClassName(fields[0]);
                    Stats known = snapshot.StatsOf(name);
                    stats.Count += known.Count;
                    stats.Bytes += known.Bytes;
                    stats.Largest = Math.Max(stats.Largest, known.Largest);
                    snapshot.Classes[name] = stats;
                }
                if (rows == 0 || rows != jvmNames.Count || snapshot.Objects != source.TotalInstances ||
                    snapshot.ClassDefinitions > snapshot.Objects)
                    throw new InvalidDataException("jhat の集計が不完全、または HPROF のオブジェクト数と一致しません。");
            }
            return snapshot;
        }
    }

    // The tables of the jhat sheet. Columns with "増減" in the header are changes.
    public sealed class JhatComparison
    {
        private static readonly double[] Widths = { 52, 16, 16, 16, 16, 18, 18, 18, 14, 18, 18 };
        private static readonly double[] SeriesWidths = { 52, 16, 16, 16, 16, 16, 16, 16, 18, 18, 18, 18, 18, 14, 14, 18, 18, 18 };
        public double[] ColumnWidths { get { return During == null ? Widths : SeriesWidths; } }
        public string MeasurementNote { get { return (During == null ? (Before != null && After != null ? "増減は After − Before です。" : "")
            : "前半は Before → During、後半は During → After の増減です。") +
            "サイズは jhat の getSize() による推定値で、同名のクラスは合算しています。個々のオブジェクトが残っているかの確認や、リークの判定には使っていません。"; } }
        public string Status { get; set; }
        public string WarningMessage { get; set; }
        public string Version { get; set; }
        public bool HasData { get { return ClassRows != null; } }
        public JhatSnapshot Before { get; private set; }
        public JhatSnapshot During { get; private set; }
        public JhatSnapshot After { get; private set; }
        public string Title { get; private set; }
        public string Subtitle { get; private set; }
        public string Section { get; private set; }
        public string[] SummaryHeaders { get; private set; }
        public string[] ClassHeaders { get; private set; }
        public object[,] SummaryRows { get; private set; }
        public object[,] ClassRows { get; private set; }

        private static object Value(bool measured, long value)
        {
            return measured ? (object)value : "N/A";
        }

        public static JhatComparison Build(JhatSnapshot before, JhatSnapshot after, string version, int limit)
        {
            return BuildComparison(before, null, after, version, limit);
        }

        public static JhatComparison BuildSeries(JhatSnapshot before, JhatSnapshot during, JhatSnapshot after, string version, int limit)
        {
            if (before == null || during == null || during.Phase != "During" || after == null)
                throw new ArgumentException("jhat の3時点比較には Before / During / After が必要です。");
            return BuildComparison(before, during, after, version, limit);
        }

        private static string Change(JhatSnapshot.Stats from, JhatSnapshot.Stats to)
        {
            if (from.Count == 0 && to.Count == 0) return "該当なし";
            return from.Count == 0 ? "新規出現" : to.Count == 0 ? "消失" :
                to.Bytes > from.Bytes ? "増加" : to.Bytes < from.Bytes ? "減少" : "変化なし";
        }

        private static JhatComparison BuildComparison(JhatSnapshot before, JhatSnapshot during, JhatSnapshot after, string version, int limit)
        {
            bool series = during != null;
            bool hasB = before != null, hasA = after != null, pair = hasB && hasA;
            if (!hasB && !hasA) throw new ArgumentException("HPROF がありません。");
            if (pair && (before.Phase != "Before" || after.Phase != "After"))
                throw new ArgumentException("HPROF の比較フェーズが不正です。");

            JhatComparison result = new JhatComparison { Before = before, During = during, After = after, Version = version, Status = "Success" };
            if (series)
            {
                result.Title = "Java 8 jhat の分析結果（3時点の比較）";
                result.Subtitle = version + "  |  Before  " + before.FileName + "  |  During  " + during.FileName + "  |  After  " + after.FileName;
                result.SummaryHeaders = new string[] { "ヒープ全体", "Before", "During", "After", "前半の増減", "後半の増減" };
                result.ClassHeaders = new string[] {
                    "クラス名", "前半の変化", "後半の変化", "Before\n件数", "During\n件数", "After\n件数", "前半\n件数の増減", "後半\n件数の増減",
                    "Before\nサイズ (バイト)", "During\nサイズ (バイト)", "After\nサイズ (バイト)", "前半\nサイズの増減 (バイト)", "後半\nサイズの増減 (バイト)",
                    "前半\nサイズの増減率", "後半\nサイズの増減率", "Before\n最大の 1 件 (バイト)", "During\n最大の 1 件 (バイト)", "After\n最大の 1 件 (バイト)"
                };
            }
            else
            {
                string left = hasB ? before.Phase : "Before";
                string right = hasA ? after.Phase : "After";
                result.Title = "Java 8 jhat の分析結果（" + (pair ? "試験前後の比較" : "単一時点の集計") + "）";
                result.Subtitle = version + "  |  " + left + "  " + (hasB ? before.FileName : "N/A") +
                    "  |  " + right + "  " + (hasA ? after.FileName : "N/A");
                result.SummaryHeaders = new string[] { "ヒープ全体", left, right, "増減" };
                result.ClassHeaders = new string[] {
                    "クラス名", "サイズの変化", left + "\n件数", right + "\n件数", "件数の増減",
                    left + "\nサイズ (バイト)", right + "\nサイズ (バイト)", "サイズの増減\n(バイト)", "サイズの増減率",
                    left + "\n最大の 1 件 (バイト)", right + "\n最大の 1 件 (バイト)"
                };
            }

            // A missing file is N/A. An absent class in a complete snapshot contributes zero.
            JhatSnapshot b = before ?? new JhatSnapshot(), a = after ?? new JhatSnapshot();
            string[] labels = { "オブジェクト数", "合計サイズ (バイト)", "インスタンスがあるクラスの数（同名は 1 件）", "クラス定義の数", "GC Root の数" };
            long[] bv = { b.Objects, b.Bytes, b.ClassCount, b.ClassDefinitions, b.RootCount };
            long[] av = { a.Objects, a.Bytes, a.ClassCount, a.ClassDefinitions, a.RootCount };
            long[] mv = series ? new long[] { during.Objects, during.Bytes, during.ClassCount, during.ClassDefinitions, during.RootCount } : null;
            result.SummaryRows = new object[labels.Length, result.SummaryHeaders.Length];
            for (int i = 0; i < labels.Length; i++)
            {
                result.SummaryRows[i, 0] = labels[i];
                result.SummaryRows[i, 1] = Value(hasB, bv[i]);
                if (series)
                {
                    result.SummaryRows[i, 2] = mv[i];
                    result.SummaryRows[i, 3] = av[i];
                    result.SummaryRows[i, 4] = mv[i] - bv[i];
                    result.SummaryRows[i, 5] = av[i] - mv[i];
                    continue;
                }
                result.SummaryRows[i, 2] = Value(hasA, av[i]);
                result.SummaryRows[i, 3] = Value(pair, av[i] - bv[i]);
            }

            HashSet<string> names = new HashSet<string>(b.Classes.Keys, StringComparer.Ordinal);
            names.UnionWith(a.Classes.Keys);
            if (series) names.UnionWith(during.Classes.Keys);
            List<KeyValuePair<string, long>> sorted = new List<KeyValuePair<string, long>>();
            foreach (string name in names)
            {
                JhatSnapshot.Stats pre = b.StatsOf(name), post = a.StatsOf(name);
                // Rank only after merging. A large temporary allocation may have zero net change.
                long magnitude = Math.Abs(post.Bytes - pre.Bytes);
                if (series)
                {
                    JhatSnapshot.Stats mid = during.StatsOf(name);
                    magnitude = Math.Max(Math.Abs(mid.Bytes - pre.Bytes), Math.Abs(post.Bytes - mid.Bytes));
                }
                sorted.Add(new KeyValuePair<string, long>(name, magnitude));
            }
            sorted.Sort(delegate(KeyValuePair<string, long> x, KeyValuePair<string, long> y) {
                int order = y.Value.CompareTo(x.Value);
                return order != 0 ? order : StringComparer.Ordinal.Compare(x.Key, y.Key);
            });

            int count = Math.Min(sorted.Count, Math.Min(1048564, Math.Max(1, limit)));
            result.Section = string.Format(CultureInfo.InvariantCulture, "クラスごとの集計（{0}が大きい順に {1:N0} 件 / 全 {2:N0} 件）",
                series ? "前半・後半のどちらかのサイズの変化" : pair ? "サイズの変化" : "合計サイズ", count, sorted.Count);
            object[,] rows = new object[count, result.ClassHeaders.Length];
            for (int i = 0; i < count; i++)
            {
                string name = sorted[i].Key;
                JhatSnapshot.Stats pre = b.StatsOf(name), post = a.StatsOf(name);
                long delta = post.Bytes - pre.Bytes;
                rows[i, 0] = name;
                if (series)
                {
                    JhatSnapshot.Stats mid = during.StatsOf(name);
                    rows[i, 1] = Change(pre, mid);
                    rows[i, 2] = Change(mid, post);
                    rows[i, 3] = pre.Count;
                    rows[i, 4] = mid.Count;
                    rows[i, 5] = post.Count;
                    rows[i, 6] = mid.Count - pre.Count;
                    rows[i, 7] = post.Count - mid.Count;
                    rows[i, 8] = pre.Bytes;
                    rows[i, 9] = mid.Bytes;
                    rows[i, 10] = post.Bytes;
                    rows[i, 11] = mid.Bytes - pre.Bytes;
                    rows[i, 12] = post.Bytes - mid.Bytes;
                    rows[i, 13] = pre.Bytes > 0 ? (object)((double)(mid.Bytes - pre.Bytes) / pre.Bytes) : "N/A";
                    rows[i, 14] = mid.Bytes > 0 ? (object)((double)(post.Bytes - mid.Bytes) / mid.Bytes) : "N/A";
                    rows[i, 15] = Value(pre.Count > 0, pre.Largest);
                    rows[i, 16] = Value(mid.Count > 0, mid.Largest);
                    rows[i, 17] = Value(post.Count > 0, post.Largest);
                    continue;
                }
                rows[i, 1] = pair ? Change(pre, post) : "N/A";
                rows[i, 2] = Value(hasB, pre.Count);
                rows[i, 3] = Value(hasA, post.Count);
                rows[i, 4] = Value(pair, post.Count - pre.Count);
                rows[i, 5] = Value(hasB, pre.Bytes);
                rows[i, 6] = Value(hasA, post.Bytes);
                rows[i, 7] = Value(pair, delta);
                rows[i, 8] = pair && pre.Bytes > 0 ? (object)((double)delta / pre.Bytes) : "N/A";
                rows[i, 9] = Value(pre.Count > 0, pre.Largest);
                rows[i, 10] = Value(post.Count > 0, post.Largest);
            }
            result.ClassRows = rows;
            return result;
        }
    }
}
