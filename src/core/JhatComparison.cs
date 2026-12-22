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

        internal readonly Dictionary<string, Stats> Classes = new Dictionary<string, Stats>(StringComparer.Ordinal);
        public string FileName { get; private set; }
        public string Phase { get; private set; }
        public long RootCount { get; private set; }
        public long ClassDefinitions { get; private set; }
        public long Objects { get; private set; }
        public long Bytes { get; private set; }
        public int ClassCount { get { return Classes.Count; } }

        // jhat writes JVM names: "[B", "[Ljava.lang.String;". Classes of the same name are added up.
        internal Stats StatsOf(string formattedName)
        {
            if (_byName == null)
            {
                _byName = new Dictionary<string, Stats>(StringComparer.Ordinal);
                foreach (KeyValuePair<string, Stats> kv in Classes)
                {
                    string name = ClassClassifier.FormatJvmClassName(kv.Key);
                    Stats sum;
                    _byName.TryGetValue(name, out sum);
                    sum.Count += kv.Value.Count;
                    sum.Bytes += kv.Value.Bytes;
                    sum.Largest = Math.Max(sum.Largest, kv.Value.Largest);
                    _byName[name] = sum;
                }
            }
            Stats found;
            _byName.TryGetValue(formattedName, out found);
            return found;
        }

        internal IEnumerable<string> FormattedNames { get { StatsOf(""); return _byName.Keys; } }
        internal long CountOf(string formattedName) { return StatsOf(formattedName).Count; }
        private Dictionary<string, Stats> _byName;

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
                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    string[] fields = line.Split('\t');
                    if (fields.Length != 4 || string.IsNullOrWhiteSpace(fields[0]) || snapshot.Classes.ContainsKey(fields[0]))
                        throw new InvalidDataException("jhat のクラス行が不正です。");
                    Stats stats = new Stats { Count = Number(fields[1]), Bytes = Number(fields[2]), Largest = Number(fields[3]) };
                    if (stats.Count == 0 || stats.Largest > stats.Bytes || stats.Largest == 0 ||
                        (stats.Bytes - 1) / stats.Largest >= stats.Count)
                        throw new InvalidDataException("jhat のクラス集計値が不正です。");
                    snapshot.Classes.Add(fields[0], stats);
                    checked
                    {
                        snapshot.Objects += stats.Count;
                        snapshot.Bytes += stats.Bytes;
                    }
                }
                if (rows == 0 || rows != snapshot.ClassCount || snapshot.Objects != source.TotalInstances ||
                    snapshot.ClassDefinitions > snapshot.Objects)
                    throw new InvalidDataException("jhat の集計が不完全、または HPROF のオブジェクト数と一致しません。");
            }
            return snapshot;
        }
    }

    // Both Excel engines consume the same numeric values and column order.
    public sealed class JhatComparison
    {
        public const string SheetName = "java8_jhat分析結果";
        public const string Note = "サイズは jhat の getSize() による推定値です。同名クラスは合算し、増減は After − Before で算出します（個々のオブジェクトの生存確認やリーク判定には使用しません）。";
        public static readonly double[] Widths = { 52, 16, 16, 16, 16, 19, 19, 19, 16, 19, 19 };
        private static readonly double[] SeriesWidths = { 52, 16, 16, 16, 16, 16, 16, 16, 19, 19, 19, 19, 19, 16, 16, 19, 19, 19 };
        public double[] ColumnWidths { get { return During == null ? Widths : SeriesWidths; } }
        public string MeasurementNote { get { return During == null ? Note :
            "前半は Before → During、後半は During → After の差分です。サイズは jhat の getSize() による推定値で、同名クラスは合算します（個々のオブジェクトの生存確認やリーク判定には使用しません）。"; } }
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
                result.Title = "Java 8 jhat  |  3時点のヒープ比較";
                result.Subtitle = version + "  |  Before  " + before.FileName + "  |  During  " + during.FileName + "  |  After  " + after.FileName;
                result.SummaryHeaders = new string[] { "全体指標", "Before", "During", "After", "前半差分", "後半差分" };
                result.ClassHeaders = new string[] {
                    "クラス名", "前半の変化", "後半の変化", "Before 件数", "During 件数", "After 件数", "前半 件数差", "後半 件数差",
                    "Before (B)", "During (B)", "After (B)", "前半 サイズ差 (B)", "後半 サイズ差 (B)", "前半 増減率", "後半 増減率",
                    "Before 最大 (B)", "During 最大 (B)", "After 最大 (B)"
                };
            }
            else
            {
                string left = hasB ? before.Phase : "Before";
                string right = hasA ? after.Phase : "After";
                result.Title = "Java 8 jhat  |  " + (pair ? "試験前後のヒープ比較" : "単一ダンプのヒープ集計（差分なし）");
                result.Subtitle = version + "  |  " + left + "  " + (hasB ? before.FileName : "N/A") +
                    "  |  " + right + "  " + (hasA ? after.FileName : "N/A");
                result.SummaryHeaders = new string[] { "全体指標", left, right, "差分" };
                result.ClassHeaders = new string[] {
                    "クラス名", "サイズ変化", left + " 件数", right + " 件数", "件数差",
                    left + " (B)", right + " (B)", "サイズ差 (B)", "増減率",
                    left + " 最大 (B)", right + " 最大 (B)"
                };
            }

            // A missing file is N/A. An absent class in a complete snapshot contributes zero.
            JhatSnapshot b = before ?? new JhatSnapshot(), a = after ?? new JhatSnapshot();
            string[] labels = { "オブジェクト数", "合計サイズ (B)", "インスタンスのあるクラス名数", "クラス定義数", "GC Root 数" };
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
                JhatSnapshot.Stats pre, post;
                b.Classes.TryGetValue(name, out pre);
                a.Classes.TryGetValue(name, out post);
                // Rank only after merging. A large temporary allocation may have zero net change.
                long magnitude = Math.Abs(post.Bytes - pre.Bytes);
                if (series)
                {
                    JhatSnapshot.Stats mid;
                    during.Classes.TryGetValue(name, out mid);
                    magnitude = Math.Max(Math.Abs(mid.Bytes - pre.Bytes), Math.Abs(post.Bytes - mid.Bytes));
                }
                sorted.Add(new KeyValuePair<string, long>(name, magnitude));
            }
            sorted.Sort(delegate(KeyValuePair<string, long> x, KeyValuePair<string, long> y) {
                int order = y.Value.CompareTo(x.Value);
                return order != 0 ? order : StringComparer.Ordinal.Compare(x.Key, y.Key);
            });

            int count = Math.Min(sorted.Count, Math.Min(1048564, Math.Max(1, limit)));
            result.Section = string.Format("クラス別集計  |  {0}の上位 {1:N0} / {2:N0} 件",
                series ? "前半・後半のサイズ差の絶対値の大きい方" : pair ? "サイズ差の絶対値" : "合計サイズ", count, sorted.Count);
            object[,] rows = new object[count, result.ClassHeaders.Length];
            for (int i = 0; i < count; i++)
            {
                string name = sorted[i].Key;
                JhatSnapshot.Stats pre, post;
                b.Classes.TryGetValue(name, out pre);
                a.Classes.TryGetValue(name, out post);
                long delta = post.Bytes - pre.Bytes;
                rows[i, 0] = name;
                if (series)
                {
                    JhatSnapshot.Stats mid;
                    during.Classes.TryGetValue(name, out mid);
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
