using System;
using System.Collections.Generic;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Figure sheet: the results of jhat
    // =========================================================================

    internal static class JhatFigureSheet
    {
        public const string SheetName = "jhat図解";

        private sealed class Row
        {
            public string Name;
            public long[] Counts = new long[3];
            public long?[] Bytes = new long?[3];
            public long Existing, Kept, Released;

            public long LargestBytes { get { return Math.Max(Bytes[0] ?? 0, Math.Max(Bytes[1] ?? 0, Bytes[2] ?? 0)); } }
        }

        private static string Phase(int p) { return SuspectDeepDiveResult.PhaseNames[p]; }
        private static string N(long value) { return SuspectDeepDiveResult.Number(value); }
        private static string Size(long value) { return SuspectDeepDiveResult.Size(value); }

        public static void Build(OpenXmlWorkbookWriter wb, JhatComparison jhat)
        {
            JhatSnapshot[] snapshots = { jhat.Before, jhat.During, jhat.After };
            List<int> phases = new List<int>();
            List<string> files = new List<string>();
            for (int p = 0; p < 3; p++)
                if (snapshots[p] != null) { phases.Add(p); files.Add(Phase(p) + "  " + snapshots[p].FileName); }
            FigureSheet page = new FigureSheet(wb, SheetName, "Java 8 jhat の分析結果  |  どのクラスが" + (phases.Count > 1 ? "増えたか" : "大きいか"), string.Join("   →   ", files.ToArray()));

            List<Row> rows = ReadRows(snapshots, phases);
            Overview(page, snapshots, phases, rows);
            Sizes(page, phases, rows);
            if (phases.Count > 1) Remaining(page, phases, rows);
        }

        private static List<Row> ReadRows(JhatSnapshot[] snapshots, List<int> phases)
        {
            Dictionary<string, Row> rows = new Dictionary<string, Row>(StringComparer.Ordinal);
            foreach (int p in phases)
                foreach (string name in snapshots[p].FormattedNames)
                {
                    Row row;
                    if (!rows.TryGetValue(name, out row)) rows.Add(name, row = new Row { Name = name });
                    row.Counts[p] = snapshots[p].CountOf(name);
                }
            foreach (Row row in rows.Values)
            {
                // A class that is absent from a complete histogram has no instance.
                foreach (int p in phases) row.Bytes[p] = snapshots[p].StatsOf(row.Name).Bytes;
                long before = row.Counts[phases[0]], after = row.Counts[phases[phases.Count - 1]];
                row.Existing = Math.Min(before, after);
                row.Kept = Math.Max(0, after - before);
                row.Released = phases.Count == 3 ? Math.Max(0, row.Counts[1] - Math.Max(before, after)) : 0;
            }
            return new List<Row>(rows.Values);
        }

        private static string Course(JhatSnapshot[] snapshots, List<int> phases, Func<JhatSnapshot, string> text)
        {
            if (phases.Count == 1) return "比較対象のダンプなし";
            string course = "";
            for (int k = 0; k < phases.Count - 1; k++) course += (k == 0 ? "" : " → ") + Phase(phases[k]) + " " + text(snapshots[phases[k]]);
            return course;
        }

        private static void Overview(FigureSheet page, JhatSnapshot[] snapshots, List<int> phases, List<Row> rows)
        {
            page.Section("1. ヒープの全体像");
            int last = phases[phases.Count - 1];
            JhatSnapshot s = snapshots[last];
            XlsxFigure f = page.Figure("jhat 主要指標");
            const double width = 260, step = 280;
            Draw.Tile(f, 0, 12, width, "合計サイズ (" + Phase(last) + ")", Size(s.Bytes), Course(snapshots, phases, delegate(JhatSnapshot x) { return Size(x.Bytes); }));
            Draw.Tile(f, step, 12, width, "オブジェクト数 (" + Phase(last) + ")", N(s.Objects), Course(snapshots, phases, delegate(JhatSnapshot x) { return N(x.Objects); }));
            Draw.Tile(f, step * 2, 12, width, "GC Root 数 (" + Phase(last) + ")", N(s.RootCount), Course(snapshots, phases, delegate(JhatSnapshot x) { return N(x.RootCount); }));
            Row most = null;
            long growth = 0;
            foreach (Row row in rows)
            {
                long delta = row.Bytes[last].Value - row.Bytes[phases[0]].Value;
                if (delta > growth || (delta == growth && delta > 0 && string.CompareOrdinal(row.Name, most.Name) < 0)) { most = row; growth = delta; }
            }
            Draw.Tile(f, step * 3, 12, width, "最も増えたクラス", phases.Count == 1 ? "N/A" : most == null ? "増加なし" : "+" + Size(growth),
                phases.Count == 1 ? "比較対象のダンプなし" : most == null ? "" : FigureText.FitClass(HeapContentInspector.SimpleName(most.Name), width - 28, 9, false));
            page.Place(f, 108, "jhat の主要指標。合計サイズ、オブジェクト数、GC Root 数、最も増えたクラス。");
            page.Row++;
        }

        private static void Sizes(FigureSheet page, List<int> phases, List<Row> rows)
        {
            rows.Sort(delegate(Row a, Row b) {
                int order = b.LargestBytes.CompareTo(a.LargestBytes);
                return order != 0 ? order : string.CompareOrdinal(a.Name, b.Name);
            });
            int count = Math.Min(8, rows.Count);
            page.Section("2. サイズの大きいクラス（上位 " + N(count) + "）");
            string[] names = new string[count];
            long?[][] values = new long?[count][];
            for (int i = 0; i < count; i++)
            {
                names[i] = HeapContentInspector.SimpleName(rows[i].Name);
                values[i] = rows[i].Bytes;
            }
            const int left = 2, width = 27, right = 30;
            int top = page.Row;
            int first = page.PhaseTable(right, width, "クラス別のサイズ (MB)", "クラス", names, phases, values, 1048576);
            int end = Math.Max(page.Row, top + 1 + 4 + count * Math.Max(2, phases.Count - 1));
            page.Row = top;
            page.Title(left, width, "図J1  クラス別のサイズ (MB)");
            page.Row++;
            XlsxFigureChart chart = page.PhaseChart(right, width, first, names, phases, values, 1048576, true);
            chart.Description = "サイズの大きいクラスを時点別に並べた横棒グラフ。数値は右の表と同じ。";
            page.Chart(chart, left, width, end - page.Row);
            page.Row = end;
            page.Paragraph("サイズは jhat の getSize() による推定値で、参照先を含まない各オブジェクト自身の大きさです。", XlsxCellStyle.NoteText);
            page.Row++;
        }

        // byte[] and String say little about the cause. The classes of the program do.
        private static void Remaining(FigureSheet page, List<int> phases, List<Row> rows)
        {
            List<Row> grown = rows.FindAll(delegate(Row r) {
                return r.Kept + r.Released > 0 && !ClassClassifier.IsJdkClass(ClassClassifier.ExtractBaseClassName(r.Name));
            });
            grown.Sort(delegate(Row a, Row b) {
                int order = (b.Kept + b.Released).CompareTo(a.Kept + a.Released);
                return order != 0 ? order : string.CompareOrdinal(a.Name, b.Name);
            });
            page.Section("3. 増えたオブジェクトは残ったか（JDK 以外のクラス）");
            if (grown.Count == 0)
            {
                page.Paragraph("前後で件数が増えたクラスはありません。", XlsxCellStyle.NoteText);
                return;
            }
            int count = Math.Min(10, grown.Count);
            bool series = phases.Count == 3;
            string[] parts = series ? new string[] { "前からある", "増えて残った", "増えて解放された" } : new string[] { "前からある", "増えて残った" };
            string[] colors = { FigureColor.Phase[0], FigureColor.Accent, FigureColor.Released };

            page.Title(2, FigureSheet.Columns - 1, "図J2  件数の内訳（上位 " + N(count) + "）");
            page.Row++;
            int height = 4 + Math.Max(3, count * 2), chartRow = page.Row;
            page.Row += height + 1;
            List<FigureColumn> columns = new List<FigureColumn>();
            columns.Add(new FigureColumn("クラス", series ? 18 : 24, XlsxCellStyle.DataText));
            foreach (int p in phases) columns.Add(new FigureColumn(Phase(p), 4, XlsxCellStyle.DataInt));
            foreach (string part in parts) columns.Add(new FigureColumn(part, 6, XlsxCellStyle.DataInt));
            columns.Add(new FigureColumn("判定", series ? 7 : 11, XlsxCellStyle.DataCenter));
            page.TableHeader(2, columns.ToArray());
            int first = ++page.Row;
            string[] names = new string[count];
            double?[][] values = { new double?[count], new double?[count], new double?[count] };
            for (int i = 0; i < count; i++)
            {
                Row r = grown[i];
                names[i] = HeapContentInspector.SimpleName(r.Name);
                List<object> cells = new List<object> { names[i] };
                foreach (int p in phases) cells.Add(r.Counts[p]);
                long[] numbers = { r.Existing, r.Kept, r.Released };
                for (int s = 0; s < parts.Length; s++)
                {
                    cells.Add(numbers[s]);
                    values[s][i] = numbers[s];
                }
                cells.Add(r.Kept == 0 ? "すべて解放" : r.Released == 0 ? "増えたまま残存" : "一部が残存");
                XlsxCellStyle?[] styles = new XlsxCellStyle?[cells.Count];
                if (r.Kept > 0) styles[cells.Count - 1] = XlsxCellStyle.ChangedLabel;
                page.TableRow(2, columns.ToArray(), cells.ToArray(), styles, false);
                page.Row++;
            }
            XlsxFigureChart chart = new XlsxFigureChart {
                Categories = names, CategoryRangeFormula = page.Range(2, first, first + count - 1), Stacked = true, AxisTitle = "件", NumberFormat = "#,##0;;"
            };
            int column = 2 + columns[0].Span + 4 * phases.Count;
            for (int s = 0; s < parts.Length; s++) page.AddSeries(chart, parts[s], colors[s], column + 6 * s, first, values[s], s > 0);
            chart.Description = "JDK 以外のクラスの件数を、前からある分、増えて残った分" + (series ? "、増えて解放された分" : "") + "に分けた横棒グラフ。数値は下の表と同じ。";
            int end = page.Row;
            page.Row = chartRow;
            page.Chart(chart, 2, FigureSheet.Columns - 1, height);
            page.Row = end;
            page.Paragraph("件数の差し引きによる内訳です。同じオブジェクトが残ったかどうかは「" + SuspectFigureSheet.SheetName + "」で個別に照合しています。", XlsxCellStyle.NoteText);
        }
    }
}
