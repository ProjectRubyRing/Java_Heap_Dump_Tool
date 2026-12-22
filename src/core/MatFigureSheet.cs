using System;
using System.Collections.Generic;
using System.Globalization;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Figure sheet: the results of Eclipse MAT
    // =========================================================================

    internal sealed class MatFigureSheet
    {
        public const string SheetName = "MAT図解";
        private readonly EclipseMatComparisonResult _mat;
        private readonly EclipseMatSnapshotOverview[] _overviews;
        private readonly List<int> _phases = new List<int>();
        private FigureSheet _page;

        // Free cells below each suspect, for a link to the comparison of its data.
        public sealed class SuspectCell
        {
            public int Row, Column, Span;
            public EclipseMatSuspectDetail Suspect;
        }

        public readonly List<SuspectCell> SuspectCells = new List<SuspectCell>();

        public MatFigureSheet(EclipseMatComparisonResult mat)
        {
            _mat = mat;
            _overviews = new EclipseMatSnapshotOverview[] { mat.BeforeOverview, mat.DuringOverview, mat.AfterOverview };
            for (int p = 0; p < 3; p++) if (_overviews[p] != null) _phases.Add(p);
        }

        public void Link(SuspectCell cell, string text, string location)
        {
            _page.Cell(cell.Row, cell.Column, cell.Span, text, XlsxCellStyle.LinkText);
            _page.Sheet.Links[OpenXmlWorkbookWriter.ToCellRef(cell.Row, cell.Column)] = location;
        }

        private static string Phase(int p) { return SuspectDeepDiveResult.PhaseNames[p]; }
        private static string Size(long value) { return SuspectDeepDiveResult.Size(value); }
        private static string Percent(double value) { return value.ToString("0.0", CultureInfo.InvariantCulture) + "%"; }
        private int Last { get { return _phases[_phases.Count - 1]; } }

        private List<EclipseMatSuspectDetail> SuspectsOf(int phase)
        {
            return _mat.SuspectDetails.FindAll(delegate(EclipseMatSuspectDetail d) { return d.Phase == Phase(phase); });
        }

        public void Build(OpenXmlWorkbookWriter wb)
        {
            string[] files = { _mat.BeforeHprofFile, _mat.DuringHprofFile, _mat.AfterHprofFile };
            List<string> names = new List<string>();
            foreach (int p in _phases) names.Add(Phase(p) + "  " + files[p]);
            _page = new FigureSheet(wb, SheetName, "Eclipse MAT の分析結果  |  何がヒープを占めているか", string.Join("   →   ", names.ToArray()));
            if (_phases.Count == 0)
            {
                _page.Paragraph("Eclipse MAT のヒープ概要を取得できなかったため、図は作成していません。", XlsxCellStyle.NoteText);
                return;
            }
            Overview();
            Holders();
            Paths();
        }

        // =====================================================================
        // Heap as a whole
        // =====================================================================

        private string Course(Func<EclipseMatSnapshotOverview, string> text)
        {
            List<string> parts = new List<string>();
            foreach (int p in _phases) if (p != Last) parts.Add(Phase(p) + " " + text(_overviews[p]));
            return parts.Count == 0 ? "比較対象のダンプなし" : string.Join(" → ", parts.ToArray());
        }

        private void Overview()
        {
            _page.Section("1. ヒープの全体像");
            EclipseMatSnapshotOverview last = _overviews[Last];
            XlsxFigure f = _page.Figure("MAT 主要指標");
            const double width = 260, step = 280;
            Draw.Tile(f, 0, 12, width, "使用ヒープ (" + Phase(Last) + ")", last.HasUsedHeapBytes ? Size(last.UsedHeapBytes) : "N/A",
                Course(delegate(EclipseMatSnapshotOverview o) { return o.HasUsedHeapBytes ? Size(o.UsedHeapBytes) : "N/A"; }));
            Draw.Tile(f, step, 12, width, "オブジェクト数 (" + Phase(Last) + ")", last.HasNumberOfObjects ? SuspectDeepDiveResult.Number(last.NumberOfObjects) : "N/A",
                Course(delegate(EclipseMatSnapshotOverview o) { return o.HasNumberOfObjects ? SuspectDeepDiveResult.Number(o.NumberOfObjects) : "N/A"; }));

            List<EclipseMatSuspectDetail> suspects = SuspectsOf(Last);
            double percent = 0;
            long bytes = 0;
            foreach (EclipseMatSuspectDetail d in suspects) { percent += d.OccupiedPercent; bytes += d.OccupiedBytes; }
            Draw.Tile(f, step * 2, 12, width, "容疑が占める割合 (" + Phase(Last) + ")", suspects.Count == 0 ? "容疑なし" : Percent(percent),
                suspects.Count == 0 ? "MAT は漏れの容疑を挙げていません" : "MAT の容疑 " + suspects.Count.ToString(CultureInfo.InvariantCulture) + " 件・" + Size(bytes));

            EclipseMatHolderSize most = null;
            foreach (EclipseMatHolderSize s in _mat.HolderSizes) if (Growth(s) > 0 && (most == null || Growth(s) > Growth(most))) most = s;
            Draw.Tile(f, step * 3, 12, width, "最も増えた保持元", most == null ? _phases.Count == 1 ? "N/A" : "増加なし" : "+" + Size(Growth(most)),
                most == null ? _phases.Count == 1 ? "比較対象のダンプなし" : "前後で比較できる保持元に増加なし" : FigureText.FitClass(HeapContentInspector.SimpleName(most.Name), width - 28, 9, false));
            _page.Place(f, 108, "Eclipse MAT の主要指標。使用ヒープ、オブジェクト数、容疑が占める割合、最も増えた保持元。");
            _page.Row++;
            HeapBars();
        }

        private static long? SizeOf(EclipseMatHolderSize s, int phase)
        {
            return phase == 0 ? s.BeforeBytes : phase == 1 ? s.DuringBytes : s.AfterBytes;
        }

        private static long Largest(EclipseMatHolderSize s)
        {
            return Math.Max(s.BeforeBytes ?? 0, Math.Max(s.DuringBytes ?? 0, s.AfterBytes ?? 0));
        }

        // Growth from the first to the last dump; 0 when MAT did not list the holder in both.
        private long Growth(EclipseMatHolderSize s)
        {
            long? first = SizeOf(s, _phases[0]), last = SizeOf(s, Last);
            return first.HasValue && last.HasValue ? last.Value - first.Value : 0;
        }

        // The length of a bar is the used heap; its orange parts are the suspects.
        private void HeapBars()
        {
            long largest = 0;
            foreach (int p in _phases) if (_overviews[p].HasUsedHeapBytes) largest = Math.Max(largest, _overviews[p].UsedHeapBytes);
            if (largest == 0) return;
            _page.Title(2, FigureSheet.Columns - 1, "図M1  使用ヒープの内訳（棒の長さ = 使用ヒープ、オレンジ = MAT の容疑、灰色 = 残り）");
            _page.Row++;
            XlsxFigure f = _page.Figure("使用ヒープの内訳");
            const double left = 130, height = 42;
            double y = 10, scale = (FigureSheet.Width - left) / largest;
            string description = "";
            foreach (int p in _phases)
            {
                EclipseMatSnapshotOverview o = _overviews[p];
                Draw.Box(f, 0, y + 4, 12, 12, FigureColor.Phase[p], null);
                Draw.Text(f, 18, y, left - 24, 20, "l", Draw.Run(Phase(p), 10, true, FigureColor.Ink));
                Draw.Text(f, 18, y + 20, left - 24, 18, "l", Draw.Run(o.HasUsedHeapBytes ? Size(o.UsedHeapBytes) : "N/A", 9, false, FigureColor.Muted));
                if (!o.HasUsedHeapBytes)
                {
                    Draw.Text(f, left, y, 400, height, "l", Draw.Run("MAT の使用ヒープを取得できませんでした", 9, false, FigureColor.Muted));
                    y += height + 16;
                    continue;
                }
                double x = left, end = left + o.UsedHeapBytes * scale;
                List<string> small = new List<string>();
                List<EclipseMatSuspectDetail> suspects = SuspectsOf(p);
                foreach (EclipseMatSuspectDetail d in suspects)
                {
                    double width = Math.Min(d.OccupiedBytes * scale, end - x);
                    if (width <= 0) continue;
                    string share = Percent(d.OccupiedPercent);
                    description += Phase(p) + " " + d.Subject + " " + share + "、";
                    Draw.Box(f, x, y, Math.Max(1, width - 2), height, FigureColor.Accent, null);
                    string text = Size(d.OccupiedBytes) + "・" + share;
                    if (width - 14 >= FigureText.Width(text, 9, false))
                    {
                        Draw.Text(f, x + 6, y + 3, width - 14, 18, "l", Draw.Run(FigureText.FitClass(d.Subject, width - 14, 9, true), 9, true, FigureColor.Ink));
                        Draw.Text(f, x + 6, y + 21, width - 14, 18, "l", Draw.Run(text, 9, false, FigureColor.Ink));
                    }
                    else small.Add(d.Subject + " " + share);
                    x += width;
                }
                if (end - x > 1) Draw.Box(f, x, y, end - x, height, FigureColor.Released, null);
                string rest = "その他 " + Size((long)((end - x) / scale));
                if (end - x - 14 >= FigureText.Width(rest, 9, false)) Draw.Text(f, x + 6, y, end - x - 12, height, "l", Draw.Run(rest, 9, false, FigureColor.Ink));
                string list = suspects.Count == 0 ? "容疑なし" : small.Count == 0 ? "" : (small.Count == suspects.Count ? "左から  " : "表示しきれない容疑  ") + string.Join("、", small.ToArray());
                // Beside a short bar, below a long one.
                double room = FigureSheet.Width - end - 12;
                if (list.Length > 0 && FigureText.Width(list, 9, false) <= room) Draw.Text(f, end + 12, y, room, height, "l", Draw.Run(list, 9, false, FigureColor.Muted));
                else if (list.Length > 0)
                {
                    Draw.Text(f, left, y + height + 2, FigureSheet.Width - left, 18, "l", Draw.Run(FigureText.Fit(list, FigureSheet.Width - left, 9, false), 9, false, FigureColor.Muted));
                    y += 18;
                }
                y += height + 16;
            }
            _page.Place(f, y, "時点ごとの使用ヒープと、MAT の容疑が占める部分。" + description.TrimEnd('、'));
            _page.Row++;
        }

        // =====================================================================
        // Retained size of the holders
        // =====================================================================

        private void Holders()
        {
            // Holders of a few bytes would only push the others together.
            List<EclipseMatHolderSize> holders = _mat.HolderSizes.FindAll(delegate(EclipseMatHolderSize s) { return Largest(s) * 100 >= Largest(_mat.HolderSizes[0]); });
            if (holders.Count == 0) return;
            if (holders.Count > 8) holders.RemoveRange(8, holders.Count - 8);
            _page.Section("2. 保持元ごとの保持量（Retained Heap）");
            string[] names = new string[holders.Count];
            long?[][] values = new long?[holders.Count][];
            bool missing = false;
            for (int i = 0; i < holders.Count; i++)
            {
                names[i] = HeapContentInspector.SimpleName(holders[i].Name);
                values[i] = new long?[3];
                for (int p = 0; p < 3; p++) values[i][p] = SizeOf(holders[i], p);
                foreach (int p in _phases) missing |= !values[i][p].HasValue;
            }
            const int left = 2, width = 27, right = 30;
            int top = _page.Row;
            int first = _page.PhaseTable(right, width, "保持量 (MB)", "クラス", names, _phases, values, 1048576);
            int end = Math.Max(_page.Row, top + 1 + 4 + names.Length * Math.Max(2, _phases.Count - 1));
            _page.Row = top;
            _page.Title(left, width, "図M2  クラスが保持している量 (MB)");
            _page.Row++;
            XlsxFigureChart chart = _page.PhaseChart(right, width, first, names, _phases, values, 1048576, true);
            chart.Description = "クラスごとの Retained Heap を時点別に並べた横棒グラフ。数値は右の表と同じ。";
            _page.Chart(chart, left, width, end - _page.Row);
            _page.Row = end;
            _page.Paragraph("static フィールドなどを持つクラスが、解放されれば空く量です。" +
                (missing ? "N/A は MAT がその時点の一覧に挙げていないことを表し、0 ではありません。" : ""), XlsxCellStyle.NoteText);
            _page.Row++;
        }

        // =====================================================================
        // Who keeps the suspects alive
        // =====================================================================

        private void Paths()
        {
            int phase = -1;
            foreach (int p in _phases) if (SuspectsOf(p).Count > 0) phase = p;
            _page.Section("3. 容疑はどこから保持されているか" + (phase < 0 ? "" : "（" + Phase(phase) + "）"));
            if (phase < 0)
            {
                _page.Paragraph("MAT はどの時点でも漏れの容疑を挙げていません。", XlsxCellStyle.NoteText);
                return;
            }
            if (phase != Last) _page.Paragraph(Phase(Last) + " では容疑が挙がっていないため、" + Phase(phase) + " の容疑を示します。", XlsxCellStyle.NoteText);
            _page.Title(2, FigureSheet.Columns - 1, "図M3  GC Root から容疑のデータまでの参照経路（矢印の文字 = 参照しているフィールド）");
            _page.Row++;
            List<EclipseMatSuspectDetail> suspects = SuspectsOf(phase);
            int count = Math.Min(3, suspects.Count);
            int columns = count == 3 ? 17 : 27, gap = count == 3 ? 2 : 1;
            XlsxFigure f = _page.Figure("GC Root からの参照経路");
            double bottom = 0;
            string description = "";
            for (int i = 0; i < count; i++)
            {
                bottom = Math.Max(bottom, Chain(f, i * (columns + gap) * FigureSheet.Grid, columns * FigureSheet.Grid, suspects[i], phase));
                description += "容疑" + suspects[i].SuspectIndex.ToString(CultureInfo.InvariantCulture) + " " + suspects[i].Subject + " " + Percent(suspects[i].OccupiedPercent) + "。";
            }
            _page.Place(f, bottom, "MAT の容疑ごとの、GC Root から蓄積点までの参照経路と、溜まっているオブジェクト。" + description);
            for (int i = 0; i < count; i++) SuspectCells.Add(new SuspectCell { Row = _page.Row, Column = 2 + i * (columns + gap), Span = columns, Suspect = suspects[i] });
            _page.Row += 2;
            if (suspects.Count > count) _page.Paragraph("ほか " + (suspects.Count - count).ToString(CultureInfo.InvariantCulture) + " 件の容疑は 10_Eclipse_MAT分析結果 を参照してください。", XlsxCellStyle.NoteText);
        }

        // The nodes to show, from the GC root to the accumulation point. -1 stands for omitted nodes.
        private static List<int> Visible(EclipseMatSuspectDetail d)
        {
            List<int> nodes = new List<int>();
            int last = d.Path.Count - 1;
            for (int i = last; i >= 0; i--)
            {
                bool keep = last < 7 || i >= last - 1 || i <= 1 || (d.HolderIndex >= 0 && Math.Abs(i - d.HolderIndex) <= 1);
                if (keep) nodes.Add(i);
                else if (nodes[nodes.Count - 1] >= 0) nodes.Add(-1);
            }
            return nodes;
        }

        private static double Chain(XlsxFigure f, double x, double width, EclipseMatSuspectDetail d, int phase)
        {
            double y = 8;
            Draw.Box(f, x, y, width, 48, FigureColor.Soft, null);
            Draw.Box(f, x, y, 5, 48, FigureColor.Accent, null);
            Draw.Text(f, x + 14, y + 4, width - 20, 22, "l", Draw.Run("容疑" + d.SuspectIndex.ToString(CultureInfo.InvariantCulture) + "  ", 11, true, FigureColor.Ink),
                Draw.Run(FigureText.FitClass(d.Subject, width - 80, 11, true), 11, true, FigureColor.Ink));
            Draw.Text(f, x + 14, y + 26, width - 20, 18, "l", Draw.Run("ヒープの " + Percent(d.OccupiedPercent) + "（" + Size(d.OccupiedBytes) + "）", 9, false, FigureColor.Muted));
            y += 60;

            if (d.Path.Count == 0)
            {
                Draw.Box(f, x, y, width, 64, null, FigureColor.Line).Dashed = true;
                Draw.Text(f, x + 12, y + 10, width - 24, 22, "l", Draw.Run(FigureText.Fit("多数の小さなオブジェクトの合計です。", width - 24, 9, false), 9, false, FigureColor.Ink));
                Draw.Text(f, x + 12, y + 32, width - 24, 22, "l", Draw.Run(FigureText.Fit("1 つの参照経路には特定されていません。", width - 24, 9, false), 9, false, FigureColor.Muted));
                y += 76;
            }
            List<int> nodes = Visible(d);
            for (int n = 0; n < nodes.Count; n++)
            {
                int i = nodes[n];
                if (i < 0)
                {
                    Draw.Text(f, x, y, width, 20, "ctr", Draw.Run("⋮  途中の参照を省略", 9, false, FigureColor.Muted));
                    y += 24;
                    continue;
                }
                y = Node(f, x, y, width, d, i);
                if (i == 0) continue;
                Draw.Line(f, x + 24, y, x + 24, y + 28, FigureColor.Muted, 1.5, true);
                if (nodes[n + 1] >= 0) Draw.Text(f, x + 36, y + 3, width - 40, 20, "l", Draw.Run(FigureText.Fit(FieldText(d.Path[i].FieldName), width - 40, 9, true), 9, true, FigureColor.Ink));
                y += 30;
            }
            return Contents(f, x, y + 12, width, d, phase);
        }

        private static string FieldText(string field)
        {
            return field == "<Java Local>" ? "ローカル変数" : field == "<JNI Local>" ? "JNI のローカル参照" : field;
        }

        private static double Node(XlsxFigure f, double x, double y, double width, EclipseMatSuspectDetail d, int i)
        {
            EclipseMatPathNode node = d.Path[i];
            bool holder = i == d.HolderIndex, end = i == 0;
            XlsxShape box = Draw.Box(f, x, y, width, 44, FigureColor.White, holder ? FigureColor.Accent : FigureColor.Line);
            if (holder) box.LineWidth = 2;
            string tag = holder ? "保持元" : end ? "蓄積点" : node.GcRoot.Length > 0 ? "GC Root" : "";
            double room = width - 24;
            if (tag.Length > 0)
            {
                double tagWidth = FigureText.Width(tag, 9, true) + 12;
                Draw.Box(f, x + width - tagWidth - 8, y + 5, tagWidth, 17, holder || end ? FigureColor.AccentSoft : FigureColor.Released, null);
                Draw.Text(f, x + width - tagWidth - 8, y + 5, tagWidth, 17, "ctr", Draw.Run(tag, 9, true, FigureColor.Ink));
                room -= tagWidth + 4;
            }
            string name = HeapContentInspector.SimpleName(node.DisplayName.StartsWith("class ", StringComparison.Ordinal) ? node.DisplayName.Substring(6) : node.DisplayName);
            Draw.Text(f, x + 12, y + 3, room, 20, "l", Draw.Run(FigureText.FitClass(name, room, 10, true), 10, true, FigureColor.Ink));
            List<string> facts = new List<string>();
            if (node.IsClassObject) facts.Add("クラス (static)");
            if (node.Label.Length > 0) facts.Add(node.Label);
            if (node.GcRoot.Length > 0) facts.Add("GC Root: " + node.GcRoot);
            // A node that does not retain the one below it is only one of several ways to reach it.
            if (i == 0 || node.RetainedBytes >= d.Path[0].RetainedBytes) facts.Add("保持 " + Size(node.RetainedBytes));
            if (node.OtherReferrers > 0) facts.Add("ほか " + node.OtherReferrers.ToString(CultureInfo.InvariantCulture) + " か所も参照");
            Draw.Text(f, x + 12, y + 23, width - 24, 18, "l", Draw.Run(FigureText.Fit(string.Join("・", facts.ToArray()), width - 24, 9, false), 9, false, FigureColor.Muted));
            return y + 44;
        }

        // The objects below the accumulation point.
        private static double Contents(XlsxFigure f, double x, double y, double width, EclipseMatSuspectDetail d, int phase)
        {
            int count = Math.Min(5, d.Classes.Count);
            if (count == 0) return y;
            Draw.Text(f, x, y, width, 20, "l", Draw.Run("溜まっているオブジェクト", 9, true, FigureColor.Ink));
            y += 24;
            long largest = 1;
            for (int i = 0; i < count; i++) largest = Math.Max(largest, d.Classes[i].ShallowBytes);
            double name = width * 0.42, bar = width * 0.2, text = width - name - bar - 16;
            for (int i = 0; i < count; i++)
            {
                EclipseMatClassShare c = d.Classes[i];
                Draw.Text(f, x, y, name, 18, "l", Draw.Run(FigureText.FitClass(HeapContentInspector.SimpleName(c.ClassName), name, 9, false), 9, false, FigureColor.Ink));
                Draw.Box(f, x + name + 6, y + 3, Math.Max(2, bar * c.ShallowBytes / largest), 12, FigureColor.Phase[phase], null);
                string number = FigureText.Count(c.Objects, text - FigureText.Width(" 個・" + Size(c.ShallowBytes), 9, false), 9, false) + " 個・" + Size(c.ShallowBytes);
                Draw.Text(f, x + name + bar + 14, y, text, 18, "l", Draw.Run(FigureText.Fit(number, text, 9, false), 9, false, FigureColor.Ink));
                y += 20;
            }
            return y + 8;
        }
    }
}
