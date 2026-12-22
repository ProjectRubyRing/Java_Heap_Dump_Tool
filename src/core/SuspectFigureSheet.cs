using System;
using System.Collections.Generic;
using System.Globalization;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Figure sheet: what each suspect holds in every dump, side by side
    // =========================================================================

    internal static class SuspectFigureSheet
    {
        private const double Line = 18;

        private static string Phase(int p) { return SuspectDeepDiveResult.PhaseNames[p]; }
        private static string N(long value) { return SuspectDeepDiveResult.Number(value); }
        private static string Size(long value) { return SuspectDeepDiveResult.Size(value); }

        private static string Signed(string text, long value)
        {
            return value > 0 ? "+" + text : value < 0 ? "−" + text.TrimStart('-') : "±0";
        }

        // Returns where each suspect starts.
        public static string[] Build(OpenXmlWorkbookWriter wb, SuspectDeepDiveResult result)
        {
            List<int> phases = result.MeasuredPhases();
            List<string> files = new List<string>();
            foreach (int p in phases) files.Add(Phase(p) + "  " + result.Files[p]);
            bool compared = phases.Count > 1;
            FigureSheet page = new FigureSheet(wb, ReportSheet.SuspectFigures, compared ? "容疑対象の前後比較図  |  何が入っていて、何が増えたか" : "容疑対象の中身  |  何が入っているか",
                string.Join("   →   ", files.ToArray()));

            Legend(page, phases);
            page.Paragraph("対象は、Eclipse MAT・jhat・本ツールの分析が挙げた保持元と、" + (compared ? "前後で増えた" : "多くのデータを持つ") +
                "保持元から選んでいます。件数・容量・値は同じ HPROF から直接読み取ったもので、" +
                "容量は保持元からたどれるオブジェクトの合計です（ほかと共有する分も含むため、MAT の Retained Heap とは一致しません）。" +
                (compared ? "「同じ」は、大きなコレクションでは件数、大きな配列では先頭と末尾を照合した結果です。" : ""), XlsxCellStyle.NoteText);
            foreach (string note in result.Notes) page.Paragraph("※ " + note, XlsxCellStyle.NoteText);
            page.Row++;
            int[] links = Overview(page, result, phases);
            string[] locations = new string[result.Targets.Count];
            for (int i = 0; i < locations.Length; i++)
            {
                page.Sheet.PageBreaks.Add(page.Row - 1);
                locations[i] = page.Reference + "A" + page.Row.ToString(CultureInfo.InvariantCulture);
                page.Sheet.Links[OpenXmlWorkbookWriter.ToCellRef(links[i], 4)] = locations[i];
                Target(page, result.Targets[i], phases);
            }
            return locations;
        }

        private static void Legend(FigureSheet page, List<int> phases)
        {
            XlsxFigure f = page.Figure("凡例");
            double x = 0;
            foreach (int p in phases)
            {
                Draw.Box(f, x, 13, 14, 14, ReportColor.Phase[p], null);
                Draw.Text(f, x + 20, 10, 70, 20, "l", Draw.Run(Phase(p), 9, false, ReportColor.Ink));
                x += 84;
            }
            x += 12;
            Draw.Box(f, x, 13, 22, 14, ReportColor.White, ReportColor.Ink).LineWidth = 2;
            Draw.Text(f, x + 30, 10, 60, 20, "l", Draw.Run("保持元", 9, false, ReportColor.Ink));
            bool compared = phases.Count > 1;
            if (compared)
            {
                x += 104;
                Draw.Line(f, x, 20, x + 30, 20, ReportColor.Ink, 2.5, true);
                Draw.Text(f, x + 38, 10, 80, 20, "l", Draw.Run("増加・新規", 9, false, ReportColor.Ink));
                x += 134;
                Draw.Box(f, x, 13, 22, 14, ReportColor.Changed, null);
                Draw.Box(f, x, 13, 3, 14, ReportColor.Ink, null);
                Draw.Text(f, x + 30, 10, 70, 20, "l", Draw.Run("値の変化", 9, false, ReportColor.Ink));
                x += 116;
                Draw.Box(f, x, 13, 22, 14, ReportColor.White, ReportColor.Muted).Dashed = true;
                Draw.Text(f, x + 30, 10, 200, 20, "l", Draw.Run("その時点には存在しないデータ", 9, false, ReportColor.Ink));
            }
            page.Place(f, 36, compared ? "記号の凡例。" + string.Join("、", phases.ConvertAll<string>(Phase).ToArray()) + " の順に濃くなる。保持元は太枠、増加と新規は太い矢印、値の変化は網かけ、存在しないデータは破線で示す。"
                : "記号の凡例。保持元は太枠で示す。");
        }

        // =====================================================================
        // Overview
        // =====================================================================

        private static int[] Overview(FigureSheet page, SuspectDeepDiveResult result, List<int> phases)
        {
            page.Section("1. 容疑対象の一覧（保持元をクリックすると詳細へ移動します）");
            long largest = 0;
            foreach (SuspectTarget t in result.Targets) foreach (int p in phases) largest = Math.Max(largest, t.States[p].Bytes);
            double divisor = largest >= 1048576 ? 1048576 : 1024;
            string unit = largest >= 1048576 ? "MB" : "KB";
            int outcome = phases.Count > 1 ? 7 : 0, name = 29 - outcome, span = 12 / phases.Count;
            List<FigureColumn> columns = new List<FigureColumn>();
            columns.Add(new FigureColumn("順位", 2, XlsxCellStyle.DataCenter));
            columns.Add(new FigureColumn("保持元", name, XlsxCellStyle.LinkText));
            foreach (int p in phases) columns.Add(new FigureColumn(Phase(p) + " 件数", span, XlsxCellStyle.DataInt));
            foreach (int p in phases) columns.Add(new FigureColumn(Phase(p) + " (" + unit + ")", span, XlsxCellStyle.DataSize));
            if (outcome > 0) columns.Add(new FigureColumn("変化", outcome, XlsxCellStyle.DataCenter));
            FigureColumn[] table = columns.ToArray();
            page.TableHeader(2, table);
            int header = page.Row++;
            int[] rows = new int[result.Targets.Count];
            for (int i = 0; i < rows.Length; i++)
            {
                SuspectTarget t = result.Targets[i];
                object[] values = new object[table.Length];
                XlsxCellStyle?[] styles = new XlsxCellStyle?[table.Length];
                values[0] = t.Rank;
                values[1] = t.Rank.ToString(CultureInfo.InvariantCulture) + "  " + t.Title;
                for (int k = 0; k < phases.Count; k++)
                {
                    SuspectSnapshot s = t.States[phases[k]];
                    values[2 + k] = s.IsCollection || s.Count > 0 ? (object)s.Count : "-";
                    if (values[2 + k] is string) styles[2 + k] = XlsxCellStyle.DataCenter;
                    values[2 + phases.Count + k] = s.Bytes / divisor;
                }
                if (outcome > 0)
                {
                    values[table.Length - 1] = t.Outcome;
                    if (t.Outcome == "増えたまま残存") styles[table.Length - 1] = XlsxCellStyle.ChangedLabel;
                }
                page.TableRow(2, table, values, styles, false);
                rows[i] = page.Row++;
            }
            page.Row++;

            page.Title(2, FigureSheet.Columns - 1, "図 0  容疑対象ごとの容量 (" + unit + ")");
            page.Row++;
            XlsxChartSpec chart = new XlsxChartSpec { NumberFormat = FigureSheet.SizeLabelFormat, AxisFormat = FigureSheet.SizeAxisFormat, AxisTitle = unit, CategoryRangeFormula = page.Range(4, rows[0], rows[rows.Length - 1]) };
            for (int k = 0; k < phases.Count; k++)
                page.AddSeries(chart, Phase(phases[k]), ReportColor.Phase[phases[k]], 2 + 2 + name + span * (phases.Count + k), rows[0], rows.Length, true);
            chart.Description = "容疑対象ごとの容量を時点別に並べた横棒グラフ。数値は直前の表と同じ。";
            int height = 4 + rows.Length * (phases.Count == 1 ? 2 : phases.Count);
            page.Chart(chart, 2, FigureSheet.Columns - 1, height);
            page.Row += height + 1;
            return rows;
        }

        // =====================================================================
        // One suspect
        // =====================================================================

        private static void Target(FigureSheet page, SuspectTarget t, List<int> phases)
        {
            page.Cell(page.Row, 1, FigureSheet.Columns, "容疑" + t.Rank.ToString(CultureInfo.InvariantCulture) + "   " + t.Title, XlsxCellStyle.Title);
            page.Sheet.SetRowHeight(page.Row++, 28);
            page.Cell(page.Row, 1, FigureSheet.Columns, t.KindText + "   |   " + t.HolderClass + "   |   " + t.Outcome, XlsxCellStyle.Subtitle);
            page.Sheet.SetRowHeight(page.Row++, 19);
            page.Paragraph(t.Headline, XlsxCellStyle.Headline);
            page.Paragraph(t.Detail, XlsxCellStyle.NoteText);
            page.Paragraph("疑いの根拠:  " + string.Join("  ／  ", t.Evidence.ToArray()), XlsxCellStyle.NoteText);
            page.Row++;

            string number = t.Rank.ToString(CultureInfo.InvariantCulture);
            page.Title(2, FigureSheet.Columns - 1, "図 " + number + "-1  中に入っているデータ" + (phases.Count > 1 ? "の前後比較" : ""));
            page.Row++;
            Matrix(page, t, phases);
            page.Row++;
            Breakdown(page, t, phases, number);
            Samples(page, t, phases);
            Fields(page, t, phases);
            foreach (string note in t.Notes) page.Paragraph("※ " + note, XlsxCellStyle.NoteText);
            page.Row++;
        }

        // ---------------------------------------------------------------------
        // The picture: one column for each dump, one row for each origin of the data
        // ---------------------------------------------------------------------

        private sealed class Grid
        {
            public XlsxFigure Figure;
            public SuspectTarget Target;
            public List<int> Phases;
            public double Panel, Gap, Y;

            public double X(int k) { return k * (Panel + Gap); }
            public double Inner { get { return Panel - 20; } }
            public string KeyName { get { return Target.Unit == " スレッド" ? "スレッド" : "キーの形"; } }

            // The text on an arrow between two dumps.
            public string Label(string prefix, long value, string suffix, bool bold)
            {
                return prefix + FigureText.Count(value, Gap - 2 - FigureText.Width(prefix + suffix, 9, bold), 9, bold) + suffix;
            }

            public string Growth(long value, string suffix)
            {
                return value == 0 ? "±0" : Label(value > 0 ? "+" : "−", Math.Abs(value), suffix, true);
            }
        }

        private static void Matrix(FigureSheet page, SuspectTarget t, List<int> phases)
        {
            Grid g = new Grid { Figure = page.Figure("図 " + t.Title), Target = t, Phases = phases };
            g.Gap = phases.Count == 2 ? 124 : 88;
            g.Panel = phases.Count == 1 ? 680 : (FigureSheet.Width - g.Gap * (phases.Count - 1)) / phases.Count;
            XlsxFigure f = g.Figure;

            // The holder keeps the same data in every dump.
            double total = g.X(phases.Count - 1) + g.Panel;
            Draw.Box(f, 0, 4, total, 48, ReportColor.White, ReportColor.Ink).LineWidth = 2;
            Draw.Text(f, 14, 8, total - 28, 22, "l", Draw.Run("保持元   ", 9, false, ReportColor.Muted),
                Draw.Run(FigureText.Fit(t.Title, total - 100, 12, true), 12, true, ReportColor.Ink));
            Draw.Text(f, 14, 30, total - 28, 18, "l", Draw.Run(FigureText.Fit(t.KindText + "。" + Lifetime(t), total - 28, 9, false), 9, false, ReportColor.Muted));
            for (int k = 0; k < phases.Count; k++) Draw.Line(f, g.X(k) + g.Panel / 2, 53, g.X(k) + g.Panel / 2, 73, ReportColor.Muted, 1.5, true);

            g.Y = 74;
            for (int k = 0; k < phases.Count; k++)
            {
                int p = phases[k];
                Draw.Box(f, g.X(k), g.Y, g.Panel, 28, ReportColor.Phase[p], null);
                Draw.Text(f, g.X(k) + 12, g.Y, g.Panel - 24, 28, "l", Draw.Run(Phase(p), 12, true, ReportColor.TextOn(ReportColor.Phase[p])));
            }
            g.Y += 28;
            bool collection = false;
            foreach (int p in phases) collection |= t.States[p].IsCollection;
            Whole(g, collection);
            if (collection && t.ItemsMatched) foreach (int origin in phases) Origin(g, origin);
            else if (collection) Kinds(g);
            else if (t.FieldsOfValue) Members(g);
            page.Place(f, g.Y + 4, t.Title + " の中身を時点ごとに並べた図。" + t.Headline);
        }

        private static string Lifetime(SuspectTarget t)
        {
            foreach (SuspectSnapshot s in t.States)
                if (s != null && s.ValueText == "WeakHashMap") return "WeakHashMap のため、キーがほかから参照されなくなった項目は解放されます。";
            if (t.Kind == "static") return "クラスがロードされている間、ここから強参照されるデータは解放されません。";
            if (t.Kind == "threadlocal") return "スレッドが終了するか remove() を呼ぶまで解放されません。スレッドプールでは残り続けます。";
            if (t.Kind == "local") return "そのメソッドの実行が終わるまで解放されません。";
            return "このインスタンスが参照されている間は解放されません。";
        }

        private static void Row(Grid g, double height, string color, string title, string note)
        {
            if (color != null) Draw.Box(g.Figure, 0, g.Y + 12, 12, 12, color, null);
            double x = color == null ? 0 : 18;
            Draw.Text(g.Figure, x, g.Y + 7, FigureSheet.Width - x, 22, "l", Draw.Run(title, 10, true, ReportColor.Ink), Draw.Run("   " + note, 9, false, ReportColor.Muted));
            g.Y += 31;
            for (int k = 0; k < g.Phases.Count; k++) Draw.Box(g.Figure, g.X(k), g.Y, g.Panel, height, ReportColor.Soft, null);
        }

        // An arrow between two dumps with the change written above and below it.
        private static void Change(Grid g, int k, double y, string above, string below, bool accent)
        {
            double x = g.X(k) - g.Gap;
            Draw.Line(g.Figure, x + 6, y, x + g.Gap - 6, y, accent ? ReportColor.Ink : ReportColor.Muted, accent ? 2.5 : 1.5, true);
            Draw.Text(g.Figure, x + 1, y - 21, g.Gap - 2, 18, "ctr", Draw.Run(FigureText.Fit(above, g.Gap - 2, 9, true), 9, true, ReportColor.Ink));
            if (below != null) Draw.Text(g.Figure, x + 1, y + 4, g.Gap - 2, 18, "ctr", Draw.Run(FigureText.Fit(below, g.Gap - 2, 9, false), 9, false, ReportColor.Muted));
        }

        private static void Absent(Grid g, int k, double height, string text)
        {
            Draw.Box(g.Figure, g.X(k) + 10, g.Y + 10, g.Inner, height - 20, null, ReportColor.Line).Dashed = true;
            Draw.Text(g.Figure, g.X(k) + 14, g.Y + 10, g.Inner - 8, height - 20, "ctr", Draw.Run(FigureText.Fit(text, g.Inner - 8, 9, false), 9, false, ReportColor.Muted));
        }

        // Why there is nothing to show: the holder can appear during the test, or be gone after it.
        private static string Missing(Grid g, int k)
        {
            for (int i = 0; i < k; i++) if (g.Target.States[g.Phases[i]].HolderExists) return "残っていません";
            return g.Target.Kind == "static" ? "クラスがまだロードされていません" : "まだ存在しません";
        }

        // Number of items and size of everything that is held. The bars share one scale.
        private static void Whole(Grid g, bool collection)
        {
            SuspectTarget t = g.Target;
            const double height = 104;
            Row(g, height, null, collection ? "全体" : "保持している値", collection ? "棒の長さは件数、濃さはデータが最初に現れた時点を表します。" : "棒の長さは容量です。");
            long largest = 1;
            foreach (int p in g.Phases) largest = Math.Max(largest, collection ? t.States[p].Count : t.States[p].Bytes);
            for (int k = 0; k < g.Phases.Count; k++)
            {
                int p = g.Phases[k];
                SuspectSnapshot s = t.States[p], before = k == 0 ? null : t.States[g.Phases[k - 1]];
                double x = g.X(k) + 10, y = g.Y + 10;
                if (before != null)
                {
                    long items = s.Count - before.Count, bytes = s.Bytes - before.Bytes;
                    if (items == 0 && bytes == 0) Change(g, k, y + 40, "増減なし", null, false);
                    else if (collection) Change(g, k, y + 40, g.Growth(items, t.Unit), Signed(Size(bytes), bytes), items > 0);
                    else Change(g, k, y + 40, Signed(Size(bytes), bytes), null, bytes > 0);
                }
                if (!s.HolderExists)
                {
                    Absent(g, k, height, Missing(g, k));
                    continue;
                }
                Draw.Box(g.Figure, x, y, g.Inner, height - 20, ReportColor.White, ReportColor.Line);
                string value = collection ? N(s.Count) + t.Unit : s.ValueText;
                double sizeWidth = FigureText.Width(s.SizeText, 12, true) + 6;
                Draw.Text(g.Figure, x + 10, y + 6, g.Inner - 20 - sizeWidth, 26, "l", Draw.Run(FigureText.Fit(value, g.Inner - 20 - sizeWidth, 15, true), 15, true, ReportColor.Ink));
                Draw.Text(g.Figure, x + g.Inner - 10 - sizeWidth, y + 6, sizeWidth, 26, "r", Draw.Run(s.SizeText, 12, true, ReportColor.Ink));
                // A large empty table is worth a remark: it keeps its memory after the items are gone.
                string type = !collection ? HolderNote(t) : s.ValueText == "null" ? "null（参照が外されています）"
                    : s.ValueText + (s.Capacity >= 1024 && s.Capacity > 8 * s.Count ? "（配列の容量 " + N(s.Capacity) + "）" : "");
                string objects = s.Objects > 0 ? N(s.Objects) + " オブジェクト" : "";
                double room = g.Inner - 28 - FigureText.Width(objects, 9, false);
                Draw.Text(g.Figure, x + 10, y + 32, room, 18, "l", Draw.Run(FigureText.FitClass(type, room, 9, false), 9, false, ReportColor.Muted));
                if (objects.Length > 0) Draw.Text(g.Figure, x + 10 + room, y + 32, g.Inner - 20 - room, 18, "r", Draw.Run(objects, 9, false, ReportColor.Muted));

                double scale = (g.Inner - 20) / largest, at = x + 10;
                if (!collection || s.Groups.Count == 0) Bar(g.Figure, at, y + 58, (collection ? s.Count : s.Bytes) * scale, p, null);
                foreach (SuspectContentGroup group in s.Groups)
                {
                    Bar(g.Figure, at, y + 58, group.Count * scale, group.Origin, N(group.Count));
                    at += group.Count * scale;
                }
                if (collection && s.Count == 0) Draw.Line(g.Figure, x + 10, y + 58, x + 10, y + 74, ReportColor.Line, 1, false);
            }
            g.Y += height;
        }

        private static string HolderNote(SuspectTarget t)
        {
            return t.Member.Length > 0 || t.Path.Length > 0 ? "フィールド " + t.Member + t.Path : t.KindText;
        }

        // Two pixels stay free between the segments.
        private static void Bar(XlsxFigure f, double x, double y, double width, int phase, string label)
        {
            if (width <= 0) return;
            width = Math.Max(3, width - 2);
            Draw.Box(f, x, y, width, 16, ReportColor.Phase[phase], null);
            if (label != null && FigureText.Width(label, 9, true) + 8 <= width)
                Draw.Text(f, x, y, width, 16, "ctr", Draw.Run(label, 9, true, ReportColor.TextOn(ReportColor.Phase[phase])));
        }

        private static SuspectContentGroup GroupOf(SuspectSnapshot s, int origin)
        {
            return s.Groups.Find(delegate(SuspectContentGroup x) { return x.Origin == origin; });
        }

        private static double CardHeight(SuspectContentGroup g)
        {
            int lines = g.ExampleParts.Count == 0 ? g.ExampleKey == null ? 1 : 2 : 1 + g.ExampleParts.Count + (g.HiddenParts > 0 ? 1 : 0);
            return 38 + (Facts(g, "").Count / 2 + lines) * Line + 14;
        }

        // What kind of key and value the items have. Name and value alternate.
        private static List<string> Facts(SuspectContentGroup g, string keyName)
        {
            List<string> facts = new List<string>();
            bool parts = g.ExampleParts.Count > 0;
            // An item without a key is known by its class or by an ID that it contains.
            if (g.ExampleKey != null || !parts || g.Pattern != g.ExampleValue)
            {
                facts.Add(g.ExampleKey != null ? keyName : parts ? "識別子" : "種類");
                facts.Add(g.Pattern);
            }
            if (parts)
            {
                facts.Add("値の型");
                facts.Add(g.ExampleValue);
            }
            return facts;
        }

        // The items that first appeared in one dump, followed through the later ones.
        private static void Origin(Grid g, int origin)
        {
            double height = 0;
            string counts = "", values = "";
            foreach (int p in g.Phases)
            {
                SuspectContentGroup group = GroupOf(g.Target.States[p], origin);
                if (group != null) height = Math.Max(height, CardHeight(group) + 20);
                if (group != null && group.ComparedValues > 0)
                    values = "   |   " + (group.ChangedValues == 0 ? "値の変化なし" : "値が変わったもの " + N(group.ChangedValues) + g.Target.Unit) +
                        (group.ComparedValues < group.Count ? "（" + N(group.ComparedValues) + g.Target.Unit + "を照合）" : "");
                if (p >= origin) counts += (counts.Length == 0 ? "" : " → ") + (group == null ? "0" : N(group.Count));
            }
            if (height == 0) return;
            string title = g.Phases.Count == 1 ? Phase(origin) + " の中身" : origin == g.Phases[0] ? Phase(origin) + " からあるデータ" : Phase(origin) + " で入ったデータ";
            Row(g, height, ReportColor.Phase[origin], title, counts + g.Target.Unit + values);
            long previous = 0;
            for (int k = 0; k < g.Phases.Count; k++)
            {
                int p = g.Phases[k];
                SuspectContentGroup group = GroupOf(g.Target.States[p], origin);
                long count = group == null ? 0 : group.Count;
                double y = g.Y + 44;
                if (p < origin) Absent(g, k, height, "まだ入っていません");
                else
                {
                    if (p == origin && k > 0) Change(g, k, y, g.Growth(count, ""), "新規", true);
                    else if (k > 0 && previous > 0)
                    {
                        long kept = Math.Min(previous, count), gone = previous - kept;
                        if (kept == 0) Change(g, k, y, g.Label("", gone, "", true), "すべて消失", false);
                        else Change(g, k, y, g.Label("", kept, " 残存", true), gone > 0 ? g.Label("", gone, " 消失", false) : "消失なし", false);
                    }
                    if (group == null) Absent(g, k, height, "残っていません（すべて消失）");
                    else Card(g, k, group);
                }
                previous = count;
            }
            g.Y += height;
        }

        private static void Card(Grid g, int k, SuspectContentGroup group)
        {
            XlsxFigure f = g.Figure;
            double x = g.X(k) + 10, y = g.Y + 10, width = g.Inner, height = CardHeight(group);
            Draw.Box(f, x, y, width, height, ReportColor.White, ReportColor.Line);
            Draw.Box(f, x, y, 5, height, ReportColor.Phase[group.Origin], null);
            x += 14;
            width -= 24;
            Draw.Text(f, x, y + 6, width, 22, "l", Draw.Run(N(group.Count) + g.Target.Unit, 12, true, ReportColor.Ink));
            double top = y + 28, inner = width - 16;
            List<string> facts = Facts(group, g.KeyName);
            for (int i = 0; i < facts.Count; i += 2)
            {
                string label = facts[i] + "  ", more = facts[i + 1] == group.Pattern && group.PatternKinds > 1 ? "  ほか " + N(group.PatternKinds - 1) + " 種類" : "";
                string kind = FigureText.FitClass(facts[i + 1], width - FigureText.Width(label + more, 9, false), 9, false);
                Draw.Pair(f, x, top, width, 18, label, kind + more, 9, false);
                top += Line;
            }
            top += 6;

            Draw.Box(f, x, top, width, y + height - 8 - top, ReportColor.Soft, null);
            top += 2;
            if (group.ExampleParts.Count == 0 && group.ExampleKey == null)
            {
                Value(f, x + 8, top, inner, group.ExampleValue, group.ExampleChanged);
                return;
            }
            Draw.Text(f, x + 8, top, inner, Line, "l", Draw.Run("例  ", 9, false, ReportColor.Muted), group.ExampleKey == null
                ? Draw.Run("1 件分の値", 9, false, ReportColor.Muted) : Draw.Run(FigureText.Fit(group.ExampleKey, inner - 26, 9, true), 9, true, ReportColor.Ink));
            top += Line;
            if (group.ExampleParts.Count == 0) Value(f, x + 8, top, inner, "= " + group.ExampleValue, group.ExampleChanged);
            foreach (SuspectPart part in group.ExampleParts)
            {
                Mark(f, x + 4, top, width - 8, part.Changed);
                Draw.Pair(f, x + 8, top, part.Changed ? inner - 30 : inner, Line, part.Name + " = ", part.Value, 9, part.Changed);
                top += Line;
            }
            if (group.HiddenParts > 0) Draw.Text(f, x + 8, top, inner, Line, "l", Draw.Run("ほか " + N(group.HiddenParts) + " 項目", 9, false, ReportColor.Muted));
        }

        private static void Value(XlsxFigure f, double x, double y, double width, string text, bool changed)
        {
            Mark(f, x - 4, y, width + 8, changed);
            double room = changed ? width - 30 : width;
            Draw.Text(f, x, y, room, Line, "l", Draw.Run(FigureText.Fit(text, room, 9, changed), 9, changed, ReportColor.Ink));
        }

        private static void Mark(XlsxFigure f, double x, double y, double width, bool changed)
        {
            if (!changed) return;
            Draw.Box(f, x, y, width, Line, ReportColor.Changed, null);
            Draw.Box(f, x, y, 3, Line, ReportColor.Ink, null);
            Draw.Text(f, x + width - 32, y, 28, Line, "r", Draw.Run("変化", 8, true, ReportColor.Ink));
        }

        // Too many items to be matched one by one: only the kinds of keys.
        private static void Kinds(Grid g)
        {
            int rows = Math.Max(1, g.Target.Patterns.Count);
            double height = rows * Line + 36;
            Row(g, height, null, g.KeyName + "ごとの件数", "要素が多いため 1 件ずつの照合は省略し、先頭 100,000 件を分類しています。");
            for (int k = 0; k < g.Phases.Count; k++)
            {
                double x = g.X(k) + 10, y = g.Y + 10;
                Draw.Box(g.Figure, x, y, g.Inner, height - 20, ReportColor.White, ReportColor.Line);
                y += 8;
                foreach (SuspectPatternRow row in g.Target.Patterns)
                {
                    long count = row.Counts[g.Phases[k]] ?? 0;
                    Draw.Text(g.Figure, x + 10, y, g.Inner - 100, Line, "l", Draw.Run(FigureText.Fit(row.Pattern, g.Inner - 100, 9, false), 9, false, ReportColor.Ink));
                    Draw.Text(g.Figure, x + g.Inner - 90, y, 80, Line, "r", Draw.Run(N(count), 9, true, ReportColor.Ink));
                    y += Line;
                }
            }
            g.Y += height;
        }

        // The fields of a single held object.
        private static void Members(Grid g)
        {
            List<SuspectValueRow> fields = g.Target.Fields;
            int shown = Math.Min(10, fields.Count);
            if (shown == 0) return;
            double height = shown * Line + 36;
            Row(g, height, null, "フィールドに設定されている値", HeapContentInspector.SimpleName(g.Target.FieldOwner));
            for (int k = 0; k < g.Phases.Count; k++)
            {
                int p = g.Phases[k];
                double x = g.X(k) + 10, y = g.Y + 18;
                if (!g.Target.States[p].HolderExists)
                {
                    Absent(g, k, height, Missing(g, k));
                    continue;
                }
                Draw.Box(g.Figure, x, g.Y + 10, g.Inner, height - 20, ReportColor.White, ReportColor.Line);
                for (int i = 0; i < shown; i++)
                {
                    bool changed = fields[i].Changed[p];
                    Mark(g.Figure, x + 4, y, g.Inner - 8, changed);
                    Draw.Pair(g.Figure, x + 10, y, g.Inner - (changed ? 50 : 20), Line, fields[i].Name + " = ", string.IsNullOrEmpty(fields[i].Values[p]) ? "-" : fields[i].Values[p], 9, changed);
                    y += Line;
                }
            }
            g.Y += height;
        }

        // ---------------------------------------------------------------------
        // Classes and kinds of keys
        // ---------------------------------------------------------------------

        private static void Breakdown(FigureSheet page, SuspectTarget t, List<int> phases, string number)
        {
            if (t.Types.Count == 0) return;
            const int left = 2, right = 30, width = 27;
            long largest = 0;
            string[] names = new string[t.Types.Count];
            long?[][] objects = new long?[names.Length][], bytes = new long?[names.Length][];
            for (int i = 0; i < names.Length; i++)
            {
                names[i] = HeapContentInspector.SimpleName(t.Types[i].ClassName);
                objects[i] = new long?[3];
                bytes[i] = new long?[3];
                foreach (int p in phases)
                {
                    objects[i][p] = t.Types[i].Objects[p] ?? 0;
                    bytes[i][p] = t.Types[i].Bytes[p] ?? 0;
                    largest = Math.Max(largest, bytes[i][p].Value);
                }
            }
            double divisor = largest >= 1048576 ? 1048576 : 1024;
            string unit = largest >= 1048576 ? "MB" : "KB";

            int top = page.Row;
            page.PhaseTable(right, width, "クラス別の個数", "クラス", names, phases, objects, 1);
            page.Row++;
            int first = page.PhaseTable(right, width, "クラス別の容量 (" + unit + ")", "クラス", names, phases, bytes, divisor);
            int end = page.Row;
            page.Row = top;
            page.Title(left, width, "図 " + number + "-2  何が容量を占めているか（クラス別・" + unit + "）");
            page.Row++;
            XlsxChartSpec chart = page.PhaseChart(right, width, first, names.Length, phases, false);
            chart.Description = t.Title + " の容量をクラス別・時点別に並べた横棒グラフ。数値は右の表と同じ。";
            page.Chart(chart, left, width, end - page.Row);
            page.Row = end + 1;

            // One kind is already named in the picture.
            if (t.Patterns.Count < 2) return;
            string key = t.Unit == " スレッド" ? "スレッド" : "キーの形";
            string[] kinds = new string[t.Patterns.Count];
            long?[][] counts = new long?[kinds.Length][];
            for (int i = 0; i < kinds.Length; i++)
            {
                kinds[i] = t.Patterns[i].Pattern + (string.IsNullOrEmpty(t.Patterns[i].Example) || t.Patterns[i].Example == t.Patterns[i].Pattern ? "" : "    例: " + t.Patterns[i].Example);
                counts[i] = new long?[3];
                foreach (int p in phases) counts[i][p] = t.Patterns[i].Counts[p] ?? 0;
            }
            page.PhaseTable(left, FigureSheet.Columns - 1, key + "ごとの件数（# は数字）", key, kinds, phases, counts, 1);
            page.Row++;
        }

        // ---------------------------------------------------------------------
        // Values in full, side by side
        // ---------------------------------------------------------------------

        // Repeating an unchanged value would hide the changes.
        private static void Compare(FigureSheet page, FigureColumn[] columns, SuspectValueRow row, List<int> phases, int fixedColumns, object[] values)
        {
            XlsxCellStyle?[] styles = new XlsxCellStyle?[values.Length];
            string previous = null;
            for (int k = 0; k < phases.Count; k++)
            {
                string value = row.Values[phases[k]];
                bool changed = row.Changed[phases[k]];
                int c = fixedColumns + k;
                if (string.IsNullOrEmpty(value))
                {
                    values[c] = changed ? "なくなった" : "-";
                    styles[c] = XlsxCellStyle.MissingText;
                }
                else if (changed)
                {
                    values[c] = string.IsNullOrEmpty(previous) ? value : Difference(previous, value);
                    styles[c] = XlsxCellStyle.ChangedText;
                }
                else if (k > 0 && !string.IsNullOrEmpty(previous))
                {
                    values[c] = "同じ";
                    styles[c] = XlsxCellStyle.SameText;
                }
                else values[c] = value;
                previous = value;
            }
            page.TableRow(2, columns, values, styles, true);
            page.Row++;
        }

        // Of an object with many fields, only those that differ.
        private static string Difference(string previous, string value)
        {
            if (value == previous) return value + "（内容が変化）";
            string[] before = previous.Split('\n'), after = value.Split('\n');
            if (after.Length < 2) return value;
            List<string> lines = new List<string>(), names = new List<string>();
            foreach (string line in after)
            {
                names.Add(line.Split(new string[] { " = " }, StringSplitOptions.None)[0]);
                if (Array.IndexOf(before, line) < 0) lines.Add(line);
            }
            bool same = lines.Count < after.Length - 1;
            foreach (string line in before)
            {
                string name = line.Split(new string[] { " = " }, StringSplitOptions.None)[0];
                if (name.Length < line.Length && !names.Contains(name)) lines.Add("（" + name + " はなくなった）");
            }
            if (same) lines.Add("（ほかは同じ）");
            return string.Join("\n", lines.ToArray());
        }

        private static void Samples(FigureSheet page, SuspectTarget t, List<int> phases)
        {
            if (t.Samples.Count == 0) return;
            bool compared = phases.Count > 1;
            page.Title(2, FigureSheet.Columns - 1, "項目の例" + (compared ? "  同じキーの項目を時点ごとに比較（太字・網かけは新規または値の変化）" : ""));
            page.Row++;
            int span = phases.Count == 3 ? 13 : phases.Count == 2 ? 19 : 47;
            List<FigureColumn> columns = new List<FigureColumn>();
            columns.Add(new FigureColumn("キー / 項目", 8, XlsxCellStyle.DataTextWrap));
            if (compared) columns.Add(new FigureColumn("状態", FigureSheet.Columns - 1 - 8 - span * phases.Count, XlsxCellStyle.DataTextWrap));
            int first = columns.Count;
            foreach (int p in phases) columns.Add(new FigureColumn(Phase(p), span, XlsxCellStyle.DataTextWrap));
            page.TableHeader(2, columns.ToArray());
            page.Row++;
            foreach (SuspectValueRow row in t.Samples)
            {
                object[] values = new object[first + phases.Count];
                values[0] = row.Name;
                if (compared) values[1] = row.Status;
                Compare(page, columns.ToArray(), row, phases, first, values);
            }
            page.Row++;
        }

        private static void Fields(FigureSheet page, SuspectTarget t, List<int> phases)
        {
            // The values of each thread are already listed as items.
            if (t.Fields.Count == 0 || (t.FieldsOfValue && t.Samples.Count > 0)) return;
            page.Title(2, FigureSheet.Columns - 1, (t.FieldsOfValue ? "保持されている値" : "保持元") + "のフィールド" + (phases.Count > 1 ? "の前後比較  " : "  ") + HeapContentInspector.SimpleName(t.FieldOwner));
            page.Row++;
            int span = phases.Count == 3 ? 15 : phases.Count == 2 ? 22 : 45;
            List<FigureColumn> columns = new List<FigureColumn>();
            columns.Add(new FigureColumn("フィールド", FigureSheet.Columns - 1 - span * phases.Count, XlsxCellStyle.DataTextWrap));
            foreach (int p in phases) columns.Add(new FigureColumn(Phase(p), span, XlsxCellStyle.DataTextWrap));
            page.TableHeader(2, columns.ToArray());
            page.Row++;
            foreach (SuspectValueRow row in t.Fields)
            {
                object[] values = new object[1 + phases.Count];
                values[0] = row.Name;
                Compare(page, columns.ToArray(), row, phases, 1, values);
            }
            page.Row++;
        }
    }
}
