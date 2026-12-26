using System;
using System.Collections.Generic;
using System.Globalization;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Wording of the report that depends on the input. The console output uses it as well.
    // =========================================================================
    public static class ReportText
    {
        public const string SnapshotSectionTitle = "2. スナップショット別のヒープ使用量（HPROF とヒストグラムは集計方法が異なるため、同じ種別どうしで比べてください）";
        // A class row's peak is the largest of that class's own During points, which need not be
        // the During point with the largest total heap (the denominator of the overall ratio).
        public const string ClassDuringMaxHeader = "クラス別 During 最大 (MB)";
        public const string DiagnosisAndRootPathHeader = "診断と GC Root 最短経路";
        // Sheets 01 and 08: the time column holds the time that ordered the snapshots, whose
        // source (header, manifest, file name, file modification time) is shown beside it.
        public const string TimestampHeader = "時刻 (UTC)";
        public const string TimestampSourceHeader = "時刻の出典";

        public static string TimeSeriesSubtitle(CombinedAnalysisReport r)
        {
            if (r.IsIndependentComparison)
                return "採取元が異なるため、増減は参考値です。リークのリスク、スコア、残存率、単調増加率は判定していません。";
            if (!r.HasMultipleSnapshots)
                return "入力が単一時点のため、差分・残存率・単調増加率は N/A です。使用量 (MB) とインスタンス数を確認してください。";
            if (!r.HasComparableShallow)
                return "前後で入力の種類が異なるため、時点間の差分は N/A です。各時点の使用量 (MB) とインスタンス数を確認してください。";
            if (!r.HasDuringPhase)
                return "前後の使用量 (MB) とインスタンス数を比較します。中間の計測値がないため、区間差分・残存率・単調増加率は N/A です。";
            return "区間差分は、クラスごとの During 最大との差分です。前半は During − Before、後半は After − During、全体の純増は After − Before です。";
        }

        public static string ThreePointTrend(CombinedAnalysisReport r)
        {
            long middle = r.Snapshots[r.PeakDuringSnapshotIndex].TotalBytes;
            return string.Format("初回 {0} → 中間 {1}（{2}）→ 最終 {3}（{4}）　全体の増減 {5}",
                FormatSize(r.BaselineTotalBytes, false), FormatSize(middle, false),
                FormatSize(middle - r.BaselineTotalBytes, true), FormatSize(r.FinalTotalBytes, false),
                FormatSize(r.FinalTotalBytes - middle, true), FormatSize(r.NetTotalHeapGrowthBytes, true));
        }

        public static string SummaryNotes(CombinedAnalysisReport r)
        {
            string notes = r.AnalysisNotes == null ? "" : string.Join("\n", r.AnalysisNotes.ToArray());
            if (r.Snapshots.Count == 3 && r.HasDuringPhase)
                notes = ("【総ヒープの推移】" + ThreePointTrend(r) + "\n" + notes).TrimEnd();
            return notes;
        }

        // The TOP10 bar chart shows Retained only when every row has it: a missing value would
        // look like a bar of length zero.
        public static bool TopSuspectChartHasRetained(CombinedAnalysisReport r)
        {
            int n = Math.Min(10, r.LeakSuspects.Count);
            if (n == 0) return false;
            for (int i = 0; i < n; i++)
                if (!r.LeakSuspects[i].HasLatestRetained) return false;
            return true;
        }

        public static string SnapshotTimestamp(SnapshotData s)
        {
            if (string.Equals(s.TimestampSource, "Unknown", StringComparison.Ordinal) ||
                s.TimestampUtc <= new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc))
                return "不明";
            return s.TimestampUtc.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }

        public static string SnapshotTimestampSource(SnapshotData s)
        {
            string label;
            switch (s.TimestampSource ?? "")
            {
                case "HprofHeader": label = "HPROF ヘッダー"; break;
                case "Manifest": label = "マニフェスト"; break;
                case "FileName": label = "ファイル名"; break;
                case "LastWriteTime": label = "ファイル更新日時（採取時刻としては未確認）"; break;
                case "Unknown": label = "不明（採取時刻としては未確認）"; break;
                default: return "-";
            }
            // A filename-ordered comparison retains the independent evidence, even at equal times.
            if (s.HasAcquisitionTimestamp && s.TimestampSource == "FileName")
                label += string.Format(CultureInfo.InvariantCulture, " / {0}: {1:yyyy-MM-dd HH:mm:ss}",
                    string.Equals(s.SourceType, "HPROF", StringComparison.OrdinalIgnoreCase) ? "HPROF ヘッダー" : "マニフェスト",
                    s.AcquisitionTimestampUtc);
            return label;
        }

        // Keep nonzero changes visible in text. Numeric worksheet columns stay in MB.
        public static string FormatSize(long bytes, bool signed)
        {
            double mb = bytes / 1048576.0;
            string sign = signed && bytes > 0 ? "+" : "";
            if (bytes != 0 && Math.Abs(mb) < 0.01)
                return sign + bytes.ToString("N0", CultureInfo.InvariantCulture) + " バイト";
            return sign + mb.ToString("#,##0.00", CultureInfo.InvariantCulture) + " MB";
        }

        // A size within a sentence: "0.11 MB 増えました", but "80 バイト増えました".
        public static string SizeThen(long bytes, string text)
        {
            string size = FormatSize(bytes, false);
            return size + (size.EndsWith("MB", StringComparison.Ordinal) ? " " : "") + text;
        }

        public static string HeapGrowthKpi(CombinedAnalysisReport r)
        {
            if (!r.HasComparableShallow) return "N/A";
            return FormatSize(r.NetTotalHeapGrowthBytes, true) + "\n" + FormatSize(r.BaselineTotalBytes, false) + " → " + FormatSize(r.FinalTotalBytes, false);
        }

        public static string WarGrowthKpi(CombinedAnalysisReport r)
        {
            if (!r.HasComparableShallow) return "N/A";
            return FormatSize(r.NetWarGrowthBytes, true) + "\n最終時点 " + FormatSize(r.FinalWarBytes, false);
        }

        // KPI value for the overall Unreclaimed Ratio, with the reason when it cannot be measured.
        public static string UnreclaimedKpi(CombinedAnalysisReport r)
        {
            if (r.HasTotalUnreclaimedRatio)
                return string.Format(CultureInfo.InvariantCulture, "{0:0.0}%", r.TotalUnreclaimedRatio * 100.0);
            if (r.Snapshots == null || r.Snapshots.Count < 2) return "N/A (単一スナップショット)";
            if (!r.HasComparableShallow) return "N/A (前後の入力種別が異なる)";
            if (!r.HasDuringPhase) return "N/A (During なし)";
            if (r.IsIndependentComparison) return "N/A (異なる採取元の参考差分)";
            return "N/A (中間の最大値が初回以下)";
        }

        // The names of the layers as they are shown. A WAR keeps its module name.
        public static string LayerName(string layer)
        {
            switch (layer ?? "")
            {
                case "APP": return "アプリ";
                case "APP_CANDIDATE": return "アプリ（推定）";
                case "JBOSS_EAP": return "JBoss EAP";
                case "3RD_PARTY": return "サードパーティ";
            }
            if (layer != null && layer.StartsWith("WAR:", StringComparison.Ordinal)) return "WAR: " + layer.Substring(4);
            if (layer != null && layer.StartsWith("3RD_PARTY(", StringComparison.Ordinal)) return "サードパーティ（" + layer.Substring(10).TrimEnd(')') + "）";
            return layer ?? "";
        }

        // The path marks a static field, a.B.static FIELD. The field itself is a.B.FIELD.
        public static string HolderName(string holder)
        {
            return string.IsNullOrEmpty(holder) ? "-" : holder.Replace(".static ", ".");
        }

        // The diagnosis comes first; the path below it may be long.
        internal static string DiagnosisWithPath(string diagnosis, string path)
        {
            if (string.IsNullOrEmpty(path)) return diagnosis ?? "";
            return (string.IsNullOrEmpty(diagnosis) ? "" : diagnosis + "\n") + "[GC Root] " + path;
        }

        // Suspect-class findings have no specific remedy; their numbers are in the evidence column.
        // The next step is one that the input allows: without a graph there is no holder and no path to look at.
        public static string SuspectAction(CombinedAnalysisReport r)
        {
            return "対策は特定できていません。" + (r.PrimaryHprof == null ? "試験後（After）の HPROF を加えて再分析し、保持元と GC Root 経路を確認してください。"
                : !r.PrimaryHprof.HasComputedRetained ? "Full または Pruned モードで再分析し、保持元と GC Root 経路を確認してください。"
                : "シート 02 の保持元と GC Root 経路を確認してください。");
        }

        // Why HPROF-derived sheets are empty; null when a final-phase HPROF is available.
        public static string HprofUnavailableReason(CombinedAnalysisReport r)
        {
            if (r.PrimaryHprof != null) return null;
            bool anyHprof = false;
            if (r.Snapshots != null)
            {
                for (int i = 0; i < r.Snapshots.Count; i++)
                {
                    if (string.Equals(r.Snapshots[i].SourceType, "HPROF", StringComparison.OrdinalIgnoreCase)) { anyHprof = true; break; }
                }
            }
            if (!anyHprof) return "HPROF が入力されていないため";
            if (r.IsIndependentComparison) return "採取元が異なる参考比較のため";
            return "試験後（After）の HPROF がないか、採取時刻や採取元を照合できないため";
        }

        // The row of a table without data.
        internal static string NothingToShow(CombinedAnalysisReport r, string nothingFound)
        {
            return r.PrimaryHprof == null ? HprofUnavailableReason(r) + "、この表は作成していません。" : nothingFound;
        }

        public static string MissingRootPath(CombinedAnalysisReport r)
        {
            if (r.PrimaryHprof == null) return HprofUnavailableReason(r) + "、経路は分かりません。";
            if (!r.PrimaryHprof.HasComputedRetained) return "Streaming モードで解析したため、経路は分かりません。";
            return "GC Root からの経路が見つかりませんでした。シート 04～06 で保持元を確認してください。";
        }

        public static string EmptyFindings(CombinedAnalysisReport r)
        {
            if (r.IsIndependentComparison)
                return "採取元が異なるため、リーク判定は行っていません。参考差分はシート 03 で確認できます。";
            if (r.ComparisonMode == "REFERENCE_ONLY")
                return "試験の前後で入力の種類が異なるため、増減を判定していません。ヒストグラムどうし、または HPROF どうしをそろえてください。";
            return "優先して調べる項目はありません。クラスごとの結果はシート 02 と 03 で確認できます。";
        }

        public static string DominatorSubtitle(CombinedAnalysisReport r)
        {
            HprofAnalysisResult h = r.PrimaryHprof;
            if (h == null)
                return HprofUnavailableReason(r) + "、保持量は分析していません（入力ファイルはシート 08 を参照）。";
            if (!h.HasComputedRetained)
                return h.FileName + "（" + h.AnalysisModeUsed + "）では、GC Root からの到達可能性と保持量は未計測です。";
            return string.Format(CultureInfo.InvariantCulture,
                "{0}（{1}）  |  GC Root から到達可能 {2:#,##0.00} MB  |  到達不能 {3:#,##0.00} MB",
                h.FileName, h.AnalysisModeUsed, h.ReachableShallowBytes / 1048576.0, h.UnreachableShallowBytes / 1048576.0);
        }

        // New rows are appended at the end so that existing row positions stay stable.
        public static object[,] GuideRows()
        {
            return GuideRows(null);
        }

        public static object[,] GuideRows(CombinedAnalysisReport report)
        {
            ScoringOptions scoring = report == null ? new ScoringOptions() : report.Scoring;
            return new object[,]
            {
                { "Shallow Size (MB)", "オブジェクト自身が使うヒープの大きさです。参照先の大きさは含みません。", "byte[] や String が上位でも、それだけでは原因を特定できません。", "シート 02 と 04 で、どのクラスが参照を保持しているか確認します。1 MB は 1,048,576 バイトです。" },
                { "Retained Size (MB)", "その対象への参照がなくなったときに、まとめて解放できると見込まれる大きさ（保持量）です。", "クラスどうしの保持範囲は重なることがあります。クラス別の値は合計できません。", "シート 04 で、保持量の大きいオブジェクトから GC Root までの経路を確認します。Streaming モードでは未計測です。" },
                { "試験後残存率 (Unreclaimed Ratio)", "（After − Before）÷（During 最大 − Before）。試験中に増えた分のうち、試験後も残っている割合です。0～200% の範囲で表示し、分母が 0 以下なら N/A です。", string.Format(CultureInfo.InvariantCulture, "{0:0.##}% 以上が調査の目安です。100% を超えると、試験後の値が試験中の最大値を上回っています。", scoring.HighUnreclaimedRatioThreshold * 100), "同じ負荷で試験を繰り返し、負荷を止めた後の値が増え続けるか確認します。個々のオブジェクトの生存率ではありません。" },
                { "単調増加率 (Monotonicity)", "前の時点より使用量が増えた区間の割合です。使用量が同じで件数だけが増えた区間も含みます。", "100% は、比較したすべての区間で増えたことを示します。", "試験中に複数回採取し、負荷の増減やキャッシュの初期化の時期と照らし合わせます。" },
                { "2時点の比較（Before / After のみ）", "試験前後の使用量、件数の増減、新たに現れたクラスを比較します。", "試験中の計測値がないため、残存率と単調増加率は N/A です。", "残存率を確認するには、前後と同じ形式で試験中のファイルを追加します。" },
                { "WAR の自動判別 (ModuleClassLoader)", "JBoss の ModuleClassLoader が持つモジュール名から、クラスが属する WAR を判別します。", "同じ WAR の ClassLoader が複数ある場合、再デプロイ前のものが残っている可能性があります。", "シート 05 で同名の WAR を確認し、再デプロイの時刻や GC Root 経路と照合します。" },
                { "ThreadLocal の確認", "スレッドを再利用すると、前の処理で設定した値が残ることがあります。", "キー（ThreadLocal 自体）が解放済みなのに値が残っている場合は、特に注意が必要です。", "シート 07 でスレッド名と値のクラスを確認し、処理の終わりに finally で remove() を呼んでいるか調べます。" },
                { "static フィールドとコレクション", "長く使われる Map やキャッシュにデータがたまると、使用量が増え続けることがあります。", "シート 06 で要素数と保持元を確認します。配列の空きスロット率だけでは判断できません。", "キャッシュの上限、有効期限、期限切れの要素を削除する処理を確認します。" },
                { "コンテナ (ECS) のメモリ不足", "ヒープ以外でも、DirectByteBuffer やスレッドのスタックなどがメモリを使います。", "シート 07 の DirectByteBuffer は論理容量の合計です。実際の使用量とは異なります。", "BufferPoolMXBean の MemoryUsed と、同じ時刻のコンテナの使用量と上限を照合します。" },
                { "GC Root 最短経路", "GC Root から対象への最短の参照経路です。フィールド名や配列の添字を表示します。", "推定保持元は、経路上で対象に最も近い WAR / アプリのフィールドなどです。", "経路が長い場合は途中を省略します。表示する深さは設定 report.maxGcRootPathDepth（既定 25）で変更できます。" },
                { "試験後残存率の分母（全体とクラス別）", "全体の分母は、試験中の総ヒープの最大値から試験前の総ヒープを引いた値です。", "クラス別の分母は、そのクラスの During 最大から同じクラスの Before を引いた値です。", "クラスごとに最大となる時刻は異なります。各クラスの最大値の合計は、総ヒープの最大値と一致するとは限りません。" },
                { "3時点の比較（ファイル名の日時順）", "同じ形式の 3 ファイルで、名前に before / after と日時が含まれる場合、日時順に Before → During → After として比較します。", "前後だけでなく中間（During）との増減、残存率、単調増加率も算出できます。", "ファイル名の日時とヘッダーやマニフェストの時刻が異なる場合は、シート 01 の注記とシート 08 の「時刻の出典」を確認してください。" },
                { "スコアとリスク", "使用量の増加、試験後残存率、保持量、保持元の種類などを点数にした 0～100 の値です。", string.Format(CultureInfo.InvariantCulture, "{0} 点以上は CRITICAL、{1} 点以上は HIGH、{2} 点以上は MEDIUM、{3} 点以上は LOW、それ未満は INFO です。", scoring.CriticalThreshold, scoring.HighThreshold, scoring.MediumThreshold, ScoringOptions.LowThreshold), "調べる順番を決める目安です。スコアが高くても、意図して保持しているキャッシュならリークではありません。" },
                { "リーク容疑", "メモリリークの疑いがあり、優先して調べる対象です。リークと確定したものではありません。", "本ツールはスコアで、Eclipse MAT は保持量の偏りで選びます。両方が挙げた対象から調べると効率的です。", "保持元がデータを持ち続ける理由を確認します。上限のあるキャッシュなど、意図した保持なら対応は不要です。" },
                { "シートの番号", "番号はシートの種類ごとに決まっています。", "Eclipse MAT や jhat の結果がない場合、そのシートの番号（10 以降）は抜けます。", "10 は Eclipse MAT、11 は jhat の結果です。12～14 は、それらの結果と容疑対象の中身を図で示します。" }
            };
        }
    }

    // Writes a table row by row: every call fills the next column. The second, fourth, ... row is shaded.
    internal sealed class ReportTable
    {
        private readonly XlsxSheet _sheet;
        private int _col = 1;
        public readonly int HeaderRow;
        public int LastRow { get; private set; }
        public bool HasData { get; private set; }

        // A header of null belongs to the one before it.
        public ReportTable(XlsxSheet sheet, int row, params string[] headers)
        {
            _sheet = sheet;
            HeaderRow = LastRow = row;
            for (int i = 0, span; i < headers.Length; i += span)
            {
                span = 1;
                while (i + span < headers.Length && headers[i + span] == null) span++;
                Put(headers[i], XlsxCellStyle.TableHeader, span);
            }
            sheet.KeepTogether(row, row + 1);
            sheet.FitRow(row, 24);
        }

        public int FirstRow { get { return HeaderRow + 1; } }

        public void Next()
        {
            LastRow++;
            _col = 1;
            HasData = true;
            _sheet.FitRow(LastRow, 20);
        }

        private void Put(object value, XlsxCellStyle style, int span)
        {
            _sheet.SetCell(LastRow, _col, value, style);
            for (int i = 1; i < span; i++) _sheet.SetCell(LastRow, _col + i, null, style);
            if (span > 1) _sheet.MergeCells(LastRow, _col, LastRow, _col + span - 1);
            _col += span;
        }

        public void Cell(object value, XlsxCellStyle style, int span = 1)
        {
            Put(value, (LastRow - HeaderRow) % 2 == 0 ? XlsxStyle.Shaded(style) : style, span);
        }

        // What there is not, for example the module of a class without one, is "-".
        public void Text(string text, int span = 1) { Cell(string.IsNullOrEmpty(text) ? "-" : text, XlsxCellStyle.DataTextWrap, span); }
        public void Center(string text) { Cell(text, XlsxCellStyle.DataCenter); }
        public void Rank(int rank) { Cell(rank, XlsxCellStyle.DataCenter); }
        // A number that is already formatted.
        public void Number(string text) { Cell(text, text == "N/A" ? XlsxCellStyle.DataCenter : XlsxCellStyle.DataInt); }
        // Classes and modules of the application stand out.
        public void App(string text, bool app) { Cell(string.IsNullOrEmpty(text) ? "-" : text, app ? XlsxCellStyle.AppText : XlsxCellStyle.DataTextWrap); }
        public void Layer(string layer) { App(ReportText.LayerName(layer), ClassClassifier.IsActionableAppLayer(layer)); }

        // What was not measured is not zero.
        public void Int(long value, bool known = true) { if (known) Cell(value, XlsxCellStyle.DataInt); else Center("N/A"); }
        public void IntChange(long value, bool known = true) { if (known) Cell(value, XlsxCellStyle.DataDeltaInt); else Center("N/A"); }
        public void Size(long bytes, bool known = true) { Mb(bytes, known, false); }
        public void SizeChange(long bytes, bool known = true) { Mb(bytes, known, true); }
        public void Ratio(double ratio, bool known = true) { if (known) Cell(ratio, XlsxCellStyle.DataPercent); else Center("N/A"); }

        private void Mb(long bytes, bool known, bool change)
        {
            double mb = bytes / 1048576.0;
            if (known) Cell(mb, XlsxStyle.ForMb(mb, change));
            else Center("N/A");
        }

        public void Risk(string level)
        {
            Cell(level, level == "CRITICAL" ? XlsxCellStyle.BadgeCritical : level == "HIGH" ? XlsxCellStyle.BadgeHigh
                : level == "MEDIUM" ? XlsxCellStyle.BadgeMedium : level == "LOW" ? XlsxCellStyle.BadgeLow : XlsxCellStyle.BadgeInfo);
        }

        // One row over all columns, for example instead of data.
        public void Message(string text, int columns)
        {
            bool data = HasData;
            Next();
            HasData = data;
            Text(text, columns);
        }
    }

    // =========================================================================
    // The report. Both Excel engines use this workbook; the COM engine lets Excel save it.
    // =========================================================================

    public static class OpenXmlReportBuilder
    {
        private const int MaxClassLoaders = 150;

        public static void Generate(CombinedAnalysisReport report, string outputPath, string fontName, bool includeCharts)
        {
            if (report == null) throw new ArgumentNullException("report");
            OpenXmlWorkbookWriter wb = new OpenXmlWorkbookWriter(fontName);
            AddSummary(wb, report, includeCharts);
            AddSuspects(wb, report);
            AddTrend(wb, report);
            AddDominators(wb, report);
            AddClassLoaders(wb, report);
            AddHolders(wb, report);
            AddContainer(wb, report);
            AddInputs(wb, report);
            AddGuide(wb, report);
            if (report.EclipseMatResult != null && report.EclipseMatResult.HasData) AddMat(wb, report.EclipseMatResult);
            if (report.JhatResult != null && report.JhatResult.HasData) AddJhat(wb, report.JhatResult);
            if (includeCharts) FigureReportBuilder.AddSheets(wb, report);
            wb.Save(outputPath);
        }

        // =====================================================================
        // Parts of a sheet
        // =====================================================================

        private static XlsxSheet AddSheet(OpenXmlWorkbookWriter wb, ReportSheet kind, string title, string subtitle, params double[] columnWidths)
        {
            XlsxSheet ws = wb.AddSheet(kind);
            for (int c = 0; c < columnWidths.Length; c++) ws.SetColumnWidth(c + 1, columnWidths[c]);
            Bar(ws, 1, title, columnWidths.Length, XlsxCellStyle.Title, 28);
            Bar(ws, 2, subtitle, columnWidths.Length, XlsxCellStyle.Subtitle, 19);
            return ws;
        }

        private static void Bar(XlsxSheet ws, int row, string text, int columns, XlsxCellStyle style, double height)
        {
            ws.SetCell(row, 1, text, style);
            for (int c = 2; c <= columns; c++) ws.SetCell(row, c, null, style);
            ws.MergeCells(row, 1, row, columns);
            ws.FitRow(row, height);
        }

        private static void Section(XlsxSheet ws, int row, string text, int columns)
        {
            Bar(ws, row, text, columns, XlsxCellStyle.SectionHeader, 22);
            ws.KeepTogether(row, row + 1);
        }

        // Keeps the header and the first columns in view and lets the reader filter the rows.
        private static void FreezeAndFilter(XlsxSheet ws, ReportTable t, int columns, int frozenColumns)
        {
            ws.FreezeRow = t.HeaderRow;
            ws.FreezeCol = frozenColumns;
            if (t.HasData) ws.AutoFilterRange = "A" + t.HeaderRow + ":" + OpenXmlWorkbookWriter.ToCellRef(t.LastRow, columns);
        }

        private static void Kpi(XlsxSheet ws, int firstCol, int lastCol, string label, string value, XlsxCellStyle style)
        {
            for (int c = firstCol; c <= lastCol; c++)
            {
                ws.SetCell(4, c, c == firstCol ? label : null, XlsxCellStyle.KpiLabel);
                ws.SetCell(5, c, c == firstCol ? value : null, style);
            }
            ws.MergeCells(4, firstCol, 4, lastCol);
            ws.MergeCells(5, firstCol, 5, lastCol);
        }

        private static XlsxCellStyle VerdictStyle(string verdict)
        {
            return verdict == "CRITICAL" ? XlsxCellStyle.KpiCritical : verdict == "HIGH" ? XlsxCellStyle.KpiHigh
                : verdict == "MEDIUM" ? XlsxCellStyle.KpiMedium : verdict == "LOW" ? XlsxCellStyle.KpiLow : XlsxCellStyle.KpiValue;
        }

        // =====================================================================
        // 01 Summary
        // =====================================================================

        private static void AddSummary(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r, bool charts)
        {
            const int columns = 11;
            XlsxSheet ws = AddSheet(wb, ReportSheet.Summary, "Java ヒープダンプ メモリリーク分析レポート",
                string.Format(CultureInfo.InvariantCulture, "対象環境: {0}  |  出力日時: {1:yyyy-MM-dd HH:mm:ss}  |  検出した WAR: {2}",
                    r.EnvironmentName, r.GeneratedAtLocal, r.DetectedWars.Count > 0 ? string.Join(", ", r.DetectedWars.ToArray()) : "なし（アプリのクラスはパッケージ名で判別）"),
                28, 14, 18, 30, 16, 16, 16, 18, 16, 20, 32);

            Kpi(ws, 1, 2, "総合判定", r.OverallVerdictJa, VerdictStyle(r.OverallVerdict));
            Kpi(ws, 3, 4, "総ヒープの増減（Before → After）", ReportText.HeapGrowthKpi(r), XlsxCellStyle.KpiValue);
            Kpi(ws, 5, 6, "試験後残存率", ReportText.UnreclaimedKpi(r), r.IsTotalUnreclaimedHigh ? XlsxCellStyle.KpiCritical : XlsxCellStyle.KpiValue);
            Kpi(ws, 7, 8, "WAR・アプリの増減", ReportText.WarGrowthKpi(r), XlsxCellStyle.KpiValue);
            Kpi(ws, 9, columns, "優先して調べる項目", string.Format(CultureInfo.InvariantCulture, "{0} 件\n入力ファイル {1} 件", r.Findings.Count, r.Snapshots.Count), XlsxCellStyle.KpiValue);
            ws.SetRowHeight(4, 20);
            ws.FitRow(5, 42);
            string notes = ReportText.SummaryNotes(r);
            if (notes.Length > 0) Bar(ws, 6, notes, columns, XlsxCellStyle.NoteBar, 20);

            Section(ws, 7, "1. 優先して調べる項目と確認方法", columns);
            ReportTable t = new ReportTable(ws, 8, "優先度", "重要度", "分類", "調査対象（クラス・モジュールなど）", "判定の根拠", null, "保持経路 / GC Root（抜粋）", null, null, "次に確認すること", null);
            foreach (ExecutiveFinding f in r.Findings)
            {
                t.Next();
                t.Rank(f.Priority);
                t.Risk(f.Severity);
                t.Text(f.Category);
                t.Text(f.TargetProgram);
                t.Text(f.EvidenceSummary, 2);
                t.Text(f.RootCausePath, 3);
                t.Text(f.RecommendedAction, 2);
            }
            if (!t.HasData) t.Message(ReportText.EmptyFindings(r), columns);

            int row = t.LastRow + 2;
            Section(ws, row, ReportText.SnapshotSectionTitle, columns);
            ReportTable trend = new ReportTable(ws, row + 1, "スナップショット", "フェーズ", "種別", "総ヒープ (MB)", "WAR・アプリ (MB)", "JBoss EAP (MB)", "サードパーティ (MB)", "JDK (MB)", "インスタンス数",
                ReportText.TimestampHeader, ReportText.TimestampSourceHeader);
            foreach (SnapshotData s in r.Snapshots)
            {
                trend.Next();
                trend.Text(s.SnapshotId);
                trend.Center(s.Phase);
                trend.Center(s.SourceType);
                trend.Size(s.TotalBytes);
                trend.Size(s.WarAppBytes);
                trend.Size(s.JBossBytes);
                trend.Size(s.ThirdPartyBytes);
                trend.Size(s.JdkBytes);
                trend.Int(s.TotalInstances);
                trend.Center(ReportText.SnapshotTimestamp(s));
                trend.Text(ReportText.SnapshotTimestampSource(s));
            }

            row = trend.LastRow + 2;
            Section(ws, row, "3. 優先して調べるクラス（上位 10 件）", columns);
            ReportTable top = new ReportTable(ws, row + 1, "クラス名（短縮）", "レイヤー", "スコア", "リスク", "純増 (MB)", "Retained (MB)", "Before (MB)", ReportText.ClassDuringMaxHeader, "After (MB)", "試験後残存率", "推定保持元");
            for (int i = 0; i < Math.Min(10, r.LeakSuspects.Count); i++)
            {
                TimeSeriesClassRow s = r.LeakSuspects[i];
                top.Next();
                top.Text(HeapContentInspector.SimpleName(s.ClassName));
                top.Layer(s.Layer);
                top.Int(s.LeakScore);
                top.Risk(s.RiskLevel);
                top.SizeChange(s.NetGrowthBytes, r.HasComparableShallow);
                top.Size(s.LatestRetainedBytes, s.HasLatestRetained);
                top.Size(s.BeforeBytes, r.HasBeforePoint);
                top.Size(s.PeakDuringBytes, r.HasDuringPhase);
                top.Size(s.AfterBytes, r.HasAfterPoint);
                top.Ratio(s.UnreclaimedRatio, r.HasDuringPhase && s.HasUnreclaimedRatio);
                top.Text(ReportText.HolderName(s.SuspectedHolder));
            }
            if (!top.HasData) top.Message(SuspectsEmpty(r), columns);
            if (charts) AddSummaryCharts(ws, r, trend, top);
        }

        // Both charts side by side below the tables that hold their values.
        private static void AddSummaryCharts(XlsxSheet ws, CombinedAnalysisReport r, ReportTable trend, ReportTable top)
        {
            bool hasTrend = r.CanChartShallowTrend && trend.HasData, retained = ReportText.TopSuspectChartHasRetained(r);
            int first = top.LastRow + 1, rows = Math.Max(16, 6 + (top.LastRow - top.HeaderRow) * (retained ? 2 : 1));
            if (hasTrend)
            {
                XlsxChartSpec chart = NewChart(ws, trend, "line", "ヒープ使用量の推移 (MB)", 0, 5, first, rows);
                AddSeries(chart, ws, trend, "総ヒープ", "D", ReportColor.Phase[2]);
                AddSeries(chart, ws, trend, "WAR・アプリ", "E", ReportColor.Phase[1]);
                AddSeries(chart, ws, trend, "JDK", "H", ReportColor.Phase[0]);
            }
            if (!top.HasData) return;
            string measure = r.HasComparableShallow ? "純増" : r.HasMultipleSnapshots ? "After の使用量" : "使用量";
            XlsxChartSpec bars = NewChart(ws, top, "bar", "優先して調べるクラスの" + measure + (retained ? "と保持量" : "") + " (MB)", hasTrend ? 5 : 0, hasTrend ? 11 : 6, first, rows);
            AddSeries(bars, ws, top, measure, r.HasComparableShallow ? "E" : r.HasAfterPoint ? "I" : "G", ReportColor.Phase[2]);
            if (retained) AddSeries(bars, ws, top, "保持量 (Retained)", "F", ReportColor.Phase[0]);
        }

        private static XlsxChartSpec NewChart(XlsxSheet ws, ReportTable t, string type, string title, int fromCol, int toCol, int fromRow, int rows)
        {
            XlsxChartSpec chart = new XlsxChartSpec {
                ChartType = type, Title = title, FromCol = fromCol, ToCol = toCol, FromRow = fromRow, ToRow = fromRow + rows,
                CategoryRangeFormula = Range(ws, t, "A"), NumberFormat = FigureSheet.SizeLabelFormat, AxisFormat = FigureSheet.SizeAxisFormat
            };
            ws.Charts.Add(chart);
            // With the empty row above it. Otherwise its upper line would also be printed at the end of the page before.
            ws.KeepTogether(fromRow, fromRow + rows);
            return chart;
        }

        private static void AddSeries(XlsxChartSpec chart, XlsxSheet ws, ReportTable t, string name, string column, string color)
        {
            chart.SeriesNames.Add(name);
            chart.SeriesColorsHex.Add(color);
            chart.SeriesValueFormulas.Add(Range(ws, t, column));
            chart.Labeled.Add(chart.ChartType == "bar");
        }

        private static string Range(XlsxSheet ws, ReportTable t, string column)
        {
            return string.Format("'{0}'!${1}${2}:${1}${3}", ws.Name.Replace("'", "''"), column, t.FirstRow, t.LastRow);
        }

        // =====================================================================
        // 02 Suspects
        // =====================================================================

        private static string SuspectsEmpty(CombinedAnalysisReport r)
        {
            return r.IsIndependentComparison ? ReportText.EmptyFindings(r) : "リークの疑いがあるクラスはありませんでした。クラスごとの結果はシート 03 で確認できます。";
        }

        private static void AddSuspects(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = AddSheet(wb, ReportSheet.Suspects, "メモリリークの疑いがあるクラス（スコア順）",
                "スコアは調査の優先度です。増減や保持量が大きいクラスから、右端の診断と GC Root 経路を確認してください。",
                7, 11, 8, 18, 40, 24, 12, 14, 12, 13, 12, 11, 12, 11, 13, 11, 34, 70);
            ReportTable t = new ReportTable(ws, 4, "順位", "リスク", "スコア", "レイヤー", "クラス名", "ClassLoader / モジュール", "Before (MB)", ReportText.ClassDuringMaxHeader, "After (MB)",
                "純増 (MB)", "純増 (件数)", "増加率", "試験後残存率", "単調増加率", "Retained (MB)", "ヒープ占有率", "推定保持元", ReportText.DiagnosisAndRootPathHeader);
            foreach (TimeSeriesClassRow s in r.LeakSuspects)
            {
                t.Next();
                t.Rank(s.Rank);
                t.Risk(s.RiskLevel);
                t.Int(s.LeakScore);
                t.Layer(s.Layer);
                t.App(s.ClassName, ClassClassifier.IsActionableAppLayer(s.Layer));
                t.Text(s.ClassLoaderName);
                t.Size(s.BeforeBytes, r.HasBeforePoint);
                t.Size(s.PeakDuringBytes, r.HasDuringPhase);
                t.Size(s.AfterBytes, r.HasAfterPoint);
                t.SizeChange(s.NetGrowthBytes, r.HasComparableShallow);
                t.IntChange(s.NetGrowthInstances, r.HasComparableShallow);
                if (r.HasComparableShallow && s.IsNewClass) t.Cell("新規", XlsxCellStyle.ChangedLabel);
                else t.Ratio(s.GrowthPercent / 100.0, r.HasComparableShallow);
                t.Ratio(s.UnreclaimedRatio, r.HasDuringPhase && s.HasUnreclaimedRatio);
                t.Ratio(s.MonotonicityRatio, r.HasTrendMetrics);
                t.Size(s.LatestRetainedBytes, s.HasLatestRetained);
                t.Ratio(s.LatestRetainedPercent / 100.0, s.HasLatestRetained);
                t.Text(ReportText.HolderName(s.SuspectedHolder));
                t.Text(ReportText.DiagnosisWithPath(s.Diagnosis, s.ShortestPathToGcRoot));
            }
            FreezeAndFilter(ws, t, 18, 5);
            if (!t.HasData) t.Message(SuspectsEmpty(r), 18);
            ws.AddDataBars(10, t.FirstRow, t.LastRow);
            ws.AddDataBars(15, t.FirstRow, t.LastRow);
        }

        // =====================================================================
        // 03 Every class in every snapshot
        // =====================================================================

        private static void AddTrend(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            List<double> widths = new List<double> { 10, 8, 18, 44, 24, 24 };
            List<string> headers = new List<string> { "リスク", "スコア", "レイヤー", "クラス名", "パッケージ", "ClassLoader / モジュール" };
            foreach (SnapshotData s in r.Snapshots)
            {
                string label = "[" + s.Phase + "] " + s.SnapshotId;
                headers.AddRange(new string[] { label + "\n(MB)", label + "\n(件数)" });
                widths.AddRange(new double[] { 15, 15 });
            }
            int net = headers.Count + 3;
            headers.AddRange(new string[] { "Before → During\n増減 (MB)", "During → After\n増減 (MB)", "Before → After\n純増 (MB)", "試験後残存率", "単調増加率" });
            widths.AddRange(new double[] { 15, 15, 15, 12, 12 });

            XlsxSheet ws = AddSheet(wb, ReportSheet.Trend, "クラスごとの使用量とインスタンス数の推移", ReportText.TimeSeriesSubtitle(r), widths.ToArray());
            ReportTable t = new ReportTable(ws, 4, headers.ToArray());
            foreach (TimeSeriesClassRow s in r.TimeSeriesRows)
            {
                t.Next();
                t.Risk(s.RiskLevel);
                t.Int(s.LeakScore, !r.IsIndependentComparison);
                t.Layer(s.Layer);
                t.App(s.ClassName, ClassClassifier.IsActionableAppLayer(s.Layer));
                t.Text(s.PackagePrefix);
                t.Text(s.ClassLoaderName);
                for (int i = 0; i < r.Snapshots.Count; i++)
                {
                    t.Size(s.SnapshotBytes[i]);
                    t.Int(s.SnapshotInstances[i]);
                }
                t.SizeChange(s.DeltaBeforeToDuringBytes, r.HasDuringPhase);
                t.SizeChange(s.DeltaDuringToAfterBytes, r.HasDuringPhase);
                t.SizeChange(s.NetGrowthBytes, r.HasComparableShallow);
                t.Ratio(s.UnreclaimedRatio, r.HasDuringPhase && s.HasUnreclaimedRatio);
                t.Ratio(s.MonotonicityRatio, r.HasTrendMetrics);
            }
            FreezeAndFilter(ws, t, headers.Count, 4);
            if (!t.HasData) t.Message("表示の条件を満たすクラスはありませんでした。", headers.Count);
            ws.AddDataBars(net, t.FirstRow, t.LastRow);
        }

        // =====================================================================
        // 04 Largest retained objects
        // =====================================================================

        private static string DominatorsEmpty(CombinedAnalysisReport r)
        {
            return r.PrimaryHprof != null && !r.PrimaryHprof.HasComputedRetained
                ? "Streaming モードでは Dominator Tree を作らないため、保持量の大きいオブジェクトを算出できません。Full または Pruned モードで再解析してください。"
                : ReportText.NothingToShow(r, "表示の条件（保持量が 64 KB 以上、かつヒープの 0.05% 以上）を満たすオブジェクトはありませんでした。");
        }

        private static void AddDominators(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = AddSheet(wb, ReportSheet.Dominators, "保持量の大きいオブジェクト（HPROF の Dominator Tree 分析）", ReportText.DominatorSubtitle(r),
                7, 16, 18, 38, 24, 13, 13, 11, 34, 16, 30, 18, 66);
            ReportTable t = new ReportTable(ws, 4, "順位", "Object ID", "レイヤー", "クラス名", "ClassLoader / モジュール", "Shallow (MB)", "Retained (MB)", "ヒープ占有率", "データの蓄積点",
                "直接支配する\nオブジェクト数", "支配下の主なクラス", "GC Root の種類", ReportText.DiagnosisAndRootPathHeader);
            if (r.PrimaryHprof != null)
                foreach (DominatorSuspect d in r.PrimaryHprof.TopDominators)
                {
                    t.Next();
                    t.Rank(d.Rank);
                    t.Center(d.ObjectIdHex);
                    t.Layer(d.Layer);
                    t.App(d.IsClassObject ? d.ClassName + "（クラス自体）" : d.ClassName, ClassClassifier.IsActionableAppLayer(d.Layer));
                    t.Text(d.ClassLoaderName);
                    t.Size(d.ShallowBytes);
                    t.Size(d.RetainedBytes);
                    t.Ratio(d.RetainedPercent / 100.0);
                    t.Text(d.AccumulationPointClass);
                    t.Int(d.DominatedChildCount);
                    t.Text(d.TopDominatedSummary);
                    t.Center(d.GcRootType);
                    t.Text(ReportText.DiagnosisWithPath(d.DiagnosisHint, d.ShortestPathToGcRoot));
                }
            FreezeAndFilter(ws, t, 13, 0);
            if (!t.HasData) t.Message(DominatorsEmpty(r), 13);
            ws.AddDataBars(7, t.FirstRow, t.LastRow);
        }

        // =====================================================================
        // 05 WARs, class loaders, layers, packages
        // =====================================================================

        private static void AddClassLoaders(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            const int columns = 11;
            HprofAnalysisResult h = r.PrimaryHprof;
            bool retained = h != null && h.HasComputedRetained;
            XlsxSheet ws = AddSheet(wb, ReportSheet.ClassLoaders, "WAR・ClassLoader・レイヤー・パッケージ別のヒープ内訳",
                "JBoss の ModuleClassLoader（deployment.<アプリ名>.war）を自動で検出し、WAR ごとの使用量と、再デプロイ前の ClassLoader が残っていないかを調べます。",
                36, 18, 14, 34, 16, 14, 14, 13, 13, 12, 60);
            Section(ws, 4, "A. ClassLoader の一覧（同じ WAR の重複を確認）", columns);
            ReportTable t = new ReportTable(ws, 5, "モジュール / WAR 名", "種類", "同じモジュールの\nClassLoader 数", "ClassLoader のクラス", "Object ID", "ロード済み\nクラス数", "インスタンス数", "Shallow (MB)", "Retained (MB)", "ヒープ占有率", ReportText.DiagnosisAndRootPathHeader);
            int count = h == null ? 0 : h.ClassLoaders.Count;
            for (int i = 0; i < Math.Min(count, MaxClassLoaders); i++)
            {
                ClassLoaderDiagnostic cl = h.ClassLoaders[i];
                bool duplicate = cl.IsWarDeployment && cl.DuplicateCountForSameModule > 1;
                t.Next();
                t.App(cl.ModuleName, cl.IsWarDeployment);
                t.Center(cl.IsWarDeployment ? "WAR" : "-");
                t.Cell(cl.DuplicateCountForSameModule, duplicate ? XlsxCellStyle.BadgeCritical : XlsxCellStyle.DataInt);
                t.Text(cl.ClassLoaderClassName);
                t.Center(cl.ClassLoaderObjectIdHex);
                t.Int(cl.LoadedClassCount);
                t.Int(cl.TotalInstances);
                t.Size(cl.TotalShallowBytes);
                t.Size(cl.RetainedBytes, retained);
                t.Ratio(cl.RetainedPercent / 100.0, retained);
                t.Text(ReportText.DiagnosisWithPath(cl.Warning, cl.GcRootPath));
            }
            if (!t.HasData) t.Message(ReportText.NothingToShow(r, "ClassLoader の情報はありませんでした。"), columns);
            else if (count > MaxClassLoaders)
                t.Message(string.Format(CultureInfo.InvariantCulture, "ほか {0:#,##0} 件は省略しました（WAR を先頭に、使用量の大きい順で {1} 件まで表示）。", count - MaxClassLoaders, MaxClassLoaders), columns);

            int row = t.LastRow + 2;
            Section(ws, row, "B. レイヤー別の内訳（アプリ・JBoss EAP・サードパーティ・JDK）", columns);
            t = new ReportTable(ws, row + 1, "レイヤー", "クラス数", "インスタンス数", "Shallow (MB)", "Shallow 占有率", "Retained (MB)");
            if (h != null)
                foreach (LayerSummary s in h.LayerSummaries)
                {
                    t.Next();
                    t.Layer(s.Layer);
                    t.Int(s.ClassCount);
                    t.Int(s.InstanceCount);
                    t.Size(s.ShallowBytes);
                    t.Ratio(s.ShallowPercent / 100.0);
                    t.Size(s.RetainedBytes, retained);
                }
            if (!t.HasData) t.Message(ReportText.NothingToShow(r, "レイヤー別の内訳はありませんでした。"), columns);

            row = t.LastRow + 2;
            Section(ws, row, "C. パッケージ別の使用量（Shallow の大きい順）", columns);
            t = new ReportTable(ws, row + 1, "パッケージ", "レイヤー", "クラス数", "インスタンス数", "Shallow (MB)", "Shallow 占有率", "Retained (MB)");
            if (h != null)
                foreach (PackageSummary s in h.PackageSummaries)
                {
                    t.Next();
                    t.App(s.PackagePrefix, ClassClassifier.IsActionableAppLayer(s.Layer));
                    t.Text(ReportText.LayerName(s.Layer));
                    t.Int(s.ClassCount);
                    t.Int(s.InstanceCount);
                    t.Size(s.ShallowBytes);
                    t.Ratio(s.ShallowPercent / 100.0);
                    t.Size(s.RetainedBytes, retained);
                }
            if (!t.HasData) t.Message(ReportText.NothingToShow(r, "表示の条件を満たすパッケージはありませんでした。"), columns);
        }

        // =====================================================================
        // 06 Static fields and collections
        // =====================================================================

        private static void AddHolders(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            const int columns = 11;
            HprofAnalysisResult h = r.PrimaryHprof;
            bool retained = h != null && h.HasComputedRetained;
            XlsxSheet ws = AddSheet(wb, ReportSheet.Holders, "static フィールドの保持と、要素数の多いコレクション",
                "static フィールドやキャッシュが保持しているデータと、要素数の多い Map・List・Set を、保持元と GC Root 経路とともに示します。",
                7, 18, 36, 24, 20, 30, 16, 13, 34, 28, 60);
            Section(ws, 4, "A. static フィールドが保持しているデータ（保持量の大きい順）", columns);
            ReportTable t = new ReportTable(ws, 5, "順位", "レイヤー", "保持元クラス", "static フィールド", "ClassLoader / モジュール", "保持しているクラス", "Object ID", "Shallow (MB)", "Retained (MB)", "ヒープ占有率", "診断");
            if (h != null)
                foreach (StaticHolderDiagnostic s in h.StaticHolders)
                {
                    bool app = ClassClassifier.IsActionableAppLayer(s.Layer);
                    t.Next();
                    t.Rank(s.Rank);
                    t.Layer(s.Layer);
                    t.App(s.OwnerClassName, app);
                    t.App(s.FieldName, app);
                    t.Text(s.ClassLoaderName);
                    t.Text(s.TargetClassName);
                    t.Center(s.TargetObjectIdHex);
                    t.Size(s.TargetShallowBytes, retained);
                    t.Size(s.TargetRetainedBytes, retained);
                    t.Ratio(s.RetainedPercent / 100.0, retained);
                    t.Text(s.Detail);
                }
            if (t.HasData) ws.AddDataBars(9, t.FirstRow, t.LastRow);
            else t.Message(ReportText.NothingToShow(r, "表示の条件を満たす static フィールドはありませんでした。"), columns);

            int row = t.LastRow + 2;
            Section(ws, row, "B. 要素数の多いコレクション（HashMap・ConcurrentHashMap・ArrayList など）", columns);
            // Capacity, empty-slot ratio and retained size are N/A when they were not measured: a LinkedList has
            // no slots, a length may not have been recorded, and Streaming mode has no retained sizes.
            t = new ReportTable(ws, row + 1, "順位", "Object ID", "コレクションのクラス", "要素数", "配列の容量", "空きスロット率", "Retained (MB)", "ヒープ占有率", "保持元のクラス・フィールド", "要素の型（抜粋）", "GC Root 経路");
            if (h != null)
                foreach (CollectionDiagnostic c in h.OversizedCollections)
                {
                    t.Next();
                    t.Rank(c.Rank);
                    t.Center(c.ObjectIdHex);
                    t.Text(c.CollectionClassName);
                    t.Int(c.ElementCount);
                    t.Int(c.BackingCapacity, c.HasBackingCapacity);
                    t.Ratio(c.EmptySlotRatio / 100.0, c.HasEmptySlotRatio);
                    t.Size(c.RetainedBytes, c.HasRetainedBytes);
                    t.Ratio(c.RetainedPercent / 100.0, c.HasRetainedBytes);
                    t.App(ReportText.HolderName(c.OwnerClassName), ClassClassifier.IsActionableAppLayer(c.OwnerLayer));
                    t.Text(c.SampleContentTypes);
                    t.Text(c.OwnerGcRootPath);
                }
            if (!t.HasData) t.Message(ReportText.NothingToShow(r, "表示の条件を満たすコレクションはありませんでした。"), columns);
        }

        // =====================================================================
        // 07 Threads and container resources
        // =====================================================================

        private static void AddContainer(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            const int columns = 9;
            HprofAnalysisResult h = r.PrimaryHprof;
            bool retained = h != null && h.HasComputedRetained;
            XlsxSheet ws = AddSheet(wb, ReportSheet.Container, "JBoss EAP・WAR に特有の診断（ThreadLocal・セッション・CDI・JPA・JDBC・ヒープ外メモリ）",
                "ThreadLocal、HTTP セッション、CDI・JPA・JDBC 関連のオブジェクトと、ヒープ外のメモリ使用に関わるクラスを確認します。",
                11, 28, 34, 28, 30, 18, 18, 40, 60);
            Section(ws, 4, "A. スレッドと ThreadLocal（Undertow の default task-* など）", columns);
            ReportTable t = new ReportTable(ws, 5, "リスク", "スレッド名", "スレッドの再利用", "ThreadLocal キーのクラス", "値のクラス", "値のレイヤー", "Retained (MB)", "実行中のメソッド（スタックの先頭）", "診断と対策");
            if (h != null)
                foreach (ThreadLocalDiagnostic d in h.ThreadLocals)
                {
                    t.Next();
                    t.Risk(d.RiskLevel);
                    t.Text(d.ThreadName);
                    t.Center(d.IsUndertowOrWorkerThread ? "あり（スレッドプール）" : "なし");
                    t.Text(d.ThreadLocalKeyClass);
                    t.App(d.ValueClassName, ClassClassifier.IsActionableAppLayer(d.ValueLayer));
                    t.Text(ReportText.LayerName(d.ValueLayer));
                    t.Size(d.ValueRetainedBytes, retained);
                    t.Text(d.ThreadTopFrame);
                    t.Text(d.Note);
                }
            if (!t.HasData) t.Message(ReportText.NothingToShow(r, "表示の条件を満たす ThreadLocal はありませんでした。"), columns);

            int row = t.LastRow + 2;
            Section(ws, row, "B. コンテナのリソースとヒープ外メモリ", columns);
            t = new ReportTable(ws, row + 1, "リスク", "分類", "対象のクラス / モジュール", "インスタンス数", "Shallow (MB)", "Retained (MB)", "DirectByteBuffer の\n論理容量 (MB)", "検出した内容", "対策");
            if (h != null)
                foreach (JBossResourceDiagnostic d in h.JBossDiagnostics)
                {
                    t.Next();
                    t.Risk(d.RiskLevel);
                    t.Text(LeakAnalyzer.JBossCategoryLabel(d.Category));
                    t.Text(d.ClassName);
                    t.Int(d.InstanceCount);
                    t.Size(d.ShallowBytes);
                    t.Size(d.RetainedBytes, retained);
                    if (d.ExtraMetricBytes > 0) t.Size(d.ExtraMetricBytes);
                    else t.Center("-");
                    t.Text(d.Detail);
                    t.Text(d.Remediation);
                }
            if (!t.HasData) t.Message(ReportText.NothingToShow(r, "基準を超える項目はありませんでした。"), columns);
        }

        // =====================================================================
        // 08 Input files
        // =====================================================================

        private static void AddInputs(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            const int columns = 14;
            XlsxSheet ws = AddSheet(wb, ReportSheet.Inputs, "分析したファイルと採取時刻の一覧", "入力ファイルごとに、時刻の出典、解析方法、所要時間、警告を示します。",
                6, 26, 10, 13, 32, 14, 20, 30, 16, 13, 13, 11, 22, 60);
            ReportTable t = new ReportTable(ws, 4, "番号", "スナップショット ID", "フェーズ", "種別", "ファイル名", "ファイルサイズ (MB)", ReportText.TimestampHeader, ReportText.TimestampSourceHeader,
                "インスタンス数", "総ヒープ (MB)", "WAR・アプリ (MB)", "クラス数", "解析モード（所要時間）", "警告・備考");
            long size = 0, total = 0, app = 0;
            foreach (SnapshotData s in r.Snapshots)
            {
                t.Next();
                t.Int(t.LastRow - t.HeaderRow);
                t.Text(s.SnapshotId);
                t.Center(s.Phase);
                t.Center(s.SourceType);
                t.Text(s.FileName);
                t.Size(s.FileSizeBytes);
                t.Center(ReportText.SnapshotTimestamp(s));
                t.Text(ReportText.SnapshotTimestampSource(s));
                t.Int(s.TotalInstances);
                t.Size(s.TotalBytes);
                t.Size(s.WarAppBytes);
                t.Int(s.ClassCount);
                t.Center(string.Format(CultureInfo.InvariantCulture, "{0}（{1:0.00} 秒）", s.AnalysisMode, s.ParseSeconds));
                t.Text(s.Warnings.Count > 0 ? string.Join("\n", s.Warnings.ToArray()) : "-");
                size += s.FileSizeBytes;
                total = Math.Max(total, s.TotalBytes);
                app = Math.Max(app, s.WarAppBytes);
            }
            ws.FreezeRow = t.HeaderRow;
            if (!t.HasData) return;

            int row = t.LastRow + 1;
            for (int c = 1; c <= columns; c++) ws.SetCell(row, c, null, XlsxCellStyle.BoldLabel);
            ws.SetCell(row, 1, "集計", XlsxCellStyle.BoldLabel);
            ws.SetCell(row, 2, "ファイルサイズは合計、ヒープ使用量は最大値です。", XlsxCellStyle.BoldLabel);
            ws.MergeCells(row, 2, row, 5);
            Total(ws, row, 6, "SUM", t, size);
            Total(ws, row, 10, "MAX", t, total);
            Total(ws, row, 11, "MAX", t, app);
            ws.SetRowHeight(row, 22);
        }

        private static void Total(XlsxSheet ws, int row, int col, string function, ReportTable t, long bytes)
        {
            string letter = OpenXmlWorkbookWriter.ToColLetter(col);
            double mb = bytes / 1048576.0;
            ws.SetFormula(row, col, string.Format("{0}({1}{2}:{1}{3})", function, letter, t.FirstRow, t.LastRow), mb, XlsxStyle.Shaded(XlsxStyle.ForMb(mb, false)));
        }

        // =====================================================================
        // 09 Guide
        // =====================================================================

        private static void AddGuide(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = AddSheet(wb, ReportSheet.Guide, "指標の読み方とメモリリークの調べ方",
                "スコアや判定は、調べる順番の目安です。試験条件やアプリの動作と照らし合わせてください。", 34, 52, 46, 58);
            ReportTable t = new ReportTable(ws, 4, "指標 / 項目", "計算方法・意味", "判定の目安", "確認すること");
            object[,] rows = ReportText.GuideRows(r);
            for (int i = 0; i < rows.GetLength(0); i++)
            {
                t.Next();
                t.Cell(rows[i, 0], XlsxCellStyle.BoldLabel);
                for (int c = 1; c < 4; c++) t.Text((string)rows[i, c]);
            }

            int row = t.LastRow + 2;
            Section(ws, row, "表示の意味（濃淡は補助で、内容は必ず文字でも示します）", 4);
            ReportTable legend = new ReportTable(ws, row + 1, "表示", "意味", null, null);
            Action<string, XlsxCellStyle, string> add = delegate(string text, XlsxCellStyle style, string meaning) {
                legend.Next();
                legend.Cell(text, style);
                legend.Text(meaning, 3);
            };
            add("CRITICAL", XlsxCellStyle.BadgeCritical, "最優先で調べる対象です。");
            add("HIGH", XlsxCellStyle.BadgeHigh, "優先して調べる対象です。");
            add("MEDIUM", XlsxCellStyle.BadgeMedium, "続けて監視する対象です。");
            add("LOW", XlsxCellStyle.BadgeLow, "目立った兆候はありません。");
            add("INFO", XlsxCellStyle.BadgeInfo, "参考情報です。");
            add("アプリのクラス", XlsxCellStyle.AppText, "WAR やアプリに属するクラス・モジュールです。「アプリ（推定）」は、所属をパッケージ名だけから推定したものです。");
            add("変化", XlsxCellStyle.ChangedLabel, "前の時点になかったもの、または値が変わったものです。");
            add("N/A", XlsxCellStyle.DataCenter, "計測していない、または算出できない項目です。0 ではありません。");
            add("-", XlsxCellStyle.DataCenter, "該当するものがない項目です。");
            add("数値の背景の棒", XlsxCellStyle.DataTextWrap, "同じ列の中での値の相対的な大きさを示します。左向きの棒はマイナス（減少）を表します。");
        }

        // =====================================================================
        // 10 Eclipse MAT
        // =====================================================================

        private static void AddMat(OpenXmlWorkbookWriter wb, EclipseMatComparisonResult mat)
        {
            const int columns = 8;
            bool series = mat.IsSeries, single = mat.IsSingle;
            string launcher = string.IsNullOrEmpty(mat.LauncherUsed) ? "Batch" : mat.LauncherUsed;
            string files = "Before: " + FileOrNone(mat.BeforeHprofFile) + (series ? "  |  During: " + mat.DuringHprofFile : "") + "  |  After: " + FileOrNone(mat.AfterHprofFile);
            XlsxSheet ws = AddSheet(wb, ReportSheet.Mat, "Eclipse MAT の分析結果（" + (series ? "3時点の比較" : single ? "単一時点の集計" : "試験前後の比較") + "）",
                string.Format(CultureInfo.InvariantCulture, "{0}  |  実行: {1}  |  所要時間: {2:0.0} 秒", files, launcher, mat.ExecutionSeconds),
                30, series ? 24 : 14, 36, 16, 16, 26, 26, 40);
            string note = "Eclipse MAT の場所: " + mat.MatInstallPath + "  |  結果: " + (mat.Status == "Success" ? "すべてのレポートを取得しました。" : "一部のレポートを取得できませんでした。") +
                (series || single || mat.HasSuspects2Comparison ? "" : "  |  試験前後の差分レポート (suspects2) は取得できませんでした。");
            if (mat.Notes != null && mat.Notes.Count > 0) note += "\n" + string.Join("\n", mat.Notes.ToArray());
            Bar(ws, 4, note, columns, XlsxCellStyle.NoteBar, 22);

            Section(ws, 6, "1. ヒープの概要 (System Overview)", columns);
            ReportTable t = series ? new ReportTable(ws, 7, "指標", "Before", "During", "After", "前半の増減", "後半の増減", "前半の増減率", "後半の増減率")
                : new ReportTable(ws, 7, "指標", "単位", "試験前 (Before)", "試験後 (After)", "増減 (After − Before)", "増減率", "評価", null);
            for (int i = 0; mat.OverviewDeltas != null && i < mat.OverviewDeltas.Count; i++)
            {
                t.Next();
                if (series)
                {
                    string[] values = mat.SeriesOverviewRow(i);
                    t.Cell(values[0], XlsxCellStyle.BoldLabel);
                    for (int c = 1; c < values.Length; c++) t.Number(values[c]);
                    continue;
                }
                EclipseMatMetricDelta d = mat.OverviewDeltas[i];
                t.Cell(d.MetricName, XlsxCellStyle.BoldLabel);
                t.Center(d.Unit);
                t.Number(d.BeforeDisplay);
                t.Number(d.AfterDisplay);
                t.Number(d.DeltaDisplay);
                t.Number(d.ChangePercentDisplay);
                t.Text(d.Assessment, 2);
            }
            if (!t.HasData) t.Message("System Overview の指標を取得できませんでした。", columns);

            int row = t.LastRow + 2;
            Section(ws, row, "2. リーク容疑 (Leak Suspects)" + (series ? " と、前半・後半の差分" : single ? "" : " と、試験前後の差分"), columns);
            t = new ReportTable(ws, row + 1, "元のレポート", "重要度", "容疑の見出し", "ヒープ占有率", "占有サイズ (MB)", "説明（Eclipse MAT の原文から抜粋）", null, "キーワード / 関連クラス");
            if (mat.Suspects != null)
                foreach (EclipseMatSuspectItem s in mat.Suspects)
                {
                    t.Next();
                    t.Text(s.SourceReport);
                    t.Risk(s.Severity);
                    t.Text(s.Title);
                    t.Ratio(s.OccupiedPercent / 100.0, s.HasOccupiedPercent);
                    t.Size(s.OccupiedBytes, s.HasOccupiedBytes);
                    t.Text(s.Description, 2);
                    t.Text(string.IsNullOrEmpty(s.Keywords) ? "-" : s.Keywords);
                }
            if (!t.HasData) t.Message("Eclipse MAT のレポートに、リーク容疑は見つかりませんでした。元のレポートも確認してください。", columns);

            row = t.LastRow + 2;
            Section(ws, row, "3. 使用量の多いコンポーネント（" + (series ? "前半・後半の増減" : single ? "使用量" : "試験前後の純増") + "が大きい順）", columns);
            t = series ? new ReportTable(ws, row + 1, "順位", "分類", "コンポーネント / クラス", "Before (MB)", "During (MB)", "After (MB)", "前半の増減 (MB)", "後半の増減 (MB)")
                : new ReportTable(ws, row + 1, "順位", "分類", "コンポーネント / クラス", "Before (MB)", "After (MB)", "純増 (MB)", "試験後の占有率", "変化 / 備考");
            for (int i = 0; mat.Components != null && i < mat.Components.Count; i++)
            {
                EclipseMatComponentItem c = mat.Components[i];
                t.Next();
                t.Rank(c.Rank);
                t.Text(series && !string.IsNullOrEmpty(c.DetailNote) ? c.Category + "\n" + c.DetailNote : c.Category);
                t.Text(c.ComponentName);
                t.Size(c.BeforeBytes, c.HasBefore);
                if (series)
                {
                    t.Size(c.DuringBytes ?? 0, c.DuringBytes.HasValue);
                    t.Size(c.AfterBytes, c.HasAfter);
                    t.SizeChange(c.DeltaBeforeToDuringBytes ?? 0, c.DeltaBeforeToDuringBytes.HasValue);
                    t.SizeChange(c.DeltaDuringToAfterBytes ?? 0, c.DeltaDuringToAfterBytes.HasValue);
                    continue;
                }
                t.Size(c.AfterBytes, c.HasAfter);
                t.SizeChange(c.DeltaBytes, c.HasDelta);
                t.Ratio(c.AfterSharePercent / 100.0, c.HasAfterShare);
                t.Text(string.IsNullOrEmpty(c.DetailNote) ? c.Status : c.Status + "（" + c.DetailNote + "）");
            }
            if (!t.HasData) t.Message("コンポーネントの使用量を取得できませんでした。", columns);
        }

        private static string FileOrNone(string file)
        {
            return string.IsNullOrEmpty(file) ? "なし" : file;
        }

        // =====================================================================
        // 11 jhat
        // =====================================================================

        private static void AddJhat(OpenXmlWorkbookWriter wb, JhatComparison data)
        {
            int columns = data.ClassHeaders.Length;
            XlsxSheet ws = AddSheet(wb, ReportSheet.Jhat, data.Title, data.Subtitle, data.ColumnWidths);
            Bar(ws, 3, data.MeasurementNote, columns, XlsxCellStyle.NoteBar, 22);
            AddJhatTable(ws, 4, data.SummaryHeaders, data.SummaryRows);
            Section(ws, 11, data.Section, columns);
            FreezeAndFilter(ws, AddJhatTable(ws, 12, data.ClassHeaders, data.ClassRows), columns, 1);
        }

        private static ReportTable AddJhatTable(XlsxSheet ws, int row, string[] headers, object[,] rows)
        {
            ReportTable t = new ReportTable(ws, row, headers);
            for (int i = 0; i < rows.GetLength(0); i++)
            {
                t.Next();
                for (int c = 0; c < headers.Length; c++)
                {
                    object value = rows[i, c];
                    if (c == 0) t.Text((string)value);
                    else if (value is string) t.Center((string)value);
                    else if (value is double) t.Ratio((double)value);
                    else if (headers[c].Contains("増減")) t.IntChange((long)value);
                    else t.Int((long)value);
                }
            }
            return t;
        }
    }
}
