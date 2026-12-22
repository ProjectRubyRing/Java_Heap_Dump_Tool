using System;
using System.Collections.Generic;
using System.Globalization;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Report wording shared by both Excel engines (OpenXML below and ExcelComReport.psm1),
    // so that the two outputs cannot drift apart.
    // =========================================================================
    public static class ReportText
    {
        public const string SnapshotSectionTitle = "2. スナップショット別 ヒープ集計 (HPROF とヒストグラムは算出方法が異なるため、同じ種別どうしで比較してください)";
        // Row under sheet 08: F (file size) is summed, J / K (total heap, WAR/APP) show the maximum.
        public const string AuditSummaryLabel = "ファイルサイズは合計、ヒープ量は最大値";
        public const string TopSuspectChartComparable = "調査候補 上位10クラスの純増量（MB）";
        public const string TopSuspectChartComparableRetained = "調査候補 上位10クラスの純増量と保持量（MB）";
        public const string TopSuspectChartAfter = "調査候補 上位10クラスの最終時点の容量（MB）";
        public const string TopSuspectChartAfterRetained = "調査候補 上位10クラスの最終時点の容量と保持量（MB）";

        // A class row's peak is the largest of that class's own During points, which need not be
        // the During point with the largest total heap (the denominator of the overall ratio).
        public const string ClassDuringMaxHeader = "クラス別 During 最大 (MB)";
        public const string TopSuspectSectionTitle = "3. 優先して調べるクラス（上位 10 件）";
        public const string DiagnosisAndRootPathHeader = "診断と GC Root 最短経路";
        // Suspect-class findings have no specific remedy; their numbers are in the evidence column.
        public const string SuspectActionUnidentified = "対策は特定できていません。シート 02 の保持元と GC Root 経路を確認してください。";
        // Sheet 06 B. Capacity, empty-slot ratio and retained size are N/A when not measured.
        public static readonly string[] CollectionHeaders = { "順位", "Object ID", "コレクション型", "要素数(size)", "配列容量", "空きスロット率", "Retained (MB)", "占有(%)", "保持元クラス・フィールド", "格納要素サンプル型", "GC Root 経路" };

        public static string TimeSeriesSubtitle(CombinedAnalysisReport r)
        {
            if (r.IsIndependentComparison)
                return "採取元が異なるため、増減は参考値です。リークのリスク、スコア、残存率、単調増加率は判定していません。";
            if (!r.HasComparableShallow)
                return "同じ形式の前後データがそろっていないため、時点間の差分は N/A です。各時点の使用量（MB）とインスタンス数を確認してください。";
            if (!r.HasDuringPhase)
                return "前後の使用量（MB）とインスタンス数を比較します。中間の計測値がないため、区間差分・残存率・単調増加率は N/A です。";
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

        // Excel cannot auto-fit the merged note row. Allow for wrapping and its 409 pt limit.
        public static int SummaryNoteHeight(string notes)
        {
            int lines = 0;
            foreach (string line in notes.Split('\n')) lines += 1 + line.Length / 80;
            return Math.Min(405, Math.Max(46, 16 * lines + 6));
        }

        // The TOP10 bar chart shows Retained only when every row has it: Excel draws the "N/A"
        // text of a missing value as a zero-length bar.
        public static bool TopSuspectChartHasRetained(CombinedAnalysisReport r)
        {
            int n = Math.Min(10, r.LeakSuspects.Count);
            if (n == 0) return false;
            for (int i = 0; i < n; i++)
                if (!r.LeakSuspects[i].HasLatestRetained) return false;
            return true;
        }

        // Sheets 01 and 08: the time column holds the time that ordered the snapshots, whose
        // source (header, manifest, file name, file modification time) is shown beside it.
        public const string TimestampHeader = "時刻(UTC)";
        public const string TimestampSourceHeader = "時刻の出典";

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
                case "HprofHeader": label = "HPROFヘッダー"; break;
                case "Manifest": label = "マニフェスト"; break;
                case "FileName": label = "ファイル名"; break;
                case "LastWriteTime": label = "ファイル更新日時 (採取時刻としては未確認)"; break;
                case "Unknown": label = "不明 (採取時刻としては未確認)"; break;
                default: return "-";
            }
            // A filename-ordered comparison retains the independent evidence, even at equal times.
            if (s.HasAcquisitionTimestamp && s.TimestampSource == "FileName")
                label += string.Format(CultureInfo.InvariantCulture, " / {0}: {1:yyyy-MM-dd HH:mm:ss}",
                    string.Equals(s.SourceType, "HPROF", StringComparison.OrdinalIgnoreCase) ? "HPROFヘッダー" : "マニフェスト",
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
            return sign + mb.ToString("0.00", CultureInfo.InvariantCulture) + " MB";
        }

        public static string HeapGrowthKpi(CombinedAnalysisReport r)
        {
            if (!r.HasComparableShallow) return "N/A";
            return FormatSize(r.NetTotalHeapGrowthBytes, true) + " (" +
                FormatSize(r.BaselineTotalBytes, false) + "→" + FormatSize(r.FinalTotalBytes, false) + ")";
        }

        public static string WarGrowthKpi(CombinedAnalysisReport r)
        {
            if (!r.HasComparableShallow) return "N/A";
            return FormatSize(r.NetWarGrowthBytes, true) + " (最終 " + FormatSize(r.FinalWarBytes, false) + ")";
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
            return "試験後 (After) の HPROF がない、または採取時刻・来歴を照合できないため";
        }

        public static string MissingRootPath(CombinedAnalysisReport r)
        {
            if (r.PrimaryHprof == null) return HprofUnavailableReason(r) + "、経路は未計測です。";
            if (!r.PrimaryHprof.HasComputedRetained) return "Streaming モードのため、経路は未計測です。";
            return "代表インスタンスの GC Root 経路を取得できませんでした。シート 04～06 で保持元を確認してください。";
        }

        public static string EmptyFindings(CombinedAnalysisReport r)
        {
            if (r.IsIndependentComparison)
                return "採取元が異なるため、リーク判定は行っていません。参考差分はシート 03 で確認できます。";
            if (r.ComparisonMode == "REFERENCE_ONLY")
                return "試験前後で入力形式が異なります。増減を判定するには、同じ形式のファイルをそろえてください。";
            return "優先度の高い所見はありません。クラスごとの結果はシート 02 と 03 で確認できます。";
        }

        public static string DominatorSubtitle(CombinedAnalysisReport r)
        {
            HprofAnalysisResult h = r.PrimaryHprof;
            if (h == null)
                return HprofUnavailableReason(r) + "、Dominator 分析は表示していません (入力ファイルは 08 シートを参照)。";
            if (!h.HasComputedRetained)
                return h.FileName + "（" + h.AnalysisModeUsed + "）では、GC Root からの到達可能性と保持量は未計測です。";
            return string.Format(CultureInfo.InvariantCulture,
                "{0}（{1}） | GC Root から到達可能 {2:0.00} MB | 到達不能 {3:0.00} MB",
                h.FileName, h.AnalysisModeUsed,
                Math.Round(h.ReachableShallowBytes / (1024.0 * 1024.0), 2), Math.Round(h.UnreachableShallowBytes / (1024.0 * 1024.0), 2));
        }

        public static string DominatorEmpty(CombinedAnalysisReport r)
        {
            if (r.PrimaryHprof == null) return HprofUnavailableReason(r) + "、Dominator 分析の対象外です。";
            if (!r.PrimaryHprof.HasComputedRetained) return "Streaming モードでは Dominator Tree を構築しないため、Retained Size 上位オブジェクトは算出していません。Full / Pruned モードで再解析してください。";
            return "表示条件 (Retained Size が 64 KB 以上かつヒープの 0.05% 以上) を満たすオブジェクトはありませんでした。";
        }

        public static string ClassLoaderEmpty(CombinedAnalysisReport r)
        {
            return r.PrimaryHprof == null ? HprofUnavailableReason(r) + "、ClassLoader 一覧は表示していません。" : "ClassLoader の情報はありません。";
        }

        public static string LayerEmpty(CombinedAnalysisReport r)
        {
            return r.PrimaryHprof == null ? HprofUnavailableReason(r) + "、レイヤー別の内訳は表示していません。" : "レイヤー別の内訳はありません。";
        }

        public static string PackageEmpty(CombinedAnalysisReport r)
        {
            return r.PrimaryHprof == null ? HprofUnavailableReason(r) + "、パッケージ別の占有は表示していません。" : "表示条件を満たすパッケージはありませんでした。";
        }

        public static string StaticHolderEmpty(CombinedAnalysisReport r)
        {
            return r.PrimaryHprof == null ? HprofUnavailableReason(r) + "、Static フィールドの保持は分析していません。" : "表示条件を満たす Static フィールドの保持は検出されませんでした。";
        }

        public static string CollectionEmpty(CombinedAnalysisReport r)
        {
            return r.PrimaryHprof == null ? HprofUnavailableReason(r) + "、肥大化コレクションは分析していません。" : "表示条件を満たす肥大化コレクションは検出されませんでした。";
        }

        public static string ThreadLocalEmpty(CombinedAnalysisReport r)
        {
            return r.PrimaryHprof == null ? HprofUnavailableReason(r) + "、ThreadLocal は分析していません。" : "表示条件を満たす ThreadLocal はありませんでした。";
        }

        public static string JBossEmpty(CombinedAnalysisReport r)
        {
            return r.PrimaryHprof == null ? HprofUnavailableReason(r) + "、JBoss / オフヒープ診断は行っていません。" : "JBoss EAP / オフヒープの閾値を超える項目は検出されませんでした。";
        }

        public static string JBossCategoryLabel(string category)
        {
            string label = LeakAnalyzer.JBossCategoryLabel(category);
            return string.Equals(label, category, StringComparison.Ordinal) ? label : label + " (" + category + ")";
        }

        public static readonly string[] GuideHeaders = { "指標 / 項目", "計算定義・意味", "リーク判定の目安", "実務での確認ポイント" };

        // New rows are appended at the end so that existing row positions stay stable.
        public static object[,] GuideRows()
        {
            return GuideRows(null);
        }

        public static object[,] GuideRows(CombinedAnalysisReport report)
        {
            double threshold = report == null ? ScoringOptions.DefaultHighUnreclaimedRatioThreshold : report.HighUnreclaimedRatioThreshold;
            return new object[,]
            {
                { "Shallow Size (MB)", "オブジェクト自体が使うヒープの大きさです。参照先の容量は含みません。", "byte[] や String が上位でも、それだけでは原因を特定できません。", "シート 02 と 04 で、どのクラスが参照を保持しているか確認します。1 MB は 1,048,576 バイトです。" },
                { "Retained Size (MB)", "対象への参照がなくなったときに、まとめて解放できると見込まれる容量です。", "異なるクラスの保持範囲は重なることがあります。クラス別の値は合計できません。", "シート 04 で保持量の大きいオブジェクトから GC Root までの経路を確認します。Streaming では未計測です。" },
                { "試験後残存率 (Unreclaimed Ratio)", "（After − Before）÷（During 最大 − Before）。0～200% の範囲で表示し、分母が 0 以下なら N/A とします。", string.Format(CultureInfo.InvariantCulture, "{0:0.##}% 以上が調査の目安です。100% を超えると、試験後の値が試験中の最大値を上回っています。", threshold * 100), "同じ負荷で試験を繰り返し、負荷停止後の値が増え続けるか確認します。個々のオブジェクトの生存率は示しません。" },
                { "単調増加率 (Monotonicity)", "前の時点より容量が増えた区間の割合です。容量が同じ場合は、件数が増えた区間も含みます。", "100% は、比較した全区間で増加したことを示します。", "試験中に複数回採取し、負荷の増減やキャッシュの初期化と照らし合わせます。" },
                { "2時点比較モード (Before / After のみ)", "試験前後の容量、件数の増減、新たに出現したクラスを比較します。", "試験中の比較点がないため、残存率と単調増加率は N/A です。", "残存率を確認するには、前後と同じ形式で試験中のデータを追加します。" },
                { "WAR 自動判別 (ModuleClassLoader)", "JBoss の ModuleClassLoader が持つモジュール名から、クラスが属する WAR を推定します。", "同じ WAR のローダーが複数ある場合、古いものが残っている可能性があります。", "シート 05 で同名の WAR を確認し、再デプロイの時刻や GC Root 経路と照合します。" },
                { "ThreadLocal の確認", "スレッドを再利用すると、前の処理で設定した値が残ることがあります。", "キーが既に解放されているのに値が残っている場合は、特に注意が必要です。", "シート 07 でスレッド名と値の型を確認し、処理終了時に finally で remove() を呼んでいるか調べます。" },
                { "static フィールドとコレクション", "長く使われる Map やキャッシュにデータがたまると、使用量が増え続けることがあります。", "シート 06 で要素数と保持元を確認します。配列の空きスロット率だけでは判断できません。", "キャッシュの上限、有効期限、期限切れの要素を削除する処理を確認します。" },
                { "ECS コンテナのメモリ不足", "ヒープ以外でも、DirectByteBuffer やスレッドのスタックなどがメモリを使います。", "シート 07 の DirectByteBuffer は論理容量の合計です。実際の使用量とは異なります。", "BufferPoolMXBean の MemoryUsed と、同じ時刻のコンテナの使用量と上限を照合します。" },
                { "GC Root 最短経路", "GC Root から対象への最短の参照経路です。フィールド名や配列の添字を表示します。", "推定保持元は、経路上で対象に近い WAR/APP のフィールドなどです。", "経路が長い場合は途中を省略します。表示する深さは report.maxGcRootPathDepth（既定 25）で変更できます。" },
                { "試験後残存率の分母 (全体とクラス別)", "全体の分母は、試験中の総ヒープの最大値から試験前の総ヒープを引いた値です。", "クラス別の分母は、そのクラスの During 最大から同じクラスの Before を引いた値です。", "クラスごとに最大となる時刻は異なります。各クラスの最大値の合計は、総ヒープの最大値と一致するとは限りません。" },
                { "3時点比較モード (ファイル名の日時順)", "同種3ファイルでファイル名に before / after と日時が含まれる場合、日時順に Before → During → After として比較します。", "前後（Before / After）だけでなく中間（During）の増減と残存率・単調増加率を算出できます。", "ファイル名の日時とヘッダー / マニフェストの時刻が異なる場合は、シート 01 の注記とシート 08 の時刻の出典を確認してください。" }
            };
        }
    }

    // =========================================================================
    // 9-Sheet Executive & Engineering Excel Report Builder (OpenXML Backend)
    // Mirrors ExcelComReport.psm1 sheet-for-sheet.
    // =========================================================================

    public static class OpenXmlReportBuilder
    {
        private const double MB = 1024.0 * 1024.0;

        public static void Generate(CombinedAnalysisReport report, string outputPath, string fontName, bool includeCharts)
        {
            if (report == null) throw new ArgumentNullException("report");
            OpenXmlWorkbookWriter wb = new OpenXmlWorkbookWriter(fontName);

            BuildSheet01ExecutiveSummary(wb, report, includeCharts);
            BuildSheet02LeakSuspects(wb, report);
            BuildSheet03TimeSeriesHistogram(wb, report);
            BuildSheet04HprofDominator(wb, report);
            BuildSheet05WarClassLoader(wb, report);
            BuildSheet06StaticAndCollections(wb, report);
            BuildSheet07JBossWarDiagnostics(wb, report);
            BuildSheet08SnapshotAudit(wb, report);
            BuildSheet09Guide(wb, report);
            if (report.EclipseMatResult != null && report.EclipseMatResult.HasData)
            {
                BuildSheet10EclipseMatAnalysis(wb, report);
            }

            if (report.JhatResult != null && report.JhatResult.HasData)
                BuildJhatSheet(wb, report.JhatResult);

            if (includeCharts) FigureReportBuilder.AddSheets(wb, report);

            wb.Save(outputPath);
        }

        private static void BuildJhatSheet(OpenXmlWorkbookWriter wb, JhatComparison data)
        {
            XlsxSheet ws = wb.AddSheet(JhatComparison.SheetName, "35736B");
            int columns = data.ClassHeaders.Length;
            WriteBanner(ws, data.Title, data.Subtitle, columns);
            WriteSectionBar(ws, 3, data.MeasurementNote, columns);
            WriteJhatTable(ws, 4, data.SummaryHeaders, data.SummaryRows);
            WriteSectionBar(ws, 11, data.Section, columns);
            WriteJhatTable(ws, 12, data.ClassHeaders, data.ClassRows);
            for (int c = 0; c < columns; c++) ws.SetColumnWidth(c + 1, data.ColumnWidths[c]);
            ws.FreezeRow = 12;
            ws.FreezeCol = 1;
            ws.AutoFilterRange = "A12:" + OpenXmlWorkbookWriter.ToColLetter(columns) + (12 + data.ClassRows.GetLength(0));
        }

        private static void WriteJhatTable(XlsxSheet ws, int headerRow, string[] headers, object[,] rows)
        {
            ws.SetRowHeight(headerRow, 28);
            for (int c = 0; c < headers.Length; c++)
                ws.SetCell(headerRow, c + 1, headers[c], XlsxCellStyle.TableHeader);
            for (int i = 0; i < rows.GetLength(0); i++)
            {
                bool zebra = (i % 2) == 1;
                for (int c = 0; c < headers.Length; c++)
                {
                    object value = rows[i, c];
                    XlsxCellStyle style = zebra ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt;
                    if (value is string) style = zebra ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText;
                    else if (headers[c].EndsWith("増減率", StringComparison.Ordinal)) style = zebra ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent;
                    ws.SetCell(headerRow + i + 1, c + 1, value, style);
                }
            }
        }

        private static double ToMb(long bytes)
        {
            return bytes / MB;
        }

        // Metrics that need a During (middle) snapshot are written as "N/A" text in 2-point (Before/After) mode.
        private const string NotApplicable = "N/A";

        private static void SetNaCell(XlsxSheet ws, int row, int col, bool zebra)
        {
            ws.SetCell(row, col, NotApplicable, zebra ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
        }

        private static XlsxCellStyle RiskStyle(string risk)
        {
            if (risk == "CRITICAL") return XlsxCellStyle.BadgeCritical;
            if (risk == "HIGH") return XlsxCellStyle.BadgeHigh;
            if (risk == "MEDIUM") return XlsxCellStyle.BadgeMedium;
            if (risk == "LOW") return XlsxCellStyle.BadgeLow;
            return XlsxCellStyle.BadgeInfo;
        }

        private static XlsxCellStyle KpiVerdictStyle(string verdict)
        {
            if (verdict == "CRITICAL") return XlsxCellStyle.KpiValueCritical;
            if (verdict == "HIGH") return XlsxCellStyle.KpiValueHigh;
            if (verdict == "LOW") return XlsxCellStyle.KpiValueLow;
            // MEDIUM (and INFO/unknown): neutral KPI style, matching the COM engine.
            // Previously every non-CRITICAL/HIGH verdict fell through to KpiValueLow
            // (the low-risk color), so a MEDIUM verdict was displayed as low risk.
            return XlsxCellStyle.KpiValue;
        }

        private static void WriteBanner(XlsxSheet ws, string title, string subtitle, int spanCols)
        {
            ws.SetCell(1, 1, title, XlsxCellStyle.Title);
            ws.SetCell(2, 1, subtitle, XlsxCellStyle.Subtitle);
            for (int c = 2; c <= spanCols; c++)
            {
                ws.SetCell(1, c, "", XlsxCellStyle.Title);
                ws.SetCell(2, c, "", XlsxCellStyle.Subtitle);
            }
            ws.MergeCells(1, 1, 1, spanCols);
            ws.MergeCells(2, 1, 2, spanCols);
            ws.SetRowHeight(1, 28);
            ws.SetRowHeight(2, 19);
        }

        private static void WriteSectionBar(XlsxSheet ws, int row, string title, int spanCols)
        {
            ws.SetCell(row, 1, title, XlsxCellStyle.SectionHeader);
            for (int c = 2; c <= spanCols; c++) ws.SetCell(row, c, "", XlsxCellStyle.SectionHeader);
            ws.MergeCells(row, 1, row, spanCols);
            ws.SetRowHeight(row, 22);
        }

        // =====================================================================
        // Sheet 01: エグゼクティブサマリー
        // =====================================================================
        private static void BuildSheet01ExecutiveSummary(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r, bool includeCharts)
        {
            XlsxSheet ws = wb.AddSheet("01_エグゼクティブサマリー", "1A1A1A");
            WriteBanner(ws,
                "Java ヒープダンプ / メモリリーク分析レポート (エグゼクティブサマリー)",
                string.Format("対象環境: {0} | 出力日時: {1:yyyy-MM-dd HH:mm:ss} | 検出WAR: {2}",
                    r.EnvironmentName, r.GeneratedAtLocal,
                    r.DetectedWars.Count > 0 ? string.Join(", ", r.DetectedWars.ToArray()) : "(自動検出なし / パッケージ指定判定)"),
                11);

            // KPI Cards (Rows 4-6)
            ws.SetCell(4, 1, "総合判定", XlsxCellStyle.KpiLabel);
            ws.SetCell(4, 2, "", XlsxCellStyle.KpiLabel);
            ws.MergeCells(4, 1, 4, 2);
            ws.SetCell(5, 1, r.OverallVerdictJa, KpiVerdictStyle(r.OverallVerdict));
            ws.SetCell(5, 2, "", KpiVerdictStyle(r.OverallVerdict));
            ws.MergeCells(5, 1, 5, 2);

            ws.SetCell(4, 3, "総ヒープ純増 (Before→After)", XlsxCellStyle.KpiLabel);
            ws.SetCell(4, 4, "", XlsxCellStyle.KpiLabel);
            ws.MergeCells(4, 3, 4, 4);
            ws.SetCell(5, 3, ReportText.HeapGrowthKpi(r), XlsxCellStyle.KpiValue);
            ws.SetCell(5, 4, "", XlsxCellStyle.KpiValue);
            ws.MergeCells(5, 3, 5, 4);

            ws.SetCell(4, 5, "試験後 残存率 (Unreclaimed)", XlsxCellStyle.KpiLabel);
            ws.SetCell(4, 6, "", XlsxCellStyle.KpiLabel);
            ws.MergeCells(4, 5, 4, 6);
            XlsxCellStyle unreclaimedStyle = r.IsTotalUnreclaimedHigh
                ? XlsxCellStyle.KpiValueCritical : XlsxCellStyle.KpiValue;
            ws.SetCell(5, 5, ReportText.UnreclaimedKpi(r), unreclaimedStyle);
            ws.SetCell(5, 6, "", unreclaimedStyle);
            ws.MergeCells(5, 5, 5, 6);

            ws.SetCell(4, 7, "WAR/APP領域 純増", XlsxCellStyle.KpiLabel);
            ws.SetCell(4, 8, "", XlsxCellStyle.KpiLabel);
            ws.MergeCells(4, 7, 4, 8);
            ws.SetCell(5, 7, ReportText.WarGrowthKpi(r), XlsxCellStyle.KpiValue);
            ws.SetCell(5, 8, "", XlsxCellStyle.KpiValue);
            ws.MergeCells(5, 7, 5, 8);

            ws.SetCell(4, 9, "検出された主要リスク件数", XlsxCellStyle.KpiLabel);
            ws.SetCell(4, 10, "", XlsxCellStyle.KpiLabel);
            ws.MergeCells(4, 9, 4, 10);
            ws.SetCell(5, 9, string.Format("{0} 件 (分析対象: {1} 件)", r.Findings.Count, r.Snapshots.Count), XlsxCellStyle.KpiValue);
            ws.SetCell(5, 10, "", XlsxCellStyle.KpiValue);
            ws.MergeCells(5, 9, 5, 10);

            ws.SetRowHeight(4, 20);
            ws.SetRowHeight(5, 34);

            string notes = ReportText.SummaryNotes(r);
            if (notes.Length > 0)
            {
                ws.SetCell(6, 1, notes, XlsxCellStyle.DataTextWrap);
                for (int c = 2; c <= 11; c++) ws.SetCell(6, c, "", XlsxCellStyle.DataTextWrap);
                ws.MergeCells(6, 1, 6, 11);
                ws.SetRowHeight(6, ReportText.SummaryNoteHeight(notes));
            }

            // Section 1: Priority Findings Table
            WriteSectionBar(ws, 7, "1. 優先して調べる項目と確認方法", 10);
            string[] fHeaders = new string[] { "優先度", "重要度", "分類", "調査対象（クラス・モジュール等）", "判定の根拠", "保持経路 / GC Root (抜粋)", "次に確認すること" };
            int[] fColStart = new int[] { 1, 2, 3, 4, 5, 7, 9 };
            int[] fColEnd = new int[] { 1, 2, 3, 4, 6, 8, 10 };
            ws.SetRowHeight(8, 24);
            for (int i = 0; i < fHeaders.Length; i++)
            {
                ws.SetCell(8, fColStart[i], fHeaders[i], XlsxCellStyle.TableHeader);
                for (int c = fColStart[i] + 1; c <= fColEnd[i]; c++) ws.SetCell(8, c, "", XlsxCellStyle.TableHeader);
                if (fColEnd[i] > fColStart[i]) ws.MergeCells(8, fColStart[i], 8, fColEnd[i]);
            }

            int row = 9;
            if (r.Findings.Count == 0)
            {
                ws.SetCell(row, 1, ReportText.EmptyFindings(r), XlsxCellStyle.DataText);
                for (int c = 2; c <= 10; c++) ws.SetCell(row, c, "", XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 10);
                row++;
            }
            else
            {
                for (int i = 0; i < r.Findings.Count; i++)
                {
                    ExecutiveFinding f = r.Findings[i];
                    bool z = (i % 2 == 1);
                    XlsxCellStyle txtWrap = z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap;
                    XlsxCellStyle ctr = z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter;

                    ws.SetCell(row, 1, f.Priority, ctr);
                    ws.SetCell(row, 2, f.Severity, RiskStyle(f.Severity));
                    ws.SetCell(row, 3, f.Category, txtWrap);
                    ws.SetCell(row, 4, f.TargetProgram, txtWrap);

                    ws.SetCell(row, 5, f.EvidenceSummary, txtWrap);
                    ws.SetCell(row, 6, "", txtWrap);
                    ws.MergeCells(row, 5, row, 6);

                    ws.SetCell(row, 7, f.RootCausePath, txtWrap);
                    ws.SetCell(row, 8, "", txtWrap);
                    ws.MergeCells(row, 7, row, 8);

                    ws.SetCell(row, 9, f.RecommendedAction, txtWrap);
                    ws.SetCell(row, 10, "", txtWrap);
                    ws.MergeCells(row, 9, row, 10);

                    ws.SetRowHeight(row, 40);
                    row++;
                }
            }

            // Section 2: Chart Source Data Table - Heap Trend Across Snapshots
            row++;
            WriteSectionBar(ws, row, ReportText.SnapshotSectionTitle, 11);
            row++;
            string[] tHeaders = new string[] { "スナップショット", "フェーズ", "種別", "総ヒープ(MB)", "WAR/APP(MB)", "JBoss EAP(MB)", "3rdParty(MB)", "JDK(MB)", "インスタンス数", ReportText.TimestampHeader, ReportText.TimestampSourceHeader };
            for (int c = 0; c < tHeaders.Length; c++) ws.SetCell(row, c + 1, tHeaders[c], XlsxCellStyle.TableHeader);
            ws.SetRowHeight(row, 22);
            row++;

            int trendDataStart = row;
            for (int i = 0; i < r.Snapshots.Count; i++)
            {
                SnapshotData s = r.Snapshots[i];
                bool z = (i % 2 == 1);
                ws.SetCell(row, 1, s.SnapshotId, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                ws.SetCell(row, 2, s.Phase, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                ws.SetCell(row, 3, s.SourceType, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                ws.SetCell(row, 4, ToMb(s.TotalBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                ws.SetCell(row, 5, ToMb(s.WarAppBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                ws.SetCell(row, 6, ToMb(s.JBossBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                ws.SetCell(row, 7, ToMb(s.ThirdPartyBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                ws.SetCell(row, 8, ToMb(s.JdkBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                ws.SetCell(row, 9, s.TotalInstances, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                ws.SetCell(row, 10, ReportText.SnapshotTimestamp(s), z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                ws.SetCell(row, 11, ReportText.SnapshotTimestampSource(s), z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                row++;
            }
            int trendDataEnd = row - 1;

            // Section 3: Top 10 Suspects Summary (Chart 2 source)
            row++;
            WriteSectionBar(ws, row, ReportText.TopSuspectSectionTitle, 10);
            row++;
            string[] sHeaders = new string[] { "クラス名(短縮)", "レイヤー", "スコア", "リスク", "純増(MB)", "Retained(MB)", "Before(MB)", ReportText.ClassDuringMaxHeader, "After(MB)", "残存率" };
            for (int c = 0; c < sHeaders.Length; c++) ws.SetCell(row, c + 1, sHeaders[c], XlsxCellStyle.TableHeader);
            ws.SetRowHeight(row, 22);
            row++;

            int topStart = row;
            int topCount = Math.Min(10, r.LeakSuspects.Count);
            for (int i = 0; i < topCount; i++)
            {
                TimeSeriesClassRow s = r.LeakSuspects[i];
                bool z = (i % 2 == 1);
                string cn = s.ClassName ?? "";
                string shortName = cn.Length > 42 ? ("..." + cn.Substring(cn.Length - 39)) : cn;
                ws.SetCell(row, 1, shortName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                ws.SetCell(row, 2, s.Layer, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                ws.SetCell(row, 3, s.LeakScore, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                ws.SetCell(row, 4, s.RiskLevel, RiskStyle(s.RiskLevel));
                if (r.HasComparableShallow) ws.SetCell(row, 5, ToMb(s.NetGrowthBytes), z ? XlsxCellStyle.ZebraDeltaDecimal : XlsxCellStyle.DataDeltaDecimal);
                else SetNaCell(ws, row, 5, z);
                if (s.HasLatestRetained) ws.SetCell(row, 6, ToMb(s.LatestRetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                else SetNaCell(ws, row, 6, z);
                ws.SetCell(row, 7, ToMb(s.BeforeBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                if (r.HasDuringPhase) ws.SetCell(row, 8, ToMb(s.PeakDuringBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                else SetNaCell(ws, row, 8, z);
                ws.SetCell(row, 9, ToMb(s.AfterBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                if (r.HasDuringPhase && s.HasUnreclaimedRatio) ws.SetCell(row, 10, s.UnreclaimedRatio, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                else SetNaCell(ws, row, 10, z);
                row++;
            }
            int topEnd = row - 1;

            // Embed Native Charts below the summary tables
            if (includeCharts)
            {
                int chartRowStart = row + 1;
                string sheetRef = "'" + ws.Name.Replace("'", "''") + "'!";

                if (r.CanChartShallowTrend && trendDataEnd >= trendDataStart)
                {
                    XlsxChartSpec c1 = new XlsxChartSpec();
                    c1.Title = "スナップショット別 ヒープ使用量推移 (MB)";
                    c1.ChartType = "line";
                    c1.FromCol = 0; c1.FromRow = chartRowStart;
                    c1.ToCol = 5; c1.ToRow = chartRowStart + 16;
                    c1.CategoryRangeFormula = string.Format("{0}$A${1}:$A${2}", sheetRef, trendDataStart, trendDataEnd);
                    c1.SeriesNames.Add("総ヒープ(MB)");
                    c1.SeriesValueFormulas.Add(string.Format("{0}$D${1}:$D${2}", sheetRef, trendDataStart, trendDataEnd));
                    c1.SeriesColorsHex.Add("1F1F1F");
                    c1.SeriesNames.Add("WAR/APP(MB)");
                    c1.SeriesValueFormulas.Add(string.Format("{0}$E${1}:$E${2}", sheetRef, trendDataStart, trendDataEnd));
                    c1.SeriesColorsHex.Add("666666");
                    c1.SeriesNames.Add("JDK(MB)");
                    c1.SeriesValueFormulas.Add(string.Format("{0}$H${1}:$H${2}", sheetRef, trendDataStart, trendDataEnd));
                    c1.SeriesColorsHex.Add("A3A3A3");
                    ws.Charts.Add(c1);
                }

                if (topEnd >= topStart)
                {
                    bool hasTrendChart = r.CanChartShallowTrend && trendDataEnd >= trendDataStart;
                    bool hasRetainedSeries = ReportText.TopSuspectChartHasRetained(r);
                    XlsxChartSpec c2 = new XlsxChartSpec();
                    c2.ChartType = "bar";
                    c2.FromCol = hasTrendChart ? 5 : 0; c2.FromRow = chartRowStart;
                    c2.ToCol = hasTrendChart ? 10 : 6; c2.ToRow = chartRowStart + 16;
                    c2.CategoryRangeFormula = string.Format("{0}$A${1}:$A${2}", sheetRef, topStart, topEnd);
                    if (r.HasComparableShallow)
                    {
                        c2.Title = hasRetainedSeries ? ReportText.TopSuspectChartComparableRetained : ReportText.TopSuspectChartComparable;
                        c2.SeriesNames.Add("純増(MB)");
                        c2.SeriesValueFormulas.Add(string.Format("{0}$E${1}:$E${2}", sheetRef, topStart, topEnd));
                        c2.SeriesColorsHex.Add("262626");
                    }
                    else
                    {
                        c2.Title = hasRetainedSeries ? ReportText.TopSuspectChartAfterRetained : ReportText.TopSuspectChartAfter;
                        c2.SeriesNames.Add("After(MB)");
                        c2.SeriesValueFormulas.Add(string.Format("{0}$I${1}:$I${2}", sheetRef, topStart, topEnd));
                        c2.SeriesColorsHex.Add("262626");
                    }
                    if (hasRetainedSeries)
                    {
                        c2.SeriesNames.Add("Retained(MB)");
                        c2.SeriesValueFormulas.Add(string.Format("{0}$F${1}:$F${2}", sheetRef, topStart, topEnd));
                        c2.SeriesColorsHex.Add("737373");
                    }
                    ws.Charts.Add(c2);
                }
            }

            double[] widths = new double[] { 22, 13, 18, 30, 16, 16, 18, 18, 18, 18, 34 };
            for (int c = 0; c < widths.Length; c++) ws.SetColumnWidth(c + 1, widths[c]);
        }

        // =====================================================================
        // Sheet 02: リーク容疑ランキング
        // =====================================================================
        private static void BuildSheet02LeakSuspects(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = wb.AddSheet("02_リーク容疑ランキング", "2E2E2E");
            WriteBanner(ws,
                "メモリリークの調査候補（スコア順）",
                "スコアは調査の優先度を示します。増減や保持量が大きいクラスから、右端の診断と GC Root 経路を確認してください。",
                18);

            string[] headers = new string[]
            {
                "順位", "リスク", "スコア", "レイヤー", "クラス名", "ClassLoader / Module",
                "Before (MB)", ReportText.ClassDuringMaxHeader, "After (MB)", "純増 (MB)", "純増インスタンス",
                "増加率(%)", "試験後残存率", "単調増加率", "Retained (MB)", "Retained占有(%)",
                "推定保持元 (Holder)", ReportText.DiagnosisAndRootPathHeader
            };
            ws.SetRowHeight(4, 28);
            for (int c = 0; c < headers.Length; c++) ws.SetCell(4, c + 1, headers[c], XlsxCellStyle.TableHeader);

            int row = 5;
            for (int i = 0; i < r.LeakSuspects.Count; i++)
            {
                TimeSeriesClassRow s = r.LeakSuspects[i];
                bool z = (i % 2 == 1);
                bool isWar = ClassClassifier.IsActionableAppLayer(s.Layer);

                ws.SetCell(row, 1, s.Rank, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                ws.SetCell(row, 2, s.RiskLevel, RiskStyle(s.RiskLevel));
                ws.SetCell(row, 3, s.LeakScore, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                ws.SetCell(row, 4, s.Layer, isWar ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter));
                ws.SetCell(row, 5, s.ClassName, isWar ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText));
                ws.SetCell(row, 6, s.ClassLoaderName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                ws.SetCell(row, 7, ToMb(s.BeforeBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                if (r.HasDuringPhase) ws.SetCell(row, 8, ToMb(s.PeakDuringBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                else SetNaCell(ws, row, 8, z);
                ws.SetCell(row, 9, ToMb(s.AfterBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                if (r.HasComparableShallow) ws.SetCell(row, 10, ToMb(s.NetGrowthBytes), z ? XlsxCellStyle.ZebraDeltaDecimal : XlsxCellStyle.DataDeltaDecimal);
                else SetNaCell(ws, row, 10, z);
                if (r.HasComparableShallow) ws.SetCell(row, 11, s.NetGrowthInstances, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                else SetNaCell(ws, row, 11, z);
                if (r.HasComparableShallow) ws.SetCell(row, 12, s.IsNewClass ? (object)"NEW" : (object)(s.GrowthPercent / 100.0),
                    s.IsNewClass ? XlsxCellStyle.BadgeHigh : (z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent));
                else SetNaCell(ws, row, 12, z);
                if (r.HasDuringPhase && s.HasUnreclaimedRatio) ws.SetCell(row, 13, s.UnreclaimedRatio, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                else SetNaCell(ws, row, 13, z);
                if (r.HasTrendMetrics) ws.SetCell(row, 14, s.MonotonicityRatio, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                else SetNaCell(ws, row, 14, z);
                if (s.HasLatestRetained)
                {
                    ws.SetCell(row, 15, ToMb(s.LatestRetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 16, s.LatestRetainedPercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                }
                else
                {
                    SetNaCell(ws, row, 15, z);
                    SetNaCell(ws, row, 16, z);
                }
                ws.SetCell(row, 17, string.IsNullOrEmpty(s.SuspectedHolder) ? "-" : s.SuspectedHolder, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);

                string detail = string.IsNullOrEmpty(s.ShortestPathToGcRoot)
                    ? s.Diagnosis
                    : (s.Diagnosis + "\n[GC Root] " + s.ShortestPathToGcRoot);
                ws.SetCell(row, 18, detail, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                ws.SetRowHeight(row, string.IsNullOrEmpty(s.ShortestPathToGcRoot) ? 24 : 42);
                row++;
            }

            ws.FreezeRow = 4;
            ws.FreezeCol = 5;
            if (row > 5) ws.AutoFilterRange = "A4:R" + (row - 1);

            double[] widths = new double[] { 7, 11, 8, 18, 40, 24, 12, 14, 12, 13, 14, 11, 12, 11, 13, 13, 34, 58 };
            for (int c = 0; c < widths.Length; c++) ws.SetColumnWidth(c + 1, widths[c]);
        }

        // =====================================================================
        // Sheet 03: ヒストグラム時系列推移
        // =====================================================================
        private static void BuildSheet03TimeSeriesHistogram(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = wb.AddSheet("03_ヒストグラム時系列推移", "424242");
            int snapCount = r.Snapshots.Count;
            int totalCols = 6 + snapCount * 2 + 5;

            WriteBanner(ws,
                "クラスごとの使用量とインスタンス数の推移",
                ReportText.TimeSeriesSubtitle(r),
                totalCols);

            ws.SetRowHeight(4, 30);
            ws.SetCell(4, 1, "リスク", XlsxCellStyle.TableHeader);
            ws.SetCell(4, 2, "スコア", XlsxCellStyle.TableHeader);
            ws.SetCell(4, 3, "レイヤー", XlsxCellStyle.TableHeader);
            ws.SetCell(4, 4, "クラス名", XlsxCellStyle.TableHeader);
            ws.SetCell(4, 5, "パッケージ", XlsxCellStyle.TableHeader);
            ws.SetCell(4, 6, "ClassLoader", XlsxCellStyle.TableHeader);

            int col = 7;
            for (int s = 0; s < snapCount; s++)
            {
                string label = string.Format("[{0}] {1}", r.Snapshots[s].Phase, r.Snapshots[s].SnapshotId);
                ws.SetCell(4, col++, label + "\n(MB)", XlsxCellStyle.TableHeader);
                ws.SetCell(4, col++, label + "\n(件数)", XlsxCellStyle.TableHeader);
            }
            ws.SetCell(4, col++, "Before→During\n差分(MB)", XlsxCellStyle.TableHeader);
            ws.SetCell(4, col++, "During→After\n差分(MB)", XlsxCellStyle.TableHeader);
            ws.SetCell(4, col++, "Before→After\n純増(MB)", XlsxCellStyle.TableHeader);
            ws.SetCell(4, col++, "試験後残存率", XlsxCellStyle.TableHeader);
            ws.SetCell(4, col++, "単調増加率", XlsxCellStyle.TableHeader);

            int row = 5;
            for (int i = 0; i < r.TimeSeriesRows.Count; i++)
            {
                TimeSeriesClassRow t = r.TimeSeriesRows[i];
                bool z = (i % 2 == 1);
                bool isWar = ClassClassifier.IsActionableAppLayer(t.Layer);

                ws.SetCell(row, 1, t.RiskLevel, RiskStyle(t.RiskLevel));
                if (r.IsIndependentComparison)
                    ws.SetCell(row, 2, "N/A", z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                else ws.SetCell(row, 2, t.LeakScore, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                ws.SetCell(row, 3, t.Layer, isWar ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter));
                ws.SetCell(row, 4, t.ClassName, isWar ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText));
                ws.SetCell(row, 5, t.PackagePrefix, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                ws.SetCell(row, 6, t.ClassLoaderName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);

                int c = 7;
                for (int s = 0; s < snapCount; s++)
                {
                    ws.SetCell(row, c++, ToMb(t.SnapshotBytes[s]), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, c++, t.SnapshotInstances[s], z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                }
                if (r.HasDuringPhase)
                {
                    ws.SetCell(row, c++, ToMb(t.DeltaBeforeToDuringBytes), z ? XlsxCellStyle.ZebraDeltaDecimal : XlsxCellStyle.DataDeltaDecimal);
                    ws.SetCell(row, c++, ToMb(t.DeltaDuringToAfterBytes), z ? XlsxCellStyle.ZebraDeltaDecimal : XlsxCellStyle.DataDeltaDecimal);
                }
                else
                {
                    SetNaCell(ws, row, c++, z);
                    SetNaCell(ws, row, c++, z);
                }
                if (r.HasComparableShallow) ws.SetCell(row, c++, ToMb(t.NetGrowthBytes), z ? XlsxCellStyle.ZebraDeltaDecimal : XlsxCellStyle.DataDeltaDecimal);
                else SetNaCell(ws, row, c++, z);
                if (r.HasDuringPhase && t.HasUnreclaimedRatio) ws.SetCell(row, c++, t.UnreclaimedRatio, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                else SetNaCell(ws, row, c++, z);
                if (r.HasTrendMetrics) ws.SetCell(row, c++, t.MonotonicityRatio, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                else SetNaCell(ws, row, c++, z);
                row++;
            }

            ws.FreezeRow = 4;
            ws.FreezeCol = 4;
            if (row > 5) ws.AutoFilterRange = "A4:" + OpenXmlWorkbookWriter.ToColLetter(totalCols) + (row - 1);

            ws.SetColumnWidth(1, 10);
            ws.SetColumnWidth(2, 8);
            ws.SetColumnWidth(3, 18);
            ws.SetColumnWidth(4, 44);
            ws.SetColumnWidth(5, 24);
            ws.SetColumnWidth(6, 22);
            for (int c = 7; c <= totalCols; c++) ws.SetColumnWidth(c, 14);
        }

        // =====================================================================
        private static void SetMergedEmptyRow(XlsxSheet ws, int row, string message, int spanCols)
        {
            ws.SetCell(row, 1, message, XlsxCellStyle.DataText);
            for (int c = 2; c <= spanCols; c++) ws.SetCell(row, c, "", XlsxCellStyle.DataText);
            ws.MergeCells(row, 1, row, spanCols);
            ws.SetRowHeight(row, 22);
        }

        // =====================================================================
        // Sheet 04: HPROF_Dominator分析
        // =====================================================================
        private static void BuildSheet04HprofDominator(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = wb.AddSheet("04_HPROF_Dominator分析", "575757");
            WriteBanner(ws,
                "HPROF Dominator Tree 分析 (Retained Size 上位オブジェクト / 蓄積点 / GC Root 経路)",
                ReportText.DominatorSubtitle(r),
                13);

            string[] headers = new string[]
            {
                "順位", "Object ID", "レイヤー", "Dominator クラス名", "ClassLoader",
                "Shallow (MB)", "Retained (MB)", "ヒープ占有(%)", "蓄積点 (Accumulation Point)",
                "支配子オブジェクト数", "主な保持子クラス", "GC Root種別", "GC Root 最短経路 & 診断"
            };
            ws.SetRowHeight(4, 26);
            for (int c = 0; c < headers.Length; c++) ws.SetCell(4, c + 1, headers[c], XlsxCellStyle.TableHeader);

            int row = 5;
            if (r.PrimaryHprof != null && r.PrimaryHprof.TopDominators.Count > 0)
            {
                for (int i = 0; i < r.PrimaryHprof.TopDominators.Count; i++)
                {
                    DominatorSuspect d = r.PrimaryHprof.TopDominators[i];
                    bool z = (i % 2 == 1);
                    bool isWar = ClassClassifier.IsActionableAppLayer(d.Layer);

                    ws.SetCell(row, 1, d.Rank, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 2, d.ObjectIdHex, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 3, d.Layer, isWar ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter));
                    ws.SetCell(row, 4, d.ClassName, isWar ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText));
                    ws.SetCell(row, 5, d.ClassLoaderName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 6, ToMb(d.ShallowBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 7, ToMb(d.RetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 8, d.RetainedPercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    ws.SetCell(row, 9, d.AccumulationPointClass, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 10, d.DominatedChildCount, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 11, d.TopDominatedSummary, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetCell(row, 12, d.GcRootType, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    string gcCol = string.IsNullOrEmpty(d.DiagnosisHint)
                        ? (d.ShortestPathToGcRoot ?? "")
                        : ((d.ShortestPathToGcRoot ?? "") + "\n[" + d.DiagnosisHint + "]");
                    ws.SetCell(row, 13, gcCol, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetRowHeight(row, 42);
                    row++;
                }
            }
            else
            {
                SetMergedEmptyRow(ws, row, ReportText.DominatorEmpty(r), 13);
            }

            ws.FreezeRow = 4;
            if (row > 5) ws.AutoFilterRange = "A4:M" + (row - 1);

            double[] widths = new double[] { 7, 16, 18, 38, 22, 12, 13, 12, 34, 14, 30, 18, 60 };
            for (int c = 0; c < widths.Length; c++) ws.SetColumnWidth(c + 1, widths[c]);
        }

        // =====================================================================
        // Sheet 05: WAR_ClassLoader分析
        // =====================================================================
        private static void BuildSheet05WarClassLoader(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = wb.AddSheet("05_WAR_ClassLoader分析", "6B6B6B");
            WriteBanner(ws,
                "JBoss EAP 8.1.9 WAR / ModuleClassLoader・レイヤー・パッケージ別 ヒープ内訳",
                "org.jboss.modules.ModuleClassLoader (deployment.<app>.war) を自動検出し、WAR 別のメモリ占有と ClassLoader リークを診断します。",
                11);

            int row = 4;
            WriteSectionBar(ws, row, "A. ClassLoader / JBoss ModuleClassLoader 一覧 (同一WARの重複検出)", 11);
            row++;
            string[] clHeaders = new string[] { "Module / WAR名", "WAR判定", "重複インスタンス数", "ClassLoaderクラス", "Object ID", "ロード済クラス数", "インスタンス数", "Shallow (MB)", "Retained (MB)", "占有(%)", "診断 / GC Root経路" };
            for (int c = 0; c < clHeaders.Length; c++) ws.SetCell(row, c + 1, clHeaders[c], XlsxCellStyle.TableHeader);
            ws.SetRowHeight(row, 24);
            row++;

            if (r.PrimaryHprof != null && r.PrimaryHprof.ClassLoaders.Count > 0)
            {
                int maxCl = Math.Min(r.PrimaryHprof.ClassLoaders.Count, 150);
                for (int i = 0; i < maxCl; i++)
                {
                    ClassLoaderDiagnostic cl = r.PrimaryHprof.ClassLoaders[i];
                    bool z = (i % 2 == 1);
                    bool leak = cl.IsWarDeployment && cl.DuplicateCountForSameModule > 1;
                    ws.SetCell(row, 1, cl.ModuleName, cl.IsWarDeployment ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText));
                    ws.SetCell(row, 2, cl.IsWarDeployment ? "WAR" : "-", cl.IsWarDeployment ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter));
                    ws.SetCell(row, 3, cl.DuplicateCountForSameModule, leak ? XlsxCellStyle.BadgeCritical : (z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt));
                    ws.SetCell(row, 4, cl.ClassLoaderClassName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 5, cl.ClassLoaderObjectIdHex, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 6, cl.LoadedClassCount, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 7, cl.TotalInstances, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 8, ToMb(cl.TotalShallowBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    if (r.PrimaryHprof.HasComputedRetained)
                    {
                        ws.SetCell(row, 9, ToMb(cl.RetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                        ws.SetCell(row, 10, cl.RetainedPercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    }
                    else
                    {
                        SetNaCell(ws, row, 9, z);
                        SetNaCell(ws, row, 10, z);
                    }
                    string warn = string.IsNullOrEmpty(cl.GcRootPath) ? cl.Warning : (cl.Warning + "\n" + cl.GcRootPath);
                    ws.SetCell(row, 11, warn, leak ? XlsxCellStyle.BadgeCritical : (z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap));
                    if (leak) ws.SetRowHeight(row, 38);
                    row++;
                }
            }
            else
            {
                SetMergedEmptyRow(ws, row, ReportText.ClassLoaderEmpty(r), 11);
                row++;
            }

            // Section B: Layer Summary
            row++;
            WriteSectionBar(ws, row, "B. レイヤー別 (WAR / JBoss EAP / 3rdParty / JDK) メモリ内訳", 11);
            row++;
            string[] lHeaders = new string[] { "レイヤー", "クラス数", "インスタンス数", "Shallow (MB)", "Shallow占有(%)", "Retained (MB)" };
            for (int c = 0; c < lHeaders.Length; c++) ws.SetCell(row, c + 1, lHeaders[c], XlsxCellStyle.TableHeader);
            row++;

            if (r.PrimaryHprof != null && r.PrimaryHprof.LayerSummaries.Count > 0)
            {
                for (int i = 0; i < r.PrimaryHprof.LayerSummaries.Count; i++)
                {
                    LayerSummary ls = r.PrimaryHprof.LayerSummaries[i];
                    bool z = (i % 2 == 1);
                    ws.SetCell(row, 1, ls.Layer, ClassClassifier.IsActionableAppLayer(ls.Layer) ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText));
                    ws.SetCell(row, 2, ls.ClassCount, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 3, ls.InstanceCount, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 4, ToMb(ls.ShallowBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 5, ls.ShallowPercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    if (r.PrimaryHprof.HasComputedRetained) ws.SetCell(row, 6, ToMb(ls.RetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    else SetNaCell(ws, row, 6, z);
                    row++;
                }
            }
            else
            {
                SetMergedEmptyRow(ws, row, ReportText.LayerEmpty(r), 11);
                row++;
            }

            // Section C: Package Breakdown
            row++;
            WriteSectionBar(ws, row, "C. パッケージ別 ヒープ占有 TOP (アプリ内のリーク箇所特定用)", 11);
            row++;
            string[] pHeaders = new string[] { "パッケージプレフィックス", "レイヤー", "クラス数", "インスタンス数", "Shallow (MB)", "Shallow占有(%)", "Retained (MB)" };
            for (int c = 0; c < pHeaders.Length; c++) ws.SetCell(row, c + 1, pHeaders[c], XlsxCellStyle.TableHeader);
            row++;

            if (r.PrimaryHprof != null && r.PrimaryHprof.PackageSummaries.Count > 0)
            {
                for (int i = 0; i < r.PrimaryHprof.PackageSummaries.Count; i++)
                {
                    PackageSummary ps = r.PrimaryHprof.PackageSummaries[i];
                    bool z = (i % 2 == 1);
                    ws.SetCell(row, 1, ps.PackagePrefix, ClassClassifier.IsActionableAppLayer(ps.Layer) ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText));
                    ws.SetCell(row, 2, ps.Layer, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 3, ps.ClassCount, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 4, ps.InstanceCount, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 5, ToMb(ps.ShallowBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 6, ps.ShallowPercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    if (r.PrimaryHprof.HasComputedRetained) ws.SetCell(row, 7, ToMb(ps.RetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    else SetNaCell(ws, row, 7, z);
                    row++;
                }
            }
            else
            {
                SetMergedEmptyRow(ws, row, ReportText.PackageEmpty(r), 11);
            }

            double[] widths = new double[] { 34, 14, 14, 34, 16, 14, 14, 13, 13, 12, 46 };
            for (int c = 0; c < widths.Length; c++) ws.SetColumnWidth(c + 1, widths[c]);
        }

        // =====================================================================
        // Sheet 06: Static保持_コレクション分析
        // =====================================================================
        private static void BuildSheet06StaticAndCollections(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = wb.AddSheet("06_Static保持_コレクション分析", "808080");
            WriteBanner(ws,
                "Static フィールド保持 & 肥大化コレクション (Map / List / Set) 分析",
                "WAR アプリの Static 変数・シングルトンキャッシュおよび要素数が肥大化したコレクションと保持元 GC Root を一覧表示します。",
                11);

            int row = 4;
            WriteSectionBar(ws, row, "A. Static フィールドによるヒープ保持 TOP (WAR/APPクラス優先表示)", 11);
            row++;
            string[] shHeaders = new string[] { "順位", "レイヤー", "保持元クラス", "Staticフィールド名", "ClassLoader", "保持対象クラス", "Object ID", "Shallow (MB)", "Retained (MB)", "占有(%)", "診断コメント" };
            for (int c = 0; c < shHeaders.Length; c++) ws.SetCell(row, c + 1, shHeaders[c], XlsxCellStyle.TableHeader);
            ws.SetRowHeight(row, 24);
            row++;

            if (r.PrimaryHprof != null && r.PrimaryHprof.StaticHolders.Count > 0)
            {
                for (int i = 0; i < r.PrimaryHprof.StaticHolders.Count; i++)
                {
                    StaticHolderDiagnostic sh = r.PrimaryHprof.StaticHolders[i];
                    bool z = (i % 2 == 1);
                    bool isWar = ClassClassifier.IsActionableAppLayer(sh.Layer);
                    ws.SetCell(row, 1, sh.Rank, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 2, sh.Layer, isWar ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter));
                    ws.SetCell(row, 3, sh.OwnerClassName, isWar ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText));
                    ws.SetCell(row, 4, sh.FieldName, isWar ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText));
                    ws.SetCell(row, 5, sh.ClassLoaderName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 6, sh.TargetClassName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 7, sh.TargetObjectIdHex, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    if (r.PrimaryHprof.HasComputedRetained)
                    {
                        ws.SetCell(row, 8, ToMb(sh.TargetShallowBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                        ws.SetCell(row, 9, ToMb(sh.TargetRetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                        ws.SetCell(row, 10, sh.RetainedPercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    }
                    else
                    {
                        SetNaCell(ws, row, 8, z);
                        SetNaCell(ws, row, 9, z);
                        SetNaCell(ws, row, 10, z);
                    }
                    ws.SetCell(row, 11, sh.Detail, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    row++;
                }
            }
            else
            {
                SetMergedEmptyRow(ws, row, ReportText.StaticHolderEmpty(r), 11);
                row++;
            }

            row++;
            WriteSectionBar(ws, row, "B. 肥大化コレクション一覧 (HashMap / ConcurrentHashMap / ArrayList 等)", 11);
            row++;
            string[] cHeaders = ReportText.CollectionHeaders;
            for (int c = 0; c < cHeaders.Length; c++) ws.SetCell(row, c + 1, cHeaders[c], XlsxCellStyle.TableHeader);
            ws.SetRowHeight(row, 24);
            row++;

            if (r.PrimaryHprof != null && r.PrimaryHprof.OversizedCollections.Count > 0)
            {
                for (int i = 0; i < r.PrimaryHprof.OversizedCollections.Count; i++)
                {
                    CollectionDiagnostic cd = r.PrimaryHprof.OversizedCollections[i];
                    bool z = (i % 2 == 1);
                    ws.SetCell(row, 1, cd.Rank, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 2, cd.ObjectIdHex, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 3, cd.CollectionClassName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 4, cd.ElementCount, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    // Unmeasured values are N/A: a LinkedList has no slot array, a length may not
                    // have been recorded, and Streaming mode has no retained sizes.
                    if (cd.HasBackingCapacity) ws.SetCell(row, 5, cd.BackingCapacity, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    else SetNaCell(ws, row, 5, z);
                    if (cd.HasEmptySlotRatio) ws.SetCell(row, 6, cd.EmptySlotRatio / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    else SetNaCell(ws, row, 6, z);
                    if (cd.HasRetainedBytes)
                    {
                        ws.SetCell(row, 7, ToMb(cd.RetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                        ws.SetCell(row, 8, cd.RetainedPercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    }
                    else
                    {
                        SetNaCell(ws, row, 7, z);
                        SetNaCell(ws, row, 8, z);
                    }
                    ws.SetCell(row, 9, cd.OwnerClassName, ClassClassifier.IsActionableAppLayer(cd.OwnerLayer) ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText));
                    ws.SetCell(row, 10, cd.SampleContentTypes, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetCell(row, 11, cd.OwnerGcRootPath, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetRowHeight(row, 36);
                    row++;
                }
            }
            else
            {
                SetMergedEmptyRow(ws, row, ReportText.CollectionEmpty(r), 11);
                row++;
            }

            double[] widths = new double[] { 7, 16, 36, 22, 18, 30, 15, 12, 30, 26, 52 };
            for (int c = 0; c < widths.Length; c++) ws.SetColumnWidth(c + 1, widths[c]);
        }

        // =====================================================================
        // Sheet 07: JBoss_WAR特化診断
        // =====================================================================
        private static void BuildSheet07JBossWarDiagnostics(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = wb.AddSheet("07_JBoss_WAR特化診断", "949494");
            WriteBanner(ws,
                "JBoss EAP 8.1.9 / OpenJDK 21 / ECS 特化リーク診断 (ThreadLocal・Session・CDI・Hibernate・JDBC・Off-Heap)",
                "ThreadLocal、HTTP セッション、CDI・JPA・JDBC 関連のオブジェクトと、ヒープ外のメモリ使用に関わるクラスを確認します。",
                9);

            int row = 4;
            WriteSectionBar(ws, row, "A. スレッド / ThreadLocal リーク診断 (Undertow default task-* 等)", 9);
            row++;
            string[] tlHeaders = new string[] { "リスク", "スレッド名", "ワーカースレッド", "ThreadLocal Key クラス", "保持値（Value）クラス", "値のレイヤー", "Retained (MB)", "スレッド実行スタック先頭", "診断・対策" };
            for (int c = 0; c < tlHeaders.Length; c++) ws.SetCell(row, c + 1, tlHeaders[c], XlsxCellStyle.TableHeader);
            ws.SetRowHeight(row, 24);
            row++;

            if (r.PrimaryHprof != null && r.PrimaryHprof.ThreadLocals.Count > 0)
            {
                for (int i = 0; i < r.PrimaryHprof.ThreadLocals.Count; i++)
                {
                    ThreadLocalDiagnostic tl = r.PrimaryHprof.ThreadLocals[i];
                    bool z = (i % 2 == 1);
                    ws.SetCell(row, 1, tl.RiskLevel, RiskStyle(tl.RiskLevel));
                    ws.SetCell(row, 2, tl.ThreadName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 3, tl.IsUndertowOrWorkerThread ? "YES (Pooled)" : "NO", tl.IsUndertowOrWorkerThread ? XlsxCellStyle.BadgeHigh : (z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter));
                    ws.SetCell(row, 4, tl.ThreadLocalKeyClass, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 5, tl.ValueClassName, ClassClassifier.IsActionableAppLayer(tl.ValueLayer) ? XlsxCellStyle.WarHighlight : (z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText));
                    ws.SetCell(row, 6, tl.ValueLayer, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    if (r.PrimaryHprof.HasComputedRetained) ws.SetCell(row, 7, ToMb(tl.ValueRetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    else SetNaCell(ws, row, 7, z);
                    ws.SetCell(row, 8, tl.ThreadTopFrame, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 9, tl.Note, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetRowHeight(row, 32);
                    row++;
                }
            }
            else
            {
                SetMergedEmptyRow(ws, row, ReportText.ThreadLocalEmpty(r), 9);
                row++;
            }

            row++;
            WriteSectionBar(ws, row, "B. JBoss EAP 8.1.9 コンテナ / リソース / ECS オフヒープ診断", 9);
            row++;
            string[] jbHeaders = new string[] { "リスク", "カテゴリ", "対象クラス / モジュール", "インスタンス数", "Shallow (MB)", "Retained (MB)", "Direct 論理容量 (MB)", "検出詳細", "推奨対策" };
            for (int c = 0; c < jbHeaders.Length; c++) ws.SetCell(row, c + 1, jbHeaders[c], XlsxCellStyle.TableHeader);
            ws.SetRowHeight(row, 24);
            row++;

            if (r.PrimaryHprof != null && r.PrimaryHprof.JBossDiagnostics.Count > 0)
            {
                for (int i = 0; i < r.PrimaryHprof.JBossDiagnostics.Count; i++)
                {
                    JBossResourceDiagnostic jd = r.PrimaryHprof.JBossDiagnostics[i];
                    bool z = (i % 2 == 1);
                    ws.SetCell(row, 1, jd.RiskLevel, RiskStyle(jd.RiskLevel));
                    ws.SetCell(row, 2, ReportText.JBossCategoryLabel(jd.Category), z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 3, jd.ClassName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 4, jd.InstanceCount, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 5, ToMb(jd.ShallowBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    if (r.PrimaryHprof.HasComputedRetained) ws.SetCell(row, 6, ToMb(jd.RetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    else SetNaCell(ws, row, 6, z);
                    if (jd.ExtraMetricBytes > 0) ws.SetCell(row, 7, ToMb(jd.ExtraMetricBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    else ws.SetCell(row, 7, "-", z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 8, jd.Detail, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetCell(row, 9, jd.Remediation, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetRowHeight(row, 34);
                    row++;
                }
            }
            else
            {
                SetMergedEmptyRow(ws, row, ReportText.JBossEmpty(r), 9);
                row++;
            }

            double[] widths = new double[] { 11, 24, 34, 24, 30, 16, 15, 36, 46 };
            for (int c = 0; c < widths.Length; c++) ws.SetColumnWidth(c + 1, widths[c]);
        }

        // =====================================================================
        // Sheet 08: スナップショット比較一覧
        // =====================================================================
        private static void BuildSheet08SnapshotAudit(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = wb.AddSheet("08_スナップショット比較一覧", "A8A8A8");
            WriteBanner(ws,
                "解析に使用したファイルと採取時刻の記録",
                "入力ファイルごとに、時刻の出典、解析方法、所要時間、警告を表示します。",
                14);

            string[] headers = new string[]
            {
                "順", "スナップショットID", "フェーズ", "入力種別", "ファイル名", "ファイルサイズ(MB)",
                ReportText.TimestampHeader, ReportText.TimestampSourceHeader, "総オブジェクト数", "総ヒープ(MB)", "WAR/APP(MB)", "クラス数", "解析モード / 所要(秒)", "警告・備考"
            };
            ws.SetRowHeight(4, 26);
            for (int c = 0; c < headers.Length; c++) ws.SetCell(4, c + 1, headers[c], XlsxCellStyle.TableHeader);

            int row = 5;
            for (int i = 0; i < r.Snapshots.Count; i++)
            {
                SnapshotData s = r.Snapshots[i];
                bool z = (i % 2 == 1);
                ws.SetCell(row, 1, i + 1, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                ws.SetCell(row, 2, s.SnapshotId, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                ws.SetCell(row, 3, s.Phase, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                ws.SetCell(row, 4, s.SourceType, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                ws.SetCell(row, 5, s.FileName, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                ws.SetCell(row, 6, ToMb(s.FileSizeBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                ws.SetCell(row, 7, ReportText.SnapshotTimestamp(s), z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                ws.SetCell(row, 8, ReportText.SnapshotTimestampSource(s), z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                ws.SetCell(row, 9, s.TotalInstances, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                ws.SetCell(row, 10, ToMb(s.TotalBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                ws.SetCell(row, 11, ToMb(s.WarAppBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                ws.SetCell(row, 12, s.ClassCount, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                ws.SetCell(row, 13, string.Format(CultureInfo.InvariantCulture, "{0} ({1:0.00}s)", s.AnalysisMode, s.ParseSeconds), z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                ws.SetCell(row, 14, s.Warnings.Count > 0 ? string.Join(" / ", s.Warnings.ToArray()) : "-", z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                row++;
            }

            // Summary formula row
            if (row > 5)
            {
                for (int c = 1; c <= 14; c++) ws.SetCell(row, c, "", XlsxCellStyle.BoldLabel);
                ws.SetCell(row, 1, "集計", XlsxCellStyle.BoldLabel);
                ws.SetCell(row, 2, ReportText.AuditSummaryLabel, XlsxCellStyle.BoldLabel);
                ws.SetFormula(row, 6, string.Format("SUM(F5:F{0})", row - 1), XlsxCellStyle.DataDecimal);
                ws.SetFormula(row, 10, string.Format("MAX(J5:J{0})", row - 1), XlsxCellStyle.DataDecimal);
                ws.SetFormula(row, 11, string.Format("MAX(K5:K{0})", row - 1), XlsxCellStyle.DataDecimal);
                ws.SetRowHeight(row, 22);
            }

            ws.FreezeRow = 4;
            double[] widths = new double[] { 6, 22, 12, 13, 30, 15, 20, 30, 16, 13, 13, 11, 24, 38 };
            for (int c = 0; c < widths.Length; c++) ws.SetColumnWidth(c + 1, widths[c]);
        }

        // =====================================================================
        // Sheet 09: 分析ガイド・凡例
        // =====================================================================
        private static void BuildSheet09Guide(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = wb.AddSheet("09_分析ガイド・凡例", "BFBFBF");
            WriteBanner(ws,
                "指標の読み方とメモリリークの調べ方",
                "判定は調査の目安です。試験条件やアプリの動作と照らし合わせてください。N/A は未計測または算出できない項目です。",
                4);

            object[,] items = ReportText.GuideRows(r);
            ws.SetRowHeight(4, 24);
            for (int col = 0; col < 4; col++) ws.SetCell(4, col + 1, ReportText.GuideHeaders[col], XlsxCellStyle.TableHeader);
            for (int rIdx = 0; rIdx < items.GetLength(0); rIdx++)
            {
                bool z = (rIdx % 2 == 1);
                int row = 5 + rIdx;
                ws.SetCell(row, 1, items[rIdx, 0], XlsxCellStyle.BoldLabel);
                ws.SetCell(row, 2, items[rIdx, 1], z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                ws.SetCell(row, 3, items[rIdx, 2], z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                ws.SetCell(row, 4, items[rIdx, 3], z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                ws.SetRowHeight(row, 68);
            }

            ws.SetColumnWidth(1, 34);
            ws.SetColumnWidth(2, 44);
            ws.SetColumnWidth(3, 38);
            ws.SetColumnWidth(4, 52);
        }

        // =====================================================================
        // Sheet 10: Eclipse MAT 詳細比較分析結果 (Before vs. After)
        // =====================================================================
        private static void BuildSheet10EclipseMatAnalysis(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            EclipseMatComparisonResult mat = r.EclipseMatResult;
            XlsxSheet ws = wb.AddSheet("10_Eclipse_MAT分析結果", "D4D4D4");

            string sub = string.Format(
                "実行エンジン: Eclipse MAT ({0}) | Before: {1} | After: {2} | 所要時間: {3:0.0}秒 | suspects2差分比較: {4}",
                string.IsNullOrEmpty(mat.LauncherUsed) ? "Batch" : mat.LauncherUsed,
                string.IsNullOrEmpty(mat.BeforeHprofFile) ? "(なし)" : mat.BeforeHprofFile,
                string.IsNullOrEmpty(mat.AfterHprofFile) ? "(なし)" : mat.AfterHprofFile,
                mat.ExecutionSeconds,
                mat.HasSuspects2Comparison ? "実施済" : "未実施");

            WriteBanner(ws,
                mat.IsSeries ? EclipseMatComparisonResult.SeriesTitle : "Eclipse MAT (Memory Analyzer Tool) 詳細解析・試験前後比較レポート",
                mat.IsSeries ? mat.SeriesSubtitle : sub,
                8);

            int row = 4;
            // Execution metadata / notice bar
            string matNote = string.Format("Eclipse MAT 配置パス: {0} | ステータス: {1}",
                mat.MatInstallPath, mat.Status);
            if (mat.Notes != null && mat.Notes.Count > 0)
            {
                matNote += " | " + string.Join(" / ", mat.Notes.ToArray());
            }
            ws.SetCell(row, 1, matNote, XlsxCellStyle.BadgeLow);
            for (int c = 2; c <= 8; c++) ws.SetCell(row, c, "", XlsxCellStyle.BadgeLow);
            ws.MergeCells(row, 1, row, 8);
            ws.SetRowHeight(row, 26);
            row += 2;

            // Section 1: System Overview Before vs. After Comparison
            WriteSectionBar(ws, row, mat.IsSeries ? EclipseMatComparisonResult.SeriesOverviewTitle : "1. Eclipse MAT システム概要 試験前後比較 (System Overview: Before vs. After)", 8);
            row++;
            string[] h1 = mat.IsSeries ? EclipseMatComparisonResult.SeriesOverviewHeaders : new string[] { "指標名 (Eclipse MAT)", "単位", "試験前 (Before)", "試験後 (After)", "差分 (After - Before)", "増減率", "評価・所見", "" };
            for (int c = 0; c < 8; c++) ws.SetCell(row, c + 1, h1[c], XlsxCellStyle.TableHeader);
            if (!mat.IsSeries) ws.MergeCells(row, 7, row, 8);
            ws.SetRowHeight(row, 24);
            row++;

            if (mat.OverviewDeltas == null || mat.OverviewDeltas.Count == 0)
            {
                ws.SetCell(row, 1, "System Overview の比較指標は取得されませんでした。", XlsxCellStyle.DataText);
                for (int c = 2; c <= 8; c++) ws.SetCell(row, c, "", XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 8);
                ws.SetRowHeight(row, 22);
                row++;
            }
            else
            {
                for (int i = 0; i < mat.OverviewDeltas.Count; i++)
                {
                    if (mat.IsSeries)
                    {
                        string[] values = mat.SeriesOverviewRow(i);
                        for (int c = 0; c < values.Length; c++)
                            ws.SetCell(row, c + 1, values[c], c == 0 ? XlsxCellStyle.BoldLabel :
                                i % 2 == 1 ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                        ws.SetRowHeight(row++, 22);
                        continue;
                    }
                    EclipseMatMetricDelta d = mat.OverviewDeltas[i];
                    bool z = (i % 2 == 1);
                    ws.SetCell(row, 1, d.MetricName, XlsxCellStyle.BoldLabel);
                    ws.SetCell(row, 2, d.Unit, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 3, d.BeforeDisplay, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 4, d.AfterDisplay, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 5, d.DeltaDisplay, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 6, d.ChangePercentDisplay, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 7, d.Assessment, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 8, "", z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.MergeCells(row, 7, row, 8);
                    ws.SetRowHeight(row, 22);
                    row++;
                }
            }

            row++;
            // Section 2: Leak Suspects (suspects2 + After + Before)
            WriteSectionBar(ws, row, mat.IsSeries ? "2. Eclipse MAT のリーク候補（各時点と前半・後半の差分）" : "2. Eclipse MAT のリーク候補 (Leak Suspects / suspects2 試験前後比較)", 8);
            row++;
            string[] h2 = new string[] { "解析元レポート", "重要度", "容疑タイトル", "占有率(%)", "占有サイズ(MB)", "詳細説明 (Eclipse MAT 原文抜粋)", "", "キーワード / 関連クラス" };
            for (int c = 0; c < 8; c++) ws.SetCell(row, c + 1, h2[c], XlsxCellStyle.TableHeader);
            ws.MergeCells(row, 6, row, 7);
            ws.SetRowHeight(row, 24);
            row++;

            if (mat.Suspects == null || mat.Suspects.Count == 0)
            {
                ws.SetCell(row, 1, "Eclipse MAT のレポートからリーク候補を取得できませんでした。元のレポートも確認してください。", XlsxCellStyle.DataText);
                for (int c = 2; c <= 8; c++) ws.SetCell(row, c, "", XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 8);
                ws.SetRowHeight(row, 22);
                row++;
            }
            else
            {
                for (int i = 0; i < mat.Suspects.Count; i++)
                {
                    EclipseMatSuspectItem s = mat.Suspects[i];
                    bool z = (i % 2 == 1);
                    ws.SetCell(row, 1, s.SourceReport, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 2, s.Severity, RiskStyle(s.Severity));
                    ws.SetCell(row, 3, s.Title, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    if (s.HasOccupiedPercent)
                        ws.SetCell(row, 4, s.OccupiedPercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    else
                        ws.SetCell(row, 4, NotApplicable, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    if (s.HasOccupiedBytes)
                        ws.SetCell(row, 5, ToMb(s.OccupiedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    else
                        ws.SetCell(row, 5, NotApplicable, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 6, s.Description, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetCell(row, 7, "", z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.MergeCells(row, 6, row, 7);
                    ws.SetCell(row, 8, string.IsNullOrEmpty(s.Keywords) ? "-" : s.Keywords, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetRowHeight(row, 66);
                    row++;
                }
            }

            row++;
            // Section 3: Top Components / Top Consumers Before vs. After
            WriteSectionBar(ws, row, mat.IsSeries ? EclipseMatComparisonResult.SeriesComponentsTitle : "3. Eclipse MAT 上位コンポーネント / Top Consumers 試験前後比較 (純増順)", 8);
            row++;
            string[] h3 = mat.IsSeries ? EclipseMatComparisonResult.SeriesComponentHeaders : new string[] { "順位", "分類", "コンポーネント / クラス名", "試験前 (MB)", "試験後 (MB)", "純増 (MB)", "試験後占有率", "変化判定 / 備考" };
            for (int c = 0; c < 8; c++) ws.SetCell(row, c + 1, h3[c], XlsxCellStyle.TableHeader);
            ws.SetRowHeight(row, 24);
            row++;

            if (mat.Components == null || mat.Components.Count == 0)
            {
                ws.SetCell(row, 1, "Top Components / Top Consumers の比較データは取得されませんでした。", XlsxCellStyle.DataText);
                for (int c = 2; c <= 8; c++) ws.SetCell(row, c, "", XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 8);
                ws.SetRowHeight(row, 22);
                row++;
            }
            else
            {
                for (int i = 0; i < mat.Components.Count; i++)
                {
                    EclipseMatComponentItem ci = mat.Components[i];
                    bool z = (i % 2 == 1);
                    if (mat.IsSeries)
                    {
                        object[] values = mat.SeriesComponentRow(i);
                        for (int c = 0; c < values.Length; c++)
                        {
                            XlsxCellStyle style = c == 0 ? (z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt)
                                : values[c] is string ? (z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap)
                                : c >= 6 ? (z ? XlsxCellStyle.ZebraDeltaDecimal : XlsxCellStyle.DataDeltaDecimal)
                                : (z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                            ws.SetCell(row, c + 1, values[c], style);
                        }
                        ws.SetRowHeight(row++, 42);
                        continue;
                    }
                    ws.SetCell(row, 1, (double)ci.Rank, z ? XlsxCellStyle.ZebraInt : XlsxCellStyle.DataInt);
                    ws.SetCell(row, 2, ci.Category, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    ws.SetCell(row, 3, ci.ComponentName, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    if (ci.HasBefore)
                        ws.SetCell(row, 4, ToMb(ci.BeforeBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    else
                        ws.SetCell(row, 4, NotApplicable, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    if (ci.HasAfter)
                        ws.SetCell(row, 5, ToMb(ci.AfterBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    else
                        ws.SetCell(row, 5, NotApplicable, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    if (ci.HasDelta)
                        ws.SetCell(row, 6, ToMb(ci.DeltaBytes), z ? XlsxCellStyle.ZebraDeltaDecimal : XlsxCellStyle.DataDeltaDecimal);
                    else
                        ws.SetCell(row, 6, NotApplicable, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    if (ci.HasAfterShare)
                        ws.SetCell(row, 7, ci.AfterSharePercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    else
                        ws.SetCell(row, 7, NotApplicable, z ? XlsxCellStyle.ZebraCenter : XlsxCellStyle.DataCenter);
                    string noteText = string.IsNullOrEmpty(ci.DetailNote) ? ci.Status : (ci.Status + " (" + ci.DetailNote + ")");
                    ws.SetCell(row, 8, noteText, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetRowHeight(row, 24);
                    row++;
                }
            }

            double[] widths = new double[] { 30, mat.IsSeries ? 24 : 14, 36, 15, 16, 24, 22, 34 };
            for (int c = 0; c < widths.Length; c++) ws.SetColumnWidth(c + 1, widths[c]);
        }
    }
}
