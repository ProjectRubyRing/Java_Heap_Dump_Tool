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
        public const string TopSuspectChartComparable = "リーク容疑クラス TOP10: 純増(MB)";
        public const string TopSuspectChartComparableRetained = "リーク容疑クラス TOP10: 純増(MB) vs Retained(MB)";
        public const string TopSuspectChartAfter = "リーク容疑クラス TOP10: After(MB)";
        public const string TopSuspectChartAfterRetained = "リーク容疑クラス TOP10: After(MB) vs Retained(MB)";

        // A class row's peak is the largest of that class's own During points, which need not be
        // the During point with the largest total heap (the denominator of the overall ratio).
        public const string ClassDuringMaxHeader = "クラス別 During 最大 (MB)";
        public const string TopSuspectSectionTitle = "3. リーク容疑クラス TOP10 (グラフ元データ。クラス行の残存率は、そのクラスの During 最大を分母にします)";
        public const string DiagnosisAndRootPathHeader = "診断と GC Root 最短経路";
        // Suspect-class findings have no specific remedy; their numbers are in the evidence column.
        public const string SuspectActionUnidentified = "対策は特定できていません。シート 02 の保持元と GC Root 経路を確認してください。";
        // Sheet 06 B. Capacity, empty-slot ratio and retained size are N/A when not measured.
        public static readonly string[] CollectionHeaders = { "順位", "Object ID", "コレクション型", "要素数(size)", "配列容量", "空きスロット率", "Retained (MB)", "占有(%)", "保持元クラス・フィールド", "格納要素サンプル型", "GC Root 経路" };

        public static string TimeSeriesSubtitle(CombinedAnalysisReport r)
        {
            const string common = "全スナップショット (GC.class_histogram / HPROF) のインスタンス数とサイズ(MB)を横並び比較します。";
            return r.HasDuringPhase
                ? common + "Before→During / During→After 差分は、クラスごとの During 最大との差分です。"
                : common + "During (試験中) スナップショットがないため、During 関連の差分・残存率・単調増加率は N/A です。";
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
            // A pair ordered by its file names keeps the confirmed time; show both.
            if (s.HasAcquisitionTimestamp && s.AcquisitionTimestampUtc != s.TimestampUtc)
                label += string.Format(CultureInfo.InvariantCulture, " / {0}: {1:yyyy-MM-dd HH:mm:ss}",
                    string.Equals(s.SourceType, "HPROF", StringComparison.OrdinalIgnoreCase) ? "HPROFヘッダー" : "マニフェスト",
                    s.AcquisitionTimestampUtc);
            return label;
        }

        // KPI value for the overall Unreclaimed Ratio, with the reason when it cannot be measured.
        public static string UnreclaimedKpi(CombinedAnalysisReport r)
        {
            if (r.HasTotalUnreclaimedRatio)
                return string.Format(CultureInfo.InvariantCulture, "{0:0.0}%", r.TotalUnreclaimedRatio * 100.0);
            if (r.Snapshots == null || r.Snapshots.Count < 2) return "N/A (単一スナップショット)";
            if (!r.HasComparableShallow) return "N/A (前後の入力種別が異なる)";
            if (!r.HasDuringPhase) return "N/A (During なし)";
            return "N/A (During ピーク ≦ Before)";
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
            if (r.ComparisonMode == "INDEPENDENT_PAIR") return "採取元が異なる参考比較のため";
            return "試験後 (After) の HPROF がない、または採取時刻・来歴を照合できないため";
        }

        private static bool IsStreaming(CombinedAnalysisReport r)
        {
            return r.PrimaryHprof != null && (r.PrimaryHprof.AnalysisModeUsed ?? "").StartsWith("Streaming", StringComparison.Ordinal);
        }

        public static string DominatorSubtitle(CombinedAnalysisReport r)
        {
            HprofAnalysisResult h = r.PrimaryHprof;
            if (h == null)
                return HprofUnavailableReason(r) + "、Dominator 分析は表示していません (入力ファイルは 08 シートを参照)。";
            return string.Format(CultureInfo.InvariantCulture,
                "対象HPROF: {0} ({1}) | Reachable: {2:0.00} MB | Unreachable(GC待ち): {3:0.00} MB",
                h.FileName, h.AnalysisModeUsed,
                Math.Round(h.ReachableShallowBytes / (1024.0 * 1024.0), 2), Math.Round(h.UnreachableShallowBytes / (1024.0 * 1024.0), 2));
        }

        public static string DominatorEmpty(CombinedAnalysisReport r)
        {
            if (r.PrimaryHprof == null) return HprofUnavailableReason(r) + "、Dominator 分析の対象外です。";
            if (IsStreaming(r)) return "Streaming モードでは Dominator Tree を構築しないため、Retained Size 上位オブジェクトは算出していません。Full / Pruned モードで再解析してください。";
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
            return r.PrimaryHprof == null ? HprofUnavailableReason(r) + "、ThreadLocal は分析していません。" : "危険な ThreadLocal の残存は検出されませんでした。";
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
            return new object[,]
            {
                { "Shallow Size (MB)", "そのクラス / オブジェクト自体が直接使うヒープ容量 (参照先は含まない)。", "byte[] / String / HashMap$Node が上位になりやすい。", "Shallow だけでは原因を特定できないため、Retained Size と GC Root 経路を合わせて確認する。" },
                { "Retained Size (MB)", "Dominator Tree に基づき、そのオブジェクトが GC で解放されたときに連鎖して解放される総量。", "ヒープ全体の 10% 以上を占めるオブジェクト / Static フィールドは最優先で調査する。", "04_HPROF_Dominator分析 の「蓄積点 (Accumulation Point)」と「GC Root 最短経路」から、保持しているコードを特定する。" },
                { "試験後残存率 (Unreclaimed Ratio)", "(After − Before) ÷ (During Peak − Before)。負荷中に増えた分のうち、試験後も解放されずに残った割合 (0%〜200% の範囲で表示。100% 超は試験後もさらに増加)。", "70% 以上 = 強いリーク兆候 / 20% 未満 = 一過性の負荷 (GC で正常に解放)。", "試験終了後に jcmd <pid> GC.run を 1〜2 回実行してから After を取得すると精度が上がる。" },
                { "単調増加率 (Monotonicity)", "Before → During → … → After の各区間のうち、増加した区間の割合。", "3 時点以上で 100% (全区間で増加) は典型的なスローリーク。66% 以上も要注意。", "5〜10 分おきに GC.class_histogram を複数取得すると、増加傾向を確実に判断できる。" },
                { "2時点比較モード (Before / After のみ)", "Before と After の 2 ファイルだけで、クラス別の純増・増加率・新規出現クラス・Retained Size を比較するモード。", "試験後残存率・During Peak・単調増加率は During を含む 3 時点以上が必要なため N/A。純増と増加率が大きい WAR/APP クラスを優先して調査する。", "一過性の負荷とリークを区別するには、試験中 (During) のヒストグラムを 1 点以上追加する (残存率が算出される)。" },
                { "WAR 自動判別 (ModuleClassLoader)", "JBoss EAP 8.1.9 の org.jboss.modules.ModuleClassLoader から deployment.<app>.war を自動判別する。", "WAR:<app.war> レイヤーの増加や大きな Retained Size は、アプリのコード修正で直接解決できる。", "同じ WAR の ModuleClassLoader が 2 個以上ある場合は、再デプロイ時の ClassLoader リーク (CRITICAL)。" },
                { "ThreadLocal リーク (Undertow)", "JBoss Undertow のプールスレッド (default task-*) は使い回されるため、ThreadLocal.remove() の漏れがそのまま恒久的なリークになる。", "ワーカースレッド上の WAR クラスの残存や Stale エントリを検出したら、すぐに修正対象とする。", "Servlet Filter / JAX-RS ContainerResponseFilter / CDI Interceptor の finally で必ず remove() を呼ぶ。" },
                { "Static / コレクションのリーク", "WAR クラスの static Map / List / キャッシュや @ApplicationScoped Bean に、上限や TTL なしで要素がたまり続けるパターン。", "06_Static保持_コレクション分析 で要素数・空きスロット率・保持元フィールドを確認する。", "Caffeine / Infinispan などのサイズ上限・有効期限付きキャッシュに置き換える。" },
                { "ECS コンテナの OOMKill 対策", "ヒープ以外 (DirectByteBuffer / Metaspace / ネイティブ / スレッドスタック) の増加でコンテナのメモリ上限を超え、SIGKILL (Exit 137) される。", "07_JBoss_WAR特化診断 の DirectByteBuffer 容量は参考値。BufferPoolMXBean の MemoryUsed とコンテナの実メモリ使用量を照合する。", "-Xmx を含むメモリ配分を確認し、実測に基づいて必要な場合だけ調整する。" },
                { "GC Root 最短経路", "GC Root (スレッド・JNI 参照・システムクラスなど) から対象オブジェクトまでの最短の参照経路。「.フィールド名」「[配列の添字]」「<loaded class>」(ClassLoader が定義したクラス) などで表記。", "経路上で最後に現れる WAR/APP クラスのフィールド (なければ対象に最も近い配列以外の保持元) を「推定保持元 (Holder)」として表示する。", "設定 report.maxGcRootPathDepth (既定 25) を超える長い経路は、途中を「...(N 段省略)...」として GC Root 側と対象側を表示する。" },
                { "試験後残存率の分母 (全体とクラス別)", "全体の残存率は、総ヒープが最大だった During 1 時点を分母にします。", "クラス行の残存率は、そのクラスの During 最大 (シート 01・02 の「クラス別 During 最大 (MB)」) を分母にします。", "クラスごとの最大は別々の During 時点から取るため、総ヒープが最大だった時点の値とは一致しないことがあります。" }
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

            wb.Save(outputPath);
        }

        private static void BuildJhatSheet(OpenXmlWorkbookWriter wb, JhatComparison data)
        {
            XlsxSheet ws = wb.AddSheet(JhatComparison.SheetName, "35736B");
            int columns = data.ClassHeaders.Length;
            WriteBanner(ws, data.Title, data.Subtitle, columns);
            WriteSectionBar(ws, 3, JhatComparison.Note, columns);
            WriteJhatTable(ws, 4, data.SummaryHeaders, data.SummaryRows);
            WriteSectionBar(ws, 11, data.Section, columns);
            WriteJhatTable(ws, 12, data.ClassHeaders, data.ClassRows);
            for (int c = 0; c < columns; c++) ws.SetColumnWidth(c + 1, JhatComparison.Widths[c]);
            ws.FreezeRow = 12;
            ws.FreezeCol = 1;
            ws.AutoFilterRange = "A12:K" + (12 + data.ClassRows.GetLength(0));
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
                    else if (c == 8) style = zebra ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent;
                    ws.SetCell(headerRow + i + 1, c + 1, value, style);
                }
            }
        }

        private static double ToMb(long bytes)
        {
            return Math.Round(bytes / MB, 2);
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
                10);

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
            ws.SetCell(5, 3, r.HasComparableShallow ? string.Format("{0:+0.00;-0.00;0.00} MB ({1:0.0}→{2:0.0} MB)",
                ToMb(r.NetTotalHeapGrowthBytes), ToMb(r.BaselineTotalBytes), ToMb(r.FinalTotalBytes)) : "N/A", XlsxCellStyle.KpiValue);
            ws.SetCell(5, 4, "", XlsxCellStyle.KpiValue);
            ws.MergeCells(5, 3, 5, 4);

            ws.SetCell(4, 5, "試験後 残存率 (Unreclaimed)", XlsxCellStyle.KpiLabel);
            ws.SetCell(4, 6, "", XlsxCellStyle.KpiLabel);
            ws.MergeCells(4, 5, 4, 6);
            XlsxCellStyle unreclaimedStyle = (r.HasTotalUnreclaimedRatio && r.TotalUnreclaimedRatio >= 0.70)
                ? XlsxCellStyle.KpiValueCritical : XlsxCellStyle.KpiValue;
            ws.SetCell(5, 5, ReportText.UnreclaimedKpi(r), unreclaimedStyle);
            ws.SetCell(5, 6, "", unreclaimedStyle);
            ws.MergeCells(5, 5, 5, 6);

            ws.SetCell(4, 7, "WAR/APP領域 純増", XlsxCellStyle.KpiLabel);
            ws.SetCell(4, 8, "", XlsxCellStyle.KpiLabel);
            ws.MergeCells(4, 7, 4, 8);
            ws.SetCell(5, 7, r.HasComparableShallow ? string.Format("{0:+0.00;-0.00;0.00} MB (最終 {1:0.00} MB)",
                ToMb(r.NetWarGrowthBytes), ToMb(r.FinalWarBytes)) : "N/A", XlsxCellStyle.KpiValue);
            ws.SetCell(5, 8, "", XlsxCellStyle.KpiValue);
            ws.MergeCells(5, 7, 5, 8);

            ws.SetCell(4, 9, "検出された主要リスク件数", XlsxCellStyle.KpiLabel);
            ws.SetCell(4, 10, "", XlsxCellStyle.KpiLabel);
            ws.MergeCells(4, 9, 4, 10);
            ws.SetCell(5, 9, string.Format("{0} 件 (分析スナップショット: {1})", r.Findings.Count, r.Snapshots.Count), XlsxCellStyle.KpiValue);
            ws.SetCell(5, 10, "", XlsxCellStyle.KpiValue);
            ws.MergeCells(5, 9, 5, 10);

            ws.SetRowHeight(4, 20);
            ws.SetRowHeight(5, 34);

            // Row 6: analysis notes (e.g. 2-point Before/After comparison mode). Empty for regular time-series inputs.
            if (r.AnalysisNotes != null && r.AnalysisNotes.Count > 0)
            {
                ws.SetCell(6, 1, "【分析モード注記】 " + string.Join(" / ", r.AnalysisNotes.ToArray()), XlsxCellStyle.DataTextWrap);
                for (int c = 2; c <= 10; c++) ws.SetCell(6, c, "", XlsxCellStyle.DataTextWrap);
                ws.MergeCells(6, 1, 6, 10);
                ws.SetRowHeight(6, 46);
            }

            // Section 1: Priority Findings Table
            WriteSectionBar(ws, 7, "1. リーク原因候補サマリー＆推奨アクション (優先度順)", 10);
            string[] fHeaders = new string[] { "優先度", "重要度", "分類", "原因候補プログラム / クラス", "エビデンス概要", "保持経路 / GC Root (抜粋)", "推奨対策アクション" };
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
                ws.SetCell(row, 1, r.ComparisonMode == "INDEPENDENT_PAIR"
                    ? "リーク判定は行っていません。クラス別の参考差分は時系列比較シートを確認してください。"
                    : "顕著なメモリリーク所見は検出されませんでした。詳細は各シートを確認してください。", XlsxCellStyle.DataText);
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
                "リーク容疑クラス ランキング (時系列推移 × HPROF Retained Size × GC Root経路)",
                "WAR/APPクラスと増加・滞留の大きいクラスをリークスコア(0-100)順にランク付けし、保持元(Holder)とGC Root経路を特定します。",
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
                "クラス別 ヒストグラム時系列推移比較 (Before → During → After)",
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
                if (r.ComparisonMode == "INDEPENDENT_PAIR")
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
        // Sheet 04: HPROF_Dominator分析
        // =====================================================================
        private static void BuildSheet04HprofDominator(OpenXmlWorkbookWriter wb, CombinedAnalysisReport r)
        {
            XlsxSheet ws = wb.AddSheet("04_HPROF_Dominator分析", "575757");
            WriteBanner(ws,
                "HPROF Dominator Tree 分析 (Retained Size 上位オブジェクト / 蓄積点 / GC Root経路)",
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
                ws.SetCell(row, 1, ReportText.DominatorEmpty(r), XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 13);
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
                "org.jboss.modules.ModuleClassLoader (deployment.<app>.war) を自動検出し、WAR別メモリ占有とClassLoaderリークを診断します。",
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
                    ws.SetCell(row, 9, ToMb(cl.RetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 10, cl.RetainedPercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    string warn = string.IsNullOrEmpty(cl.GcRootPath) ? cl.Warning : (cl.Warning + "\n" + cl.GcRootPath);
                    ws.SetCell(row, 11, warn, leak ? XlsxCellStyle.BadgeCritical : (z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap));
                    if (leak) ws.SetRowHeight(row, 38);
                    row++;
                }
            }
            else
            {
                ws.SetCell(row, 1, ReportText.ClassLoaderEmpty(r), XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 11);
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
                    ws.SetCell(row, 6, ToMb(ls.RetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    row++;
                }
            }
            else
            {
                ws.SetCell(row, 1, ReportText.LayerEmpty(r), XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 11);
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
                    ws.SetCell(row, 7, ToMb(ps.RetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    row++;
                }
            }
            else
            {
                ws.SetCell(row, 1, ReportText.PackageEmpty(r), XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 11);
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
                "Staticフィールド保持 & 肥大化コレクション (Map / List / Set) 分析",
                "WARアプリのStatic変数・シングルトンキャッシュおよび要素数の肥大化したコレクションと保持元GC Rootを一覧表示します。",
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
                    ws.SetCell(row, 8, ToMb(sh.TargetShallowBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 9, ToMb(sh.TargetRetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 10, sh.RetainedPercent / 100.0, z ? XlsxCellStyle.ZebraPercent : XlsxCellStyle.DataPercent);
                    ws.SetCell(row, 11, sh.Detail, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    row++;
                }
            }
            else
            {
                ws.SetCell(row, 1, ReportText.StaticHolderEmpty(r), XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 11);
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
                ws.SetCell(row, 1, ReportText.CollectionEmpty(r), XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 11);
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
                "Undertowワーカースレッド上のThreadLocal解放漏れ、HTTPセッション肥大化、CDI/JPA/JDBCリソース、ECS OOMKill要因となるDirectBufferを診断します。",
                9);

            int row = 4;
            WriteSectionBar(ws, row, "A. スレッド / ThreadLocal リーク診断 (Undertow default task-* 等)", 9);
            row++;
            string[] tlHeaders = new string[] { "リスク", "スレッド名", "Workerスレッド", "ThreadLocal Key クラス", "保持値(Value) クラス", "Valueレイヤー", "Retained (MB)", "スレッド実行スタック先頭", "診断・対策" };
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
                    ws.SetCell(row, 7, ToMb(tl.ValueRetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 8, tl.ThreadTopFrame, z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
                    ws.SetCell(row, 9, tl.Note, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetRowHeight(row, 32);
                    row++;
                }
            }
            else
            {
                ws.SetCell(row, 1, ReportText.ThreadLocalEmpty(r), XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 9);
                row++;
            }

            row++;
            WriteSectionBar(ws, row, "B. JBoss EAP 8.1.9 コンテナ / リソース / ECS オフヒープ診断", 9);
            row++;
            string[] jbHeaders = new string[] { "リスク", "カテゴリ", "対象クラス / モジュール", "インスタンス数", "Shallow (MB)", "Retained (MB)", "ネイティブ/Direct (MB)", "検出詳細", "推奨対策" };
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
                    ws.SetCell(row, 6, ToMb(jd.RetainedBytes), z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 7, jd.ExtraMetricBytes > 0 ? (object)ToMb(jd.ExtraMetricBytes) : (object)"-", z ? XlsxCellStyle.ZebraDecimal : XlsxCellStyle.DataDecimal);
                    ws.SetCell(row, 8, jd.Detail, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetCell(row, 9, jd.Remediation, z ? XlsxCellStyle.ZebraTextWrap : XlsxCellStyle.DataTextWrap);
                    ws.SetRowHeight(row, 34);
                    row++;
                }
            }
            else
            {
                ws.SetCell(row, 1, ReportText.JBossEmpty(r), XlsxCellStyle.DataText);
                ws.MergeCells(row, 1, row, 9);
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
                "入力スナップショット監査ログ (性能試験エビデンス一覧)",
                "本レポートのインプットとなったHPROF / GC.class_histogramファイルのメタデータと解析所要時間一覧です。",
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
                ws.SetCell(row, 1, "集計", XlsxCellStyle.BoldLabel);
                ws.SetCell(row, 2, ReportText.AuditSummaryLabel, XlsxCellStyle.BoldLabel);
                ws.SetFormula(row, 6, string.Format("SUM(F5:F{0})", row - 1), XlsxCellStyle.DataDecimal);
                ws.SetFormula(row, 10, string.Format("MAX(J5:J{0})", row - 1), XlsxCellStyle.DataDecimal);
                ws.SetFormula(row, 11, string.Format("MAX(K5:K{0})", row - 1), XlsxCellStyle.DataDecimal);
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
                "分析指標・判定基準・JBoss EAP 8.1.9 / ECS メモリリーク調査プレイブック",
                "本Excelレポートの各指標の読み方と、原因プログラム特定〜修正までの標準手順をまとめています。",
                4);

            object[,] items = ReportText.GuideRows();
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
                ws.SetRowHeight(row, 48);
            }

            ws.SetColumnWidth(1, 28);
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
                "Eclipse MAT (Memory Analyzer Tool) 詳細解析・試験前後比較レポート",
                sub,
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
            WriteSectionBar(ws, row, "1. Eclipse MAT システム概要 試験前後比較 (System Overview: Before vs. After)", 8);
            row++;
            string[] h1 = new string[] { "指標名 (Eclipse MAT)", "単位", "試験前 (Before)", "試験後 (After)", "差分 (After - Before)", "増減率", "評価・所見", "" };
            for (int c = 0; c < 8; c++) ws.SetCell(row, c + 1, h1[c], XlsxCellStyle.TableHeader);
            ws.MergeCells(row, 7, row, 8);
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
            WriteSectionBar(ws, row, "2. Eclipse MAT リーク容疑者 (Leak Suspects / suspects2 試験前後比較)", 8);
            row++;
            string[] h2 = new string[] { "解析元レポート", "重要度", "容疑タイトル", "占有率(%)", "占有サイズ(MB)", "詳細説明 (Eclipse MAT 原文抜粋)", "", "キーワード / 関連クラス" };
            for (int c = 0; c < 8; c++) ws.SetCell(row, c + 1, h2[c], XlsxCellStyle.TableHeader);
            ws.MergeCells(row, 6, row, 7);
            ws.SetRowHeight(row, 24);
            row++;

            if (mat.Suspects == null || mat.Suspects.Count == 0)
            {
                ws.SetCell(row, 1, "Eclipse MAT により顕著な Problem Suspect は検出されませんでした。", XlsxCellStyle.DataText);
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
            WriteSectionBar(ws, row, "3. Eclipse MAT 上位コンポーネント / Top Consumers 試験前後比較 (純増順)", 8);
            row++;
            string[] h3 = new string[] { "順位", "分類", "コンポーネント / クラス名", "試験前 (MB)", "試験後 (MB)", "純増 (MB)", "試験後占有率", "変化判定 / 備考" };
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
                        ws.SetCell(row, 6, "N/A", z ? XlsxCellStyle.ZebraText : XlsxCellStyle.DataText);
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

            double[] widths = new double[] { 30, 14, 36, 15, 16, 24, 22, 34 };
            for (int c = 0; c < widths.Length; c++) ws.SetColumnWidth(c + 1, widths[c]);
        }
    }
}
