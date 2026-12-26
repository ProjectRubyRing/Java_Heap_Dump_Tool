using System;
using System.Collections.Generic;
using System.Globalization;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Figure sheets of the report: Eclipse MAT, jhat and the suspects in depth.
    // They follow the sheets with the tables.
    // =========================================================================

    public static class FigureReportBuilder
    {
        public static bool HasFigures(CombinedAnalysisReport report)
        {
            return HasMat(report) || HasJhat(report) || HasSuspects(report);
        }

        private static bool HasMat(CombinedAnalysisReport r) { return r.EclipseMatResult != null && r.EclipseMatResult.HasData; }
        private static bool HasJhat(CombinedAnalysisReport r) { return r.JhatResult != null && r.JhatResult.HasData; }
        private static bool HasSuspects(CombinedAnalysisReport r) { return r.SuspectDeepDive != null && r.SuspectDeepDive.HasData; }

        // Tells the reader of the summary sheet where the figures are.
        public static string Note(CombinedAnalysisReport report)
        {
            List<string> sheets = new List<string>();
            if (HasMat(report)) sheets.Add(ReportSheet.MatFigures.Name);
            if (HasJhat(report)) sheets.Add(ReportSheet.JhatFigures.Name);
            if (HasSuspects(report))
                sheets.Add(ReportSheet.SuspectFigures.Name + "（疑いのある対象に何が入っているか" + (report.SuspectDeepDive.MeasuredPhases().Count > 1 ? "を前後で比較）" : "）"));
            return "分析結果を図で示すシートを追加しました: " + string.Join("、", sheets.ToArray());
        }

        internal static void AddSheets(OpenXmlWorkbookWriter wb, CombinedAnalysisReport report)
        {
            MatFigureSheet mat = null;
            if (HasMat(report))
            {
                mat = new MatFigureSheet(report.EclipseMatResult);
                mat.Build(wb);
            }
            if (HasJhat(report)) JhatFigureSheet.Build(wb, report.JhatResult, HasSuspects(report));
            if (!HasSuspects(report)) return;
            string[] locations = SuspectFigureSheet.Build(wb, report.SuspectDeepDive);
            if (mat != null) LinkSuspects(mat, report.SuspectDeepDive, locations);
        }

        private static bool MatchesSuspect(SuspectTarget t, EclipseMatSuspectDetail d)
        {
            if (t.Kind != d.HolderKind || t.HolderClass != d.HolderClass) return false;
            if (t.Kind != "instance") return t.Member == d.HolderMember;
            if (t.Member == d.HolderMember || string.IsNullOrEmpty(d.HolderMember)) return true;
            if (!string.IsNullOrEmpty(t.Member) || string.IsNullOrEmpty(t.Path)) return false;
            string prefix = "." + d.HolderMember;
            if (!t.Path.StartsWith(prefix, StringComparison.Ordinal)) return false;
            if (t.Path.Length == prefix.Length) return true;
            char next = t.Path[prefix.Length];
            return next == '.' || next == '[';
        }

        // From a suspect of MAT to what its holder contains.
        private static void LinkSuspects(MatFigureSheet mat, SuspectDeepDiveResult suspects, string[] locations)
        {
            foreach (MatFigureSheet.SuspectCell cell in mat.SuspectCells)
                for (int i = 0; i < suspects.Targets.Count; i++)
                {
                    SuspectTarget t = suspects.Targets[i];
                    if (!MatchesSuspect(t, cell.Suspect)) continue;
                    mat.Link(cell, (suspects.MeasuredPhases().Count > 1 ? "→ 中身の前後比較（容疑" : "→ 中身（容疑") + t.Rank.ToString(CultureInfo.InvariantCulture) + "）", locations[i]);
                    break;
                }
        }
    }
}
