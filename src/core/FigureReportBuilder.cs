using System;
using System.Collections.Generic;
using System.Globalization;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Figure sheets of the report: Eclipse MAT, jhat and the suspects in depth.
    // They follow the numbered sheets, whose order and content stay the same.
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
            if (HasMat(report)) sheets.Add(MatFigureSheet.SheetName);
            if (HasJhat(report)) sheets.Add(JhatFigureSheet.SheetName);
            if (HasSuspects(report))
                sheets.Add(SuspectFigureSheet.SheetName + "（疑いのある対象に何が入っているか" + (report.SuspectDeepDive.MeasuredPhases().Count > 1 ? "を前後で比較）" : "）"));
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
            if (HasJhat(report)) JhatFigureSheet.Build(wb, report.JhatResult);
            if (!HasSuspects(report)) return;
            string[] locations = SuspectFigureSheet.Build(wb, report.SuspectDeepDive);
            if (mat != null) LinkSuspects(mat, report.SuspectDeepDive, locations);
        }

        // From a suspect of MAT to what its holder contains.
        private static void LinkSuspects(MatFigureSheet mat, SuspectDeepDiveResult suspects, string[] locations)
        {
            foreach (MatFigureSheet.SuspectCell cell in mat.SuspectCells)
                for (int i = 0; i < suspects.Targets.Count; i++)
                {
                    SuspectTarget t = suspects.Targets[i];
                    if (t.Kind != cell.Suspect.HolderKind || t.HolderClass != cell.Suspect.HolderClass || t.Member != cell.Suspect.HolderMember) continue;
                    mat.Link(cell, (suspects.MeasuredPhases().Count > 1 ? "→ 中身の前後比較（容疑" : "→ 中身（容疑") + t.Rank.ToString(CultureInfo.InvariantCulture) + "）", locations[i]);
                    break;
                }
        }

        // Only the figure sheets. The COM engine copies them from this file into its workbook,
        // so that both engines show the same figures.
        public static void Save(CombinedAnalysisReport report, string path, string fontName)
        {
            OpenXmlWorkbookWriter wb = new OpenXmlWorkbookWriter(fontName);
            AddSheets(wb, report);
            wb.Save(path);
        }
    }
}
