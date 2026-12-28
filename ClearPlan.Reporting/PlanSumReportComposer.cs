using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;

namespace ClearPlan.Reporting
{
    /// <summary>Joins the report of a plan sum with one chapter per plan. Works on detached documents only.</summary>
    public static class PlanSumReportComposer
    {
        public static void Compose(ReviewReportDocument sum, IList<ReviewReportDocument> chapters, PlanSumScope scope)
        {
            if (sum == null) throw new ArgumentNullException("sum");
            if (scope == null) throw new ArgumentNullException("scope");
            sum.PlanSum = scope;
            sum.PlanChapters = (chapters ?? new List<ReviewReportDocument>()).Where(chapter => chapter != null).ToList();
            sum.ComponentPlans = sum.PlanChapters.Select(chapter =>
                (chapter.Plans ?? new List<ReviewReportPlanRow>()).FirstOrDefault() ??
                new ReviewReportPlanRow { DisplayLabel = chapter.PlanDisplayLabel }).ToList();
            // The sum review lists the checks of all its plans in one table. A finding that a chapter
            // repeats is shown there only; anything without such a counterpart stays at the front.
            var inChapters = new HashSet<string>(sum.PlanChapters.SelectMany(chapter =>
                chapter.PlanCheckRows ?? new List<ReviewReportCheckRow>()).Where(row => row != null).Select(Finding), StringComparer.Ordinal);
            sum.PlanCheckRows = (sum.PlanCheckRows ?? new List<ReviewReportCheckRow>())
                .Where(row => row != null && !inChapters.Contains(Finding(row)) &&
                    // Eclipse warnings belong to one plan; they stay here only if a chapter is missing.
                    (!Core.Review.PlanWarnings.Is(row.Category) || sum.PlanChapters.Count == 0 || sum.PlanChapters.Any(chapter => chapter.ChapterUnavailable))).ToList();
            if (sum.PlanChapters.Count > 0) sum.Sources = (sum.Sources ?? new List<ReviewReportSourceRow>()).Where(row => row != null && row.StableId != Core.Review.PlanWarnings.SourceStableId).ToList();
        }

        public static ReviewReportDocument UnavailableChapter(ReviewReportDocument sum, string label)
        {
            if (sum == null) throw new ArgumentNullException("sum");
            return new ReviewReportDocument { LanguageCode = sum.LanguageCode, Synthetic = sum.Synthetic, ScenarioId = sum.ScenarioId,
                PatientDisplayLabel = sum.PatientDisplayLabel, ModeLabel = sum.ModeLabel, Watermark = sum.Watermark,
                SoftwareVersion = sum.SoftwareVersion, GeneratedUtc = sum.GeneratedUtc, PlanDisplayLabel = label, ChapterUnavailable = true };
        }

        /// <summary>States how the summed dose may be read; shown below the plan table.</summary>
        public static string DoseNote(PlanSumScope scope)
        {
            if (scope == null) return null;
            if (!scope.SummedGoalsApplicable)
                return ReviewLanguage.Label("Dosisziele werden nicht auf der Summe bewertet. ", "Dose goals are not assessed on the sum. ") + scope.ReasonText() +
                    ReviewLanguage.Label(" Die Ziele stehen im Kapitel des jeweiligen Plans.", " Goals are listed in the chapter of each plan.");
            return ReviewLanguage.Label("Sequenzieller Boost: Ziele, DVH und Isodosen beziehen sich auf die Summendosis. 100 % = Summe der Verschreibungen. Physikalische Dosis, keine EQD2-Umrechnung.",
                    "Sequential boost: goals, DVH and isodoses refer to the summed dose. 100 % = sum of the prescriptions. Physical dose, no EQD2 conversion.") +
                (scope.MixedFractionation ? ReviewLanguage.Label(" Die Pläne haben unterschiedliche Einzeldosen; Gesamtdosis-Grenzwerte nur mit dieser Einschränkung lesen.",
                    " The plans use different doses per fraction; read total-dose limits with this restriction.") : "");
        }

        private static string Finding(ReviewReportCheckRow row)
        {
            return row.Status + "\u001f" + row.Severity + "\u001f" + row.Category + "\u001f" + row.Message + "\u001f" + row.ObservedValue;
        }
    }
}
