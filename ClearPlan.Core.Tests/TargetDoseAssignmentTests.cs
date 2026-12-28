using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;

namespace ClearPlan.Core.Tests
{
    /// <summary>Which prescribed dose "100 %" means for a target; never guessed when several doses are possible.</summary>
    internal static class TargetDoseAssignmentTests
    {
        private static TargetPrescriptionDose Level(string id, double fraction, int count)
        { return new TargetPrescriptionDose { TargetId = id, TargetType = "Volume", DosePerFractionGy = fraction, FractionCount = count }; }

        public static void LimitUsesItsOwnLevelOrTheOnlyDose()
        {
            var two = new[] { Level("PTV1", 2, 25), Level("PTV2", 2, 30) };
            TestAssert.Equal<double?>(60, TargetDoseAssignment.ForLimit(two, " ptv2 "));
            TestAssert.Equal<double?>(null, TargetDoseAssignment.ForLimit(two, "PTV3"), "Two doses and no matching name: not guessed.");
            TestAssert.Equal<double?>(50, TargetDoseAssignment.ForLimit(new[] { Level("Tumour bed", 2, 25) }, "PTV1"), "One dose level leaves no choice.");
            TestAssert.Equal<double?>(50, TargetDoseAssignment.ForLimit(new[] { Level("A", 2, 25), Level("B", 2, 25) }, "PTV1"), "Equal doses leave no choice either.");
            TestAssert.Equal<double?>(null, TargetDoseAssignment.ForLimit(new[] { Level("PTV1", 2, 25), Level("PTV1", 2, 30) }, "PTV1"));
            TestAssert.Equal<double?>(null, TargetDoseAssignment.ForLimit(new TargetPrescriptionDose[0], "PTV1"));
            TestAssert.Equal<double?>(null, TargetDoseAssignment.ForLimit(new[] { Level("A", 2, 25), Level("B", 0, 0) }, "PTV1"), "An unreadable level stays a second possibility.");
        }

        public static void CoverageRuleUsesTheOnlyLevelOnlyForItsTarget()
        {
            var free = new[] { Level("Tumour bed", 2, 25) };
            TestAssert.Equal("PTV", Single(free, "PTV", new[] { "PTV", "CTV" }, new string[0], new[] { "PTV" }), "The only PTV of the plan.");
            TestAssert.Equal("PTV1", Single(free, "PTV1", new[] { "PTV1", "PTV2" }, new[] { "ptv1" }, new[] { "PTV1", "PTV2" }), "Named in the limits of this prescription.");
            TestAssert.Equal(null, Single(free, "PTV2", new[] { "PTV1", "PTV2" }, new[] { "PTV1" }, new[] { "PTV1", "PTV2" }));
            TestAssert.Equal(null, Single(free, "CTV", new[] { "PTV", "CTV" }, new string[0], new[] { "PTV" }), "No dose is passed on to an inner target.");
            TestAssert.Equal(null, Single(new[] { Level("PTV2", 2, 5) }, "PTV1", new[] { "PTV1", "PTV2" }, new[] { "PTV1" }, new[] { "PTV1", "PTV2" }), "The level names another structure of the plan.");
            TestAssert.Equal("PTV2", Single(new[] { Level("PTV2", 2, 5) }, "PTV2", new[] { "PTV1", "PTV2" }, new string[0], new[] { "PTV1", "PTV2" }));

            // "Isodose line 30 Gy": the dose is tied to the target by the limits or the only PTV, so the coverage rule must evaluate it.
            var line = new[] { new TargetPrescriptionDose { TargetId = "Isodose 30 Gy", TargetType = "Isodose", DosePerFractionGy = 6, FractionCount = 5 } };
            var tied = TargetDoseAssignment.ForStructure(line, "PTV", new[] { "PTV", "CTV" }, new[] { "PTV" }, new[] { "PTV" });
            var rule = new DefaultTargetReviewRule { Id = "d98", Enabled = true, TargetTypes = new List<string> { "PTV" }, Metric = "D98%", Comparator = ">", Reference = "target-prescription", PrescriptionPercent = 95 };
            var row = UserTargetCoverageRule.Evaluate(rule, "PTV", tied, 5, 28.725, true);
            TestAssert.Equal(ReviewStatusCodes.Pass, row.Status, row.Explanation); TestAssert.Equal(28.5, row.Goal.Value);
            TestAssert.True(UserTargetCoverageRule.IsWithoutPrescription(UserTargetCoverageRule.Evaluate(rule, "CTV", TargetDoseAssignment.ForStructure(line, "CTV", new[] { "PTV", "CTV" }, new[] { "PTV" }, new[] { "PTV" }), 5, 30, true).StableId));
        }

        private static string Single(IList<TargetPrescriptionDose> levels, string id, string[] structures, string[] limits, string[] ptvs)
        {
            var found = TargetDoseAssignment.ForStructure(levels, id, structures, limits, ptvs).Where(level => level.TargetId == id).ToList();
            return found.Count == 0 ? null : found.Single().TargetId;
        }

        public static void QualityIndicesUseTheDoseOfTheirOwnTarget()
        {
            var sib = new[] { Level("PTV_60", 2, 30), Level("PTV_50", 5.0 / 3, 30) }; string source, reason;
            Func<IEnumerable<TargetPrescriptionDose>, string, string[], int?, double?> dose = (levels, id, ptvs, fractions) =>
                TargetDoseAssignment.ForQuality(levels, id, ptvs, new string[0], ptvs, fractions, 60, out source, out reason);
            var both = new[] { "PTV_60", "PTV_50", "PTV_X" };
            TestAssert.Equal(50d, Math.Round(dose(sib, "PTV_50", both, 30).Value, 6), "The lower level keeps its own dose, not the plan dose.");
            TestAssert.Equal(60d, dose(sib, "PTV_60", both, 30).Value); 
            TestAssert.Equal<double?>(null, TargetDoseAssignment.ForQuality(sib, "PTV_X", both, new string[0], both, 30, 60, out source, out reason));
            TestAssert.True(source == null && reason.Length > 0, "A target without a level stays open; the plan dose is no substitute.");
            TestAssert.Equal<double?>(null, dose(sib, "PTV_50", both, 5), "The level belongs to another number of fractions.");
            TestAssert.Equal<double?>(null, dose(new TargetPrescriptionDose[0], "PTV_50", both, 30), "Several PTVs and no prescription: open.");
            TestAssert.Equal<double?>(60, TargetDoseAssignment.ForQuality(null, "PTV", new[] { "PTV" }, null, new[] { "PTV" }, 30, 60, out source, out reason));
            TestAssert.Equal("plan", source, "Only one PTV and no prescription: plan dose, marked as such.");
            TestAssert.Equal("PTV_60 60 Gy, PTV_50 50 Gy", TargetDoseAssignment.Summary(sib)); TestAssert.Equal(null, TargetDoseAssignment.Summary(null));
        }

        public static void ReportNamesVolumesInTg263SyntaxAndFoldsTargetsWithoutDose()
        {
            string before = Localization.ReviewLanguage.Code;
            try
            {
                foreach (string code in new[] { "de", "en" })
                {
                    var data = new Reporting.ReviewReportDocument { LanguageCode = code, ActivePlanKey = "K", ModeLabel = "TEST", Watermark = "TEST" };
                    data.Plans.Add(new Reporting.ReviewReportPlanRow { PlanKey = "K", DisplayLabel = "DEMO" });
                    data.PqmRows.Add(new Reporting.ReviewReportPqmRow { StableId = "default-ptv-PTV1", TemplateStructure = "PTV1", ResolvedStructureId = "PTV1", Objective = "D98%", Comparator = ">", Goal = 47.5, AchievedValue = 49, Unit = "Gy", Status = "pass", Severity = "none", SourceLabel = "Default" });
                    data.PqmRows.Add(new Reporting.ReviewReportPqmRow { StableId = "default-no-rx-ptv-PTVX", TemplateStructure = "PTVX", ResolvedStructureId = "PTVX", Objective = "D98%", Unit = "Gy", Status = "not-evaluated", Severity = "warning", SourceLabel = "Default" });
                    data.PlanAnalysis = new PlanAnalysis.ReviewPlanAnalysis();
                    data.PlanAnalysis.TargetQuality.Add(PlanAnalysis.TargetQualityCalculator.Calculate("PTV1", 50, 100, 95, 110, 400, 52, 48));
                    string html = System.Net.WebUtility.HtmlDecode(new Reporting.MigraDoc.HtmlReviewReportRenderer().Render(data));
                    string pdf = MigraDoc.DocumentObjectModel.IO.DdlWriter.WriteToString((MigraDoc.DocumentObjectModel.Document)typeof(Reporting.MigraDoc.ReportPdf).GetMethod("CreateReviewReport",
                        System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic).Invoke(new Reporting.MigraDoc.ReportPdf(), new object[] { data }));
                    foreach (string text in new[] { html, pdf })
                    {
                        TestAssert.False(text.Contains("TV at Rx") || text.Contains("V100 [") || text.Contains("Plan Rx"));
                        TestAssert.True(text.Contains("V50Gy: 95") && text.Contains("V50Gy: 110") && text.Contains("V25Gy: 400") && text.Contains("V25Gy/V50Gy") && text.Contains("D98%[Gy]"), code + ": the dose itself, not a percentage that means something else for every target.");
                        TestAssert.False(text.Contains("V100%") || text.Contains("V50%"));
                        TestAssert.False(text.Contains("<td>PTVX</td>")); TestAssert.Equal(2, text.Split(new[] { "PTVX" }, StringSplitOptions.None).Length, "Only once, in the note.");
                    }
                }
            }
            finally { Localization.ReviewLanguage.Code = before; }
        }

        public static void TargetsOutsideThePrescriptionBecomeOneNote()
        {
            var rule = new DefaultTargetReviewRule { Id = "ptv", Metric = "D98%", Comparator = ">", PrescriptionPercent = 95, TargetTypes = new List<string> { "PTV" }, Enabled = true };
            var levels = new[] { Level("PTV2", 2, 5) };
            var outside = UserTargetCoverageRule.Evaluate(rule, "PTV1", levels, 5, 50, true);
            TestAssert.True(UserTargetCoverageRule.IsWithoutPrescription(outside.StableId)); TestAssert.Equal("not-evaluated", outside.Status);
            TestAssert.False(UserTargetCoverageRule.IsWithoutPrescription(UserTargetCoverageRule.Evaluate(rule, "PTV2", levels, 5, 50, true).StableId));
            TestAssert.False(UserTargetCoverageRule.IsWithoutPrescription(UserTargetCoverageRule.Evaluate(rule, "PTV1", null, 5, 50, true, "Prescription unavailable.").StableId), "Without a prescription the gap stays a row.");
            TestAssert.True(UserTargetCoverageRule.WithoutPrescriptionNote(new[] { "PTV1", "CTV", "PTV1" }).EndsWith(": PTV1, CTV."));
            TestAssert.Equal(null, UserTargetCoverageRule.WithoutPrescriptionNote(new string[0]));
        }
    }
}
