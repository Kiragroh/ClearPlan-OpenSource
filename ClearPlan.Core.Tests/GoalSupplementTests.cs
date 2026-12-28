using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Reflection;
using ClearPlan.Core.Review;
using ClearPlan.Core.Simulation;
using ClearPlan.Presentation.ViewModels;
using ClearPlan.Reporting;
using ClearPlan.Reporting.MigraDoc;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.IO;

namespace ClearPlan.Core.Tests
{
    internal static class GoalSupplementTests
    {
        public static void UnreadWordingBecomesAGoalOnceEnteredByHand()
        {
            var goals = PrescriptionGoalReader.Read(new[] { new PrescriptionLimit { Structure = "Myelon", Type = "FreeText", Value1 = "so niedrig wie moeglich" } });
            var before = PrescriptionGoalRows.Create(goals, Context()).Single();
            TestAssert.True(PrescriptionGoalRows.IsWordingOnly(before) && before.Status == ReviewStatusCodes.NotEvaluated);
            var entries = new Dictionary<string, PrescriptionGoalSupplement> { { before.StableId, new PrescriptionGoalSupplement { Structure = "SpinalCord", Text = "D0.1cc < 45 Gy" } } };
            var after = PrescriptionGoalRows.Create(goals, Context(), entries).Single();
            TestAssert.Equal(before.StableId, after.StableId, "The entry stays attached to the same prescription line.");
            TestAssert.Equal("SpinalCord", after.ResolvedStructureId); TestAssert.Equal(ReviewStatusCodes.Pass, after.Status); TestAssert.Equal<double?>(41, after.AchievedValue);
            TestAssert.Equal("so niedrig wie moeglich", after.SupplementedWording, "The original wording stays visible next to the entry.");
        }

        public static void MissingStructureCanBeChosenWithoutTypingTheGoalAgain()
        {
            var goals = PrescriptionGoalReader.Read(new[] { new PrescriptionLimit { Structure = "Myelon", Type = "MaximumDose", Value1 = "45", Unit1 = "Gy" } });
            var before = PrescriptionGoalRows.Create(goals, Context()).Single();
            TestAssert.Equal(ReviewStatusCodes.NotEvaluated, before.Status);
            var after = PrescriptionGoalRows.Create(goals, Context(), new Dictionary<string, PrescriptionGoalSupplement> { { before.StableId, new PrescriptionGoalSupplement { Structure = "SpinalCord" } } }).Single();
            TestAssert.Equal(ReviewStatusCodes.Pass, after.Status); TestAssert.Equal("Dmax", after.Objective);
            var wrong = PrescriptionGoalRows.Create(goals, Context(), new Dictionary<string, PrescriptionGoalSupplement> { { before.StableId, new PrescriptionGoalSupplement { Structure = "NotInPlan" } } }).Single();
            TestAssert.Equal(ReviewStatusCodes.NotEvaluated, wrong.Status, "A structure that is not in the plan is never used.");
        }

        public static void FormListsOpenLinesAndPreviewsTheReading()
        {
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("de"))
            {
                var goals = PrescriptionGoalReader.Read(new[] { new PrescriptionLimit { Structure = "Myelon", Type = "FreeText", Value1 = "schonen" },
                    new PrescriptionLimit { Structure = "SpinalCord", Type = "MaximumDose", Value1 = "45", Unit1 = "Gy" } });
                var form = new PrescriptionSupplementViewModel(PrescriptionGoalRows.Create(goals, Context()), null);
                TestAssert.Equal(1, form.Lines.Count, "Lines that were read and evaluated need no entry.");
                var line = form.Lines[0]; TestAssert.Equal("schonen", line.Wording); TestAssert.True(line.Structures.Contains("SpinalCord"));
                TestAssert.Equal(0, form.Entries().Count, "Untouched lines are not changed.");
                line.Text = "Dmean < 20 Gy"; line.Structure = "SpinalCord";
                TestAssert.True(line.Reading.Contains("Dmean") && line.Reading.Contains("20") && line.IsReady); TestAssert.Equal(1, form.Entries().Count);
                line.Text = "möglichst wenig"; TestAssert.True(!line.IsReady && line.Reading.Contains("Nicht eindeutig")); TestAssert.Equal(0, form.Entries().Count);
            }
        }

        public static void ReportGivesEclipseGoalsTheirOwnSection()
        {
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("en"))
            {
                var data = new ReviewSnapshotReportMapper().Map(SyntheticScenarioFactory.Create("mixed-review")); data.LanguageCode = "en";
                data.Sources.Add(new ReviewReportSourceRow { StableId = "source-eclipse-goals", SourceCode = "eclipse-clinical-goals", Status = ReviewStatusCodes.NotConfigured });
                foreach (string text in Texts(data))
                {
                    int own = text.IndexOf("Eclipse Clinical Goals"), note = text.IndexOf("No Eclipse Clinical Goals are assigned to this plan."), rest = text.IndexOf("Clinical goals | Prescription and configuration");
                    TestAssert.True(own >= 0 && note > own && rest > note, "The section stays and says that Eclipse holds no goals.");
                }
                data.PqmRows[0].StableId = "eclipse-goal-1"; data.PqmRows[0].SourceLabel = ReviewGoalPresentation.EclipseSourceLabel; data.Sources.Last().Status = ReviewStatusCodes.Available;
                data.GoalSelection.SetSource(ReviewGoalPresentation.ConfiguredKind, true);
                foreach (string text in Texts(data))
                    TestAssert.True(text.IndexOf("Clinical goals | Prescription and configuration") > text.IndexOf("taken unchanged from Eclipse"), "Eclipse goals first, everything else in its own section.");
            }
        }

        private static IEnumerable<string> Texts(ReviewReportDocument data)
        {
            yield return DdlWriter.WriteToString((Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data }));
            yield return WebUtility.HtmlDecode(new HtmlReviewReportRenderer().Render(data));
        }

        private static PrescriptionGoalContext Context()
        {
            return new PrescriptionGoalContext { PlanFractions = 30, PrescriptionFractions = 30, DoseValid = true, StructureOptions = new List<string> { "Lung_L", "SpinalCord" },
                ResolveStructure = name => name == "SpinalCord" ? name : null, Measure = (id, goal) => 41 };
        }
    }
}
