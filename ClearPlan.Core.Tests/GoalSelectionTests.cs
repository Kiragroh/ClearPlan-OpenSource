using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;
using Newtonsoft.Json;

namespace ClearPlan.Core.Tests
{
    /// <summary>Choice of clinical goals from Eclipse, the prescription and the configuration: per source and per goal.</summary>
    internal static class GoalSelectionTests
    {
        public static void AutomaticRuleKeepsKnownDefaults()
        {
            var rows = Rows();
            var states = States(rows, new ReviewGoalSelection());
            TestAssert.Equal("active", states["eclipse-goal-1"]);
            TestAssert.Equal("active", states["rx-goal-extra"], "Additional prescription limits are shown automatically.");
            TestAssert.Equal("duplicate", states["rx-goal-same"], "A limit Eclipse already checks is only counted.");
            TestAssert.Equal("source-off", states["refdb-1"], "RefDB stays a substitute while Eclipse goals exist.");
            rows.RemoveAll(row => row.StableId.StartsWith("eclipse-goal-"));
            states = States(rows, new ReviewGoalSelection());
            TestAssert.Equal("active", states["refdb-1"]); TestAssert.Equal("active", states["rx-goal-same"]);
        }

        public static void EachSourceCanBeSwitched()
        {
            var selection = new ReviewGoalSelection();
            selection.SetSource(ReviewGoalPresentation.EclipseKind, false);
            selection.SetSource(ReviewGoalPresentation.PrescriptionKind, true);
            selection.SetSource(ReviewGoalPresentation.ConfiguredKind, true);
            var states = States(Rows(), selection);
            TestAssert.Equal("source-off", states["eclipse-goal-1"]); TestAssert.Equal("active", states["refdb-1"]);
            TestAssert.Equal("active", states["rx-goal-same"], "Without the Eclipse source the prescription limit is no duplicate.");
            selection.SetSource(ReviewGoalPresentation.PrescriptionKind, false);
            TestAssert.Equal("source-off", States(Rows(), selection)["rx-goal-extra"]);
            selection.Reset();
            TestAssert.Equal("active", States(Rows(), selection)["eclipse-goal-1"]);
        }

        public static void SingleGoalsCanBeTakenOrIgnored()
        {
            var selection = new ReviewGoalSelection();
            selection.Ignore("eclipse-goal-1", "klinisch nicht relevant");
            selection.Include("refdb-1"); selection.Include("rx-goal-same");
            var states = States(Rows(), selection);
            TestAssert.Equal("ignored", states["eclipse-goal-1"]);
            TestAssert.Equal("active", states["refdb-1"], "One goal of a switched-off source.");
            TestAssert.Equal("active", states["rx-goal-same"]);
            TestAssert.Equal("klinisch nicht relevant", selection.Reason("eclipse-goal-1"));
            selection.Clear("eclipse-goal-1");
            TestAssert.Equal("active", States(Rows(), selection)["eclipse-goal-1"]); TestAssert.Equal(null, selection.Reason("eclipse-goal-1"));
        }

        public static void DuplicatesNeedSameStructureMetricAndLimit()
        {
            var rows = Rows();
            var same = rows.Single(row => row.StableId == "rx-goal-same");
            same.Goal = 31; TestAssert.Equal("active", States(rows, new ReviewGoalSelection())["rx-goal-same"], "A different limit is shown.");
            same.Goal = 35; TestAssert.Equal("duplicate", States(rows, new ReviewGoalSelection())["rx-goal-same"], "The tolerated value counts as covered.");
            same.Goal = 30; same.ResolvedStructureId = "Lung_R"; TestAssert.Equal("active", States(rows, new ReviewGoalSelection())["rx-goal-same"]);
            same.ResolvedStructureId = "Lung_L"; same.Comparator = ">="; TestAssert.Equal("active", States(rows, new ReviewGoalSelection())["rx-goal-same"]);
            same.Comparator = "<"; TestAssert.Equal("duplicate", States(rows, new ReviewGoalSelection())["rx-goal-same"]);
            TestAssert.Equal("active", States(rows, new ReviewGoalSelection { ShowDuplicates = true })["rx-goal-same"]);
        }

        public static void PercentAndGrayCompareOnlyOnTheSameDose()
        {
            var eclipse = Row("eclipse-goal-1", "PTV", "D 95.0 %", ">=", 57, "Gy");
            var prescription = Row("rx-goal-1", "PTV", "D95%", ">=", 95, "%"); prescription.ReferenceDoseGy = 60;
            var rows = new List<ReviewPqmRow> { eclipse, prescription };
            TestAssert.Equal("duplicate", States(rows, new ReviewGoalSelection())["rx-goal-1"]);
            prescription.ReferenceDoseGy = 50;
            TestAssert.Equal("active", States(rows, new ReviewGoalSelection())["rx-goal-1"]);
            eclipse.Goal = 95; eclipse.Unit = "%";
            TestAssert.Equal("active", States(rows, new ReviewGoalSelection())["rx-goal-1"], "Percent of the plan dose is not percent of another target dose.");
            TestAssert.Equal("duplicate", States(rows, new ReviewGoalSelection(), 50)["rx-goal-1"]);
        }

        public static void NothingIgnoredIsSilentlyDropped()
        {
            var selection = new ReviewGoalSelection(); selection.Ignore("eclipse-goal-1", "Grund A");
            var summary = ReviewGoalSelector.Summarize(Rows(), selection, null);
            TestAssert.Equal(1, summary.Ignored.Count); TestAssert.Equal("eclipse-goal-1", summary.Ignored[0].StableId);
            TestAssert.Equal(1, summary.DuplicateCount); TestAssert.Equal(1, summary.SourceOffCount);
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("de"))
            {
                string text = summary.Disclosure();
                TestAssert.True(text.Contains("1 Ziel von Hand ignoriert") && text.Contains("Lung_L") && text.Contains("Grund A"), text);
                TestAssert.True(text.Contains("nicht als bestanden"), text);
            }
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("en"))
                TestAssert.True(summary.Disclosure().Contains("1 goal ignored by hand"), summary.Disclosure());
            TestAssert.Equal(string.Empty, ReviewGoalSelector.Summarize(Rows(), new ReviewGoalSelection(), null).IgnoredText());
        }

        public static void SelectionCopiesAndStoresOnlySourceDefaults()
        {
            var selection = new ReviewGoalSelection { ShowDuplicates = true };
            selection.SetSource(ReviewGoalPresentation.PrescriptionKind, false); selection.Ignore("a", "x");
            var copy = selection.Clone(); copy.Clear("a"); copy.SetSource(ReviewGoalPresentation.PrescriptionKind, true);
            TestAssert.Equal(false, selection.Source(ReviewGoalPresentation.PrescriptionKind)); TestAssert.True(selection.IsIgnored("a"));
            var stored = JsonConvert.DeserializeObject<ReviewGoalSourceDefaults>(JsonConvert.SerializeObject(selection.ToDefaults()));
            var restored = new ReviewGoalSelection(stored);
            TestAssert.Equal(false, restored.Source(ReviewGoalPresentation.PrescriptionKind)); TestAssert.True(restored.ShowDuplicates);
            TestAssert.False(restored.IsIgnored("a"), "Single decisions belong to one plan and are never saved as a default.");
        }

        private static List<ReviewPqmRow> Rows()
        {
            var eclipse = Row("eclipse-goal-1", "Lung_L", "V 20.00 Gy", "<=", 30, "%"); eclipse.Variation = 35;
            return new List<ReviewPqmRow> { eclipse, Row("rx-goal-same", "Lung_L", "V20Gy", "<=", 30, "%"),
                Row("rx-goal-extra", "Heart", "Dmean", "<=", 5, "Gy"), Row("refdb-1", "Cord", "Max[Gy]", "<=", 45, "Gy") };
        }
        private static ReviewPqmRow Row(string id, string structure, string objective, string comparator, double goal, string unit)
        {
            return new ReviewPqmRow { StableId = id, ResolvedStructureId = structure, TemplateStructure = structure, Objective = objective, Comparator = comparator,
                Goal = goal, Unit = unit, Status = "pass", Severity = "none", SourceLabel = id.StartsWith("eclipse") ? ReviewGoalPresentation.EclipseSourceLabel :
                id.StartsWith("rx") ? ReviewGoalPresentation.PrescriptionSourceLabel : "RefDB" };
        }
        private static Dictionary<string, string> States(List<ReviewPqmRow> rows, ReviewGoalSelection selection, double? planDose = null)
        { return ReviewGoalSelector.Evaluate(rows, selection, planDose).ToDictionary(pair => pair.Key, pair => pair.Value); }
    }
}
