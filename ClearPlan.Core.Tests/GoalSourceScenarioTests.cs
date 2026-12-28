using System.Linq;
using ClearPlan.Core.Review;
using ClearPlan.Core.Simulation;

namespace ClearPlan.Core.Tests
{
    /// <summary>The public demonstration of goals from three sources uses the same rules as the clinical path.</summary>
    internal static class GoalSourceScenarioTests
    {
        public static void IsValidAndShowsEverySource()
        {
            var snapshot = SyntheticGoalSourceScenario.Create();
            var result = ReviewSnapshotValidator.ValidateForSimulator(snapshot);
            TestAssert.True(result.IsValid, string.Join("; ", result.Issues.Select(issue => issue.Code + " " + issue.Path)));
            var kinds = snapshot.PqmRows.Select(row => ReviewGoalPresentation.SourceKind(row.SourceLabel, row.StableId)).Distinct().OrderBy(kind => kind);
            TestAssert.Equal("configured,eclipse,prescription", string.Join(",", kinds));
            var coverage = snapshot.PqmRows.Single(row => row.TemplateCode == "RX-1");
            TestAssert.Equal("D98%", coverage.Objective); TestAssert.Equal(ReviewStatusCodes.Pass, coverage.Status);
            var parotid = snapshot.PqmRows.Single(row => row.StableId.StartsWith("rx-goal-") && row.TemplateStructure == "Parotid_R");
            TestAssert.Equal<double?>(20, parotid.Goal); TestAssert.Equal<double?>(26, parotid.Variation, "opt. and max. become goal and variation.");
            TestAssert.Equal(ReviewStatusCodes.NotEvaluated, snapshot.PqmRows.Single(row => row.TemplateStructure == "Larynx").Status, "A missing structure is never a pass.");
            var states = ReviewGoalSelector.Evaluate(snapshot.PqmRows, new ReviewGoalSelection(), 60);
            TestAssert.True(states.Values.Contains(ReviewGoalStates.Duplicate), "The cord limit is already an Eclipse goal.");
            TestAssert.Equal("-2,-3,5", string.Join(",", new[] { snapshot.TreatmentSetup.Shifts[0].LateralCm, snapshot.TreatmentSetup.Shifts[0].LongitudinalCm, snapshot.TreatmentSetup.Shifts[0].VerticalCm.Value * -1 }.Select(value => ((int)value.Value).ToString())));
        }
    }
}
