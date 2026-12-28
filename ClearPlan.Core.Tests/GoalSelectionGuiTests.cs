using System.IO;
using System.Linq;
using ClearPlan.Core.Review;
using ClearPlan.Core.Settings;
using ClearPlan.Core.Simulation;
using ClearPlan.Presentation.ViewModels;

namespace ClearPlan.Core.Tests
{
    /// <summary>Goal choice in the review workspace: three sources, single goals, several at once, filter and defaults.</summary>
    internal static class GoalSelectionGuiTests
    {
        public static void EverySourceHasASwitchAndACount()
        {
            var workspace = Create();
            TestAssert.Equal("eclipse,prescription,configured", string.Join(",", workspace.Goals.Sources.Select(source => source.Kind)));
            TestAssert.Equal("True,True,False", string.Join(",", workspace.Goals.Sources.Select(source => source.IsOn)));
            TestAssert.Equal("1,2", string.Join(",", workspace.Goals.Sources.Take(2).Select(source => source.Count)));
            int before = Shown(workspace);
            string summary = workspace.PqmSummary;
            workspace.Goals.Sources[1].IsOn = false;
            TestAssert.Equal(before - 2, Shown(workspace), "Switching the prescription off removes its goals from overview and report.");
            TestAssert.False(summary == workspace.PqmSummary);
            workspace.Goals.Sources[2].IsOn = true;
            TestAssert.True(workspace.IncludeConfiguredGoals && Shown(workspace) > before);
        }

        public static void SingleGoalsAreTakenAndIgnored()
        {
            var workspace = Create();
            var extra = Row(workspace, "rx-goal-a");
            TestAssert.True(extra.IsTaken);
            extra.IsTaken = false;
            TestAssert.Equal(ReviewGoalStates.Ignored, extra.State);
            TestAssert.Equal(2, Shown(workspace));
            TestAssert.True(All(workspace).Contains(extra), "An ignored goal stays in the list to be taken back.");
            extra.IsTaken = true;
            TestAssert.False(workspace.Goals.Selection.HasSingleDecisions, "Taking it back leaves no trace.");
            var configured = workspace.PqmRows.First(row => row.SourceKind == ReviewGoalPresentation.ConfiguredKind);
            TestAssert.False(configured.IsTaken);
            configured.IsTaken = true;
            TestAssert.Equal(4, Shown(workspace), "One goal of a switched-off source can be taken alone.");
            configured.IsTaken = false;
            TestAssert.Equal(ReviewGoalStates.SourceOff, configured.State);
        }

        public static void SeveralGoalsAtOnceWithReason()
        {
            var workspace = Create(); var goals = workspace.Goals;
            goals.Reason = "nicht relevant";
            goals.IgnoreSelectedCommand.Execute(new[] { Row(workspace, "rx-goal-a"), Row(workspace, "rx-goal-b") });
            TestAssert.Equal(1, Shown(workspace));
            TestAssert.Equal("nicht relevant", goals.Selection.Reason("rx-goal-a"));
            TestAssert.True(goals.SummaryText.Contains("2 ignoriert"), goals.SummaryText);
            goals.TakeSelectedCommand.Execute(new[] { Row(workspace, "rx-goal-a") });
            TestAssert.Equal(2, Shown(workspace));
            goals.ResetCommand.Execute(null);
            TestAssert.Equal(3, Shown(workspace));
            goals.OnlySelectedCommand.Execute(new[] { Row(workspace, "rx-goal-b") });
            TestAssert.Equal("rx-goal-b", string.Join(",", workspace.VisiblePqmRows.Cast<ReviewPqmRowViewModel>().Select(row => row.StableId)));
        }

        public static void UnmatchedOrgansAreIgnoredButTargetsStay()
        {
            var workspace = Create(snapshot =>
            {
                snapshot.PqmRows.First(row => row.StableId == "rx-goal-a").ResolvedStructureId = "";
                var target = snapshot.PqmRows.First(row => row.StableId == "rx-goal-b"); target.ResolvedStructureId = ""; target.TemplateStructure = "PTV_60";
            });
            workspace.HideUnmatched = false;
            workspace.Goals.IgnoreUnmatchedCommand.Execute(null);
            TestAssert.Equal(ReviewGoalStates.Ignored, Row(workspace, "rx-goal-a").State);
            TestAssert.Equal(ReviewGoalStates.Active, Row(workspace, "rx-goal-b").State, "A target without a match must stay visible.");
        }

        public static void SearchAndFilterOnlyNarrowTheList()
        {
            var workspace = Create(); int shown = Shown(workspace);
            workspace.Goals.Search = "rx organ";
            TestAssert.True(All(workspace).Length > 0 && All(workspace).All(row => row.TemplateStructure == "RX organ"));
            TestAssert.Equal(shown, Shown(workspace), "The search never changes overview, summary or report.");
            workspace.Goals.Search = "";
            Row(workspace, "rx-goal-a").IsTaken = false;
            workspace.Goals.Filter = workspace.Goals.Filters.First(filter => filter.Key == "ignored");
            TestAssert.Equal("rx-goal-a", string.Join(",", All(workspace).Select(row => row.StableId)));
        }

        public static void DefaultsKeepSourcesOnlyAndStateSurvivesRefresh()
        {
            string folder = Path.Combine(Path.GetTempPath(), "clearplan-goals-" + System.Guid.NewGuid().ToString("N"));
            var store = DisplayPreferences.Store; var current = DisplayPreferences.Current;
            try
            {
                DisplayPreferences.Store = new DisplayPreferencesStore(Path.Combine(folder, "global.json"), Path.Combine(folder, "user.json"));
                var workspace = Create();
                workspace.Goals.Sources[1].IsOn = false;
                Row(workspace, "eclipse-goal-1").IsTaken = false;
                TestAssert.True(workspace.Goals.SaveDefaults());
                string saved = File.ReadAllText(Path.Combine(folder, "user.json"));
                TestAssert.True(saved.Contains("\"prescription\": false"), saved);
                TestAssert.False(saved.Contains("eclipse-goal-1"), "Decisions about one plan are never stored.");
                TestAssert.False(Create().Goals.Sources[1].IsOn, "A new plan starts with the saved sources.");
                var refreshed = Create(); refreshed.RestorePresentationState(workspace);
                TestAssert.Equal(ReviewGoalStates.Ignored, Row(refreshed, "eclipse-goal-1").State);
            }
            finally { DisplayPreferences.Store = store; DisplayPreferences.Current = current; if (Directory.Exists(folder)) Directory.Delete(folder, true); }
        }

        public static void CouchShiftCardNamesDirectionAndHint()
        {
            var workspace = Create();
            TestAssert.True(workspace.CouchShift.Available);
            TestAssert.Equal(3, workspace.CouchShift.Isocenters[0].Moves.Count);
            TestAssert.True(workspace.CouchShift.Isocenters[0].Moves.All(move => move.Image != null && move.Text.Length > 0));
            var missing = Create(snapshot => snapshot.TreatmentSetup = null);
            TestAssert.False(missing.CouchShift.Available);
            TestAssert.True(missing.CouchShift.Message.Length > 0);
        }

        private static ReviewWorkspaceViewModel Create(System.Action<ReviewSnapshot> change = null)
        {
            var snapshot = SyntheticScenarioFactory.Create("mixed-review");
            snapshot.PqmRows.RemoveAll(row => ReviewGoalPresentation.SourceKind(row.SourceLabel, row.StableId) != ReviewGoalPresentation.ConfiguredKind);
            foreach (var row in snapshot.PqmRows) if (string.IsNullOrWhiteSpace(row.ResolvedStructureId)) row.ResolvedStructureId = "Matched";
            snapshot.PqmRows.Add(Goal("eclipse-goal-1", ReviewGoalPresentation.EclipseSourceLabel, "Eclipse organ", "Dmean"));
            snapshot.PqmRows.Add(Goal("rx-goal-a", ReviewGoalPresentation.PrescriptionSourceLabel, "RX organ", "Dmax"));
            snapshot.PqmRows.Add(Goal("rx-goal-b", ReviewGoalPresentation.PrescriptionSourceLabel, "RX organ", "V20Gy"));
            snapshot.TreatmentSetup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, new double[] { 0, 0, 0 },
                new[] { new CouchShiftField { Id = "A1", IsocenterMm = new double[] { 20, -10, 0 } } });
            if (change != null) change(snapshot);
            return new ReviewWorkspaceViewModel(snapshot);
        }

        private static ReviewPqmRow Goal(string id, string source, string structure, string objective)
        {
            return new ReviewPqmRow { StableId = id, SourceLabel = source, TemplateStructure = structure, ResolvedStructureId = structure, Objective = objective,
                Comparator = "<=", Goal = 20, AchievedValue = 10, Unit = objective[0] == 'V' ? "%" : "Gy", Status = ReviewStatusCodes.Pass, Severity = ReviewSeverityCodes.None };
        }

        private static ReviewPqmRowViewModel Row(ReviewWorkspaceViewModel workspace, string id) { return workspace.PqmRows.First(row => row.StableId == id); }
        private static int Shown(ReviewWorkspaceViewModel workspace) { return workspace.VisiblePqmRows.Cast<object>().Count(); }
        private static ReviewPqmRowViewModel[] All(ReviewWorkspaceViewModel workspace) { return workspace.Goals.View.Cast<ReviewPqmRowViewModel>().ToArray(); }
    }
}
