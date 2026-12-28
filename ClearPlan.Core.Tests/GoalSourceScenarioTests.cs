using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using ClearPlan.Core.Simulation;
using ClearPlan.Reporting;
using ClearPlan.Reporting.MigraDoc;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.IO;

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

        private static readonly Regex German = new Regex(@"\b(nicht|wird|ist|und|oder|der|die|das|mit|keine?|Vorgabe|Verschreibung|Benutzerursprung|Lagerung|Ziele?|des Plans|Fehler|Warnung|Hinweis|Szenario|Kriterien|zugeordnete)\b|[äöüß]", RegexOptions.IgnoreCase);

        public static void ReportHasOneLanguage()
        {
            foreach (string language in new[] { "en", "de" })
            {
                var data = new ReviewSnapshotReportMapper().Map(SyntheticGoalSourceScenario.Create()); data.LanguageCode = language;
                var document = (Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data });
                string html = Regex.Replace(new HtmlReviewReportRenderer().Render(data), @"<(style|script|svg)\b.*?</\1>|<[^>]+>", " ", RegexOptions.Singleline);
                foreach (string text in new[] { Regex.Replace(DdlWriter.WriteToString(document), @"[A-Za-z0-9+/=]{60,}", " "), System.Net.WebUtility.HtmlDecode(html) })
                {
                    if (language == "en") { Match found = German.Match(text); TestAssert.False(found.Success, "German text in the English report: " + Around(text, found)); }
                    else TestAssert.False(text.Contains("Not assessed as passed") || text.Contains("goal hidden"), "English note in the German report.");
                }
            }
        }

        public static void EverySetupAndPrescriptionMessageIsTranslated()
        {
            var messages = new List<string>();
            var field = new[] { new CouchShiftField { Id = "1", IsocenterMm = new double[] { 1, 2, 3 } } };
            foreach (var setup in new[]
            {
                CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", false, null, field), CouchShiftCalculator.Build("Sitting", "HeadFirstSupine", true, new double[] { 1, 1, 1 }, field),
                CouchShiftCalculator.Build("HeadFirstSupine", "FeetFirstSupine", true, new double[] { 0, 0, 0 }, new CouchShiftField[0]), CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, null, field),
                CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, new double[] { 1, 1, 1 }, field)
            }) { messages.Add(setup.Reason); messages.AddRange(CouchShiftCalculator.Checks(setup).Select(row => row.Message)); }
            using (ReviewLanguage.Scope("en"))
                foreach (string message in messages.Where(item => item != null).Distinct())
                    TestAssert.False(German.IsMatch(ReviewLanguage.Text(message)), "Not translated: " + message);
        }

        /// <summary>Every page of the workspace, as shown in the documentation, uses one language.</summary>
        public static void EnglishWorkspaceShowsNoGermanText()
        {
            string original = ReviewLanguage.Code; var found = new List<string>();
            try
            {
                ReviewLanguage.Code = "en";
                var view = new ClearPlan.Presentation.Views.ReviewWorkspaceView { DataContext = new ClearPlan.Presentation.ViewModels.ReviewWorkspaceViewModel(SyntheticGoalSourceScenario.Create()) };
                var tabs = (System.Windows.Controls.TabControl)view.FindName("WorkspaceNavigation");
                foreach (var tab in tabs.Items.OfType<System.Windows.Controls.TabItem>().Where(item => item.IsEnabled && item.Name != "CollisionTab"))
                {
                    tabs.SelectedItem = tab;
                    view.Measure(new System.Windows.Size(1500, 2600)); view.Arrange(new System.Windows.Rect(0, 0, 1500, 2600)); view.UpdateLayout();
                    var pending = new Queue<System.Windows.DependencyObject>(); pending.Enqueue(view);
                    while (pending.Count > 0)
                    {
                        var item = pending.Dequeue(); var block = item as System.Windows.Controls.TextBlock;
                        if (block != null && German.IsMatch(block.Text ?? "")) found.Add(tab.Name + ": " + block.Text);
                        for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(item); i++) pending.Enqueue(System.Windows.Media.VisualTreeHelper.GetChild(item, i));
                    }
                }
            }
            finally { ReviewLanguage.Code = original; }
            TestAssert.Equal("", string.Join(" | ", found.Distinct()));
        }

        private static string Around(string text, Match found)
        { return found.Success ? text.Substring(Math.Max(0, found.Index - 60), Math.Min(140, text.Length - Math.Max(0, found.Index - 60))) : string.Empty; }
    }
}
