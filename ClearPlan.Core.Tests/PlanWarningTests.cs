using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using ClearPlan.Core.Simulation;
using ClearPlan.Presentation.ViewModels;
using ClearPlan.Reporting;
using ClearPlan.Reporting.MigraDoc;

namespace ClearPlan.Core.Tests
{
    /// <summary>Warnings Eclipse stores with the calculation of a plan: shown on their own, so that none is overlooked.</summary>
    internal static class PlanWarningTests
    {
        private static PlanWarningLog Log(string field, string category, params string[] lines) { return new PlanWarningLog { FieldId = field, Category = category, Lines = lines }; }

        public static void OnlyWarningsAndErrorsAreTaken()
        {
            var rows = PlanWarnings.Rows(new[] { Log("1.1", "Dose", "Information: Grid 2.5 mm", "Warning: Field exits the body.", "WARNUNG: Kurve nicht kalibriert.", "Error: Dose failed.", "FEHLER: Abbruch.", "Fluence is ok", "Information: Warning: level off", null) });
            TestAssert.Equal("Field exits the body.|Kurve nicht kalibriert.|Dose failed.|Abbruch.", string.Join("|", rows.Select(row => row.Message)));
            TestAssert.Equal("Minor,Minor,Major,Major", string.Join(",", rows.Select(row => ReviewGrade.Of(row.Status, row.Severity))), "Errors weigh more than warnings.");
            TestAssert.True(rows.All(row => PlanWarnings.Is(row.Category) && row.CheckId == "ECLIPSE-DOSE"), "One lasting identifier per kind of calculation.");
            TestAssert.Equal(4, rows.Select(row => row.CheckCode).Distinct().Count());
        }

        public static void TheSameMessageIsListedOnceWithItsFields()
        {
            var rows = PlanWarnings.Rows(new[] { Log("1.1", "Dose", "Warning: A", "Warning: A"), Log("1.2", "Dose", "Warning: A", "Warning: B"), Log("1.3", "Optimization", "Warning: A") });
            TestAssert.Equal("A:1.1, 1.2|B:1.2|A:1.3", string.Join("|", rows.Select(row => row.Message + ":" + row.ObservedValue)));
            TestAssert.Equal("ECLIPSE-OPTIMIZATION", rows[2].CheckId);
            using (ReviewLanguage.Scope("de")) TestAssert.Equal("Dosisberechnung,Optimierung,Freigabeprüfung", string.Join(",", new[] { "ECLIPSE-DOSE", "ECLIPSE-OPTIMIZATION", "ECLIPSE-WARNING" }.Select(PlanWarnings.Origin)));
        }

        public static void MissingLogsAreNotReportedAsNoWarnings()
        {
            TestAssert.Equal("available", PlanWarnings.Source(3, 3).Status);
            TestAssert.Equal("not-evaluated", PlanWarnings.Source(2, 3).Status, "Some fields have no stored log.");
            TestAssert.Equal("not-configured", PlanWarnings.Source(0, 3).Status);
            TestAssert.Equal("unavailable", PlanWarnings.Source(null, 3).Status);
            using (ReviewLanguage.Scope("en"))
            {
                TestAssert.True(PlanWarnings.StateText(0, "available").StartsWith("No warnings", StringComparison.Ordinal));
                foreach (string status in new[] { "not-configured", "unavailable" }) TestAssert.False(PlanWarnings.StateText(0, status).Contains("No warnings"));
                TestAssert.True(PlanWarnings.StateText(0, "not-evaluated").Contains("not stored a log for every field"));
                TestAssert.True(PlanWarnings.StateText(0, null) == null && PlanWarnings.StateText(2, "available") == null);
            }
        }

        private static ReviewSnapshot Snapshot(string status, params PlanWarningLog[] logs)
        {
            var snapshot = SyntheticGoalSourceScenario.Create();
            snapshot.PlanCheckRows.RemoveAll(row => PlanWarnings.Is(row.Category)); snapshot.Sources.RemoveAll(row => row.StableId == PlanWarnings.SourceStableId);
            snapshot.PlanCheckRows.AddRange(PlanWarnings.Rows(logs));
            if (status != null) { var source = PlanWarnings.Source(1, 1); source.Status = status; snapshot.Sources.Add(source); }
            return snapshot;
        }

        private static string Ddl(ReviewReportDocument data)
        {
            return MigraDoc.DocumentObjectModel.IO.DdlWriter.WriteToString((MigraDoc.DocumentObjectModel.Document)typeof(ReportPdf)
                .GetMethod("CreateReviewReport", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data }));
        }

        public static void ReportHasItsOwnSectionBeforeThePlanChecks()
        {
            var data = new ReviewSnapshotReportMapper().Map(Snapshot("available", Log("1.1", "Dose", "Warning: Synthetic warning text"))); data.LanguageCode = "en";
            string html = new HtmlReviewReportRenderer().Render(data), pdf = Ddl(data);
            int section = html.IndexOf("id=\"warnings\"", StringComparison.Ordinal), checks = html.IndexOf("id=\"checks\"", StringComparison.Ordinal);
            TestAssert.True(section > 0 && section < checks);
            TestAssert.True(html.IndexOf("Synthetic warning text", StringComparison.Ordinal) > section && html.LastIndexOf("Synthetic warning text", StringComparison.Ordinal) < checks, "A warning is listed in its own section only.");
            TestAssert.True(pdf.Contains("Eclipse warnings") && pdf.Contains("Synthetic warning text"));
            TestAssert.True(pdf.IndexOf("Eclipse warnings:", StringComparison.Ordinal) > 0 && pdf.IndexOf("Eclipse warnings:", StringComparison.Ordinal) < pdf.IndexOf("Synthetic warning text", StringComparison.Ordinal), "The first page names the number.");
            data.LanguageCode = "de"; TestAssert.True(new HtmlReviewReportRenderer().Render(data).Contains("Warnungen aus Eclipse"));
        }

        public static void ReportSaysWhenThereIsNoWarningOrNoLog()
        {
            Func<string, string> html = status => { var data = new ReviewSnapshotReportMapper().Map(Snapshot(status)); data.LanguageCode = "en"; return new HtmlReviewReportRenderer().Render(data); };
            TestAssert.True(html("available").Contains("No warnings")); TestAssert.False(html("unavailable").Contains("No warnings"));
            TestAssert.True(html("unavailable").Contains("could not be read")); TestAssert.False(html(null).Contains("id=\"warnings\""), "Older data say nothing about warnings.");
        }

        public static void ReviewShowsThemApartFromThePlanChecks()
        {
            using (ReviewLanguage.Scope("en"))
            {
                var snapshot = Snapshot("available", Log("1.1", "Dose", "Warning: A", "Error: B")); int all = snapshot.PlanCheckRows.Count;
                var workspace = new ReviewWorkspaceViewModel(snapshot);
                TestAssert.Equal(2, workspace.WarningRows.Count); TestAssert.Equal(all - 2, workspace.PlanCheckRows.Count); TestAssert.Equal("2", workspace.WarningNavCount);
                TestAssert.Equal("Dose calculation", workspace.WarningRows[0].OriginText); TestAssert.Equal("1.1", workspace.WarningRows[0].ObservedValue);
                TestAssert.True(workspace.ReviewFailCount >= 1, "An error from Eclipse counts on the overview.");
                TestAssert.True(new ReviewWorkspaceViewModel(Snapshot("not-configured")).WarningSourceText.Contains("no calculation log"));
            }
        }

        public static void SumListsThemInThePlanChaptersOnly()
        {
            Func<ReviewReportDocument> map = () => new ReviewSnapshotReportMapper().Map(Snapshot(null, Log("1.1", "Dose", "Warning: A")));
            var sum = map(); PlanSumReportComposer.Compose(sum, new List<ReviewReportDocument> { map() }, new PlanSumScope());
            TestAssert.False(sum.PlanCheckRows.Any(row => PlanWarnings.Is(row.Category)));
            sum = map(); PlanSumReportComposer.Compose(sum, new List<ReviewReportDocument> { PlanSumReportComposer.UnavailableChapter(sum, "P2") }, new PlanSumScope());
            TestAssert.True(sum.PlanCheckRows.Any(row => PlanWarnings.Is(row.Category)), "Without its chapter the warning stays at the front.");
        }

        public static void EclipseReaderIsReadOnlyAndFeedsReportAndReview()
        {
            string reader = System.IO.File.ReadAllText(System.IO.Path.Combine("ClearPlan.Script", "Review", "EsapiPlanWarnings.cs"));
            TestAssert.True(reader.Contains("CalculationLogs") && reader.Contains("MessageLines"));
            TestAssert.False(reader.Contains("BeginModifications") || reader.Contains("ApprovalStatus"), "Approved plans are read as well.");
            TestAssert.True(System.IO.File.ReadAllText(System.IO.Path.Combine("ClearPlan.Script", "Review", "EsapiReviewSnapshotBuilder.cs")).Contains("EsapiPlanWarnings.Read("));
        }
    }
}
