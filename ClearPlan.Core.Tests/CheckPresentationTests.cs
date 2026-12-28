using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Text.RegularExpressions;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using ClearPlan.Core.ReviewLog;
using ClearPlan.Core.Simulation;
using ClearPlan.Presentation.ViewModels;
using ClearPlan.Reporting;
using ClearPlan.Reporting.MigraDoc;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.IO;

namespace ClearPlan.Core.Tests
{
    /// <summary>PlanCheck findings: Minor/Major as priority, one lasting identifier per check, readable messages.</summary>
    internal static class CheckPresentationTests
    {
        public static void GradeIsMinorMajorOrNothing()
        {
            TestAssert.Equal("Minor", ReviewGrade.Of("variation", "warning")); TestAssert.Equal("Major", ReviewGrade.Of("fail", "error"));
            TestAssert.Equal("Minor", ReviewGrade.Of("fail", "warning")); TestAssert.Equal("Major", ReviewGrade.Of("failed", null)); TestAssert.Equal("Minor", ReviewGrade.Of("warning", ""));
            foreach (string open in new[] { "pass", "info", "not-evaluated", "unavailable", null }) TestAssert.Equal(null, ReviewGrade.Of(open, "warning"), "No deviation, no grade: " + open);
        }

        public static void ReportShowsPriorityAndIdentifierWithoutCategory()
        {
            var data = new ReviewReportDocument { LanguageCode = "en", ActivePlanKey = "K", ModeLabel = "TEST", Watermark = "TEST" };
            data.Plans.Add(new ReviewReportPlanRow { PlanKey = "K", DisplayLabel = "DEMO" });
            data.PlanCheckRows.Add(new ReviewReportCheckRow { CheckCode = "plan-010", CheckId = "PLAN-010", Category = "Default", Status = "pass", Severity = "none", Message = "First" });
            data.PlanCheckRows.Add(new ReviewReportCheckRow { CheckCode = "plan-020-2", CheckId = "PLAN-020", Category = "Default", Status = "variation", Severity = "warning", Message = "Second" });
            data.PlanCheckRows.Add(new ReviewReportCheckRow { CheckCode = "plan-001", CheckId = "PLAN-001", Category = "Default", Status = "fail", Severity = "error", Message = "Third" });
            data.PqmRows.Add(new ReviewReportPqmRow { TemplateStructure = "PTV", ResolvedStructureId = "PTV", Objective = "D98%", Comparator = ">", Goal = 95, AchievedValue = 90, Unit = "%", Status = "fail", Severity = "error", Priority = "P1" });
            string html = WebUtility.HtmlDecode(new HtmlReviewReportRenderer().Render(data));
            string checks = html.Substring(html.IndexOf("<section id=\"checks\"", StringComparison.Ordinal)); checks = checks.Substring(0, checks.IndexOf("</section>", StringComparison.Ordinal));
            TestAssert.Equal("Prio.|Message|Status|Check ID", string.Join("|", Regex.Matches(checks, "<th scope=\"col\">(.*?)</th>").Cast<Match>().Select(match => match.Groups[1].Value)));
            TestAssert.True(checks.IndexOf("Third", StringComparison.Ordinal) < checks.IndexOf("Second", StringComparison.Ordinal) && checks.IndexOf("Second", StringComparison.Ordinal) < checks.IndexOf("First", StringComparison.Ordinal), "Major first, then minor.");
            TestAssert.True(checks.Contains("<td>Major</td>") && checks.Contains("<td>Minor</td>") && checks.Contains("<td>PLAN-020</td>") && !checks.Contains("plan-020-2") && !checks.Contains("Default"));
            string goals = html.Substring(html.IndexOf("<section id=\"goals\"", StringComparison.Ordinal)); goals = goals.Substring(0, goals.IndexOf("</section>", StringComparison.Ordinal));
            TestAssert.True(!goals.Contains("Major") && !goals.Contains("Goal prio") && goals.Contains("<td>P1</td>") && Regex.Matches(goals, ">Prio\\.<").Count == 1);
            string pdf = DdlWriter.WriteToString((Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data }));
            TestAssert.True(pdf.Contains("Major") && pdf.Contains("Minor") && pdf.Contains("PLAN-020") && !pdf.Contains("plan-020-2") && !pdf.Contains("Category") && !pdf.Contains("(major)"));
        }

        public static void LogCountsRepeatedFindingsUnderOneIdentifier()
        {
            var snapshot = SyntheticScenarioFactory.Create("baseline-pass"); snapshot.PlanCheckRows.Clear();
            snapshot.PlanCheckRows.Add(new ReviewCheckRow { CheckCode = "plan-020", CheckId = "PLAN-020", Status = "variation", Unit = "text" });
            snapshot.PlanCheckRows.Add(new ReviewCheckRow { CheckCode = "plan-020-2", CheckId = "PLAN-020", Status = "variation", Unit = "text" });
            snapshot.PlanCheckRows.Add(new ReviewCheckRow { CheckCode = "user-origin", Status = "pass", Unit = "text" });
            var record = ReviewLogRecordBuilder.Build(snapshot, new ReviewLogContext { Mode = ReviewLogModes.Live, ReviewId = Guid.NewGuid() },
                new ReviewLogPseudonymizer(Enumerable.Range(1, 32).Select(i => (byte)i).ToArray(), false), new ReviewLogOptions());
            TestAssert.Equal("PLAN-020,PLAN-020,user-origin", string.Join(",", record.Rows[ReviewLogSchema.CheckFindingTable].Select(row => row[2])));
        }

        public static void ReferencePointHasOneIdentifierAndAReadableText()
        {
            TestAssert.Equal("Primary reference point PTV: total dose limit 50 Gy, per session 2 Gy.", PlanCheckText.ReferencePoint("[PRIMARY] PTV (Plan1)", 50, 2, false));
            TestAssert.Equal("Reference point Cord, plan Plan1.", PlanCheckText.ReferencePoint("Cord (Plan1)", double.NaN, 0, true));
            string before = ReviewLanguage.Code;
            try
            {
                ReviewLanguage.Code = "de";
                TestAssert.Equal("Primärer Referenzpunkt PTV: Gesamtdosisgrenze 50 Gy, je Sitzung 2 Gy.", ReviewLanguage.Text("Primary reference point PTV: total dose limit 50 Gy, per session 2 Gy."));
                TestAssert.Equal("Referenzpunkt Cord, Plan Plan1.", ReviewLanguage.Text("Reference point Cord, plan Plan1."));
                TestAssert.Equal("Plan 'A' hat kein zugeordnetes Zielvolumen.", ReviewLanguage.Text("Plan 'A' has no target volume assigned."));
                TestAssert.Equal("Free text of a plan.", ReviewLanguage.Text("Free text of a plan."), "Unknown text stays as it is.");
                foreach (Match message in Regex.Matches(File.ReadAllText(Path.Combine("ClearPlan.Script", "Calculators", "ErrorCalculator.cs")), "AddNewRow\\(\\s*(?:string\\.Format\\(\\s*)?((?:\"[^\"]*\"|planSetup\\.Id|planSetup\\.TargetVolumeID|\\s*\\+\\s*)+)"))
                {
                    string text = Regex.Replace(string.Concat(Regex.Matches(message.Groups[1].Value, "\"([^\"]*)\"|planSetup\\.\\w+").Cast<Match>().Select(part => part.Value[0] == '"' ? part.Groups[1].Value : "X1")), "\\{[01](:[^}]*)?\\}", "2.5").Replace("{2}", "X1").Replace("{2:0.##}", "3");
                    if (text.Length == 0 || text.StartsWith("ClearPlan could", StringComparison.Ordinal) || text.StartsWith("PlanSum contains", StringComparison.Ordinal)) continue;
                    TestAssert.False(ReviewLanguage.Text(text) == text, "No German text for: " + text);
                }
                ReviewLanguage.Code = "en"; TestAssert.Equal("Plan 'A' has no target volume assigned.", ReviewLanguage.Text("Plan 'A' has no target volume assigned."));
            }
            finally { ReviewLanguage.Code = before; }
        }

        public static void EclipsePreApprovalCheckIsOnlyAskedBeforeApproval()
        {
            foreach (string open in new[] { "UnApproved", "Reviewed" }) TestAssert.True(NativeValidationPolicy.Applies(open), open);
            foreach (string done in new[] { "PlanningApproved", "TreatmentApproved", "Completed", "CompletedEarly", "ExternallyApproved", "Retired", "Rejected", "Unknown", null }) TestAssert.False(NativeValidationPolicy.Applies(done), done);
            string source = File.ReadAllText(Path.Combine("ClearPlan.Script", "Review", "EsapiWarningsBuilder.cs"));
            TestAssert.True(source.IndexOf("NativeValidationPolicy.Applies", StringComparison.Ordinal) > 0 && source.IndexOf("NativeValidationPolicy.Applies", StringComparison.Ordinal) < source.IndexOf("IsValidForPlanApproval(out", StringComparison.Ordinal));
        }

        public static void GuiShowsTheSamePriorityAndIdentifier()
        {
            var row = new ReviewCheckRowViewModel(new ReviewCheckRow { CheckCode = "plan-020-2", CheckId = "PLAN-020", Status = "variation", Severity = "warning", Message = "Text" });
            TestAssert.Equal("Minor", row.GradeText); TestAssert.Equal("PLAN-020", row.CheckId);
            TestAssert.Equal("–", new ReviewCheckRowViewModel(new ReviewCheckRow { CheckCode = "a", Status = "pass", Severity = "none" }).GradeText);
            string xaml = File.ReadAllText(Path.Combine("ClearPlan.Presentation", "Views", "ReviewWorkspaceView.xaml"));
            TestAssert.False(xaml.Contains("'Kategorie'") || xaml.Contains("'Schweregrad'")); TestAssert.True(xaml.Contains("{Binding GradeText}") && xaml.Contains("{Binding CheckId}"));
        }

        public static void EvaluationLogIsConfiguredAndShownInTheSettings()
        {
            string view = File.ReadAllText(Path.Combine("ClearPlan.Script", "Views", "SettingsView.xaml")), model = File.ReadAllText(Path.Combine("ClearPlan.Script", "ViewModels", "SettingsViewModel.cs"));
            foreach (string name in new[] { "ReviewLogEnabled", "ReviewLogDirectory", "ReviewLogKeyFile", "ReviewLogMessages", "ReviewLogLocation" }) TestAssert.True(view.Contains("{Binding " + name) && model.Contains(name), name);
            TestAssert.True(model.Contains("settings.ReviewLog.Enabled = ReviewLogEnabled") && model.Contains("settings.Paths.ReviewLogDirectory = ReviewLogDirectory"));
            string ini = File.ReadAllText(Path.Combine("ClearPlan.Script", "Distribution", "settings.ini")); TestAssert.True(ini.Contains("ReviewLogDirectory"));
        }
    }
}
