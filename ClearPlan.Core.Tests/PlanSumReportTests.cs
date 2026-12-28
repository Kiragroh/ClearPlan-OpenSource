using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Text.RegularExpressions;
using ClearPlan.Core.Localization;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Core.Simulation;
using ClearPlan.Reporting;
using ClearPlan.Reporting.MigraDoc;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.IO;

namespace ClearPlan.Core.Tests
{
    internal static class PlanSumReportTests
    {
        // Scope: when may dose goals be read on the summed dose?
        public static void SequentialBoostAllowsSummedGoals()
        {
            var scope = PlanSumScope.Evaluate(new[] { Component("Base", 50, 2, 51), Component("Boost", 16, 2, 16.2) });
            TestAssert.True(scope.SummedGoalsApplicable);
            TestAssert.Equal(66.0, scope.TotalPrescriptionGy.Value);
            TestAssert.False(scope.MixedFractionation);
            TestAssert.True(scope.ReasonText() == null);
        }

        public static void SeparateSitesWithholdSummedGoals()
        {
            // Two lesions in one CT: the summed maximum lies in one of them, the other plan contributes little there.
            var scope = PlanSumScope.Evaluate(new[] { Component("Lesion A", 50, 5, 55), Component("Lesion B", 50, 5, 1.5) });
            TestAssert.False(scope.SummedGoalsApplicable);
            TestAssert.False(scope.TotalPrescriptionGy.HasValue, "Prescriptions of separate sites must not be added.");
            using (ReviewLanguage.Scope("en")) TestAssert.True(scope.ReasonText().Contains("Lesion B") && scope.ReasonText().Contains("same region"));
        }

        public static void UncertainSumsWithholdSummedGoals()
        {
            var cases = new Dictionary<string, Action<PlanSumComponent>> {
                { "valid dose", c => c.HasValidDose = false }, { "subtract", c => c.Added = false },
                { "weight", c => c.Weight = 0.5 }, { "weight unknown", c => c.Weight = null },
                { "structure set", c => c.SameStructureSet = false }, { "no prescription", c => c.PrescriptionGy = null },
                { "no dose at maximum", c => c.DoseAtSumMaximumGy = null }, { "nan", c => c.DoseAtSumMaximumGy = double.NaN } };
            foreach (var item in cases)
            {
                var boost = Component("Boost", 16, 2, 16.2);
                item.Value(boost);
                var scope = PlanSumScope.Evaluate(new[] { Component("Base", 50, 2, 51), boost });
                TestAssert.False(scope.SummedGoalsApplicable, item.Key);
                TestAssert.True(!string.IsNullOrWhiteSpace(scope.ReasonText()), item.Key);
            }
            TestAssert.False(PlanSumScope.Evaluate(new[] { Component("Only", 50, 2, 51) }).SummedGoalsApplicable);
            TestAssert.False(PlanSumScope.Evaluate(null).SummedGoalsApplicable);
        }

        public static void DifferentFractionDosesAreFlagged()
        {
            var scope = PlanSumScope.Evaluate(new[] { Component("Base", 50, 2, 51), Component("Boost", 15, 5, 15.5) });
            TestAssert.True(scope.SummedGoalsApplicable && scope.MixedFractionation);
        }

        // Composition: every finding keeps exactly one place.
        public static void ComponentChecksMoveToTheirChapter()
        {
            var sum = Sum(); var chapters = Chapters();
            sum.PlanCheckRows = new List<ReviewReportCheckRow> { Check("SUM-003", "ISO differs"), Check("7-3", "Only in base plan"), Check("PLAN-9", "Known nowhere else") };
            chapters[0].PlanCheckRows = new List<ReviewReportCheckRow> { Check("7", "Only in base plan") };
            chapters[1].PlanCheckRows = new List<ReviewReportCheckRow>();
            PlanSumReportComposer.Compose(sum, chapters, Boost());
            TestAssert.Equal("SUM-003,PLAN-9", string.Join(",", sum.PlanCheckRows.Select(row => row.CheckCode)));
            TestAssert.Equal(1, chapters[0].PlanCheckRows.Count);
        }

        public static void ComponentTableListsEveryPlan()
        {
            var sum = Sum();
            PlanSumReportComposer.Compose(sum, Chapters(), Boost());
            TestAssert.Equal("Base plan,Boost plan", string.Join(",", sum.ComponentPlans.Select(row => row.DisplayLabel)));
            TestAssert.Equal(2, sum.PlanChapters.Count);
        }

        public static void PdfPutsSumFirstThenOneSectionPerPlan()
        {
            using (ReviewLanguage.Scope("en"))
            {
                var sum = Sum(); PlanSumReportComposer.Compose(sum, Chapters(), Boost());
                var pdf = Pdf(sum);
                TestAssert.Equal(3, pdf.Sections.Count);
                string front = Ddl(pdf, 0), first = Ddl(pdf, 1), second = Ddl(pdf, 2);
                TestAssert.True(front.Contains("Plans in this sum") && front.Contains("Base plan") && front.Contains("Boost plan"));
                TestAssert.True(front.Contains("Dose-volume overview") && front.Contains("CT overview"));
                TestAssert.False(front.Contains("Delivery and modulation summary") || front.Contains("PTV quality"), "Plan parameters belong to the chapters.");
                TestAssert.True(first.Contains("Plan 1 of 2") && first.Contains("Base plan") && second.Contains("Plan 2 of 2") && second.Contains("Boost plan"));
                foreach (string chapter in new[] { first, second })
                {
                    TestAssert.True(chapter.Contains("Delivery and modulation summary") && chapter.Contains("PlanCheck") && chapter.Contains("Field review"));
                    TestAssert.False(chapter.Contains("Dose-volume overview") || chapter.Contains("CT overview"), "Dose is assessed once, on the sum.");
                    TestAssert.False(chapter.Contains("GOAL_OF_COMPONENT"), "A boost alone must not be graded against total-dose goals.");
                }
            }
        }

        public static void DifferentIsocentersAreNamedInTheReportLanguage()
        {
            foreach (string language in new[] { "de", "en" })
                using (ReviewLanguage.Scope(language))
                {
                    var sum = Sum(); sum.LanguageCode = language; sum.Synthetic = false;
                    foreach (var image in sum.PlanImages) { image.Synthetic = false; image.CenteredOnSummedMaximum = true; }
                    PlanSumReportComposer.Compose(sum, Chapters(), Boost());
                    string front = Ddl(Pdf(sum), 0);
                    TestAssert.True(front.Contains(language == "de" ? "Auf das Maximum der Summendosis zentriert" : "Centered on the highest summed dose"), language);
                    TestAssert.False(front.Contains("Auf das Isozentrum zentriert") || front.Contains("Isocenter-centered"));
                    TestAssert.Equal(language == "en", front.Contains("different isocenters"));
                }
        }

        public static void CheckMessagesAreGermanInTheGermanReport()
        {
            var messages = new[] { new PlanSumScope().GoalsMessage(), new PlanSumScope { SummedGoalsApplicable = true }.GoalsMessage(),
                new PlanSumScope { SummedGoalsApplicable = true, MixedFractionation = true }.GoalsMessage(),
                PlanSumScope.UnconfirmedGoalTableMessage, PlanSumScope.CollisionUnavailableMessage };
            using (ReviewLanguage.Scope("de"))
                foreach (string message in messages) TestAssert.False(ReviewLanguage.Text(message) == message, message);
            using (ReviewLanguage.Scope("en"))
                foreach (string message in messages) TestAssert.Equal(message, ReviewLanguage.Text(message));
        }

        public static void SumRowStatesPhysicalDoseOnly()
        {
            using (ReviewLanguage.Scope("en"))
            {
                var sum = Sum(); PlanSumReportComposer.Compose(sum, Chapters(), Boost());
                string front = Ddl(Pdf(sum), 0), html = Html(sum);
                foreach (string text in new[] { front, html })
                    TestAssert.True(text.Contains("66") && text.Contains("no EQD2 conversion"));
                int row = html.IndexOf("<td>Plan sum</td>", StringComparison.Ordinal);
                TestAssert.True(row > 0, "The sum row is missing.");
                TestAssert.False(html.Substring(row - 60, html.IndexOf("</tr>", row, StringComparison.Ordinal) - row + 60).Contains("navailable"),
                    "Cells without a meaning for the sum stay empty.");
            }
        }

        public static void WithheldSumShowsReasonAndPerPlanGoals()
        {
            using (ReviewLanguage.Scope("en"))
            {
                var sum = Sum();
                sum.PqmRows[0].TemplateStructure = "GOAL_ON_SUM";
                var scope = PlanSumScope.Evaluate(new[] { Component("Lesion A", 50, 5, 55), Component("Lesion B", 50, 5, 1.5) });
                PlanSumReportComposer.Compose(sum, Chapters(), scope);
                var pdf = Pdf(sum); string html = Html(sum);
                TestAssert.True(Ddl(pdf, 0).Contains("not assessed on the sum") && !Ddl(pdf, 0).Contains("GOAL_ON_SUM"));
                TestAssert.True(Ddl(pdf, 1).Contains("GOAL_OF_COMPONENT") && Ddl(pdf, 2).Contains("GOAL_OF_COMPONENT"));
                TestAssert.True(Ddl(pdf, 1).Contains("Dose-volume overview"), "Goals per plan need the DVH of that plan.");
                TestAssert.True(html.Contains("not assessed on the sum") && !html.Contains("GOAL_ON_SUM") && html.Contains("GOAL_OF_COMPONENT"));
            }
        }

        public static void UnreadableChapterStaysVisible()
        {
            using (ReviewLanguage.Scope("en"))
            {
                var sum = Sum(); var chapters = Chapters();
                chapters[1] = PlanSumReportComposer.UnavailableChapter(sum, "Boost plan");
                PlanSumReportComposer.Compose(sum, chapters, Boost());
                TestAssert.True(Ddl(Pdf(sum), 2).Contains("Boost plan") && Ddl(Pdf(sum), 2).Contains("could not be read"));
                TestAssert.True(Html(sum).Contains("could not be read"));
            }
        }

        public static void HtmlChaptersHaveUniqueAnchors()
        {
            using (ReviewLanguage.Scope("en"))
            {
                var sum = Sum(); PlanSumReportComposer.Compose(sum, Chapters(), Boost());
                string html = Html(sum);
                var ids = Regex.Matches(html, "\\sid=\"([^\"]+)\"").Cast<Match>().Select(match => match.Groups[1].Value).ToList();
                TestAssert.Equal(ids.Count, ids.Distinct().Count());
                foreach (Match link in Regex.Matches(html, "href=\"#([^\"]+)\"")) TestAssert.True(ids.Contains(link.Groups[1].Value), "Dead link: " + link.Groups[1].Value);
                TestAssert.True(html.Contains("Plan 1 of 2") && html.Contains("Plan 2 of 2"));
                TestAssert.True(html.IndexOf("id=\"dvh\"", StringComparison.Ordinal) < html.IndexOf("Plan 1 of 2</h2>", StringComparison.Ordinal));
            }
        }

        public static void SinglePlanReportIsUnchanged()
        {
            using (ReviewLanguage.Scope("en"))
            {
                var single = Document("Single");
                TestAssert.Equal(1, Pdf(single).Sections.Count);
                string html = Html(single);
                TestAssert.False(html.Contains("Plan 1 of") || html.Contains("Plans in this sum"));
            }
        }

        private static PlanSumComponent Component(string label, double prescription, double perFraction, double atMaximum)
        {
            return new PlanSumComponent { Label = label, HasValidDose = true, Added = true, Weight = 1, SameStructureSet = true,
                PrescriptionGy = prescription, DosePerFractionGy = perFraction, DoseAtSumMaximumGy = atMaximum };
        }
        private static PlanSumScope Boost() { return PlanSumScope.Evaluate(new[] { Component("Base plan", 50, 2, 51), Component("Boost plan", 16, 2, 16.2) }); }
        private static ReviewReportCheckRow Check(string code, string message)
        { return new ReviewReportCheckRow { CheckCode = code, Category = "Legacy", Message = message, Status = ReviewStatusCodes.Variation, Severity = ReviewSeverityCodes.Warning }; }
        private static ReviewReportDocument Document(string label)
        {
            var snapshot = SyntheticScenarioFactory.Create("mixed-review");
            snapshot.PlanAnalysis = SyntheticPlanAnalysisFactory.Create(true, true);
            snapshot.PlanImages = SyntheticPlanImageFactory.Create(snapshot.ActivePlanKey);
            var document = new ReviewSnapshotReportMapper().Map(snapshot);
            // One wide section per part; the portrait default adds a landscape section for the images.
            document.LanguageCode = "en"; document.PlanDisplayLabel = label; document.PageLayout = "landscape";
            foreach (var plan in document.Plans) plan.DisplayLabel = label;
            return document;
        }
        private static ReviewReportDocument Sum() { return Document("Sum of both"); }
        private static List<ReviewReportDocument> Chapters()
        {
            var chapters = new List<ReviewReportDocument> { Document("Base plan"), Document("Boost plan") };
            foreach (var chapter in chapters) chapter.PqmRows[0].TemplateStructure = "GOAL_OF_COMPONENT";
            return chapters;
        }
        private static Document Pdf(ReviewReportDocument data)
        { return (Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data }); }
        private static string Ddl(Document document, int section) { return DdlWriter.WriteToString(document.Sections[section]); }
        private static string Html(ReviewReportDocument data) { return WebUtility.HtmlDecode(new HtmlReviewReportRenderer().Render(data)); }
    }
}
