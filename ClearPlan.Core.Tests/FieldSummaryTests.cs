using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Core.Simulation;
using ClearPlan.Reporting;
using ClearPlan.Reporting.MigraDoc;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.IO;

namespace ClearPlan.Core.Tests
{
    internal static class FieldSummaryTests
    {
        public static void DoseRateIsWeightedByTimeAndIgnoresBeamOff()
        {
            // 100 MU in 10 s (600 MU/min), 20 MU in 10 s (120 MU/min), 5 s without dose.
            var rate = FieldDoseRate.From(Beam("A1", Point(null, null), Point(600, 10), Point(120, 10), Point(0, 5)));
            TestAssert.True(rate.Available && rate.Estimated);
            TestAssert.Equal(360d, Math.Round(rate.Mean.Value, 6)); TestAssert.Equal(120d, rate.Minimum.Value); TestAssert.Equal(600d, rate.Maximum.Value);
            TestAssert.Equal(600d, rate.Setting.Value);
            var none = FieldDoseRate.From(new ReviewBeamAnalysis { BeamId = "static", NominalDoseRateMuPerMin = 400 });
            TestAssert.False(none.Available, "A setting alone is no course of the dose rate."); TestAssert.Equal(400d, none.Setting.Value);
            var beam = Beam("A2", Point(600, 10)); beam.DoseRateEstimateStatus = "Unavailable";
            TestAssert.False(FieldDoseRate.From(beam).Available, "Values of a rejected estimate are never summarised.");
        }

        public static void OnePageListsClearanceModulationAndDoseRateOfEveryField()
        {
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("en"))
            {
                var data = Data(); data.CollisionBeams = new List<CollisionReportBeam> { Clearance("ARC_1", 83.4, 40), Clearance("ARC_2", 121.7, 200) };
                string ddl = Ddl(data), html = System.Net.WebUtility.HtmlDecode(new HtmlReviewReportRenderer().Render(data));
                foreach (string text in new[] { ddl, html })
                    foreach (string value in new[] { "Fields | Clearance, modulation and dose rate", "BAM", "0.412", "0.287", "83.4", "121.7", "360", "120", "600", "ARC_1", "ARC_2" })
                        TestAssert.True(text.Contains(value), "Field overview lacks " + value);
                TestAssert.Equal(2, Count(ddl, Convert.ToBase64String(new byte[] { 1, 2, 3 })), "One picture for every field in the PDF.");
                TestAssert.Equal(2, Count(html, Convert.ToBase64String(new byte[] { 1, 2, 3 })), "One picture for every field in the HTML.");
                TestAssert.True(ddl.Contains("Smallest clearance 83.4 mm at gantry 40"), "The field's own page repeats its key figures.");
            }
        }

        public static void PictureOfASingleFieldStaysBelowTheTable()
        {
            var data = Data(); data.PlanAnalysis.Beams.RemoveAt(1); data.CollisionBeams.Add(Clearance("ARC_1", 83.4, 40));
            data.CollisionBeams[0].OrientationPng = new byte[] { 4, 5, 6 };
            string ddl = Ddl(data); int start = ddl.IndexOf(Convert.ToBase64String(new byte[] { 1, 2, 3 }), StringComparison.Ordinal);
            var width = System.Text.RegularExpressions.Regex.Match(ddl.Substring(start), "Width = \"?([0-9.]+)cm");
            // 12 cm are free below the table; picture and orientation strip need 0.91 of the width.
            TestAssert.True(width.Success && double.Parse(width.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture) * 0.91 <= 12, "Width " + width.Groups[1].Value);
        }

        public static void PageStaysWithoutClearanceAndSaysSo()
        {
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("de"))
            {
                string ddl = Ddl(Data());
                TestAssert.True(ddl.Contains("Felder | Abstand, Modulation und Dosisrate") && ddl.Contains("Abstand nicht berechnet"));
                TestAssert.True(ddl.Contains("0.287"), "BAM is shown even if no clearance could be calculated.");
                TestAssert.Equal(1, Count(ddl, "Keine gemessene Bestrahlung"), "The dose-rate note is printed once, not on every page.");
            }
        }

        private static int Count(string text, string part) { return text.Split(new[] { part }, StringSplitOptions.None).Length - 1; }
        private static ReviewControlPointSample Point(double? rate, double? seconds) { return new ReviewControlPointSample { EstimatedDoseRateMuPerMin = rate, EstimatedSegmentDurationSeconds = seconds }; }
        private static ReviewBeamAnalysis Beam(string id, params ReviewControlPointSample[] points)
        { return new ReviewBeamAnalysis { BeamId = id, NominalDoseRateMuPerMin = 600, DoseRateEstimateStatus = "Estimated", ControlPoints = points.ToList() }; }
        private static CollisionReportBeam Clearance(string id, double mm, double gantry)
        {
            return new CollisionReportBeam { BeamId = id, Status = "pass", OverviewPng = new byte[] { 1, 2, 3 }, Rows = new List<CollisionReportRow> {
                new CollisionReportRow { MinimumDistanceMm = mm, GantryDegrees = gantry, Status = "pass", BodyDistance = "90", TableDistance = "150" } } };
        }
        private static ReviewReportDocument Data()
        {
            var data = new ReviewSnapshotReportMapper().Map(SyntheticScenarioFactory.Create("mixed-review"));
            data.LanguageCode = ClearPlan.Core.Localization.ReviewLanguage.Code; data.IncludeBeamEyeViews = false; data.CollisionBeams.Clear(); data.CollisionPreviewPng = null;
            data.PlanAnalysis = new ReviewPlanAnalysis { Beams = new List<ReviewBeamAnalysis> {
                Beam("ARC_1", Point(null, null), Point(600, 10), Point(120, 10)), Beam("ARC_2", Point(null, null), Point(600, 10), Point(120, 10)) } };
            data.PlanAnalysis.Beams[0].Pam = 0.412; data.PlanAnalysis.Beams[1].Pam = 0.287;
            return data;
        }
        private static string Ddl(ReviewReportDocument data)
        { return DdlWriter.WriteToString((Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data })); }
    }
}
