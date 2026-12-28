using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Core.Simulation;
using ClearPlan.Rendering;
using ClearPlan.Reporting;
using ClearPlan.Reporting.MigraDoc;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.IO;
using MigraDoc.DocumentObjectModel.Tables;

namespace ClearPlan.Core.Tests
{
    /// <summary>Printed plan report: couch shift, field table, goal selection and the plain table style.</summary>
    internal static class PlanReportLayoutTests
    {
        public static void SetupPrescriptionAndFieldsComeBeforeGoals()
        {
            string ddl = Ddl(Create("de"));
            int position = -1;
            foreach (string heading in new[] { "Patient und Plan", "Dosisverordnung", "Tischverschiebung", "Felder", "Klinische Ziele", "PlanCheck", "PTV-Qualität" })
            {
                int next = ddl.IndexOf("\"" + heading, StringComparison.Ordinal) >= 0 ? ddl.IndexOf("\"" + heading, StringComparison.Ordinal) : ddl.IndexOf(heading, position + 1, StringComparison.Ordinal);
                TestAssert.True(next > position, heading + " is missing or out of order.");
                position = next;
            }
            foreach (string text in new[] { "2.00 cm nach links", "5.00 cm abwärts", "3.00 cm heraus", "CT-Markierungen", "Kopf voran, Rückenlage", "HNO drei Stufen", "Fußende" })
                TestAssert.True(ddl.Contains(text), "Missing in the report: " + text);
            string english = Ddl(Create("en"));
            foreach (string text in new[] { "Patient and plan", "Couch shift", "2.00 cm left", "5.00 cm down", "3.00 cm out", "Head first, supine" })
                TestAssert.True(english.Contains(text), "Missing in the English report: " + text);
        }

        public static void MissingShiftIsExplainedWithoutNumbersOrPictograms()
        {
            var data = Create("de");
            data.TreatmentSetup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", false, null, new[] { new CouchShiftField { Id = "Arc 1", IsocenterMm = new double[] { 1, 2, 3 } } });
            string ddl = Ddl(data);
            TestAssert.True(ddl.Contains("Benutzerursprung im CT nicht gesetzt")); TestAssert.False(ddl.Contains("0.00 cm"));
            data.TreatmentSetup = null;
            TestAssert.True(Ddl(data).Contains("Tischverschiebung nicht verfügbar"), "Older snapshots say so instead of leaving the section out silently.");
        }

        public static void SwitchedOffShiftLeavesTheReport()
        {
            var data = Create("de");
            data.TreatmentSetup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", false, null, new[] { new CouchShiftField { Id = "Arc 1", IsocenterMm = new double[] { 1, 2, 3 } } }, CouchShiftReference.Off);
            string ddl = Ddl(data);
            TestAssert.False(ddl.Contains("Tischverschiebung"), "Switched off means no section and no excuse."); TestAssert.True(ddl.Contains("Dosisverordnung"));
        }
        public static void TablesArePlainAndStatusNeedsNoFill()
        {
            var document = Document(Create("de"));
            var tables = document.Sections.Cast<Section>().SelectMany(section => section.Elements.Cast<DocumentObject>().OfType<Table>()).ToList();
            TestAssert.True(tables.Count > 4);
            foreach (var cell in tables.SelectMany(table => table.Rows.Cast<Row>()).SelectMany(row => row.Cells.Cast<Cell>()))
                TestAssert.True(cell.Shading.Color.IsEmpty && cell.Row.Shading.Color.IsEmpty, "No coloured table cells.");
            TestAssert.Equal("Arial", document.Styles[StyleNames.Normal].Font.Name, "Report font.");
        }

        public static void LayoutTurnsTextPagesOnly()
        {
            var data = Create("de");
            TestAssert.Equal("portrait", data.PageLayout, "Portrait text is the default.");
            var portrait = Document(data);
            TestAssert.Equal(Orientation.Portrait, portrait.Sections[0].PageSetup.Orientation);
            TestAssert.Equal(Orientation.Landscape, portrait.Sections[1].PageSetup.Orientation, "Images, DVH and beam views keep the wide page.");
            TestAssert.True(DdlWriter.WriteToString(portrait).Contains("Demo"), "Every section keeps the patient footer.");
            data.PageLayout = "landscape";
            TestAssert.True(Document(data).Sections.Cast<Section>().All(section => section.PageSetup.Orientation == Orientation.Landscape));
        }

        public static void ReportFollowsTheGoalSelection()
        {
            var data = Create("de");
            data.PqmRows = new List<ReviewReportPqmRow>
            {
                Goal("eclipse-goal-1", ReviewGoalPresentation.EclipseSourceLabel, "SpinalCord", "Dmax", 45),
                Goal("rx-goal-a", ReviewGoalPresentation.PrescriptionSourceLabel, "SpinalCord", "Dmax", 45),
                Goal("rx-goal-b", ReviewGoalPresentation.PrescriptionSourceLabel, "Brainstem", "Dmax", 54),
                Goal("refdb-1", "RefDB: Table", "Heart", "Dmean", 5)
            };
            data.PqmRows.Add(new ReviewReportPqmRow { StableId = "rx-goal-c", SourceLabel = ReviewGoalPresentation.PrescriptionSourceLabel, TemplateStructure = "Larynx", ResolvedStructureId = "Larynx",
                Objective = "so niedrig wie möglich", Unit = ReviewUnitCodes.Text, Status = "not-evaluated", Severity = "info" });
            TestAssert.Equal("eclipse-goal-1,rx-goal-b,rx-goal-c", Ids(data));
            string ddl = Ddl(data);
            TestAssert.True(ddl.Contains("Vorgaben der Verschreibung") && ddl.Contains("schon durch ein gezeigtes Ziel abgedeckt"));
            TestAssert.True(ddl.Contains("Larynx: so niedrig wie möglich"), "Free text of the prescription is quoted in one line below the table.");
            data.GoalSelection.Ignore("rx-goal-b", "anderer Kurs");
            data.GoalSelection.SetSource(ReviewGoalPresentation.ConfiguredKind, true);
            TestAssert.Equal("eclipse-goal-1,refdb-1,rx-goal-c", Ids(data)); TestAssert.True(data.IncludeConfiguredGoals);
            ddl = Ddl(data);
            TestAssert.True(ddl.Contains("1 Ziel von Hand ignoriert") && ddl.Contains("Brainstem Dmax (anderer Kurs)"), "An ignored goal is always disclosed.");
            string html = new HtmlReviewReportRenderer().Render(data);
            TestAssert.True(html.Contains("1 Ziel von Hand ignoriert") && html.Contains("so niedrig wie m") && html.Contains("Tischverschiebung") && html.Contains("5.00 cm abw"));
            foreach (string kind in new[] { "eclipse", "prescription", "configured" }) data.GoalSelection.SetSource(kind, false);
            TestAssert.Equal("", Ids(data));
            ddl = Ddl(data);
            TestAssert.True(ddl.Contains("Kein klinisches Ziel ausgewählt") && !ddl.Contains("weder in Eclipse hinterlegt"), "Deselected is not the same as absent.");
        }

        /// <summary>One reason for many goals is printed once below the table, not in every row.</summary>
        public static void SharedReasonsBecomeOneFootnote()
        {
            var data = new ReviewSnapshotReportMapper().Map(SyntheticPublicationScenarioFactory.Create(true)); data.LanguageCode = "en";
            foreach (var row in data.PqmRows) { row.Status = ReviewStatusCodes.NotEvaluated; row.Severity = "info"; row.Explanation = "Goal scope is not confirmed."; }
            var document = (Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data });
            string ddl = DdlWriter.WriteToString(document); string reason = "Goal table not confirmed for this plan yet";
            TestAssert.Equal(2, ddl.Split(new[] { reason }, StringSplitOptions.None).Length, "The reason is printed once.");
            TestAssert.True(ddl.Contains("Not evaluated ¹") && ddl.Contains("¹ " + reason), "Rows point to the footnote.");
            var limit = data.PqmRows[0]; limit.StableId = "rx-goal-x"; limit.AchievedValue = null; limit.Explanation = "Vorgabe der Verschreibung: Dmax. Nicht bewertet: Keine gültige Dosis im Plan.";
            TestAssert.True(new HtmlReviewReportRenderer().Render(data).Contains("No valid dose in the plan."), "A prescription limit names its own reason.");
        }

        public static void LongFieldNamesStayInsideTheirColumn()
        {
            var table = Document(Create("de")).Sections[0].Elements.Cast<DocumentObject>().OfType<Table>().First(item => DdlWriter.WriteToString(item).Contains("SYNTHETIC_"));
            using (var bitmap = new System.Drawing.Bitmap(1, 1)) using (var graphics = System.Drawing.Graphics.FromImage(bitmap))
                foreach (Row row in table.Rows) for (int column = 0; column < table.Columns.Count; column++)
                {
                    var paragraph = (Paragraph)row.Cells[column].Elements[0];
                    double size = paragraph.Format.Font.Size.Point > 0 ? paragraph.Format.Font.Size.Point : table.Format.Font.Size.Point;
                    string text = string.Concat(paragraph.Elements.Cast<DocumentObject>().Select(item => item is Text ? ((Text)item).Content : item is Character ? "\n" : ""));
                    foreach (string word in text.Split(' ', '\n')) using (var font = new System.Drawing.Font("Arial", (float)size, System.Drawing.GraphicsUnit.Point))
                    {
                        graphics.PageUnit = System.Drawing.GraphicsUnit.Point;
                        TestAssert.True(graphics.MeasureString(word, font, int.MaxValue, System.Drawing.StringFormat.GenericTypographic).Width <= table.Columns[column].Width.Point - 6.5, "Text runs into the next column: " + word);
                    }
                }
        }

        public static void ComparatorsUseMathematicalSigns()
        {
            var data = Create("en"); string ddl = Ddl(data);
            TestAssert.False(ddl.Contains("<= ") || ddl.Contains(">= "));
            TestAssert.True(System.Net.WebUtility.HtmlDecode(new HtmlReviewReportRenderer().Render(data)).Contains("≥ 57 Gy"));
        }

        public static void PictogramsShowDirectionOnlyWhenThereIsOne()
        {
            byte[] none = CouchShiftPictogram.Render(CouchShiftAxis.Lateral, 0), left = CouchShiftPictogram.Render(CouchShiftAxis.Lateral, -1), right = CouchShiftPictogram.Render(CouchShiftAxis.Lateral, 1);
            TestAssert.True(ArrowCentre(none) == null, "No shift, no arrow.");
            TestAssert.True(ArrowCentre(left).Item1 < ArrowCentre(right).Item1);
            TestAssert.True(ArrowCentre(CouchShiftPictogram.Render(CouchShiftAxis.Vertical, 1)).Item2 < ArrowCentre(CouchShiftPictogram.Render(CouchShiftAxis.Vertical, -1)).Item2, "Up is up.");
            // Side view with the gantry on the right: "in" points right.
            TestAssert.True(ArrowCentre(CouchShiftPictogram.Render(CouchShiftAxis.Longitudinal, 1)).Item1 > ArrowCentre(CouchShiftPictogram.Render(CouchShiftAxis.Longitudinal, -1)).Item1);
        }

        /// <summary>Mean position of the arrow colour; the arrow head pulls it towards the tip.</summary>
        private static Tuple<double, double> ArrowCentre(byte[] png)
        {
            using (var stream = new System.IO.MemoryStream(png)) using (var image = new System.Drawing.Bitmap(stream))
            {
                double x = 0, y = 0; int count = 0;
                for (int row = 0; row < image.Height; row++) for (int column = 0; column < image.Width; column++)
                {
                    var pixel = image.GetPixel(column, row);
                    if (pixel.A < 128 || pixel.R - pixel.B < 80) continue;
                    x += column; y += row; count++;
                }
                return count == 0 ? null : Tuple.Create(x / count, y / count);
            }
        }

        private static string Ids(ReviewReportDocument data) { return string.Join(",", data.VisiblePqmRows().Select(row => row.StableId)); }
        private static ReviewReportPqmRow Goal(string id, string source, string structure, string metric, double goal)
        {
            return new ReviewReportPqmRow { StableId = id, SourceLabel = source, TemplateStructure = structure, ResolvedStructureId = structure, Objective = metric, Comparator = "<=",
                Goal = goal, AchievedValue = goal - 1, Unit = "Gy", Status = "pass", Severity = "none" };
        }

        internal static ReviewReportDocument Create(string language)
        {
            var snapshot = SyntheticScenarioFactory.Create("mixed-review");
            snapshot.PlanImages = SyntheticPlanImageFactory.Create(snapshot.ActivePlanKey);
            snapshot.PlanAnalysis = SyntheticPlanAnalysisFactory.Create(true, true);
            snapshot.TreatmentSetup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, new double[] { 10, -20, 30 },
                snapshot.PlanAnalysis.Beams.Select(beam => new CouchShiftField { Id = beam.BeamId, IsocenterMm = new double[] { 30, -70, 60 } }));
            snapshot.TreatmentSetup.PrescriptionName = "HNO drei Stufen";
            var data = new ReviewSnapshotReportMapper().Map(snapshot);
            data.LanguageCode = language;
            return data;
        }

        private static Document Document(ReviewReportDocument data)
        { return (Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data }); }
        private static string Ddl(ReviewReportDocument data) { return DdlWriter.WriteToString(Document(data)); }
    }
}
