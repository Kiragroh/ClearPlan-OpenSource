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
using MigraDoc.DocumentObjectModel.Tables;

namespace ClearPlan.Core.Tests
{
    /// <summary>Printed report of a plan with several dose levels, long structure names, many static fields and many curves.</summary>
    internal static class LargePlanReportTests
    {
        private const string LongName = "PTV2_SIB_Tumorbett_rechte_Lunge_oben";

        public static void LongStructureNamesStayInsideTheirColumn()
        {
            var data = Data();
            data.PqmRows[0].TemplateStructure = data.PqmRows[0].ResolvedStructureId = LongName;
            data.PlanAnalysis.TargetQuality = new List<ReviewTargetQuality> { Quality(LongName, 60) };
            var tables = Document(data).Sections.Cast<Section>().SelectMany(section => section.Elements.Cast<DocumentObject>().OfType<Table>()).ToList(); int found = 0;
            using (var bitmap = new System.Drawing.Bitmap(1, 1)) using (var graphics = System.Drawing.Graphics.FromImage(bitmap))
            {
                graphics.PageUnit = System.Drawing.GraphicsUnit.Point;
                foreach (var table in tables) foreach (Row row in table.Rows) for (int column = 0; column < table.Columns.Count; column++)
                {
                    var paragraph = row.Cells[column].Elements.Cast<DocumentObject>().OfType<Paragraph>().FirstOrDefault(); if (paragraph == null) continue;
                    string text = string.Concat(paragraph.Elements.Cast<DocumentObject>().Select(item => item is Text ? ((Text)item).Content : item is Character ? "\n" : ""));
                    if (!text.Replace("\n", "").Contains(LongName) && !text.Contains("V60Gy)")) continue;
                    found++; double size = paragraph.Format.Font.Size.Point > 0 ? paragraph.Format.Font.Size.Point : table.Format.Font.Size.Point;
                    TestAssert.True(size >= 7, "Still readable.");
                    using (var font = new System.Drawing.Font("Arial", (float)size, System.Drawing.GraphicsUnit.Point)) foreach (string word in text.Split(' ', '\n'))
                        TestAssert.True(graphics.MeasureString(word, font, int.MaxValue, System.Drawing.StringFormat.GenericTypographic).Width <= table.Columns[column].Width.Point - 6.5, "Text runs into the next column: " + word);
                }
            }
            TestAssert.True(found >= 4, "Goal, quality and input tables were checked: " + found);
        }

        public static void TargetsWithoutOwnDoseAreNamedOnceInsteadOfEmptyRows()
        {
            var data = Data(); string note = "Die Verschreibung nennt für dieses PTV keine eigene Dosis; die Plandosis gilt nicht ersatzweise.";
            data.PlanAnalysis.TargetQuality = new List<ReviewTargetQuality> { Quality("PTV_60", 60), new ReviewTargetQuality { StructureId = "PTV_A", Note = note }, new ReviewTargetQuality { StructureId = "PTV_B", Note = note } };
            string ddl = Ddl(data);
            TestAssert.True(ddl.Contains("Ohne eigene Dosis in der Verschreibung, daher ohne Kennzahlen: PTV_A, PTV_B."));
            TestAssert.False(ddl.Contains(note), "One line for all of them.");
        }

        public static void StaticFieldsShareAPage()
        {
            var data = Data(); data.IncludeBeamEyeViews = true; data.CollisionBeams.Clear();
            var arc = data.PlanAnalysis.Beams[0]; var open = Enumerable.Range(1, 4).Select(index => Static("F" + index, index * 40)).ToList();
            data.PlanAnalysis.Beams = open; int four = Pages(data);
            data.PlanAnalysis.Beams = open.Take(2).ToList(); int two = Pages(data);
            TestAssert.Equal(1, four - two, "Two static fields per page.");
            data.PlanAnalysis.Beams = new List<ReviewBeamAnalysis>(open.Take(2)) { arc }; TestAssert.Equal(1, Pages(data) - two, "An arc keeps its own page.");
            data.PlanAnalysis.Beams = open; string ddl = Ddl(data);
            foreach (var beam in open) TestAssert.True(ddl.Contains("Feldübersicht | " + beam.BeamId), beam.BeamId);
            TestAssert.False(ddl.Contains("Dosisrate gestrichelt"), "No dose-rate course for a static field.");
        }

        public static void ManyFieldNamesDoNotSeparateAFieldFromItsPicture()
        {
            var data = Data(); data.IncludeBeamEyeViews = true;
            data.FieldRows = Enumerable.Range(1, 9).Select(index => new ReviewReportFieldRow { TreatmentOrder = index, BeamNumber = index, CurrentId = "F" + index, ExpectedId = "F" + index, CurrentName = "n", SuggestedName = "n", IdStatus = "pass", NameStatus = "pass" }).ToList();
            var body = Document(data).Sections.Cast<Section>().SelectMany(section => section.Elements.Cast<DocumentObject>()).ToList();
            int names = body.FindIndex(item => item is Paragraph && DdlWriter.WriteToString(item).Contains("Feldkennungen und -namen")), field = body.FindIndex(item => item is Paragraph && DdlWriter.WriteToString(item).Contains("Feldübersicht | "));
            TestAssert.True(names > 0 && names < field && body.Skip(names).Take(field - names).Any(item => item is PageBreak), "A long name table gets a page of its own.");
        }

        public static void FieldsAreListedByName()
        {
            var snapshot = SyntheticPublicationScenarioFactory.Create(true); snapshot.PlanAnalysis.Beams[0].BeamId = "1AA10"; snapshot.PlanAnalysis.Beams[1].BeamId = "1AA2";
            TestAssert.Equal("1AA2,1AA10", string.Join(",", new ReviewSnapshotReportMapper().Map(snapshot).PlanAnalysis.Beams.Select(beam => beam.BeamId)));
            TestAssert.Equal("1AA10", snapshot.PlanAnalysis.Beams[0].BeamId, "The plan data keep their order.");
        }

        public static void ReportsFromEclipseListFieldsByNameToo()
        {
            var analysis = SyntheticPublicationScenarioFactory.Create(true).PlanAnalysis; analysis.Beams[0].BeamId = "1AA10"; analysis.Beams[1].BeamId = "1AA2";
            var ordered = typeof(ReviewSnapshotReportMapper).GetMethod("InNameOrder"); TestAssert.NotNull(ordered, "The order must be reusable for analyses prepared later.");
            var copy = (ClearPlan.Core.PlanAnalysis.ReviewPlanAnalysis)ordered.Invoke(null, new object[] { analysis });
            TestAssert.Equal("1AA2,1AA10", string.Join(",", copy.Beams.Select(beam => beam.BeamId))); TestAssert.Equal("1AA10", analysis.Beams[0].BeamId);
            TestAssert.True(ordered.Invoke(null, new object[] { null }) == null);
            foreach (string file in new[] { "MainView.xaml.cs", "MainView.AriaUpload.cs" })
                TestAssert.True(SourceOf(file).Contains("ReviewSnapshotReportMapper.InNameOrder("), file);
        }

        private static string SourceOf(string file)
        {
            var folder = new System.IO.DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            while (folder != null && !System.IO.Directory.Exists(System.IO.Path.Combine(folder.FullName, "ClearPlan.Script"))) folder = folder.Parent;
            return System.IO.File.ReadAllText(System.IO.Path.Combine(folder.FullName, "ClearPlan.Script", file));
        }

        public static void UnconfirmedGoalTableSaysWhatToDo()
        {
            var data = Data(); foreach (var row in data.PqmRows) { row.Status = ReviewStatusCodes.NotEvaluated; row.Severity = "info"; row.Explanation = "Goal scope is not confirmed."; }
            TestAssert.True(Ddl(data).Contains("Zieltabelle für diesen Plan nicht bestätigt."));
        }

        public static void SmallStructureNamesTheSampling()
        {
            var goals = PrescriptionGoalReader.Read(new[] { new PrescriptionLimit { Structure = "Lens_L", Type = "MaximumDvhDose", Value1 = "0.03", Unit1 = "cm3", Value2 = "5", Unit2 = "Gy" } });
            Func<Func<string, string>, string> reason = missing => PrescriptionGoalRows.Create(goals, new PrescriptionGoalContext { PlanFractions = 10, PrescriptionFractions = 10, DoseValid = true,
                ResolveStructure = name => name, Measure = (id, goal) => null, MissingReason = missing }).Single().Explanation;
            TestAssert.True(reason(id => "Eclipse gibt keinen Wert aus: DVH-Abtastung der Struktur unter 90 %.").Contains("DVH-Abtastung"), reason(id => "x")); TestAssert.True(reason(id => null).Contains("Istwert nicht verfügbar."));
            TestAssert.Equal("Eclipse returns no value: DVH sampling of the structure is below 90%.", InEnglish("Eclipse gibt keinen Wert aus: DVH-Abtastung der Struktur unter 90 %."));
            var data = Data(); foreach (var row in data.PqmRows) { row.Status = ReviewStatusCodes.NotEvaluated; row.AchievedValue = null; row.Explanation = "achieved: insufficient dose or sampling coverage."; }
            TestAssert.True(Ddl(data).Contains("Dosis oder DVH-Abtastung deckt weniger als 90 % der Struktur ab."));
        }
        private static string InEnglish(string text) { using (ClearPlan.Core.Localization.ReviewLanguage.Scope("en")) return ClearPlan.Core.Localization.ReviewLanguage.Display(text); }

        public static void UnreadableCriterionSaysWhatIsMissing()
        {
            var data = Data(); foreach (var row in data.PqmRows)
            {
                row.Status = ReviewStatusCodes.NotEvaluated; row.Severity = "info"; row.AchievedValue = null;
                row.Explanation = ClinicalReviewValueMapper.SanitizeClinicalLabel("Goal: <=35; variation: 45; achieved: DVH Objective expression \"D50[Gy]\" is not a recognized expression type..", "x");
            }
            TestAssert.True(Ddl(data).Contains("Kriterium nicht lesbar, zum Beispiel fehlt „%“ oder „cc“."));
        }

        private static ReviewReportDocument Data() { var data = new ReviewSnapshotReportMapper().Map(SyntheticPublicationScenarioFactory.Create(true)); data.LanguageCode = "de"; return data; }
        private static ReviewTargetQuality Quality(string id, double dose) { return TargetQualityCalculator.Calculate(id, dose, 100, 90, 120, 360, 63, 57); }
        private static ReviewBeamAnalysis Static(string id, double gantry)
        {
            var source = SyntheticPublicationScenarioFactory.Create(true).PlanAnalysis.Beams[0]; source.BeamId = id; source.DoseRateEstimateStatus = "Unavailable"; var first = source.ControlPoints[0];
            first.PlannedDoseRateMuPerMin = first.EstimatedDoseRateMuPerMin = null; source.ControlPoints = new List<ReviewControlPointSample> { first }; return source;
        }
        private static Document Document(ReviewReportDocument data)
        { return (Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data }); }
        private static string Ddl(ReviewReportDocument data) { return DdlWriter.WriteToString(Document(data)); }
        private static int Pages(ReviewReportDocument data) { return Document(data).Sections.Cast<Section>().Sum(section => section.Elements.Cast<DocumentObject>().Count(item => item is PageBreak)); }
    }
}
