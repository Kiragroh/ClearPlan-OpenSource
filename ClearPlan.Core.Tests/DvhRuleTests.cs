using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using ClearPlan.Core.Settings;
using ClearPlan.Core.Simulation;
using ClearPlan.Presentation.ViewModels;
using ClearPlan.Reporting;
using ClearPlan.Reporting.MigraDoc;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.IO;
using MigraDoc.DocumentObjectModel.Tables;

namespace ClearPlan.Core.Tests
{
    /// <summary>Which curves are shown: goal, reference point, prescribed target, a site setting or a click. Nothing is forced.</summary>
    internal static class DvhRuleTests
    {
        public static void GoalReferencePointAndPrescriptionSelect()
        {
            var facts = new DvhSelectionFacts {
                StructureIds = new[] { "PTV 50", "PTV60", "PTV_opt", "CTV", "Heart", "Lung", "Cord", "Boost A", "Boost B" },
                GoalStructures = new[] { "heart" }, ReferencePoints = new[] { "ptv50", "Boost", "CO" }, PrescriptionTargets = new[] { "PTV60" }, EclipseSelection = new[] { "Lung" } };
            TestAssert.Equal("PTV 50:reference-point|PTV60:prescription|PTV_opt:none|CTV:none|Heart:goal|Lung:none|Cord:reference-point|Boost A:none|Boost B:none",
                string.Join("|", facts.StructureIds.Select(id => id + ":" + DvhSelectionPolicy.Reason(id, facts))), "A reference point that fits several structures decides nothing.");
        }

        public static void OnlyActiveGoalsCountAndTheDefaultCoverageRuleDoesNot()
        {
            Func<string, string, string, ReviewPqmRow> goal = (id, source, structure) => new ReviewPqmRow { StableId = id, SourceLabel = source, ResolvedStructureId = structure, Objective = "Dmax" };
            var configured = goal("a", "RefDB", "Heart"); var prescription = goal("rx-goal-1", ReviewGoalPresentation.PrescriptionSourceLabel, "Lung");
            var coverage = goal("d98", "Default", "PTV_opt"); coverage.TemplateCode = "target-d98-rx"; var unmatched = goal("b", "RefDB", " ");
            var rows = new[] { configured, prescription, coverage, unmatched, null };
            TestAssert.Equal("Heart|Lung", string.Join("|", DvhSelectionPolicy.GoalStructures(rows, null, 50)));
            var off = new ReviewGoalSelection(); off.SetSource(ReviewGoalPresentation.PrescriptionKind, false);
            TestAssert.Equal("Heart", string.Join("|", DvhSelectionPolicy.GoalStructures(rows, off.ToDefaults(), 50)), "A source that is switched off selects nothing.");
        }

        public static void PrescribedTargetsFollowTheDoseAssignment()
        {
            var one = new[] { new TargetPrescriptionDose { TargetId = "Breast", TargetType = "Volume", DosePerFractionGy = 2, FractionCount = 25 } };
            TestAssert.Equal("PTV", string.Join("|", DvhSelectionPolicy.PrescribedTargets(one, new[] { "PTV", "CTV", "Heart" }, null, new[] { "PTV" }, null)), "One dose and one PTV belong together.");
            var two = new[] { new TargetPrescriptionDose { TargetId = "ptv a", TargetType = "Volume", DosePerFractionGy = 2, FractionCount = 25 }, new TargetPrescriptionDose { TargetId = "PTV B", TargetType = "Volume", DosePerFractionGy = 2.4, FractionCount = 25 } };
            TestAssert.Equal("PTV A|PTV B", string.Join("|", DvhSelectionPolicy.PrescribedTargets(two, new[] { "PTV A", "PTV B", "PTV opt" }, null, new[] { "PTV A", "PTV B", "PTV opt" }, null)));
            TestAssert.Equal("PTV", string.Join("|", DvhSelectionPolicy.PrescribedTargets(null, new[] { "PTV", "CTV" }, null, new[] { "PTV" }, null)), "Without a prescription the only PTV is meant.");
            TestAssert.Equal("PTV 2", string.Join("|", DvhSelectionPolicy.PrescribedTargets(null, new[] { "PTV 1", "PTV 2" }, null, new[] { "PTV 1", "PTV 2" }, "PTV 2")), "Several PTVs need the target volume of the plan.");
        }

        public static void SettingsSwitchWholeGroupsOn()
        {
            With(null, () => TestAssert.Equal("goal", Shown(Series())));
            With(p => p.DvhAllOrgans = true, () => TestAssert.Equal("goal|organ", Shown(Series())));
            With(p => p.DvhAllPtv = true, () => TestAssert.Equal("goal|ptv", Shown(Series())));
            With(p => p.DvhAllCtv = true, () => TestAssert.Equal("goal|ctv|itv", Shown(Series())));
            With(p => p.DvhAllGtv = true, () => TestAssert.Equal("goal|gtv", Shown(Series())));
            With(p => p.DvhEclipseSelection = true, () => TestAssert.Equal("goal|helper", Shown(Series())));
            string folder = Path.Combine(Path.GetTempPath(), "clearplan-dvh-" + Guid.NewGuid().ToString("N"));
            try
            {
                var store = new DisplayPreferencesStore(Path.Combine(folder, "g.json"), Path.Combine(folder, "u.json"));
                store.SaveUser(new DisplayPreferences { DvhAllOrgans = true, DvhAllCtv = true, DvhAllGtv = true, DvhAllPtv = true, DvhEclipseSelection = true }); var again = store.Load();
                TestAssert.True(again.DvhAllOrgans && again.DvhAllCtv && again.DvhAllGtv && again.DvhAllPtv && again.DvhEclipseSelection);
            }
            finally { if (Directory.Exists(folder)) Directory.Delete(folder, true); }
        }

        public static void ReportShowsExactlyWhatIsTicked()
        {
            var data = new ReviewSnapshotReportMapper().Map(SyntheticPublicationScenarioFactory.Create(true)); data.LanguageCode = "de";
            var target = data.DvhSeries.First(row => row.TargetKind == "PTV"); target.Selected = false; target.DisplayName = target.StructureId = "UNTICKED_TARGET";
            TestAssert.False(Rows(data).Contains("UNTICKED_TARGET"), "An unticked target is not brought back by the report.");
            target.Selected = true;
            TestAssert.True(Rows(data).Contains("UNTICKED_TARGET"));
        }

        public static void EveryCurveCanBeUntickedAndSettingsActAtOnce()
        {
            With(null, () =>
            {
                var snapshot = SyntheticScenarioFactory.Create("baseline-pass"); snapshot.DvhSeries = Series().Select(row => { row.StableId = "dvh-" + row.StructureId; return row; }).ToList();
                var workspace = new ReviewWorkspaceViewModel(snapshot); Func<string> ticked = () => string.Join("|", workspace.DvhSeries.Where(row => row.IsSelected).Select(row => row.StructureId));
                TestAssert.Equal("goal", ticked());
                workspace.DvhSeries.Single(row => row.StructureId == "ptv").IsSelected = true;
                DisplayPreferences.Update(p => p.DvhAllOrgans = true); workspace.ApplyDvhPreferences();
                TestAssert.Equal("goal|ptv|organ", ticked(), "A changed setting keeps the clicks made before.");
                DisplayPreferences.Update(p => p.DvhAllOrgans = false); workspace.ApplyDvhPreferences();
                TestAssert.Equal("goal|ptv", ticked());
                workspace.ClearDvhSelectionCommand.Execute(null); TestAssert.Equal("", ticked());
            });
        }

        public static void SwitchingAGoalOnTicksItsStructure()
        {
            With(null, () =>
            {
                var snapshot = SyntheticScenarioFactory.Create("baseline-pass"); snapshot.DvhSeries = Series().Select(row => { row.StableId = "dvh-" + row.StructureId; return row; }).ToList();
                snapshot.PqmRows = new List<ReviewPqmRow> { new ReviewPqmRow { StableId = "rx-goal-a", SourceLabel = ReviewGoalPresentation.PrescriptionSourceLabel, TemplateStructure = "organ", ResolvedStructureId = "organ", Objective = "Dmax", Status = ReviewStatusCodes.Pass, Severity = "none" } };
                var workspace = new ReviewWorkspaceViewModel(snapshot);
                var source = workspace.Goals.Sources.Single(item => item.Kind == ReviewGoalPresentation.PrescriptionKind); source.IsOn = false; workspace.ClearDvhSelectionCommand.Execute(null);
                TestAssert.False(workspace.DvhSeries.Single(row => row.StructureId == "organ").IsSelected);
                source.IsOn = true;
                TestAssert.True(workspace.DvhSeries.Single(row => row.StructureId == "organ").IsSelected);
            });
        }

        private static object Drawing(string name, params object[] values)
        { return typeof(ReportPdf).Assembly.GetType("ClearPlan.Reporting.MigraDoc.Internal.ReviewImageRenderer", true).GetMethod(name, BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic).Invoke(null, values); }

        public static void TableShowsTheLineInsteadOfALegend()
        {
            var data = new ReviewSnapshotReportMapper().Map(SyntheticPublicationScenarioFactory.Create(true)); data.LanguageCode = "de";
            data.DvhSeries.ForEach(row => row.Selected = false); var first = data.DvhSeries.First(row => row.Points.Count > 1); first.Selected = true; first.ColorHex = "#C81E5A";
            Func<int[]> size = () => { using (var stream = new System.IO.MemoryStream(Convert.FromBase64String(((string)Drawing("Dvh", data)).Substring(7)))) using (var image = System.Drawing.Image.FromStream(stream)) return new[] { image.Width, image.Height }; };
            int[] one = size();
            for (int i = 0; i < 30; i++) data.DvhSeries.Add(new ReviewReportDvhSeries { StableId = "y" + i, StructureId = "Organ " + i, DisplayName = "Organ with a long name " + i, ColorHex = "#3366AA", LineStyle = i == 0 ? "dash" : "solid", Selected = true, Points = first.Points, Statistics = first.Statistics });
            TestAssert.Equal(string.Join("x", one), string.Join("x", size()), "The picture holds the curves only; more structures do not change it.");
            using (var mark = (Bitmap)Drawing("DvhLineMark", "#C81E5A", "solid")) { var pixel = mark.GetPixel(mark.Width / 2, mark.Height / 2); TestAssert.True(pixel.R == 200 && pixel.G == 30 && pixel.B == 90, pixel.ToString()); }
            using (var mark = (Bitmap)Drawing("DvhLineMark", "#3366AA", "dash")) TestAssert.True(Enumerable.Range(0, mark.Width).Any(x => mark.GetPixel(x, mark.Height / 2).A == 0), "A dashed curve has a dashed mark.");
            using (var mark = (Bitmap)Drawing("DvhLineMark", "not a colour", null)) TestAssert.True(mark.Width > 0);
            var document = Render(data); var table = document.Sections.Cast<Section>().SelectMany(section => section.Elements.Cast<DocumentObject>().OfType<Table>()).First(item => DdlWriter.WriteToString(item.Rows[0]).Contains("Dmean"));
            var rows = table.Rows.Cast<Row>().Skip(1).ToList(); TestAssert.Equal(31, rows.Count);
            TestAssert.True(rows.All(row => row.Cells[0].Elements.Cast<DocumentObject>().OfType<Paragraph>().Any(item => item.Elements.Cast<DocumentObject>().OfType<global::MigraDoc.DocumentObjectModel.Shapes.Image>().Any())), "Every plotted structure has its mark.");
            string html = new HtmlReviewReportRenderer().Render(data); string part = html.Substring(html.IndexOf("<section id=\"dvh\"", StringComparison.Ordinal)); part = part.Substring(0, part.IndexOf("</section>", StringComparison.Ordinal));
            TestAssert.Equal(31, System.Text.RegularExpressions.Regex.Matches(part, "class=\"line-mark\"").Count);
        }

        public static void TableNamesHighResolutionAndDensityOverride()
        {
            var snapshot = SyntheticPublicationScenarioFactory.Create(true); var curves = snapshot.DvhSeries.Where(row => row.Points.Count > 1).Take(3).ToList(); snapshot.DvhSeries = curves; curves.ForEach(row => row.Selected = true);
            var plain = new ReviewSnapshotReportMapper().Map(snapshot); plain.LanguageCode = "de"; TestAssert.False(DdlWriter.WriteToString(Render(plain)).Contains("Dichte"), "Older snapshots do not say, so the table does not either.");
            curves[0].HighResolution = true; curves[1].HighResolution = false; curves[1].AssignedHu = -300; curves[2].HighResolution = false;
            snapshot = ReviewSnapshotJson.Copy(snapshot);
            foreach (string language in new[] { "de", "en" })
            {
                var data = new ReviewSnapshotReportMapper().Map(snapshot); data.LanguageCode = language;
                var table = Render(data).Sections.Cast<Section>().SelectMany(section => section.Elements.Cast<DocumentObject>().OfType<Table>()).First(item => DdlWriter.WriteToString(item.Rows[0]).Contains("Dmean"));
                Func<int, int, string> cell = (row, column) => DdlWriter.WriteToString(table.Rows[row].Cells[column]);
                TestAssert.True(cell(0, 9).Contains(language == "de" ? "Auflösung" : "Resolution") && cell(0, 10).Contains(language == "de" ? "Dichte [HU]" : "Density [HU]"));
                var rows = Enumerable.Range(1, 3).ToDictionary(row => curves.Single(curve => cell(row, 1).Contains(curve.DisplayName)).StableId);
                TestAssert.True(cell(rows[curves[0].StableId], 9).Contains(language == "de" ? "hoch" : "high") && cell(rows[curves[0].StableId], 10).Contains("CT"));
                TestAssert.True(cell(rows[curves[1].StableId], 9).Contains("normal") && cell(rows[curves[1].StableId], 10).Contains("−300"));
                string html = System.Net.WebUtility.HtmlDecode(new HtmlReviewReportRenderer().Render(data)); TestAssert.True(html.Contains("<td>" + (language == "de" ? "hoch" : "high") + "</td>") && html.Contains("<td>−300</td>"));
            }
            var row1 = new ReviewDvhSeriesViewModel(curves[1], true); using (ReviewLanguage.Scope("de")) { TestAssert.Equal("normal", row1.ResolutionText); TestAssert.Equal("−300", row1.DensityText); }
            string view = File.ReadAllText(Path.Combine("ClearPlan.Presentation", "Views", "ReviewWorkspaceView.xaml")); TestAssert.True(view.Contains("{Binding ResolutionText}") && view.Contains("{Binding DensityText}"));
        }

        public static void PlanCheckListsHighResolutionAndDensityOverride()
        {
            var list = new List<StructureDetail> { new StructureDetail { Id = "PTV", HighResolution = true }, new StructureDetail { Id = "Metal", HighResolution = false, AssignedHu = 3000 }, new StructureDetail { Id = "CouchSurface", AssignedHu = -300.4, HighResolution = false, Couch = true } };
            var rows = StructureDetail.Checks(list); TestAssert.Equal("structure-high-resolution,structure-density", string.Join(",", rows.Select(row => row.CheckCode)));
            TestAssert.True(rows.All(row => row.Status == ReviewStatusCodes.Info && row.Severity == ReviewSeverityCodes.Info), "A note, not a deviation.");
            using (ReviewLanguage.Scope("de")) { TestAssert.Equal("Strukturen in hoher Auflösung: PTV.", ReviewLanguage.Text(rows[0].Message)); TestAssert.Equal("Dichteüberschreibung: Metal (3000 HU). Tischmodell: CouchSurface (−300 HU).", ReviewLanguage.Text(rows[1].Message)); }
            using (ReviewLanguage.Scope("en")) TestAssert.Equal("Density override: Metal (3000 HU). Couch model: CouchSurface (−300 HU).", ReviewLanguage.Text(rows[1].Message));
            list.RemoveAt(1); using (ReviewLanguage.Scope("de")) TestAssert.Equal("Dichteüberschreibung nur im Tischmodell: CouchSurface (−300 HU).", ReviewLanguage.Text(StructureDetail.Checks(list)[1].Message));
            TestAssert.Equal(0, StructureDetail.Checks(new[] { new StructureDetail { Id = "Heart", HighResolution = false } }).Count);
            var unread = StructureDetail.Checks(null); TestAssert.Equal(1, unread.Count); TestAssert.Equal(ReviewStatusCodes.NotEvaluated, unread[0].Status, "Not readable is not the same as none.");
        }

        public static void ChartUsesTheFullWidthAndTheTableStaysSmall()
        {
            var data = new ReviewSnapshotReportMapper().Map(SyntheticPublicationScenarioFactory.Create(true)); data.LanguageCode = "de";
            var some = data.DvhSeries.First(row => row.Selected);
            for (int i = 0; i < 40; i++) data.DvhSeries.Add(new ReviewReportDvhSeries { StableId = "x" + i, StructureId = "Organ " + i, DisplayName = "Organ " + i, ColorHex = "#3366AA", LineStyle = "solid", Selected = true, Points = some.Points, Statistics = some.Statistics });
            var document = Render(data); var wide = document.Sections.Cast<Section>().First(section => section.Elements.Cast<DocumentObject>().Any(item => item is Paragraph && DdlWriter.WriteToString(item).Contains("DVH-Statistik")));
            var items = wide.Elements.Cast<DocumentObject>().ToList(); int heading = items.FindIndex(item => item is Paragraph && DdlWriter.WriteToString(item).Contains("DVH-Statistik"));
            var chart = items.Take(heading).OfType<global::MigraDoc.DocumentObjectModel.Shapes.Image>().Last(); var table = items.Skip(heading).OfType<Table>().First();
            double content = 29.7 - 2 * 1.2;
            TestAssert.True(chart.Width.Centimeter > content - 0.3, "Chart width " + chart.Width.Centimeter);
            TestAssert.True(table.Format.Font.Size.Point <= 7.5 && table.TopPadding.Millimeter <= 0.3, "Compact table");
            TestAssert.True(table.Rows[0].HeadingFormat, "A table that runs on repeats its header.");
        }

        public static void DoseAxisHasRoundSteps()
        {
            var step = typeof(ClearPlan.Reporting.MigraDoc.ReportPdf).Assembly.GetTypes().Single(type => type.Name == "ReviewImageRenderer").GetMethod("DoseStep", System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Public);
            TestAssert.NotNull(step, "The report axis needs round dose steps.");
            TestAssert.Equal("10,5,20,1,0.1", string.Join(",", new[] { 65.0, 48.3, 110, 7, 1 }.Select(max => ((double)step.Invoke(null, new object[] { max })).ToString(System.Globalization.CultureInfo.InvariantCulture))));
        }

        public static void CtPixelsAreInterpolatedSmoothly()
        {
            var image = new ReviewPlanImage { Kind = "coronal", SourceStatus = "available", WidthPixels = 8, HeightPixels = 8, PixelSpacingXMillimeters = 1, PixelSpacingYMillimeters = 5, GrayscalePixels = Enumerable.Range(0, 64).Select(i => (byte)(i / 8 < 4 ? 40 : 200)).ToArray(), Overlays = new List<ReviewImageOverlay>() };
            using (var stream = new MemoryStream(ClearPlan.Rendering.PlanImageRenderer.Render(image, false, false, false))) using (var bitmap = new Bitmap(stream))
            {
                var column = Enumerable.Range(200, 1040).Select(y => (int)bitmap.GetPixel(720, y).G).ToList();
                TestAssert.True(column.Zip(column.Skip(1), (a, b) => Math.Abs(a - b)).Max() < 20, "Thick slices must not print as hard steps.");
                TestAssert.True(Math.Abs(column[0] - 40) < 8 && Math.Abs(column.Last() - 200) < 8, "Gray values away from the edge are unchanged: " + column[0] + "/" + column.Last());
                TestAssert.True(Math.Abs(column.FindIndex(value => value > 120) + 200 - 720) < 12, "The edge stays where it is.");
                var left = Enumerable.Range(62, 100).Select(x => (int)bitmap.GetPixel(x, 400).G); // no dark seam from sampling beyond the border
                TestAssert.True(left.Where(value => value > 0).Count() == 100);
            }
        }

        public static void ReportAndReviewDoNotAskToCheck()
        {
            foreach (string language in new[] { "de", "en" })
                using (ReviewLanguage.Scope(language))
                {
                    var data = new ReviewSnapshotReportMapper().Map(SyntheticGoalSourceScenario.Create()); data.LanguageCode = language;
                    foreach (string text in new[] { DdlWriter.WriteToString(Render(data)), new HtmlReviewReportRenderer().Render(data) })
                        foreach (string phrase in new[] { "Vor Gebrauch", "Bitte pr", "Check before use", "Please check", "im TPS pr", "in the TPS" })
                            TestAssert.False(text.Contains(phrase), language + ": " + phrase);
                    foreach (var origin in new[] { new double[] { 0, 0, 0 }, new double[] { 1, 2, 3 } })
                    {
                        var setup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, origin, new[] { new CouchShiftField { Id = "1", IsocenterMm = new double[] { 1, 1, 1 } } });
                        foreach (string text in CouchShiftCalculator.Checks(setup).Select(row => ReviewLanguage.Text(row.Message)).Concat(new[] { CouchShiftText.Hint(setup) }))
                            TestAssert.False(text.Contains("prüfen") || text.Contains("Check ") || text.Contains("must "), text);
                    }
                }
        }

        private static List<ReviewDvhSeries> Series()
        {
            Func<string, string, string, string, ReviewDvhSeries> make = (id, kind, role, reason) => new ReviewDvhSeries { StructureId = id, DisplayName = id, TargetKind = kind, Role = role, SelectionReason = reason, ColorHex = "#336699", LineStyle = "solid",
                Points = new List<ReviewDvhPoint> { new ReviewDvhPoint { DoseGy = 0, VolumePercent = 100 }, new ReviewDvhPoint { DoseGy = 50, VolumePercent = 0 } } };
            var helper = make("helper", "", ReviewDvhRoleCodes.Other, "none"); helper.SelectedInEclipse = true;
            return new List<ReviewDvhSeries> { make("goal", "", ReviewDvhRoleCodes.OrganAtRisk, "goal"), make("ptv", "PTV", ReviewDvhRoleCodes.Target, "none"), make("ctv", "CTV", ReviewDvhRoleCodes.Target, "none"), make("itv", "ITV", ReviewDvhRoleCodes.Target, "none"),
                make("gtv", "GTV", ReviewDvhRoleCodes.Target, "none"), make("organ", "", ReviewDvhRoleCodes.OrganAtRisk, "none"), helper, make("body", "", ReviewDvhRoleCodes.External, "none") };
        }
        private static string Shown(IEnumerable<ReviewDvhSeries> rows) { return string.Join("|", rows.Where(row => DvhSelectionPolicy.IsDefault(row, DisplayPreferences.Current)).Select(row => row.StructureId)); }
        private static Document Render(ReviewReportDocument data) { return (Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data }); }
        private static string Rows(ReviewReportDocument data)
        {
            var section = new Document().AddSection();
            typeof(ReportPdf).GetMethod("AddDvhRows", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { section, data.VisibleDvhSeries() });
            string html = new HtmlReviewReportRenderer().Render(data); int start = html.IndexOf("id=\"dvh\"", StringComparison.Ordinal);
            string part = html.Substring(start, html.IndexOf("</section>", start, StringComparison.Ordinal) - start), pdf = DdlWriter.WriteToString(section.Document);
            TestAssert.Equal(part.Contains("UNTICKED_TARGET"), pdf.Contains("UNTICKED_TARGET"), "PDF and HTML agree."); return pdf;
        }
        private static void With(Action<DisplayPreferences> change, Action check)
        {
            var before = DisplayPreferences.Current;
            try { DisplayPreferences.Current = new DisplayPreferences(); if (change != null) DisplayPreferences.Update(change); check(); } finally { DisplayPreferences.Current = before; }
        }
    }
}
