using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using ClearPlan.Core.Localization;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Core.Simulation;
using ClearPlan.Presentation.ViewModels;
using ClearPlan.Rendering;
using ClearPlan.Reporting;
using ClearPlan.Reporting.MigraDoc;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.IO;
using Newtonsoft.Json;

namespace ClearPlan.Core.Tests
{
    /// <summary>Setup fields for the isocenter verification: stored DRR in the beam frame, field table, report page and viewer.</summary>
    internal static class SetupFieldTests
    {
        // One bright pixel is placed where a known patient point falls on the stored image; it must land on the same point in the beam frame.
        public static void StoredImageIsMappedByItsPatientGeometry()
        {
            var point = new BeamPoint3D(22, -14, 31);
            var gantry = new Func<double, BeamPoint3D>(angle => new BeamPoint3D(1000 * Math.Sin(angle * Math.PI / 180), -1000 * Math.Cos(angle * Math.PI / 180), 0));
            foreach (double angle in new[] { 0.0, 90, 270, 35 })
                foreach (double rotation in new[] { 0.0, 90 })
                    foreach (bool feetFirst in new[] { false, true })
                        foreach (double distance in new[] { 0.0, 500 })
                            foreach (int mirror in new[] { 1, -1 })
                            {
                                // Feet first: the patient lies turned by 180 degrees about the vertical axis.
                                Func<BeamPoint3D, BeamPoint3D> turn = p => feetFirst ? new BeamPoint3D(-p.X, p.Y, -p.Z) : p;
                                var frame = MeshTargetProjector.CreateFrame(new BeamPoint3D(), turn(gantry(angle)), turn(gantry(0)), turn(gantry(90)), rotation * Math.PI / 180);
                                var plane = Plane(frame, distance, mirror, turn(point));
                                var image = ReferenceImageResampler.Create(plane, frame, 60, 240);
                                int brightest = Array.IndexOf(image.GrayscalePixels, image.GrayscalePixels.Max());
                                double x = -60 + (brightest % 240 + 0.5) * 0.5, y = 60 - (brightest / 240 + 0.5) * 0.5;
                                var expected = MeshTargetProjector.ProjectPoint(turn(point), frame);
                                TestAssert.True(Math.Abs(x - expected.X) < 1.1 && Math.Abs(y - expected.Y) < 1.1,
                                    string.Format("Gantry {0}, rotation {1}, feet first {2}, plane {3}, mirror {4}: {5}/{6} instead of {7}/{8}", angle, rotation, feetFirst, distance, mirror, x, y, expected.X, expected.Y));
                            }
        }

        // Eclipse gives no position for a stored field image. It is centred on the isocenter in the isocenter plane and does not turn with the collimator.
        public static void ImageWithoutPositionIsPlacedInTheUnturnedFieldFrame()
        {
            foreach (double gantry in new[] { 0.0, 90, 180, 270 }) foreach (double rotation in new[] { 0.0, 30, -7 })
            {
                var unturned = SyntheticDrrFactory.CreateHfsFrame(gantry, 0, 0, 1000);
                var turned = SyntheticDrrFactory.CreateHfsFrame(gantry, rotation, 0, 1000);
                var values = new float[512 * 512]; const int column = 330, row = 190;
                values[row * 512 + column] = 100;
                var plane = ReferenceImagePlane.CentredOnField(512, 512, 500.0 / 512, 500.0 / 512, values, unturned);
                var image = ReferenceImageResampler.Create(plane, turned, 120, 480);
                int brightest = Array.IndexOf(image.GrayscalePixels, image.GrayscalePixels.Max());
                double x = -120 + (brightest % 480 + 0.5) * 0.5, y = 120 - (brightest / 480 + 0.5) * 0.5;
                double u = (column - 255.5) * 500 / 512, v = (255.5 - row) * 500 / 512;
                var expected = MeshTargetProjector.ProjectPoint(new BeamPoint3D(unturned.XAxis.X * u + unturned.YAxis.X * v, unturned.XAxis.Y * u + unturned.YAxis.Y * v, unturned.XAxis.Z * u + unturned.YAxis.Z * v), turned);
                TestAssert.True(Math.Abs(x - expected.X) < 1.1 && Math.Abs(y - expected.Y) < 1.1, gantry + "/" + rotation + ": " + x + "/" + y + " instead of " + expected.X + "/" + expected.Y);
            }
            TestAssert.Throws<ArgumentException>(() => ReferenceImagePlane.CentredOnField(512, 512, 0.1, 0.1, new float[512 * 512], SyntheticDrrFactory.CreateHfsFrame(0, 0, 0, 1000)), "A 5 cm image is no field DRR.");
        }

        public static void ImageWithoutUsableGeometryIsRefused()
        {
            var frame = SyntheticDrrFactory.CreateHfsFrame(0, 0, 0, 1000);
            var plane = Plane(frame, 0, 1, new BeamPoint3D(1, 2, 3));
            plane.YAxis = plane.XAxis;
            TestAssert.Throws<ArgumentException>(() => ReferenceImageResampler.Create(plane, frame, 60, 64));
            plane = Plane(SyntheticDrrFactory.CreateHfsFrame(90, 0, 0, 1000), 0, 1, new BeamPoint3D(1, 2, 3));
            TestAssert.Throws<ArgumentException>(() => ReferenceImageResampler.Create(plane, frame, 60, 64), "A lateral image is no image of an anterior field.");
            plane = Plane(frame, 0, 1, new BeamPoint3D(1, 2, 3)); plane.SpacingX = 0;
            TestAssert.Throws<ArgumentException>(() => ReferenceImageResampler.Create(plane, frame, 60, 64));
        }

        public static void SetupFieldsStayOutOfTheAnalysisButSurviveTheCopy()
        {
            var analysis = Analysis();
            double? total = analysis.TotalMetersetMu; int beams = analysis.Beams.Count;
            var copy = PlanAnalysisSnapshot.Copy(analysis);
            TestAssert.Equal(3, copy.SetupFields.Count); TestAssert.Equal(beams, copy.Beams.Count); TestAssert.Equal(total, copy.TotalMetersetMu);
            var field = copy.SetupFields[1]; var cp = field.ControlPoints[0];
            TestAssert.True(field.IsSetupField); TestAssert.Equal<double?>(918, field.SsdMm);
            TestAssert.True(cp.BevImage.GrayscalePixels.Length > 0 && !ReferenceEquals(cp.BevImage.GrayscalePixels, analysis.SetupFields[1].ControlPoints[0].BevImage.GrayscalePixels));
            TestAssert.Equal(75.0, cp.Aperture.Jaws.X2); TestAssert.NotNull(cp.ReferencePointMm);
            TestAssert.False(JsonConvert.SerializeObject(new ReviewPlanAnalysis()).Contains("SetupFields"), "Older snapshots stay as they were.");
        }

        public static void FieldTableListsSetupFieldsFirst()
        {
            var data = Create("de");
            var rows = Lines(data);
            TestAssert.Equal("CBCT,Setup AP,Setup LAT", string.Join(",", rows.Take(3).Select(row => row[0])));
            var headings = Headings();
            TestAssert.Equal("Setup-Feld", rows[0][headings.IndexOf("MU")]);
            TestAssert.Equal("15.0 × 15.0", rows[0][headings.IndexOf("X × Y [cm]")]);
            TestAssert.Equal("91.8", rows[2][headings.IndexOf("SSD [cm]")]); TestAssert.Equal("–", rows[0][headings.IndexOf("SSD [cm]")]);
            TestAssert.Equal("90°", rows[2][headings.IndexOf("Gantry")]); TestAssert.Equal("1", rows[0][headings.IndexOf("Iso")]);
            TestAssert.True(rows.Count > 3 && rows.Skip(3).All(row => row[headings.IndexOf("MU")] != "Setup-Feld"));
            using (ReviewLanguage.Scope("en")) TestAssert.Equal("Setup field", Lines(data)[0][headings.IndexOf("MU")]);
        }

        public static void IsocenterIsGivenInUserCoordinates()
        {
            var setup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, new double[] { 10, -20, 30 },
                new[] { new CouchShiftField { Id = "Setup AP", IsSetupField = true, IsocenterMm = new double[] { 30, -70, 60 } } });
            TestAssert.Equal("X 2.00 · Y −5.00 · Z 3.00 cm", CouchShiftText.UserCoordinates(setup.Shifts[0]));
            // The same patient point lying prone: Eclipse turns the user axes with the patient position.
            setup = CouchShiftCalculator.Build("HeadFirstProne", "HeadFirstProne", true, new double[] { 10, -20, 30 },
                new[] { new CouchShiftField { Id = "Setup AP", IsSetupField = true, IsocenterMm = new double[] { 30, -70, 60 } } });
            TestAssert.Equal("X −2.00 · Y 5.00 · Z 3.00 cm", CouchShiftText.UserCoordinates(setup.Shifts[0]));
            string ddl = Ddl(Create("de"));
            TestAssert.True(ddl.Contains("Isozentrum in Benutzerkoordinaten") && ddl.Contains("X 2.00 · Y −5.00 · Z 3.00 cm"));
            TestAssert.True(ddl.Contains("CBCT, Setup AP, Setup LAT"), "The setup fields of the isocenter are named at the shift.");
        }

        public static void ReportShowsOneImagePerSetupFieldAndNamesTheMissing()
        {
            foreach (string language in new[] { "de", "en" })
            {
                var data = Create(language);
                string ddl = Ddl(data), html = Html(data), heading = language == "de" ? "Setup-Felder | Isozentrumsverifikation" : "Setup fields | Isocenter verification";
                TestAssert.True(ddl.Contains(heading), heading); TestAssert.True(html.Contains(heading));
                string missing = language == "de" ? "Ohne hinterlegte DRR: CBCT" : "Without a stored DRR: CBCT";
                TestAssert.True(ddl.Contains(missing), missing); TestAssert.True(html.Contains(missing));
                TestAssert.Equal(2, Regex.Matches(html, "class=\"setup-image\"").Count);
                TestAssert.True(ddl.IndexOf(heading, StringComparison.Ordinal) > ddl.IndexOf("Tischverschiebung", StringComparison.Ordinal));
                data.IncludeSetupFields = false;
                TestAssert.False(Ddl(data).Contains(heading), "Switched off."); TestAssert.False(Html(data).Contains(heading));
                TestAssert.True(Lines(data).Count > 3, "The table keeps the setup fields.");
            }
        }

        public static void PlanWithoutSetupFieldsSaysSo()
        {
            var data = Create("de"); data.PlanAnalysis.SetupFields.Clear();
            string ddl = Ddl(data);
            TestAssert.False(ddl.Contains("Isozentrumsverifikation")); TestAssert.True(ddl.Contains("Der Plan enthält keine Setup-Felder."));
            data = Create("de"); foreach (var field in data.PlanAnalysis.SetupFields) field.ControlPoints[0].BevImage = null;
            ddl = Ddl(data);
            TestAssert.False(ddl.Contains("Isozentrumsverifikation"), "No page without any image.");
            TestAssert.True(ddl.Contains("An den Setup-Feldern ist keine DRR hinterlegt."));
        }

        public static void SetupImageMarksJawsIsocenterAndUserOrigin()
        {
            var field = Analysis().SetupFields[0]; var cp = field.ControlPoints[0];
            byte[] with = BeamEyeViewRenderer.RenderSetupField(field, true);
            using (var stream = new MemoryStream(with)) using (var bitmap = new System.Drawing.Bitmap(stream))
            {
                TestAssert.Equal(bitmap.Width, bitmap.Height, "Square picture without the information rail.");
                TestAssert.True(Count(bitmap, c => c.R > 245 && Math.Abs(c.G - 149) < 12 && c.B < 20) > 400, "Jaw frame in its standard color.");
                TestAssert.True(Count(bitmap, IsOriginColour) > 60, "User origin cross.");
            }
            cp.ReferencePointMm = null;
            using (var stream = new MemoryStream(BeamEyeViewRenderer.RenderSetupField(field, true))) using (var bitmap = new System.Drawing.Bitmap(stream))
                TestAssert.Equal(0, Count(bitmap, IsOriginColour), "No origin, no cross.");
        }

        public static void ViewerHasNoTargetOrLeafTextOnSetupImages()
        {
            var field = SyntheticGoalSourceScenario.Create().PlanAnalysis.SetupFields[0]; var cp = field.ControlPoints[0];
            byte[] plain = BeamEyeViewRenderer.RenderGui(field, cp, cp.BevImage, true, true, "drr");
            byte[] withTargets = BeamEyeViewRenderer.RenderGui(field, cp, cp.BevImage, true, true, "drr+ptv");
            TestAssert.True(plain.SequenceEqual(withTargets), "Setup images must not carry the target note of the treatment view.");
        }

        public static void ViewerOffersSetupFieldsWithoutTouchingThePlots()
        {
            var model = new PlanAnalysisViewModel(Analysis(), true);
            var beam = model.SelectedBeam;
            TestAssert.Equal(model.Beams.Count + 3, model.BevFields.Count); TestAssert.True(ReferenceEquals(beam, model.SelectedBevField));
            model.SelectedBevField = model.BevFields.Last(field => field.BeamId == "Setup AP");
            TestAssert.True(ReferenceEquals(beam, model.SelectedBeam), "Plots and tables keep the treatment field.");
            TestAssert.Equal("Setup AP", model.SelectedBevField.BeamId); TestAssert.Equal(0, model.MaximumControlPointPosition);
            TestAssert.True(ReferenceEquals(model.SelectedBevField.ControlPoints[0], model.SelectedControlPoint));
            model.ActivateBevAsync().Wait(5000); TestAssert.NotNull(model.BevImageSource);
            TestAssert.False(model.GenerateDrrCommand.CanExecute(null), "Setup images are read from the plan, never calculated here.");
            model.SelectedBevField = model.BevFields.Last(field => field.BeamId == "CBCT"); model.ActivateBevAsync().Wait(5000);
            TestAssert.True(model.SelectedControlPoint.BevImage == null && model.BevStatusText.Contains("keine DRR hinterlegt"), model.BevStatusText);
            model.SelectedBeam = model.Beams.Last();
            TestAssert.True(ReferenceEquals(model.Beams.Last(), model.SelectedBevField), "Choosing a treatment field leaves the setup field.");
            string xaml = Source("ClearPlan.Presentation", "Views", "BeamEyeView.xaml");
            TestAssert.True(xaml.Contains("{Binding BevFields}") && xaml.Contains("{Binding SelectedBevField}"));
            TestAssert.True(Source("ClearPlan.Presentation", "Views", "ReviewWorkspaceView.xaml").Contains("IncludeSetupFields"));
        }

        public static void PlanHeaderShowsCalculationNormalizationAndApproval()
        {
            var data = Create("de");
            foreach (string text in new[] { "AAA 18.0", "CT-Auflösung:", "0.98 × 0.98 mm, Schichtdicke 2.0 mm", "Dosisauflösung:", "2.5 × 2.5 mm, Schichtdicke 3.0 mm", "Bolus 5 mm", "Ref PTV", "Freigabe Planung", "Structure Set:", "STR_1" })
                TestAssert.True(Ddl(data).Contains(text), "Missing: " + text);
            TestAssert.True(Ddl(data).Contains("Beispiel, Anna")); data.PatientDisplayLabel = "Pseudonym: X1"; data.Synthetic = false;
            TestAssert.False(Ddl(data).Contains("Beispiel, Anna"), "A pseudonymised report names no staff either.");
            TestAssert.False(JsonConvert.SerializeObject(data.TreatmentSetup).Contains("Beispiel"), "Staff names never enter stored snapshots.");
            data.TreatmentSetup.CalculationModel = null; data.TreatmentSetup.DoseResolutionMm = null; data.TreatmentSetup.BolusIds.Clear();
            string ddl = Ddl(data); TestAssert.False(ddl.Contains("Berechnung:"), "No dose, no line."); TestAssert.False(ddl.Contains("Bolus:"));
        }

        public static void ReportNamesCreatorAndBothApprovers()
        {
            foreach (string language in new[] { "de", "en" })
            {
                var data = Create(language); string ddl = Ddl(data).Replace("\r", "").Replace("\n", " ");
                foreach (string name in new[] { "Beispiel, Berta", "Beispiel, Anna", "Beispiel, Carl" }) TestAssert.True(ddl.Contains(name), language + ": " + name);
                string html = System.Net.WebUtility.HtmlDecode(new HtmlReviewReportRenderer().Render(data));
                TestAssert.True(html.Contains("Beispiel, Berta") && html.Contains("Beispiel, Carl"));
                data.PatientDisplayLabel = "Pseudonym: X1"; data.Synthetic = false; TestAssert.False(Ddl(data).Contains("Beispiel,"), "A pseudonymised report names no staff.");
            }
        }

        public static void StaffNamesSurviveTheSessionCopyButNotTheStoredText()
        {
            var snapshot = SyntheticScenarioFactory.Create("mixed-review");
            snapshot.TreatmentSetup = new ReviewTreatmentSetup { Creator = "Beispiel, Berta", PlanningApprover = "Beispiel, Anna", TreatmentApprover = "Beispiel, Carl" };
            var copy = ReviewSnapshotJson.Copy(snapshot);
            TestAssert.False(ReferenceEquals(copy.TreatmentSetup, snapshot.TreatmentSetup));
            TestAssert.Equal("Beispiel, Berta|Beispiel, Anna|Beispiel, Carl", string.Join("|", copy.TreatmentSetup.Creator, copy.TreatmentSetup.PlanningApprover, copy.TreatmentSetup.TreatmentApprover));
            TestAssert.False(ReviewSnapshotJson.Serialize(snapshot).Contains("Beispiel"), "Names stay out of every stored snapshot.");
            snapshot.TreatmentSetup = null; TestAssert.Equal(null, ReviewSnapshotJson.Copy(snapshot).TreatmentSetup);
            string host = Source("ClearPlan.Script", "Review", "ClinicalReviewWorkspaceHost.cs");
            TestAssert.False(host.Contains("ReviewSnapshotJson.Deserialize("), "The analysis step must copy with names, or the report loses them.");
        }

        public static void CreatorComesFromThePlanOrItsFirstEntry()
        {
            var history = new[] { new PlanHistoryEntry { Status = "PlanningApproved", UserId = "D\\phys", UserName = "Beispiel, Anna", Time = new DateTime(2026, 12, 3) },
                new PlanHistoryEntry { Status = "ExternallyApproved", UserId = "x", UserName = "Extern", Time = new DateTime(2026, 12, 1) },
                new PlanHistoryEntry { Status = "UnApproved", UserId = "D\\plan", UserName = "Beispiel, Berta", Time = new DateTime(2026, 12, 2) } };
            TestAssert.Equal("Beispiel, Berta", PlanHistoryEntry.CreatorName(null, history), "Without a creator field: whoever entered the plan first, not the external approval.");
            TestAssert.Equal("Beispiel, Anna", PlanHistoryEntry.CreatorName("d\\PHYS", history), "A user ID is shown with the name Eclipse knows for it.");
            TestAssert.Equal("other", PlanHistoryEntry.CreatorName("D\\other", history), "Unknown ID without the domain.");
            TestAssert.Equal(null, PlanHistoryEntry.CreatorName(" ", new PlanHistoryEntry[0]));
            TestAssert.Equal(null, PlanHistoryEntry.CreatorName(null, null));
            TestAssert.Equal(null, PlanHistoryEntry.CreatorName(null, history.Take(2)), "Only an external approval: nobody is named.");
        }

        public static void DoseWithoutAlgorithmIsImportedDose()
        {
            var data = Create("de"); data.TreatmentSetup.CalculationModel = null;
            TestAssert.True(Ddl(data).Contains("Imported dose")); data.LanguageCode = "en"; TestAssert.True(Ddl(data).Contains("Imported dose"));
            data.TreatmentSetup.CalculationModel = "AAA_18.0.1"; TestAssert.False(Ddl(data).Contains("Imported dose"));
        }

        public static void ResolutionOfImageAndDoseIsAlwaysGiven()
        {
            var data = Create("en"); string html = System.Net.WebUtility.HtmlDecode(new HtmlReviewReportRenderer().Render(data));
            foreach (string text in new[] { "CT resolution:", "0.98 × 0.98 mm, slice thickness 2.0 mm", "Dose resolution:", "2.5 × 2.5 mm, slice thickness 3.0 mm" }) TestAssert.True(Ddl(data).Contains(text) && html.Contains(text), text);
            data.TreatmentSetup.ImageResolutionMm = null; data.TreatmentSetup.DoseResolutionMm = new[] { 2.5, double.NaN, 3 };
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("en"))
            {
                var pairs = ReportPdfPairs(data); TestAssert.Equal("unavailable", pairs["CT resolution:"]); TestAssert.Equal("unavailable", pairs["Dose resolution:"], "A missing value is named, never guessed.");
            }
        }
        private static Dictionary<string, string> ReportPdfPairs(ReviewReportDocument data)
        {
            var pairs = (List<KeyValuePair<string, string>>)typeof(ReportPdf).GetMethod("PatientPairs", BindingFlags.Static | BindingFlags.NonPublic).Invoke(null, new object[] { data, data.Plans[0], data.TreatmentSetup });
            return pairs.Concat((List<KeyValuePair<string, string>>)typeof(ReportPdf).GetMethod("PrescriptionPairs", BindingFlags.Static | BindingFlags.NonPublic).Invoke(null, new object[] { data.Plans[0], data.TreatmentSetup, null })).ToDictionary(pair => pair.Key, pair => pair.Value);
        }

        public static void ModesAndSandboxCoverSetupFields()
        {
            var snapshot = SyntheticScenarioFactory.Create("mixed-review"); snapshot.PlanAnalysis = Analysis();
            TestAssert.True(ReviewSnapshotValidator.Validate(snapshot).IsValid);
            snapshot.PlanAnalysis.SetupFields[0].ControlPoints[0].BevImage.Synthetic = false;
            TestAssert.False(ReviewSnapshotValidator.Validate(snapshot).IsValid, "Clinical pixels never enter a synthetic case.");
        }

        public static void DemoCaseHasSetupFieldsWithImages()
        {
            var snapshot = SyntheticGoalSourceScenario.Create();
            TestAssert.Equal(3, snapshot.PlanAnalysis.SetupFields.Count);
            TestAssert.Equal(2, snapshot.PlanAnalysis.SetupFields.Count(field => field.ControlPoints[0].BevImage != null));
            TestAssert.True(snapshot.TreatmentSetup.Shifts.Single().FieldIds.Take(3).SequenceEqual(snapshot.PlanAnalysis.SetupFields.Select(field => field.BeamId).OrderBy(id => id, NaturalOrder.Instance)));
            TestAssert.True(ReviewSnapshotValidator.Validate(snapshot).IsValid);
        }

        public static void EclipseReaderOnlyReads()
        {
            string code = Source("ClearPlan.Script", "Review", "EsapiSetupFieldBuilder.cs");
            foreach (string required in new[] { "b.IsSetupField", "ReferenceImage", "GetSourceLocation", "CentredOnField", "ReferencePoint(plan)", "ReferenceImageResampler.Create" })
                TestAssert.True(code.Contains(required), required);
            foreach (string forbidden in new[] { "BeginModifications", "CreateOrReplaceDRR", "AddSetupBeam", "ApplyParameters" }) TestAssert.False(code.Contains(forbidden), forbidden);
            TestAssert.True(Source("ClearPlan.Script", "Review", "EsapiPlanAnalysisBuilder.cs").Contains("EsapiSetupFieldBuilder.Build("));
        }

        private static ReferenceImagePlane Plane(BeamProjectionFrame frame, double beyondIsocenter, int mirror, BeamPoint3D bright)
        {
            const int size = 400; const double spacing = 0.5;
            Func<BeamPoint3D, BeamPoint3D, double, BeamPoint3D> add = (a, b, k) => new BeamPoint3D(a.X + b.X * k, a.Y + b.Y * k, a.Z + b.Z * k);
            var toIso = new BeamPoint3D((frame.Isocenter.X - frame.Source.X) / 1000, (frame.Isocenter.Y - frame.Source.Y) / 1000, (frame.Isocenter.Z - frame.Source.Z) / 1000);
            var centre = add(frame.Isocenter, toIso, beyondIsocenter);
            var x = add(new BeamPoint3D(), frame.XAxis, mirror); var y = add(new BeamPoint3D(), frame.YAxis, -1);
            double scale = (1000 + beyondIsocenter) / 1000, pixel = spacing * scale, half = (size - 1) / 2.0 * pixel;
            var plane = new ReferenceImagePlane { Width = size, Height = size, SpacingX = pixel, SpacingY = pixel, Origin = add(add(centre, x, -half), y, -half), XAxis = x, YAxis = y, Values = new float[size * size] };
            var target = MeshTargetProjector.ProjectPoint(bright, frame);
            int column = (int)Math.Round((mirror * target.X * scale + half) / pixel), row = (int)Math.Round((-target.Y * scale + half) / pixel);
            for (int dy = -1; dy <= 1; dy++) for (int dx = -1; dx <= 1; dx++) plane.Values[(row + dy) * size + column + dx] = dx == 0 && dy == 0 ? 100 : 60;
            return plane;
        }

        private static ReviewPlanAnalysis Analysis()
        {
            var analysis = SyntheticPlanAnalysisFactory.Create(true, true);
            analysis.SetupFields = SyntheticSetupFieldFactory.Create(new double[] { 30, -70, 60 }, new double[] { 10, -20, 30 }, analysis.Beams[0].MachineId);
            return analysis;
        }

        private static ReviewReportDocument Create(string language)
        {
            var snapshot = SyntheticScenarioFactory.Create("mixed-review");
            snapshot.PlanImages = SyntheticPlanImageFactory.Create(snapshot.ActivePlanKey); snapshot.PlanAnalysis = Analysis();
            snapshot.TreatmentSetup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, new double[] { 10, -20, 30 },
                snapshot.PlanAnalysis.SetupFields.Concat(snapshot.PlanAnalysis.Beams).Select(beam => new CouchShiftField { Id = beam.BeamId, IsSetupField = beam.IsSetupField, IsocenterMm = new double[] { 30, -70, 60 } }));
            var setup = snapshot.TreatmentSetup;
            setup.CalculationModel = "AAA 18.0"; setup.DoseResolutionMm = new[] { 2.5, 2.5, 3 }; setup.ImageResolutionMm = new[] { 0.9766, 0.9766, 2 }; setup.PrimaryReferencePointId = "Ref PTV"; setup.StructureSetId = "STR_1"; setup.BolusIds.Add("Bolus 5 mm");
            setup.PlanningApprovalDate = "28.12.2026"; setup.PlanningApprover = "Beispiel, Anna"; setup.Creator = "Beispiel, Berta"; setup.TreatmentApprovalDate = "28.12.2026"; setup.TreatmentApprover = "Beispiel, Carl";
            var data = new ReviewSnapshotReportMapper().Map(snapshot); data.LanguageCode = language;
            return data;
        }

        private static string Source(params string[] parts)
        {
            var root = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            while (root != null && !File.Exists(Path.Combine(root.FullName, "ClearPlan.sln"))) root = root.Parent;
            return File.ReadAllText(Path.Combine(new[] { root.FullName }.Concat(parts).ToArray()));
        }
        private static bool IsOriginColour(System.Drawing.Color c) { return c.R < 90 && c.G > 200 && c.B > 200; }
        private static int Count(System.Drawing.Bitmap bitmap, Func<System.Drawing.Color, bool> match)
        { int n = 0; for (int y = 0; y < bitmap.Height; y++) for (int x = 0; x < bitmap.Width; x++) if (match(bitmap.GetPixel(x, y))) n++; return n; }
        private static List<string> Headings() { return ((string[])typeof(ReportPdf).GetField("FieldHeadings", BindingFlags.Static | BindingFlags.NonPublic).GetValue(null)).ToList(); }
        private static List<string[]> Lines(ReviewReportDocument data)
        { return (List<string[]>)typeof(ReportPdf).GetMethod("FieldLines", BindingFlags.Static | BindingFlags.NonPublic).Invoke(null, new object[] { data.PlanAnalysis, data.TreatmentSetup }); }
        private static string Html(ReviewReportDocument data) { return new HtmlReviewReportRenderer().Render(data); }
        private static string Ddl(ReviewReportDocument data)
        { return DdlWriter.WriteToString((Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(new ReportPdf(), new object[] { data })); }
    }
}
