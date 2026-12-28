using System;
using System.Collections.Generic;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Rendering;

namespace ClearPlan.Core.Tests
{
    /// <summary>GUI-only tight frames (2026-11-20): outermost shown isodose + 10 mm for CT planes,
    /// outermost opening or jaw + 10 mm over all control points for the BEV.</summary>
    internal static class GuiTightFrameTests
    {
        public static void IsodoseFit()
        {
            var image = new ReviewPlanImage { WidthPixels = 200, HeightPixels = 200,
                PixelSpacingXMillimeters = 1, PixelSpacingYMillimeters = 2, IsocenterPixelX = 100, IsocenterPixelY = 100 };
            TestAssert.True(PlanImageViewport.CalculateIsodoseFit(image, 10) == null, "Without isodoses the caller keeps the default frame.");
            var path = new ReviewImagePath { Closed = true };
            foreach (var p in new[] { new[] { 80.0, 90.0 }, new[] { 130.0, 90.0 }, new[] { 130.0, 110.0 }, new[] { 80.0, 110.0 } })
                path.Points.Add(new ReviewImagePoint { X = p[0], Y = p[1] });
            image.Overlays.Add(new ReviewImageOverlay { Kind = "isodose", SourceStatus = ReviewStatusCodes.Available, DoseGy = 10, Paths = new List<ReviewImagePath> { path } });
            image.Overlays.Add(new ReviewImageOverlay { Kind = "structure", SourceStatus = ReviewStatusCodes.Available,
                Paths = new List<ReviewImagePath> { new ReviewImagePath { Points = { new ReviewImagePoint { X = 0, Y = 0 }, new ReviewImagePoint { X = 199, Y = 199 } } } } });
            var fit = PlanImageViewport.CalculateIsodoseFit(image, 10);
            TestAssert.NotNull(fit);
            // Width 50 px x 1 mm = 50 mm, height 20 px x 2 mm = 40 mm -> half 25 mm + 10 mm margin; structures are ignored.
            TestAssert.True(Math.Abs(fit.HalfExtentMillimeters - 35) < 1e-9, "Half extent was " + fit.HalfExtentMillimeters);
            TestAssert.True(Math.Abs(fit.CenterPixelX - 105) < 1e-9 && Math.Abs(fit.CenterPixelY - 100) < 1e-9);
            TestAssert.True(fit.MapX(80) > 0 && fit.MapX(130) < 1 && fit.MapY(90) > 0 && fit.MapY(110) < 1, "Isodose must stay inside the frame.");
            // The GUI uses the tight frame; the report path keeps the 2%-region/full-CT frame.
            TestAssert.True(Math.Abs(PlanImageRenderer.CalculateGuiViewport(image, true).HalfExtentMillimeters - 35) < 1e-9);
            TestAssert.True(PlanImageRenderer.CalculateViewport(image, true).HalfExtentMillimeters > 35);
        }

        public static void ReferenceIsodoseFit()
        {
            var image = new ReviewPlanImage { WidthPixels = 200, HeightPixels = 200,
                PixelSpacingXMillimeters = 1, PixelSpacingYMillimeters = 1, IsocenterPixelX = 100, IsocenterPixelY = 100 };
            Func<double, double, ReviewImageOverlay> level = (percent, half) =>
            {
                var path = new ReviewImagePath { Closed = true };
                path.Points.Add(new ReviewImagePoint { X = 100 - half, Y = 100 - half });
                path.Points.Add(new ReviewImagePoint { X = 100 + half, Y = 100 - half });
                path.Points.Add(new ReviewImagePoint { X = 100 + half, Y = 100 + half });
                return new ReviewImageOverlay { Kind = "isodose", SourceStatus = ReviewStatusCodes.Available, PrescriptionPercent = percent,
                    DoseGy = percent / 100 * 60, Paths = new List<ReviewImagePath> { path } };
            };
            image.Overlays.Add(level(2, 90)); image.Overlays.Add(level(20, 40)); image.Overlays.Add(level(50, 20));
            // 20 % reference: half extent 40 mm + 10 mm, not the 2 % line at 90 mm.
            Close(50, PlanImageViewport.CalculateIsodoseFit(image, 10, 20).HalfExtentMillimeters);
            // 30 % is not shown: the lowest shown level above it (50 %) is used.
            Close(30, PlanImageViewport.CalculateIsodoseFit(image, 10, 30).HalfExtentMillimeters);
            // No shown level at or above 100 %: all shown isodoses (outermost 2 %).
            Close(100, PlanImageViewport.CalculateIsodoseFit(image, 10, 100).HalfExtentMillimeters);
            var previous = ClearPlan.Core.Settings.DisplayPreferences.Current;
            try
            {
                ClearPlan.Core.Settings.DisplayPreferences.Current = new ClearPlan.Core.Settings.DisplayPreferences();
                Close(30, PlanImageRenderer.CalculateGuiViewport(image, true).HalfExtentMillimeters);
            }
            finally { ClearPlan.Core.Settings.DisplayPreferences.Current = previous; }
        }

        public static void ReferenceLevelComesFromTheDosePlane()
        {
            // 101 x 101 samples of 1 mm; dose falls linearly with the distance to the centre: 30 % lies at 35 mm, though only 50 % is drawn.
            var plane = new ReviewImageDosePlane { Columns = 101, Rows = 101, PrescriptionGy = 60, SamplesGy = new double[101 * 101], Source = "test" };
            for (int y = 0; y < 101; y++) for (int x = 0; x < 101; x++)
                plane.SamplesGy[y * 101 + x] = Math.Max(0, 60 * (1 - Math.Sqrt((x - 50) * (x - 50) + (y - 50) * (y - 50)) / 50));
            var image = new ReviewPlanImage { Kind = "axial", WidthPixels = 101, HeightPixels = 101, GrayscalePixels = new byte[101 * 101], PixelSpacingXMillimeters = 1, PixelSpacingYMillimeters = 1,
                IsocenterPixelX = 50, IsocenterPixelY = 50, DosePlane = plane };
            var path = new ReviewImagePath { Closed = true };
            foreach (var p in new[] { new[] { 25.0, 25.0 }, new[] { 75.0, 25.0 }, new[] { 75.0, 75.0 } }) path.Points.Add(new ReviewImagePoint { X = p[0], Y = p[1] });
            image.Overlays.Add(new ReviewImageOverlay { Kind = "isodose", SourceStatus = ReviewStatusCodes.Available, PrescriptionPercent = 50, DoseGy = 30, Paths = new List<ReviewImagePath> { path } });
            var fit = PlanImageViewport.CalculateIsodoseFit(image, 10, 30);
            TestAssert.Equal(30.0, fit.ZoomIsodosePercent.Value); TestAssert.True(Math.Abs(fit.HalfExtentMillimeters - 45) <= 1, "Half extent " + fit.HalfExtentMillimeters);
            var previous = ClearPlan.Core.Settings.DisplayPreferences.Current;
            try
            {
                ClearPlan.Core.Settings.DisplayPreferences.Current = new ClearPlan.Core.Settings.DisplayPreferences();
                foreach (string code in new[] { "de", "en" }) using (ClearPlan.Core.Localization.ReviewLanguage.Scope(code))
                {
                    string caption = (string)typeof(ClearPlan.Reporting.MigraDoc.ReportPdf).Assembly.GetType("ClearPlan.Reporting.MigraDoc.Internal.ReviewImageRenderer").GetMethod("CtSummary").Invoke(null, new object[] { image });
                    TestAssert.True(caption.Contains("18") && caption.Contains("30") && caption.Contains("10 mm") && caption.Contains("FOV " + (fit.HalfExtentMillimeters * 2).ToString("0") + " mm"), caption);
                    // The report works on its own copy of the images; the frame must not change on the way there.
                    var report = new ClearPlan.Reporting.ReviewReportDocument { ActivePlanKey = "p", PlanImages = new List<ReviewPlanImage> { image } }; image.PlanKey = "p";
                    var renderer = typeof(ClearPlan.Reporting.MigraDoc.ReportPdf).Assembly.GetType("ClearPlan.Reporting.MigraDoc.Internal.ReviewImageRenderer");
                    var shown = (List<ReviewPlanImage>)renderer.GetMethod("VisiblePlanImages").Invoke(null, new object[] { report });
                    TestAssert.Equal(caption, (string)renderer.GetMethod("CtSummary").Invoke(null, new object[] { shown[0] }));
                }
            }
            finally { ClearPlan.Core.Settings.DisplayPreferences.Current = previous; }
        }

        public static void ReportFieldFrameFollowsTheOpening()
        {
            var cp = new ReviewControlPointSample { Aperture = new ApertureGeometry { Jaws = new ApertureRectangle(-150, -150, 150, 150),
                EffectiveOpenings = new List<ApertureRectangle> { new ApertureRectangle(-20, -10, 20, 10) } } };
            cp.Aperture.Layers = new List<ApertureLayer> { new ApertureLayer { Label = "MLC", LeafTravelAxis = "X", LeafBoundariesMm = new[] { -10d, 10d }, Bank1PositionsMm = new[] { -20d }, Bank2PositionsMm = new[] { 20d } } };
            var beam = new ReviewBeamAnalysis { BeamId = "1", HasJaws = true, MlcLayerCount = 1 }; beam.ControlPoints.Add(cp);
            TestAssert.Equal(50.0, BeamEyeViewRenderer.ApertureFitExtentMm(beam, cp, 30).Value, "The opening counts, not the wide jaws.");
            var previous = ClearPlan.Core.Settings.DisplayPreferences.Current;
            try
            {
                TestAssert.Equal(30.0, new ClearPlan.Core.Settings.DisplayPreferences().ApertureMarginMillimeters);
                TestAssert.Equal(100.0, new ClearPlan.Core.Settings.DisplayPreferences { ApertureMarginMillimeters = 900 }.Normalized().ApertureMarginMillimeters);
                ClearPlan.Core.Settings.DisplayPreferences.Current = new ClearPlan.Core.Settings.DisplayPreferences { ApertureMarginMillimeters = 30 };
                string near = Convert.ToBase64String(BeamEyeViewRenderer.RenderReport(beam, cp, null, false));
                ClearPlan.Core.Settings.DisplayPreferences.Current = new ClearPlan.Core.Settings.DisplayPreferences { ApertureMarginMillimeters = 80 };
                TestAssert.False(near == Convert.ToBase64String(BeamEyeViewRenderer.RenderReport(beam, cp, null, false)), "The report picture follows the margin setting.");
            }
            finally { ClearPlan.Core.Settings.DisplayPreferences.Current = previous; }
        }

        public static void PreferencePrecedence()
        {
            string dir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "clearplan-display-" + Guid.NewGuid().ToString("N"));
            try
            {
                var store = new ClearPlan.Core.Settings.DisplayPreferencesStore(System.IO.Path.Combine(dir, "DisplayDefaults.json"),
                    System.IO.Path.Combine(dir, "State", "Benutzer", ClearPlan.Core.Settings.DisplayPreferencesStore.UserFileName(@"UKL\Max Muster")));
                TestAssert.Equal(30.0, store.Load().ZoomIsodosePercent); TestAssert.Equal("default", store.LastSource);
                store.SaveGlobal(new ClearPlan.Core.Settings.DisplayPreferences { ZoomIsodosePercent = 30, BevMode = "mlc" });
                TestAssert.Equal(30.0, store.Load().ZoomIsodosePercent); TestAssert.Equal("global", store.LastSource);
                store.SaveUser(new ClearPlan.Core.Settings.DisplayPreferences { ZoomIsodosePercent = 50, BevMode = "ptv" });
                var user = store.Load();
                TestAssert.Equal(50.0, user.ZoomIsodosePercent); TestAssert.Equal("ptv", user.BevMode); TestAssert.Equal("user", store.LastSource);
                TestAssert.True(store.ResetUser());
                TestAssert.Equal("mlc", store.Load().BevMode); TestAssert.Equal("global", store.LastSource);
                TestAssert.False(store.ResetUser(), "Deleting twice must report that no user file exists.");
                TestAssert.Equal("uklmaxmuster.display.json", ClearPlan.Core.Settings.DisplayPreferencesStore.UserFileName("UKL Max Muster"));
                var odd = new ClearPlan.Core.Settings.DisplayPreferences { ZoomIsodosePercent = 900, ZoomMarginMillimeters = -3, BevMode = "x" }.Normalized();
                TestAssert.True(odd.ZoomIsodosePercent == 100 && odd.ZoomMarginMillimeters == 0 && odd.BevMode == "drr");
            }
            finally { try { System.IO.Directory.Delete(dir, true); } catch (Exception) { } }
        }

        private static void Close(double expected, double actual)
        {
            TestAssert.True(Math.Abs(expected - actual) < 1e-9, "Expected " + expected + ", got " + actual);
        }

        public static void CollimatorRotationSource()
        {
            var cp = new ReviewControlPointSample { CollimatorAngleDegrees = 15 };
            var beam = new ReviewBeamAnalysis();
            // Without native calibration the GUI uses the nominal collimator angle, never 0.
            Close(15, BeamEyeViewRenderer.GuiCollimatorRotation(beam, cp).Value);
            beam.BldToDisplayRotationDegrees = -15;
            Close(-15, BeamEyeViewRenderer.GuiCollimatorRotation(beam, cp).Value);
            cp.CollimatorAngleDegrees = 350; beam.BldToDisplayRotationDegrees = null;
            Close(-10, BeamEyeViewRenderer.GuiCollimatorRotation(beam, cp).Value);
            TestAssert.True(BeamEyeViewRenderer.GuiCollimatorRotation(null, null) == null);
            // The report path keeps its validated frame: no calibrated image means no rotation there.
            var state = BeamEyeViewRenderer.InspectState(beam, cp, null, false);
            Close(0, state.DisplayRotationDegrees);
        }

        public static void ApertureFit()
        {
            Func<double, double, ReviewControlPointSample> cp = (open, jaw) => new ReviewControlPointSample
            {
                Aperture = new ApertureGeometry
                {
                    Jaws = new ApertureRectangle(-jaw, -jaw, jaw, jaw),
                    EffectiveOpenings = new List<ApertureRectangle> { new ApertureRectangle(-open, -10, open, 10) }
                }
            };
            var beam = new ReviewBeamAnalysis();
            beam.ControlPoints.Add(cp(20, 30));
            beam.ControlPoints.Add(cp(42, 30));
            // Outermost over all CPs is the 42 mm opening -> 52 mm, rounded up to 55 mm.
            TestAssert.Equal(55.0, BeamEyeViewRenderer.ApertureFitExtentMm(beam, beam.ControlPoints[0], 10).Value);
            beam.ControlPoints.Clear();
            beam.ControlPoints.Add(cp(5, 8));
            TestAssert.Equal(30.0, BeamEyeViewRenderer.ApertureFitExtentMm(beam, beam.ControlPoints[0], 10).Value);
            TestAssert.True(BeamEyeViewRenderer.ApertureFitExtentMm(new ReviewBeamAnalysis(), new ReviewControlPointSample(), 10) == null);
        }
    }
}
