using System;
using System.Linq;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Core.Simulation;

namespace ClearPlan.Core.Tests
{
    /// <summary>The generated chest of the public demonstration: one definition for CT, contours, dose, DVH and projections.</summary>
    internal static class SyntheticThoraxTests
    {
        public static void DemoCaseHasTwoDoseLevelsFromThePrescription()
        {
            var snapshot = SyntheticGoalSourceScenario.Create();
            TestAssert.True(ReviewSnapshotValidator.ValidateForSimulator(snapshot).IsValid);
            var targets = snapshot.PqmRows.Where(row => row.StableId.StartsWith("rx-goal-") && row.TemplateStructure.StartsWith("PTV") && row.Comparator == ">=").ToList();
            TestAssert.Equal("PTV_60:57,PTV_54:51.3", string.Join(",", targets.Select(row => row.TemplateStructure + ":" + row.Goal.Value.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture))));
            TestAssert.True(targets.All(row => row.Status == ReviewStatusCodes.Pass), "Both levels are covered.");
            TestAssert.Equal("PTV_60:60,PTV_54:54", string.Join(",", snapshot.PlanAnalysis.TargetQuality.Select(row => row.StructureId + ":" + row.ReferenceDoseGy)));
        }

        public static void ImagesContoursAndDoseAgree()
        {
            var snapshot = SyntheticGoalSourceScenario.Create(); var image = snapshot.PlanImages.Single(item => item.Kind == "transversal");
            Func<double, double, double[]> world = (column, row) => new[] { (column - image.IsocenterPixelX.Value) * image.PixelSpacingXMillimeters, (row - image.IsocenterPixelY.Value) * image.PixelSpacingYMillimeters, 0 };
            foreach (string id in new[] { "PTV_60", "PTV_54", "Lungs", "SpinalCord" })
            {
                var paths = image.Overlays.Single(overlay => overlay.Kind == "structure" && overlay.Label == id).Paths;
                TestAssert.True(paths.Count > 0, id);
                foreach (var point in paths.SelectMany(path => path.Points)) { var p = world(point.X, point.Y); TestAssert.True(Math.Abs(SyntheticThoraxPhantom.Level(id, p[0], p[1], p[2])) < 1, id + " contour lies on the surface."); }
            }
            foreach (var overlay in image.Overlays.Where(item => item.Kind == "isodose" && item.DoseGy > 5 && item.DoseGy < 58))
                foreach (var point in overlay.Paths.SelectMany(path => path.Points).Where((item, index) => index % 25 == 0))
                {
                    var p = world(point.X, point.Y); if (SyntheticThoraxPhantom.Level("External", p[0], p[1], p[2]) > -3) continue;
                    TestAssert.True(Math.Abs(SyntheticThoraxPhantom.DoseGy(p[0], p[1], p[2]) - overlay.DoseGy.Value) < 1.5, overlay.Label);
                }
            // The mean dose of a coarse independent sampling matches the shown DVH.
            double sum = 0; int count = 0;
            for (double x = -124; x < 215; x += 4.3) for (double y = -99; y < 118; y += 4.3) for (double z = -178; z < 180; z += 4.3)
                if (SyntheticThoraxPhantom.Level("Lungs", x, y, z) <= 0) { sum += SyntheticThoraxPhantom.DoseGy(x, y, z); count++; }
            TestAssert.True(Math.Abs(sum / count - SyntheticDvhMetrics.MeanDoseGy(snapshot.DvhSeries.Single(series => series.StructureId == "Lungs").Points)) < 0.3, "DVH and dose use one definition.");
        }

        public static void PhantomLooksLikeAChest()
        {
            TestAssert.True(SyntheticThoraxPhantom.Hu(-60, 10, 20) < -600, "Right lung"); TestAssert.True(SyntheticThoraxPhantom.Hu(150, 20, 20) < -600, "Left lung");
            TestAssert.True(Math.Abs(SyntheticThoraxPhantom.Hu(0, 0, 0)) < 120, "Tumor is soft tissue."); TestAssert.True(SyntheticThoraxPhantom.Hu(-200, 0, 0) < -950, "Air outside");
            var snapshot = SyntheticGoalSourceScenario.Create();
            double lungs = snapshot.DvhSeries.Single(series => series.StructureId == "Lungs").VolumeCc.Value; TestAssert.True(lungs > 2200 && lungs < 6500, "Lung volume " + lungs);
            double heart = snapshot.DvhSeries.Single(series => series.StructureId == "Heart").VolumeCc.Value; TestAssert.True(heart > 400 && heart < 950, "Heart volume " + heart);
            TestAssert.True(snapshot.ProvenanceText.Contains("no patient"));
        }

        /// <summary>A contour that only one plane shows must not give a dose level another color there: one legend serves all planes.</summary>
        public static void DoseLevelHasOneColorInAllPlanes()
        {
            var document = new ClearPlan.Reporting.ReviewSnapshotReportMapper().Map(SyntheticGoalSourceScenario.Create());
            var levels = document.PlanImages.SelectMany(image => image.Overlays).Where(o => o.Kind == "isodose").GroupBy(o => o.Label).ToList();
            TestAssert.True(levels.Count > 4, "Dose levels in the report.");
            foreach (var level in levels) TestAssert.Equal(1, level.Select(o => o.ColorHex).Distinct().Count(), "One color for " + level.Key);
        }

        public static void LeavesFollowTheTarget()
        {
            var snapshot = SyntheticGoalSourceScenario.Create();
            foreach (var beam in snapshot.PlanAnalysis.Beams)
            {
                TestAssert.True(beam.Pam.Value > 0.05 && beam.Pam.Value < 0.75, "BAM " + beam.Pam);
                TestAssert.NotNull(beam.ControlPoints[0].BevImage); var last = beam.ControlPoints.Last();
                TestAssert.True(SyntheticThoraxPhantom.CreateDrr(beam, last).ProjectionDescription.Contains("chest"), "Later control points show the same phantom.");
            }
        }
    }
}
