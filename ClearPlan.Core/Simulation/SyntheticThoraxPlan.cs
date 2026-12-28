using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;

namespace ClearPlan.Core.Simulation
{
    /// <summary>Two partial arcs whose leaves follow the projected targets of <see cref="SyntheticThoraxPhantom"/>. Illustrative geometry, no dose is calculated from it.</summary>
    internal static class SyntheticThoraxPlan
    {
        private const int Intervals = 60;

        internal static ReviewPlanAnalysis Create(IList<ReviewDvhSeries> dvh)
        {
            var plan = new ReviewPlanAnalysis
            {
                DosePerFractionGy = 2, PlanNormalizationPercent = 100, TargetStructureId = "PTV_60", AvailableTargetStructureIds = new List<string> { "PTV_60", "PTV_54" },
                GeometryProvenance = "Illustrative leaf positions around the projected PTVs of the generated chest phantom, not a commissioned machine model. " + PlanAnalysisCalculator.SamplingDefinition,
                DoseRateProvenance = "Estimated synthetic plan trace; calculated from cumulative MU, gantry angles and explicit synthetic speed limits. No measured delivery."
            };
            var high = SyntheticThoraxPhantom.Mesh("PTV_60"); var low = SyntheticThoraxPhantom.Mesh("PTV_54");
            var profile = new DoseRateEstimationProfile { Id = "SYNTHETIC_SINGLE_LAYER_RATE", MachineIds = new List<string> { "SYNTHETIC_C_ARM" }, MaxGantrySpeedDegreesPerSecond = 6,
                Assumption = "Public synthetic example only. Configured gantry-speed bound; excludes acceleration, leaf motion and holds." };
            for (int arc = 0; arc < 2; arc++)
            {
                var beam = new ReviewBeamAnalysis { BeamId = "ARC_" + (arc + 1), BeamNumber = arc + 1, MachineId = "SYNTHETIC_C_ARM", MlcModel = "Synthetic single-layer", EnergyDisplay = "6 MV (synthetic)", Technique = "VMAT",
                    GantryDirection = arc == 0 ? "Clockwise" : "CounterClockwise", MetersetMu = arc == 0 ? 318 : 287, NominalDoseRateMuPerMin = 600, SsdMm = arc == 0 ? 884 : 902 };
                double total = Enumerable.Range(1, Intervals).Sum(index => Weight(index, arc)), sum = 0;
                for (int index = 0; index <= Intervals; index++)
                {
                    if (index > 0) sum += Weight(index, arc);
                    // 181 to 50 degrees through 0, on the side of the tumor.
                    double turn = 229.0 * index / Intervals, gantry = arc == 0 ? (181 + turn) % 360 : (410 - turn) % 360, collimator = arc == 0 ? 15 : 345;
                    var frame = SyntheticDrrFactory.CreateHfsFrame(gantry, collimator, 0, 1000);
                    var first = MeshTargetProjector.Project(high, frame, 2.5); var second = MeshTargetProjector.Project(low, frame, 2.5);
                    var cp = new ReviewControlPointSample
                    {
                        Index = index, GantryAngleDegrees = gantry, CollimatorAngleDegrees = collimator, PatientSupportAngleDegrees = 0, CumulativeMetersetWeight = sum / total, NominalDoseRateMuPerMin = 600,
                        Aperture = Aperture(first.Concat(second).ToList(), index, arc), TargetProjectionStrips = first, TargetProjectionResolutionMm = 2.5, IsocenterMm = new[] { 0.0, 0.0, 0.0 },
                        TargetProjectionProvenance = "PTV_60 of the generated chest phantom; triangulated surface and perspective projection at SAD 1000 mm, raster 2.5 mm."
                    };
                    if (index == 0)
                    {
                        cp.BevImage = SyntheticThoraxPhantom.CreateDrr(beam, cp);
                        cp.DisplayTargets.Add(new ProjectedTarget { Id = "PTV_60", Outlines = Outline(first) }); cp.DisplayTargets.Add(new ProjectedTarget { Id = "PTV_54", Outlines = Outline(second) });
                    }
                    beam.ControlPoints.Add(cp);
                }
                DoseRateEstimator.Apply(beam, profile); plan.Beams.Add(beam);
            }
            PlanAnalysisCalculator.Calculate(plan);
            var body = dvh.Single(series => series.StructureId == "External");
            foreach (var level in SyntheticThoraxPhantom.Structures.Where(item => item.DoseGy.HasValue))
            {
                var target = dvh.Single(series => series.StructureId == level.Id); double dose = level.DoseGy.Value;
                var quality = TargetQualityCalculator.Calculate(level.Id, dose, target.VolumeCc, Volume(target, dose), Volume(body, dose), Volume(body, dose / 2),
                    SyntheticDvhMetrics.DoseGyAtRelativeVolumePercent(target.Points, 2), SyntheticDvhMetrics.DoseGyAtRelativeVolumePercent(target.Points, 98));
                quality.BodyStructureId = "External"; quality.ReferenceDoseSource = "prescription"; plan.TargetQuality.Add(quality);
            }
            plan.TargetQualityNote = TargetQualityCalculator.Definition + " " + SyntheticThoraxPhantom.Provenance;
            return plan;
        }

        private static double Weight(int index, int arc) { return 0.35 + Math.Pow(Math.Sin((index - 0.5) * Math.PI / 23 + arc * 0.8), 2); }
        private static double? Volume(ReviewDvhSeries series, double dose) { return series.VolumeCc * SyntheticDvhMetrics.RelativeVolumePercentAtDoseGy(series.Points, dose) / 100; }

        /// <summary>40 inner leaves of 5 mm and 10 outer leaves of 10 mm on each side; the window moves inside the target outline plus 5 mm.</summary>
        private static ApertureGeometry Aperture(IList<ApertureRectangle> targets, int index, int arc)
        {
            const double margin = 5; var boundaries = new List<double>(); for (double y = -200; y < -100; y += 10) boundaries.Add(y); for (double y = -100; y < 100; y += 5) boundaries.Add(y); for (double y = 100; y <= 200; y += 10) boundaries.Add(y);
            double left = targets.Min(item => item.X1) - margin, right = targets.Max(item => item.X2) + margin, bottom = targets.Min(item => item.Y1) - margin, top = targets.Max(item => item.Y2) + margin;
            int leaves = boundaries.Count - 1; var layer = new ApertureLayer { Label = "MLC", LeafBoundariesMm = boundaries.ToArray(), Bank1PositionsMm = new double[leaves], Bank2PositionsMm = new double[leaves] };
            for (int leaf = 0; leaf < leaves; leaf++)
            {
                var row = targets.Where(item => item.Y2 > boundaries[leaf] - margin && item.Y1 < boundaries[leaf + 1] + margin).ToList();
                // Closed pairs meet behind the jaw.
                if (row.Count == 0) { layer.Bank1PositionsMm[leaf] = layer.Bank2PositionsMm[leaf] = left - 15; continue; }
                double a = row.Min(item => item.X1) - margin, b = row.Max(item => item.X2) + margin, phase = index * 0.42 + arc * 1.7;
                double start = 0.34 * (0.5 + 0.5 * Math.Sin(phase + leaf * 0.35)) * (0.6 + 0.4 * Math.Sin(leaf * 1.9)), end = 0.34 * (0.5 + 0.5 * Math.Cos(phase * 0.8 + leaf * 0.27)) * (0.6 + 0.4 * Math.Cos(leaf * 2.3));
                layer.Bank1PositionsMm[leaf] = a + (b - a) * start; layer.Bank2PositionsMm[leaf] = b - (b - a) * end;
            }
            var aperture = new ApertureGeometry { Jaws = new ApertureRectangle(left, bottom, right, top) }; aperture.Layers.Add(layer); return aperture;
        }

        /// <summary>One closed line around the raster rows of a target.</summary>
        private static List<List<BeamPoint>> Outline(IEnumerable<ApertureRectangle> strips)
        {
            var rows = strips.GroupBy(item => (item.Y1 + item.Y2) / 2).OrderBy(group => group.Key).Select(group => new { Y = group.Key, Left = group.Min(item => item.X1), Right = group.Max(item => item.X2) }).ToList();
            return new List<List<BeamPoint>> { rows.Select(row => new BeamPoint(row.Left, row.Y)).Concat(rows.AsEnumerable().Reverse().Select(row => new BeamPoint(row.Right, row.Y))).ToList() };
        }
    }
}
