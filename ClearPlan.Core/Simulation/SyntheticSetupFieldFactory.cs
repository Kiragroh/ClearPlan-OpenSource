using System;
using System.Collections.Generic;
using System.Threading;
using ClearPlan.Core.PlanAnalysis;

namespace ClearPlan.Core.Simulation
{
    /// <summary>Two orthogonal setup fields with a projection of the analytical phantom and one CBCT field without an image.</summary>
    public static class SyntheticSetupFieldFactory
    {
        public static List<ReviewBeamAnalysis> Create(double[] isocenterMm, double[] userOriginMm, string machineId, Func<ReviewControlPointSample, BeamEyeViewImage> image = null)
        {
            image = image ?? SyntheticPublicationScenarioFactory.CreateSetupDrr;
            return new List<ReviewBeamAnalysis>
            {
                Field("Setup AP", 901, 0, 905, isocenterMm, userOriginMm, machineId, image), Field("Setup LAT", 902, 90, 918, isocenterMm, userOriginMm, machineId, image),
                Field("CBCT", 903, 0, null, isocenterMm, userOriginMm, machineId, null)
            };
        }

        private static ReviewBeamAnalysis Field(string id, int number, double gantry, double? ssd, double[] iso, double[] origin, string machineId, Func<ReviewControlPointSample, BeamEyeViewImage> image)
        {
            var cp = new ReviewControlPointSample { GantryAngleDegrees = gantry, IsocenterMm = (double[])iso.Clone(), Aperture = new ApertureGeometry { Jaws = new ApertureRectangle(-75, -75, 75, 75) } };
            var frame = SyntheticDrrFactory.CreateHfsFrame(gantry, 0, 0, 1000);
            cp.ReferencePointMm = MeshTargetProjector.ProjectPoint(new BeamPoint3D(origin[0] - iso[0], origin[1] - iso[1], origin[2] - iso[2]), frame);
            if (image != null) cp.BevImage = image(cp);
            return new ReviewBeamAnalysis
            {
                BeamId = id, BeamNumber = number, IsSetupField = true, MachineId = machineId, EnergyDisplay = "6X", Technique = "STATIC", HasJaws = true, SsdMm = ssd,
                BldToDisplayRotationDegrees = 0, GeometryStatus = "available", ControlPoints = new List<ReviewControlPointSample> { cp }
            };
        }
    }
}
