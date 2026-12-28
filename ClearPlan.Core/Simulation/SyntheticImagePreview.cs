using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.PlanAnalysis;

namespace ClearPlan.Core.Simulation
{
    /// <summary>One generated field with every marking (jaws, leaves, two PTVs, reference point) for the preview of the color settings.</summary>
    public static class SyntheticImagePreview
    {
        private static readonly Lazy<ReviewBeamAnalysis> Example = new Lazy<ReviewBeamAnalysis>(() =>
        {
            var plan = SyntheticThoraxPlan.Create(SyntheticThoraxPhantom.Dvh()); var beam = plan.Beams[0]; var first = beam.ControlPoints[0];
            first.ReferencePointMm = new BeamPoint(-38, -32); first.ReferencePointName = "User origin";
            beam.ControlPoints = new List<ReviewControlPointSample> { first }; return beam;
        });

        public static ReviewBeamAnalysis Field() { return Example.Value; }
    }
}
