using System.Collections.Generic;
using System.Linq;

namespace ClearPlan.Core.PlanAnalysis
{
    /// <summary>Mean, lowest and highest planned dose rate of one field, next to its machine setting. Parts without dose do not count.</summary>
    public sealed class FieldDoseRate
    {
        public double? Mean { get; private set; }
        public double? Minimum { get; private set; }
        public double? Maximum { get; private set; }
        public double? Setting { get; private set; }
        /// <summary>True for the calculated course, false for values supplied with the plan.</summary>
        public bool Estimated { get; private set; }
        public bool Available { get { return Mean.HasValue; } }

        public static FieldDoseRate From(ReviewBeamAnalysis beam)
        {
            var result = new FieldDoseRate();
            if (beam == null) return result;
            result.Setting = Positive(beam.NominalDoseRateMuPerMin) ? beam.NominalDoseRateMuPerMin : null;
            var points = (beam.ControlPoints ?? new List<ReviewControlPointSample>()).Where(point => point != null).ToList();
            var supplied = points.Where(point => Positive(point.PlannedDoseRateMuPerMin)).ToList();
            var estimated = beam.DoseRateEstimateStatus != "Estimated" ? new List<ReviewControlPointSample>() :
                points.Where(point => Positive(point.EstimatedDoseRateMuPerMin) && Positive(point.EstimatedSegmentDurationSeconds)).ToList();
            if (supplied.Count > 0)
            {
                // Time of a segment = MU / rate; without MU per segment every supplied value counts once.
                bool weighted = supplied.All(point => Positive(point.IncrementalMetersetMu));
                result.Mean = weighted ? supplied.Sum(point => point.IncrementalMetersetMu.Value) / supplied.Sum(point => point.IncrementalMetersetMu.Value / point.PlannedDoseRateMuPerMin.Value)
                    : supplied.Average(point => point.PlannedDoseRateMuPerMin.Value);
                result.Minimum = supplied.Min(point => point.PlannedDoseRateMuPerMin); result.Maximum = supplied.Max(point => point.PlannedDoseRateMuPerMin);
            }
            else if (estimated.Count > 0)
            {
                result.Estimated = true;
                result.Mean = estimated.Sum(point => point.EstimatedDoseRateMuPerMin.Value * point.EstimatedSegmentDurationSeconds.Value) / estimated.Sum(point => point.EstimatedSegmentDurationSeconds.Value);
                result.Minimum = estimated.Min(point => point.EstimatedDoseRateMuPerMin); result.Maximum = estimated.Max(point => point.EstimatedDoseRateMuPerMin);
            }
            return result;
        }

        private static bool Positive(double? value) { return value.HasValue && value.Value > 0 && !double.IsNaN(value.Value) && !double.IsInfinity(value.Value); }
    }
}
