using System.Collections.Generic;
using System.Linq;

namespace ClearPlan.Core.PlanAnalysis
{
    /// <summary>Dose rate between two neighboring control points.</summary>
    public sealed class DoseRateSegment
    {
        public ReviewControlPointSample From { get; set; }
        public ReviewControlPointSample To { get; set; }
        public double RateMuPerMin { get; set; }
        public bool Estimated { get; set; }
    }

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

        /// <summary>Course of the dose rate along the field: one value per interval between two control points. Empty when it is incomplete.</summary>
        public static IList<DoseRateSegment> Segments(ReviewBeamAnalysis beam)
        {
            var points = beam == null || beam.ControlPoints == null ? new List<ReviewControlPointSample>() : beam.ControlPoints.ToList();
            var result = new List<DoseRateSegment>();
            if (points.Count < 2 || points.Any(point => point == null)) return result;
            bool supplied = points.Any(point => Positive(point.PlannedDoseRateMuPerMin));
            if (!supplied && beam.DoseRateEstimateStatus != "Estimated") return result;
            for (int i = 1; i < points.Count; i++)
            {
                double? rate = supplied ? points[i].PlannedDoseRateMuPerMin : points[i].EstimatedDoseRateMuPerMin;
                // A missing value is not beam off: an incomplete course is not shown at all.
                if (!rate.HasValue || double.IsNaN(rate.Value) || double.IsInfinity(rate.Value) || rate.Value < 0) return new List<DoseRateSegment>();
                result.Add(new DoseRateSegment { From = points[i - 1], To = points[i], RateMuPerMin = rate.Value, Estimated = !supplied });
            }
            return result;
        }

        private static bool Positive(double? value) { return value.HasValue && value.Value > 0 && !double.IsNaN(value.Value) && !double.IsInfinity(value.Value); }
    }
}
