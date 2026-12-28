using System;
using System.Collections.Generic;
using System.Linq;

namespace ClearPlan.Core.Review
{
    /// <summary>
    /// Finds the prescribed dose a target limit refers to. The name decides; without a matching name
    /// only a prescription with one single dose is unambiguous. Several possible doses stay open.
    /// </summary>
    public static class TargetDoseAssignment
    {
        /// <summary>Total dose that "100 %" means for a limit of this prescription, or null.</summary>
        public static double? ForLimit(IEnumerable<TargetPrescriptionDose> levels, string structureName)
        {
            var all = (levels ?? Enumerable.Empty<TargetPrescriptionDose>()).Where(level => level != null).ToList();
            var named = all.Where(level => Same(level.TargetId, structureName)).ToList();
            return SingleDose(named.Count > 0 ? named : all);
        }

        /// <summary>
        /// Levels for the coverage rule of one structure. A single dose whose name is no structure of the plan
        /// is assigned when the prescription limits name this structure or when it is the only PTV.
        /// A dose is never passed on to an inner target or to a target outside this prescription.
        /// The assigned level counts as a volume level, also when the prescription itself names an isodose line.
        /// </summary>
        public static IList<TargetPrescriptionDose> ForStructure(IEnumerable<TargetPrescriptionDose> levels, string structureId,
            IEnumerable<string> planStructureIds, IEnumerable<string> limitNames, IEnumerable<string> ptvIds)
        {
            var all = (levels ?? Enumerable.Empty<TargetPrescriptionDose>()).Where(level => level != null).ToList();
            if (all.Count == 0 || all.Any(level => string.Equals(level.TargetId, structureId, StringComparison.Ordinal))) return all;
            var known = (planStructureIds ?? Enumerable.Empty<string>()).ToList();
            if (!SingleDose(all).HasValue || all.Any(level => known.Any(id => Same(id, level.TargetId)))) return all;
            var ptvs = (ptvIds ?? Enumerable.Empty<string>()).ToList();
            bool named = (limitNames ?? Enumerable.Empty<string>()).Any(name => Same(name, structureId)) && ptvs.Contains(structureId, StringComparer.Ordinal);
            if (!named && !(ptvs.Count == 1 && string.Equals(ptvs[0], structureId, StringComparison.Ordinal))) return all;
            return new List<TargetPrescriptionDose> { new TargetPrescriptionDose { TargetId = structureId, TargetType = "Volume",
                DosePerFractionGy = all[0].DosePerFractionGy, FractionCount = all[0].FractionCount } };
        }

        /// <summary>
        /// Reference dose ("Rx") of one PTV for conformity, gradient and homogeneity. Only the prescription can tie a dose to a
        /// target; a plan has one dose, whatever the number of levels. The plan dose serves only a single PTV without any prescription.
        /// </summary>
        public static double? ForQuality(IEnumerable<TargetPrescriptionDose> levels, string structureId, IEnumerable<string> planStructureIds,
            IEnumerable<string> limitNames, IEnumerable<string> ptvIds, int? planFractions, double? planTotalDoseGy, out string source, out string reason)
        {
            source = null; reason = string.Empty;
            var all = (levels ?? Enumerable.Empty<TargetPrescriptionDose>()).Where(level => level != null).ToList();
            var ptvs = (ptvIds ?? Enumerable.Empty<string>()).ToList();
            if (all.Count == 0)
            {
                if (ptvs.Count == 1 && planTotalDoseGy > 0) { source = "plan"; return planTotalDoseGy; }
                reason = "No dose per target in a linked prescription; the plan dose is not used for several PTVs.";
                return null;
            }
            var own = ForStructure(all, structureId, planStructureIds, limitNames, ptvs).Where(level => Same(level.TargetId, structureId)).ToList();
            if (own.Count == 0) { reason = "The prescription gives this PTV no dose of its own; the plan dose is not used instead."; return null; }
            double? dose = SingleDose(own);
            if (!dose.HasValue) { reason = "The prescription gives this PTV several or unreadable doses."; return null; }
            if (planFractions.HasValue && own.Any(level => level.FractionCount != planFractions))
            { reason = "Prescribed and planned number of fractions differ; no reference dose for this PTV."; return null; }
            source = "prescription";
            return dose;
        }

        /// <summary>"PTV1 60 Gy, PTV2 50 Gy" in the order of the prescription; null without a readable name.</summary>
        public static string Summary(IEnumerable<TargetPrescriptionDose> levels)
        {
            var parts = (levels ?? Enumerable.Empty<TargetPrescriptionDose>()).Where(level => level != null && !string.IsNullOrWhiteSpace(level.TargetId)).Select(level =>
            {
                double? dose = SingleDose(new[] { level });
                return level.TargetId.Trim() + (dose.HasValue ? " " + dose.Value.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture) + " Gy" : string.Empty);
            }).Distinct(StringComparer.Ordinal).ToList();
            return parts.Count == 0 ? null : string.Join(", ", parts);
        }

        private static double? SingleDose(IList<TargetPrescriptionDose> levels)
        {
            var totals = levels.Select(level => level.DosePerFractionGy > 0 && level.FractionCount > 0
                ? level.DosePerFractionGy * level.FractionCount : null).ToList();
            if (totals.Count == 0 || totals.Any(total => !total.HasValue || double.IsNaN(total.Value) || double.IsInfinity(total.Value))) return null;
            return totals.Max() - totals.Min() < 1e-6 ? totals[0] : null;
        }

        private static bool Same(string first, string second)
        { return !string.IsNullOrWhiteSpace(first) && !string.IsNullOrWhiteSpace(second) && string.Equals(first.Trim(), second.Trim(), StringComparison.OrdinalIgnoreCase); }
    }
}
