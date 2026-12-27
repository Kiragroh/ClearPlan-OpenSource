using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;
using VMS.TPS.Common.Model.API;
using VMS.TPS.Common.Model.Types;
using PlanSumComponent = ClearPlan.Core.Review.PlanSumComponent;

namespace ClearPlan.Review
{
    /// <summary>Reads detached facts about a plan sum on the ESAPI thread. Never creates or changes a sum.</summary>
    public static class EsapiPlanSumReader
    {
        public static List<PlanSetup> OrderedPlans(PlanSum sum)
        {
            return sum == null ? new List<PlanSetup>() : sum.PlanSetups.OrderBy(plan => plan.CreationDateTime).ToList();
        }

        public static PlanSumScope ReadScope(PlanSum sum)
        {
            VVector? maximum = SummedMaximum(sum);
            return PlanSumScope.Evaluate(OrderedPlans(sum).Select(plan => ReadComponent(sum, plan, maximum)).ToList());
        }

        /// <summary>Location of the highest summed dose; null when it cannot be read.</summary>
        public static VVector? SummedMaximum(PlanSum sum)
        {
            VVector? location = null;
            Read(() => { if (sum != null && sum.Dose != null) location = sum.Dose.DoseMax3DLocation; });
            return location.HasValue && Finite(location.Value.x) && Finite(location.Value.y) && Finite(location.Value.z) ? location : null;
        }

        private static PlanSumComponent ReadComponent(PlanSum sum, PlanSetup plan, VVector? maximum)
        {
            // Every value is read on its own: an unreadable one stays unknown and withholds the summed goals.
            var result = new PlanSumComponent();
            Read(() => result.Label = ClinicalReviewValueMapper.SanitizeClinicalLabel(plan.Id, "Plan"));
            Read(() => result.HasValidDose = plan.IsDoseValid && plan.Dose != null);
            Read(() => result.Added = sum.GetPlanSumOperation(plan) == PlanSumOperation.Addition);
            Read(() => result.Weight = sum.GetPlanWeight(plan));
            Read(() => result.SameStructureSet = plan.StructureSet != null && sum.StructureSet != null &&
                string.Equals(plan.StructureSet.UID, sum.StructureSet.UID, StringComparison.Ordinal));
            Read(() => result.PrescriptionGy = ToGy(plan.TotalDose));
            Read(() => result.DosePerFractionGy = ToGy(plan.DosePerFraction));
            if (maximum.HasValue && result.HasValidDose) Read(() => result.DoseAtSumMaximumGy = AbsoluteDoseAt(plan, maximum.Value));
            return result;
        }

        private static double AbsoluteDoseAt(PlanSetup plan, VVector point)
        {
            // Display context only; restored before any other code can run on this thread.
            var previous = plan.DoseValuePresentation;
            try
            {
                plan.DoseValuePresentation = DoseValuePresentation.Absolute;
                return ToGy(plan.Dose.GetDoseToPoint(point));
            }
            finally { plan.DoseValuePresentation = previous; }
        }

        private static double ToGy(DoseValue dose)
        {
            return PlanImageOverlayGeometry.ToGy(dose.Dose, dose.Unit.ToString());
        }

        private static bool Finite(double value) { return !double.IsNaN(value) && !double.IsInfinity(value); }

        private static void Read(Action read)
        {
            // Vendor exception text may contain identifiers and is never shown.
            try { read(); } catch (Exception) { }
        }
    }
}
