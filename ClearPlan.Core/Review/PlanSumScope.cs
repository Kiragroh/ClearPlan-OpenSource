using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ClearPlan.Core.Localization;

namespace ClearPlan.Core.Review
{
    /// <summary>Detached facts about one plan of a plan sum. No native object leaves the ESAPI thread.</summary>
    public sealed class PlanSumComponent
    {
        public string Label { get; set; }
        public bool HasValidDose { get; set; }
        /// <summary>False when the plan is subtracted in the sum.</summary>
        public bool Added { get; set; }
        public double? Weight { get; set; }
        public bool SameStructureSet { get; set; }
        public double? PrescriptionGy { get; set; }
        public double? DosePerFractionGy { get; set; }
        /// <summary>Dose of this plan at the point of the highest summed dose.</summary>
        public double? DoseAtSumMaximumGy { get; set; }
    }

    /// <summary>
    /// Total-dose goals are read on the summed dose only for a sequential boost: all plans are fully added
    /// on one structure set and each delivers its prescription to the same region. Everything else, including
    /// unknown values, withholds the summed goals and names the reason; the plans are then assessed one by one.
    /// </summary>
    public sealed class PlanSumScope
    {
        /// <summary>Share of its own prescription each plan must deliver at the point of the highest summed dose.</summary>
        public const double SameRegionFraction = 0.9;

        public bool SummedGoalsApplicable { get; set; }
        public double? TotalPrescriptionGy { get; set; }
        public bool MixedFractionation { get; set; }
        public string ReasonDe { get; set; }
        public string ReasonEn { get; set; }

        /// <summary>Canonical English texts of the check rows; the German view comes from the display catalog.</summary>
        public const string UnconfirmedGoalTableMessage = "The goal table of this plan was selected automatically and has not been confirmed.";
        public const string CollisionUnavailableMessage = "Collision geometry could not be evaluated for this plan. No clearance is stated.";
        public string GoalsMessage()
        {
            return !SummedGoalsApplicable ? "Dose goals are not assessed on this sum, because it is not a sequential boost by the documented rule."
                : MixedFractionation ? "Sequential boost: dose goals refer to the summed physical dose, no EQD2 conversion. The plans use different doses per fraction."
                : "Sequential boost: dose goals refer to the summed physical dose, no EQD2 conversion.";
        }

        public string ReasonText()
        {
            return SummedGoalsApplicable ? null : ReviewLanguage.Label(ReasonDe, ReasonEn);
        }

        public static PlanSumScope Evaluate(IEnumerable<PlanSumComponent> components)
        {
            var plans = (components ?? Enumerable.Empty<PlanSumComponent>()).Where(plan => plan != null).ToList();
            if (plans.Count < 2)
                return Withheld("Es sind weniger als zwei Pläne der Summe lesbar.", "Fewer than two plans of the sum are readable.");
            foreach (var plan in plans)
            {
                if (!plan.HasValidDose)
                    return Withheld(plan, "hat keine gültige Dosis", "has no valid dose");
                if (!plan.Added || !plan.Weight.HasValue || System.Math.Abs(plan.Weight.Value - 1) > 0.0001)
                    return Withheld(plan, "ist nicht mit Gewicht 1 addiert", "is not added with weight 1");
                if (!plan.SameStructureSet)
                    return Withheld(plan, "verwendet einen anderen Struktursatz als die Summe", "uses a different structure set than the sum");
                if (!Positive(plan.PrescriptionGy))
                    return Withheld(plan, "hat keine lesbare Verschreibung", "has no readable prescription");
                if (!Positive(plan.DoseAtSumMaximumGy))
                    return Withheld(plan, "hat am Summenmaximum keine lesbare Dosis", "has no readable dose at the maximum of the sum");
                if (plan.DoseAtSumMaximumGy.Value < SameRegionFraction * plan.PrescriptionGy.Value)
                {
                    string share = (100 * plan.DoseAtSumMaximumGy.Value / plan.PrescriptionGy.Value).ToString("0", CultureInfo.InvariantCulture);
                    return Withheld(plan, "gibt am Summenmaximum nur " + share + " % seiner Verschreibung ab; die Pläne behandeln nicht dieselbe Region",
                        "delivers only " + share + " % of its prescription at the maximum of the sum; the plans do not treat the same region");
                }
            }
            var perFraction = plans.Select(plan => plan.DosePerFractionGy).ToList();
            return new PlanSumScope
            {
                SummedGoalsApplicable = true,
                TotalPrescriptionGy = plans.Sum(plan => plan.PrescriptionGy.Value),
                MixedFractionation = perFraction.Any(value => !Positive(value)) ||
                    perFraction.Max(value => value.Value) - perFraction.Min(value => value.Value) > 0.01
            };
        }

        private static bool Positive(double? value)
        {
            return value.HasValue && !double.IsNaN(value.Value) && !double.IsInfinity(value.Value) && value.Value > 0;
        }

        private static PlanSumScope Withheld(PlanSumComponent plan, string german, string english)
        {
            string label = string.IsNullOrWhiteSpace(plan.Label) ? "?" : plan.Label;
            return Withheld("Plan „" + label + "“ " + german + ".", "Plan '" + label + "' " + english + ".");
        }

        private static PlanSumScope Withheld(string german, string english)
        {
            return new PlanSumScope { ReasonDe = german, ReasonEn = english };
        }
    }
}
