using System.Globalization;
using System.Text.RegularExpressions;
using ClearPlan.Core.Constraints;
using VMS.TPS.Common.Model.API;
using VMS.TPS.Common.Model.Types;

namespace ClearPlan.Calculators
{
    class PQMCoveredVolumeAtDose
    {
        public static string GetCoveredVolumeAtDose(StructureSet structureSet, PlanningItemViewModel planningItem, Structure evalStructure, MatchCollection testMatch, Group evalunit, string variation)
        {
            Group eval = testMatch[0].Groups["evalpt"];
            Group unit = testMatch[0].Groups["unit"];
            double dose, variationValue = 0;
            if (!PqmNumericEvaluator.TryParseNumber(eval.Value, out dose) || dose < 0 || dose >= (double)decimal.MaxValue ||
                (evalunit.Value != "%" && evalunit.Value != "cc") ||
                (!string.IsNullOrWhiteSpace(variation) && (!PqmNumericEvaluator.TryParseNumber(variation, out variationValue) || variationValue < 0)))
                return "Unable to calculate - invalid parameter or unit";
            DoseValue.DoseUnit doseUnit;
            switch (unit.Value)
            {
                case "%": doseUnit = DoseValue.DoseUnit.Percent; break;
                case "Gy": doseUnit = DoseValue.DoseUnit.Gy; break;
                case "cGy": doseUnit = DoseValue.DoseUnit.cGy; break;
                default: return "Unable to calculate - unknown dose unit";
            }
            var item = planningItem == null ? null : planningItem.PlanningItemObject;
            if (evalStructure == null || evalStructure.IsEmpty || !(item is PlanSetup || item is PlanSum))
                return "Unable to calculate - missing structure or planning item";
            if (item is PlanSum && doseUnit == DoseValue.DoseUnit.Percent)
                return "Unable to calculate - relative dose for plan sum is unsupported";
            DVHData dvh = item.GetDVHCumulativeData(evalStructure, DoseValuePresentation.Absolute, VolumePresentation.Relative, 0.1);
            if (dvh == null) return "Unable to calculate - structure is empty";
            if (!PqmNumericEvaluator.HasSufficientCoverage(dvh.Coverage, dvh.SamplingCoverage))
                return "insufficient dose or sampling coverage";
            var presentation = doseUnit == DoseValue.DoseUnit.Percent
                ? DoseValuePresentation.Relative : DoseValuePresentation.Absolute;
            // Compare like units. A binary conversion such as 17.1 * 100 can put
            // the entire plateau just above 1710 cGy. Convert in decimal first.
            double threshold = doseUnit == DoseValue.DoseUnit.cGy ? (double)((decimal)dose / 100m) : dose;
            double coveredVolume;
            if (!PqmNumericEvaluator.TryColdVolume(percent =>
                {
                    var point = item.GetDoseAtVolume(evalStructure, percent, VolumePresentation.Relative, presentation);
                    if (!(point.Dose >= 0 && point.Dose < (double)decimal.MaxValue)) return double.NaN;
                    if (presentation == DoseValuePresentation.Relative)
                        return point.Unit == DoseValue.DoseUnit.Percent ? (double)(decimal)point.Dose : double.NaN;
                    if (point.Unit == DoseValue.DoseUnit.cGy) return (double)((decimal)point.Dose / 100m);
                    if (point.Unit == DoseValue.DoseUnit.Gy) return point.Dose;
                    return double.NaN;
                }, threshold, evalStructure.Volume, evalunit.Value,
                string.IsNullOrWhiteSpace(variation) ? (double?)null : variationValue, out coveredVolume))
                return "Unable to calculate - invalid dose or volume";
            // This text also feeds the comparator; 699.996 cc must not pass a 700 cc minimum.
            return coveredVolume.ToString("0.00##########", CultureInfo.InvariantCulture) + " " + evalunit.Value;
        }
    }
}
