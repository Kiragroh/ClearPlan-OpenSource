using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;
using VMS.TPS.Common.Model.API;
using VMS.TPS.Common.Model.Types;

namespace ClearPlan
{
    /// <summary>Copies plain values from each plan, then runs the optional local rules and the CT approval check.</summary>
    internal static class EsapiLocalPlanRules
    {
        public static List<ReviewCheckRow> Build(PlanningItem item, LocalPlanRules rules, CtCompatibilityConfiguration ct,
            bool ctAlreadyEvaluated, Func<string, string> resolvePath, ISet<string> usedIds)
        {
            var rows = new List<ReviewCheckRow>();
            var single = item as PlanSetup;
            var sum = item as PlanSum;
            var plans = single != null ? new List<PlanSetup> { single } : sum != null ? sum.PlanSetups.ToList() : new List<PlanSetup>();
            foreach (PlanSetup plan in plans)
            {
                rows.AddRange(rules.Evaluate(Observe(plan), DateTime.Now, resolvePath));
                // Older local calculators report the scanner through code 19. Do not list the same check twice.
                if (ct.Status == ReviewStatusCodes.Available && !ctAlreadyEvaluated) rows.Add(EvaluateCt(plan, ct));
            }
            foreach (var row in rows) row.CheckId = row.CheckCode;
            foreach (var row in rows)
                row.CheckCode = ClinicalReviewValueMapper.CreateUniqueStableId(row.CheckCode, "local-rule", usedIds);
            return rows;
        }

        private static LocalPlanObservation Observe(PlanSetup plan)
        {
            var beams = Read(() => plan.Beams.Where(beam => !beam.IsSetupField).ToList()) ?? new List<Beam>();
            var structures = Read(() => plan.StructureSet.Structures.Where(structure => !structure.IsEmpty).ToList());
            return new LocalPlanObservation
            {
                PatientId = Read(() => plan.Course.Patient.Id), PlanLabel = Read(() => plan.Id), PlanId = Read(() => plan.Id),
                StructureSetId = Read(() => plan.StructureSet.Id), SeriesDescription = Read(() => plan.StructureSet.Image.Series.Comment),
                GatingEnabled = ReadFlag(() => plan.UseGating),
                HasArcModulatedBeam = beams.Any(beam => beam.MLCPlanType == MLCPlanType.VMAT),
                TreatmentUnits = beams.Select(beam => Read(() => beam.TreatmentUnit.Id)).ToList(),
                BeamEnergies = beams.Select(beam => Read(() => beam.EnergyModeDisplayName)).ToList(),
                StructureIds = structures == null ? null : structures.Select(structure => structure.Id).ToList(),
                SupportStructureIds = structures == null ? new List<string>() : structures.Where(structure =>
                    string.Equals(structure.DicomType, "SUPPORT", StringComparison.OrdinalIgnoreCase)).Select(structure => structure.Id).ToList()
            };
        }

        private static ReviewCheckRow EvaluateCt(PlanSetup plan, CtCompatibilityConfiguration ct)
        {
            var series = Read(() => plan.StructureSet.Image.Series);
            var row = ct.Evaluate(Read(() => series.ImagingDeviceManufacturer), Read(() => series.ImagingDeviceModel),
                Read(() => series.ImagingDeviceSerialNo), Read(() => series.ImagingDeviceId));
            row.CheckCode = LocalPlanRules.CtCode;
            row.Category = "PlanCheck";
            row.Message = "Plan '" + ClinicalReviewValueMapper.SanitizeClinicalLabel(plan.Id, "unavailable") + "': " + row.Message;
            return row;
        }

        private static T Read<T>(Func<T> value) where T : class { try { return value(); } catch (Exception) { return null; } }
        private static bool? ReadFlag(Func<bool> value) { try { return value(); } catch (Exception) { return null; } }
    }
}
