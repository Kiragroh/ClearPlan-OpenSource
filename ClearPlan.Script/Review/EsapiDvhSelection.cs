using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;
using VMS.TPS.Common.Model.API;

namespace ClearPlan.Review
{
    /// <summary>Collects what decides which curves are shown at the start; the rule itself is DvhSelectionPolicy.</summary>
    internal static class EsapiDvhSelection
    {
        public static DvhSelectionFacts Read(PlanningItem item, IEnumerable<string> goalStructures, IEnumerable<string> eclipseSelection)
        {
            var structures = item == null || item.StructureSet == null ? new List<Structure>() : item.StructureSet.Structures.Where(structure => structure != null).ToList();
            var ids = structures.Select(structure => structure.Id).ToList();
            var ptvs = structures.Where(structure => !structure.IsEmpty && DvhSelectionPolicy.ClassifyTarget(structure.Id, structure.DicomType) == "PTV").Select(structure => structure.Id).ToList();
            var sum = item as PlanSum;
            var plans = sum != null ? EsapiPlanSumReader.OrderedPlans(sum) : item is PlanSetup ? new List<PlanSetup> { (PlanSetup)item } : new List<PlanSetup>();
            var points = new List<string>(); var targets = new List<string>();
            foreach (var plan in plans)
            {
                // An unreadable part must not take the other curves away.
                try { points.AddRange((plan.ReferencePoints ?? Enumerable.Empty<ReferencePoint>()).Where(point => point != null).Select(point => point.Id)); } catch (Exception) { }
                List<TargetPrescriptionDose> levels = null; List<string> limits = null; string planned = null;
                try
                {
                    var prescription = plan.RTPrescription;
                    levels = prescription == null || prescription.Targets == null ? null : prescription.Targets.Where(target => target != null).Select(EsapiPrescriptionGoalBuilder.Level).ToList();
                    limits = EsapiPrescriptionGoalBuilder.LimitTargetNames(prescription);
                }
                catch (Exception) { levels = null; }
                try { planned = plan.TargetVolumeID; } catch (Exception) { }
                targets.AddRange(DvhSelectionPolicy.PrescribedTargets(levels, ids, limits, ptvs, planned));
            }
            return new DvhSelectionFacts { StructureIds = ids, GoalStructures = goalStructures, ReferencePoints = points, PrescriptionTargets = targets, EclipseSelection = eclipseSelection };
        }
    }
}
