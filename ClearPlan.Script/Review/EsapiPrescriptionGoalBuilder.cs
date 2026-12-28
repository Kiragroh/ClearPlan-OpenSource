using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Constraints;
using ClearPlan.Core.Review;
using VMS.TPS.Common.Model.API;
using VMS.TPS.Common.Model.Types;

namespace ClearPlan.Review
{
    /// <summary>
    /// Reads the limits of the prescription linked to the plan and evaluates them on the plan dose. Read-only.
    /// ESAPI returns every value and unit as text; free text arrives as constraint type FreeText in the same fields.
    /// </summary>
    internal static class EsapiPrescriptionGoalBuilder
    {
        public const string SourceStableId = "source-prescription-goals";

        // Entries made by hand live in memory only, per plan, until ClearPlan is closed.
        private static readonly Dictionary<string, IDictionary<string, PrescriptionGoalSupplement>> supplements = new Dictionary<string, IDictionary<string, PrescriptionGoalSupplement>>(StringComparer.Ordinal);
        public static void Supplement(PlanSetup plan, IDictionary<string, PrescriptionGoalSupplement> entries) { supplements[plan.UID] = entries; }

        public static List<ReviewPqmRow> Build(PlanningItem item, IEnumerable<StructureDefinition> definitions, PrescriptionSyntax syntax,
            string syntaxMessage, out ReviewSourceStatus source)
        {
            var plan = item as PlanSetup;
            if (plan == null)
            {
                source = Source(ReviewStatusCodes.NotEvaluated, "Ein Summenplan hat keine eigene Verschreibung; die Vorgaben stehen bei den Einzelplänen.");
                return new List<ReviewPqmRow>();
            }
            try
            {
                RTPrescription prescription = plan.RTPrescription;
                if (prescription == null)
                {
                    source = Source(ReviewStatusCodes.NotEvaluated, "Mit dem Plan ist keine Verschreibung verknüpft.");
                    return new List<ReviewPqmRow>();
                }
                List<RTPrescriptionTarget> targets = (prescription.Targets ?? Enumerable.Empty<RTPrescriptionTarget>()).Where(target => target != null).ToList();
                var levels = targets.Select(Level).ToList();
                var limits = new List<PrescriptionLimit>();
                foreach (RTPrescriptionTarget target in targets)
                    limits.AddRange(Limits(target.TargetId, true, TargetDoseAssignment.ForLimit(new[] { Level(target) }, target.TargetId), target.Constraints));
                foreach (RTPrescriptionTargetConstraints extra in prescription.TargetConstraintsWithoutTargetLevel ?? Enumerable.Empty<RTPrescriptionTargetConstraints>())
                    if (extra != null) limits.AddRange(Limits(extra.TargetId, true, TargetDoseAssignment.ForLimit(levels, extra.TargetId), extra.Constraints));
                foreach (RTPrescriptionOrganAtRisk organ in prescription.OrgansAtRisk ?? Enumerable.Empty<RTPrescriptionOrganAtRisk>())
                    if (organ != null) limits.AddRange(Limits(organ.OrganAtRiskId, false, null, organ.Constraints));

                List<Structure> structures = plan.StructureSet == null ? new List<Structure>() : plan.StructureSet.Structures.Where(entry => entry != null && !entry.IsEmpty).ToList();
                List<int> fractions = targets.Select(target => target.NumberOfFractions).Distinct().ToList();
                IDictionary<string, PrescriptionGoalSupplement> entries; supplements.TryGetValue(plan.UID, out entries);
                var rows = PrescriptionGoalRows.Create(PrescriptionGoalReader.Read(limits, syntax), new PrescriptionGoalContext
                {
                    PlanFractions = plan.NumberOfFractions, PrescriptionFractions = fractions.Count == 1 ? fractions[0] : (int?)null,
                    DoseValid = plan.IsDoseValid && plan.Dose != null,
                    ResolveStructure = name => Resolve(name, definitions, structures),
                    StructureOptions = structures.Select(entry => entry.Id).OrderBy(id => id, StringComparer.CurrentCultureIgnoreCase).ToList(),
                    Measure = (id, goal) => Measure(plan, structures.Single(entry => entry.Id == id), goal),
                    MissingReason = id => MissingReason(plan, structures.Single(entry => entry.Id == id))
                }, entries, syntax);
                source = syntaxMessage != null
                    ? Source(ReviewStatusCodes.Fallback, syntaxMessage + " Es gilt die mitgelieferte Schreibweise.")
                    : Source(ReviewStatusCodes.Available, rows.Count == 0 ? "Die verknüpfte Verschreibung enthält keine Grenzwerte." : "Grenzwerte der verknüpften Verschreibung gelesen.");
                source.UsedFallback = syntaxMessage != null;
                return rows;
            }
            catch (Exception)
            {
                // Optional source: a read failure stays visible as such and never hides the other goals.
                source = Source(ReviewStatusCodes.Unavailable, "Die Grenzwerte der Verschreibung konnten nicht gelesen werden; es wird kein bestandenes Ergebnis angenommen.");
                return new List<ReviewPqmRow>();
            }
        }

        private static IEnumerable<PrescriptionLimit> Limits(string structure, bool isTarget, double? targetDoseGy, IEnumerable<RTPrescriptionConstraint> constraints)
        {
            return (constraints ?? Enumerable.Empty<RTPrescriptionConstraint>()).Where(item => item != null).Select(item => new PrescriptionLimit
            {
                Structure = structure, IsTarget = isTarget, TargetDoseGy = targetDoseGy, Type = item.ConstraintType.ToString(),
                Value1 = item.Value1, Unit1 = item.Unit1, Value2 = item.Value2, Unit2 = item.Unit2
            }).ToList();
        }

        private static string Resolve(string name, IEnumerable<StructureDefinition> definitions, List<Structure> structures)
        {
            if (string.IsNullOrWhiteSpace(name)) return null;
            Structure exact = structures.FirstOrDefault(entry => string.Equals(entry.Id, name.Trim(), StringComparison.OrdinalIgnoreCase));
            if (exact != null) return exact.Id;
            // Same explicit aliases and codes as for the configured goals; several candidates mean no match.
            StructureMatch match = StructureAliasResolver.Resolve(new ConstraintDefinition { StructureName = name.Trim() },
                definitions ?? Enumerable.Empty<StructureDefinition>(), structures.Select(entry => new StructureCandidate
                {
                    Id = entry.Id,
                    Codes = entry.StructureCodeInfos == null ? new List<string>() : entry.StructureCodeInfos
                        .Where(code => code != null && !string.IsNullOrWhiteSpace(code.Code)).Select(code => code.Code).ToList()
                }));
            return match.IsAmbiguous || match.Rule == StructureMatchRule.DicomType || string.IsNullOrWhiteSpace(match.CandidateId) ? null : match.CandidateId;
        }

        private static double? Measure(PlanSetup plan, Structure structure, PrescriptionGoal goal)
        {
            try
            {
                return PrescriptionGoalMeasure.Evaluate(goal, new PrescriptionDoseReader
                {
                    DoseAtVolumeGy = (volume, relative) => Gray(plan.GetDoseAtVolume(structure, volume,
                        relative ? VolumePresentation.Relative : VolumePresentation.AbsoluteCm3, DoseValuePresentation.Absolute)),
                    VolumeAtDoseGy = (dose, relative) => plan.GetVolumeAtDose(structure, PlanDose(plan, dose),
                        relative ? VolumePresentation.Relative : VolumePresentation.AbsoluteCm3),
                    StatisticGy = kind =>
                    {
                        DVHData dvh = plan.GetDVHCumulativeData(structure, DoseValuePresentation.Absolute, VolumePresentation.Relative, 0.01);
                        return dvh == null ? null : Gray(kind == GoalMetric.Maximum ? dvh.MaxDose : kind == GoalMetric.Minimum ? dvh.MinDose : dvh.MeanDose);
                    }
                });
            }
            catch (Exception) { return null; }
        }

        /// <summary>Eclipse returns an undefined dose when less than 90 % of a small structure is sampled.</summary>
        private static string MissingReason(PlanSetup plan, Structure structure)
        {
            try
            {
                DVHData dvh = plan.GetDVHCumulativeData(structure, DoseValuePresentation.Absolute, VolumePresentation.Relative, 0.1);
                return dvh != null && dvh.SamplingCoverage < 0.9 ? "Eclipse gibt keinen Wert aus: DVH-Abtastung der Struktur unter 90 %." : null;
            }
            catch (Exception) { return null; }
        }

        private static DoseValue PlanDose(PlanSetup plan, double gray)
        {
            // The system unit of the dose decides; a value in the other unit would be refused.
            return plan.TotalDose.Unit == DoseValue.DoseUnit.cGy ? new DoseValue(gray * 100.0, DoseValue.DoseUnit.cGy) : new DoseValue(gray, DoseValue.DoseUnit.Gy);
        }

        internal static TargetPrescriptionDose Level(RTPrescriptionTarget target)
        {
            return new TargetPrescriptionDose { TargetId = target.TargetId, TargetType = target.Type.ToString(),
                DosePerFractionGy = Gray(target.DosePerFraction), FractionCount = target.NumberOfFractions };
        }

        /// <summary>Targets the prescription names in limits that carry no dose level of their own.</summary>
        internal static List<string> LimitTargetNames(RTPrescription prescription)
        {
            return ((prescription == null ? null : prescription.TargetConstraintsWithoutTargetLevel) ?? Enumerable.Empty<RTPrescriptionTargetConstraints>())
                .Where(extra => extra != null && !string.IsNullOrWhiteSpace(extra.TargetId)).Select(extra => extra.TargetId).ToList();
        }

        private static double? Gray(DoseValue dose)
        {
            double value = dose.Unit == DoseValue.DoseUnit.Gy ? dose.Dose : dose.Unit == DoseValue.DoseUnit.cGy ? dose.Dose / 100.0 : double.NaN;
            return double.IsNaN(value) || double.IsInfinity(value) || value < 0 ? (double?)null : value;
        }

        private static ReviewSourceStatus Source(string status, string message)
        {
            return new ReviewSourceStatus { StableId = SourceStableId, SourceCode = "prescription-goals", SourceType = "linked-prescription",
                Status = status, Optional = true, UsedFallback = false, PathDisplayLabel = "Grenzwerte der Verschreibung", Message = message };
        }
    }
}
