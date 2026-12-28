using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;

namespace ClearPlan.Core.Simulation
{
    /// <summary>
    /// The analytical dual-layer phantom with goals from all three sources and a couch shift. Prescription limits run through
    /// the same reader and rules as in Eclipse; every achieved value comes from the displayed synthetic DVH.
    /// </summary>
    public static class SyntheticGoalSourceScenario
    {
        public const string Id = "goal-sources";

        public static ReviewSnapshot Create()
        {
            var snapshot = SyntheticPublicationScenarioFactory.Create(true);
            snapshot.ScenarioId = Id;
            snapshot.ScenarioTitle = "Goals from three sources with couch shift";
            snapshot.ScenarioDescription = "Coherent analytical phantom with Eclipse-style goals, prescription limits, configured goals and patient setup.";
            snapshot.Report.OutputFileLabel = Id + ".pdf";
            foreach (var row in snapshot.PqmRows) row.SourceLabel = "RefDB example";

            var dose = snapshot.DvhSeries.ToDictionary(series => series.StructureId, Reader, StringComparer.Ordinal);
            snapshot.PqmRows.AddRange(new[]
            {
                Eclipse(1, "PTV_60", "D 98.0 %", ">=", 57, 55, "Gy", "P1", dose), Eclipse(2, "PTV_60", "D 2.0 %", "<=", 64.2, 66, "Gy", "P2", dose),
                Eclipse(3, "SpinalCord", "Dmax", "<=", 45, null, "Gy", "P1", dose), Eclipse(4, "Parotid_L", "Dmean", "<=", 26, 30, "Gy", "P3", dose)
            });

            var limits = new List<PrescriptionLimit>
            {
                Limit("PTV_60", "MinimumDvhDose", "95", "%", "98", "%"), Limit("PTV_60", "MaximumDose", "107", "%", null, null),
                Limit("SpinalCord", "MaximumDose", "45", "Gy", null, null), Limit("Parotid_R", "FreeText", "Dmean < 20 Gy (opt.)", null, null, null),
                Limit("Parotid_R", "FreeText", "Dmean < 26 Gy (max.)", null, null, null), Limit("Parotid_L", "FreeText", "V30Gy < 40 %", null, null, null),
                Limit("Larynx", "MaximumMeanDose", "40", "Gy", null, null), Limit("Parotid_L", "FreeText", "ALARA", null, null, null)
            };
            snapshot.PqmRows.AddRange(PrescriptionGoalRows.Create(PrescriptionGoalReader.Read(limits), new PrescriptionGoalContext
            {
                PlanFractions = 30, PrescriptionFractions = 30, DoseValid = true, ResolveStructure = name => dose.ContainsKey(name) ? name : null,
                Measure = (structure, goal) => PrescriptionGoalMeasure.Evaluate(goal, dose[structure])
            }));

            double[] isocenter = { 30, -70, 60 }, origin = { 10, -20, 30 };
            snapshot.PlanAnalysis.SetupFields = SyntheticSetupFieldFactory.Create(isocenter, origin, snapshot.PlanAnalysis.Beams[0].MachineId);
            snapshot.TreatmentSetup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, origin, snapshot.PlanAnalysis.SetupFields.Concat(snapshot.PlanAnalysis.Beams)
                .Select(beam => new CouchShiftField { Id = beam.BeamId, IsSetupField = beam.IsSetupField, IsocenterMm = isocenter }));
            snapshot.TreatmentSetup.CourseId = "C1"; snapshot.TreatmentSetup.ImageId = "CT_1";
            snapshot.TreatmentSetup.PrescriptionName = "HN 30 x 2 Gy"; snapshot.TreatmentSetup.ApprovalStatus = "PlanningApproved";
            snapshot.TreatmentSetup.CalculationModel = "Analytical example"; snapshot.TreatmentSetup.DoseGridMm = 2.5; snapshot.TreatmentSetup.StructureSetId = "STR_1";
            snapshot.PlanCheckRows.AddRange(CouchShiftCalculator.Checks(snapshot.TreatmentSetup));
            return snapshot;
        }

        private static PrescriptionLimit Limit(string structure, string type, string value1, string unit1, string value2, string unit2)
        {
            bool target = structure.StartsWith("PTV", StringComparison.Ordinal);
            return new PrescriptionLimit { Structure = structure, IsTarget = target, TargetDoseGy = target ? 60 : (double?)null, Type = type, Value1 = value1, Unit1 = unit1, Value2 = value2, Unit2 = unit2 };
        }

        private static PrescriptionDoseReader Reader(ReviewDvhSeries series)
        {
            Func<double, double> scale = value => value * 100.0 / series.VolumeCc.Value;
            var statistics = ReviewDvhStatisticsCalculator.ForSeries(series, true);
            return new PrescriptionDoseReader
            {
                DoseAtVolumeGy = (volume, relative) => SyntheticDvhMetrics.DoseGyAtRelativeVolumePercent(series.Points, relative ? volume : scale(volume)),
                VolumeAtDoseGy = (gray, relative) => { double percent = SyntheticDvhMetrics.RelativeVolumePercentAtDoseGy(series.Points, gray); return relative ? percent : percent * series.VolumeCc.Value / 100.0; },
                StatisticGy = kind => kind == GoalMetric.Mean ? SyntheticDvhMetrics.MeanDoseGy(series.Points) : kind == GoalMetric.Maximum ? statistics.MaximumDoseGy : statistics.MinimumDoseGy
            };
        }

        private static ReviewPqmRow Eclipse(int number, string structure, string objective, string comparator, double goal, double? variation, string unit, string priority,
            IDictionary<string, PrescriptionDoseReader> dose)
        {
            GoalMetric metric; GoalMetric.TryParse(objective, out metric);
            double achieved = PrescriptionGoalMeasure.Evaluate(new PrescriptionGoal { Metric = metric, Unit = unit }, dose[structure]).Value;
            string status = variation.HasValue ? SyntheticDvhMetrics.EvaluateThresholdStatus(achieved, comparator, goal, variation.Value)
                : (comparator == "<=" ? achieved <= goal : achieved >= goal) ? ReviewStatusCodes.Pass : ReviewStatusCodes.Fail;
            return new ReviewPqmRow
            {
                StableId = "eclipse-goal-" + number, TemplateCode = "ECLIPSE-" + number, TemplateStructure = structure, ResolvedStructureId = structure,
                StructureOptions = new List<string> { structure }, Objective = objective, Comparator = comparator, Goal = goal, Variation = variation, AchievedValue = achieved, Unit = unit,
                Priority = priority, Status = status, Severity = status == ReviewStatusCodes.Pass ? ReviewSeverityCodes.None : status == ReviewStatusCodes.Variation ? ReviewSeverityCodes.Warning : ReviewSeverityCodes.Error,
                SourceLabel = ReviewGoalPresentation.EclipseSourceLabel, MappingDescription = "Zuordnung in Eclipse", Explanation = "Synthetic example goal; not read from Eclipse."
            };
        }
    }
}
