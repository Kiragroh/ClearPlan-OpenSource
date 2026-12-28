using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;

namespace ClearPlan.Core.Simulation
{
    /// <summary>
    /// A generated chest with a lung tumor and two dose levels, goals from all three sources and a couch shift. Prescription limits run
    /// through the same reader and rules as in Eclipse; every achieved value comes from the displayed synthetic DVH.
    /// </summary>
    public static class SyntheticGoalSourceScenario
    {
        public const string Id = "goal-sources";

        public static ReviewSnapshot Create()
        {
            var snapshot = SyntheticPublicationScenarioFactory.CreateFrame(Id, SyntheticThoraxPhantom.Provenance);
            snapshot.ScenarioTitle = "Lung, two dose levels: goals from three sources with couch shift";
            snapshot.ScenarioDescription = "Generated chest phantom with Eclipse-style goals, prescription limits, configured goals and patient setup.";
            snapshot.PlanDisplayLabel = snapshot.Plans[0].DisplayLabel = "Lung_SIB";
            snapshot.Report.Subtitle = "Generated chest phantom · 30 × 2 Gy / 1.8 Gy";
            snapshot.DvhSeries = SyntheticThoraxPhantom.Dvh();
            snapshot.PlanImages = SyntheticThoraxPhantom.Planes(snapshot.ActivePlanKey);
            snapshot.PlanAnalysis = SyntheticThoraxPlan.Create(snapshot.DvhSeries);
            SyntheticPublicationScenarioFactory.AddFieldRows(snapshot);

            var dose = snapshot.DvhSeries.ToDictionary(series => series.StructureId, Reader, StringComparer.Ordinal);
            snapshot.PqmRows.AddRange(new[]
            {
                Configured("CTV_60", "D98%", ">=", 57, 55, "Gy", "P1", dose), Configured("SpinalCord", "D2%", "<=", 40, 45, "Gy", "P1", dose), Configured("Lungs", "Dmean", "<=", 16, 20, "Gy", "P2", dose),
                Configured("Lungs", "V5Gy", "<=", 60, 65, "%", "P3", dose), Configured("Heart", "V30Gy", "<=", 30, 46, "%", "P3", dose), Configured("Esophagus", "Dmean", "<=", 30, 34, "Gy", "P3", dose),
                Eclipse(1, "PTV_60", "D 98.0 %", ">=", 57, 55, "Gy", "P1", dose), Eclipse(2, "PTV_60", "D 2.0 %", "<=", 64.2, 66, "Gy", "P2", dose),
                Eclipse(3, "PTV_54", "D 98.0 %", ">=", 51.3, 49.5, "Gy", "P1", dose), Eclipse(4, "SpinalCord", "Dmax", "<=", 45, null, "Gy", "P1", dose), Eclipse(5, "Lungs", "V20Gy", "<=", 30, 35, "%", "P2", dose)
            });
            foreach (string structure in snapshot.PqmRows.Select(row => row.ResolvedStructureId).Distinct().ToList())
                snapshot.StructureMappings.Add(new ReviewStructureMapping { StableId = "mapping-" + structure, TemplateStructure = structure, SelectedStructureId = structure,
                    AvailableStructureIds = dose.Keys.ToList(), Status = ReviewStatusCodes.Pass, Message = "Exact synthetic structure name." });

            var limits = new List<PrescriptionLimit>
            {
                Limit("PTV_60", "MinimumDvhDose", "95", "%", "98", "%"), Limit("PTV_60", "MaximumDose", "107", "%", null, null), Limit("PTV_54", "MinimumDvhDose", "95", "%", "98", "%"),
                Limit("SpinalCord", "MaximumDose", "45", "Gy", null, null), Limit("Heart", "FreeText", "Dmean < 10 Gy (opt.)", null, null, null),
                Limit("Heart", "FreeText", "Dmean < 20 Gy (max.)", null, null, null), Limit("Esophagus", "FreeText", "V50Gy < 30 %", null, null, null),
                Limit("Bronchus", "MaximumMeanDose", "50", "Gy", null, null), Limit("Esophagus", "FreeText", "ALARA", null, null, null)
            };
            snapshot.PqmRows.AddRange(PrescriptionGoalRows.Create(PrescriptionGoalReader.Read(limits), new PrescriptionGoalContext
            {
                PlanFractions = 30, PrescriptionFractions = 30, DoseValid = true, ResolveStructure = name => dose.ContainsKey(name) ? name : null,
                Measure = (structure, goal) => PrescriptionGoalMeasure.Evaluate(goal, dose[structure])
            }));

            double[] isocenter = { 30, -70, 60 }, origin = { 10, -20, 30 };
            snapshot.PlanAnalysis.SetupFields = SyntheticSetupFieldFactory.Create(isocenter, origin, snapshot.PlanAnalysis.Beams[0].MachineId, cp => SyntheticThoraxPhantom.CreateDrr(null, cp));
            snapshot.TreatmentSetup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, origin, snapshot.PlanAnalysis.SetupFields.Concat(snapshot.PlanAnalysis.Beams)
                .Select(beam => new CouchShiftField { Id = beam.BeamId, IsSetupField = beam.IsSetupField, IsocenterMm = isocenter }));
            snapshot.TreatmentSetup.CourseId = "C1"; snapshot.TreatmentSetup.ImageId = "CT_1";
            snapshot.TreatmentSetup.PrescriptionName = "Lung SIB 60/54 Gy in 30 fx"; snapshot.TreatmentSetup.ApprovalStatus = "PlanningApproved";
            snapshot.TreatmentSetup.CalculationModel = "Generated example"; snapshot.TreatmentSetup.DoseResolutionMm = new[] { 2.5, 2.5, 2.5 }; snapshot.TreatmentSetup.StructureSetId = "STR_1";
            snapshot.TreatmentSetup.ImageResolutionMm = new[] { 0.98, 0.98, 2.0 }; snapshot.TreatmentSetup.Creator = "Example, Planner";
            snapshot.TreatmentSetup.PlanningApprovalDate = "2026-09-12"; snapshot.TreatmentSetup.PlanningApprover = "Example, Physicist";
            var details = new[] { "PTV_60", "PTV_54", "CTV_60" };
            foreach (var row in snapshot.DvhSeries) row.HighResolution = details.Contains(row.StructureId);
            snapshot.PlanCheckRows.AddRange(StructureDetail.Checks(snapshot.DvhSeries.Select(row => new StructureDetail { Id = row.StructureId, HighResolution = row.HighResolution == true, AssignedHu = row.AssignedHu })));
            snapshot.PlanCheckRows.AddRange(CouchShiftCalculator.Checks(snapshot.TreatmentSetup));
            string[] fields = snapshot.PlanAnalysis.Beams.Select(beam => beam.BeamId).ToArray();
            snapshot.PlanCheckRows.AddRange(PlanWarnings.Rows(fields.Select(id => new PlanWarningLog { FieldId = id, Category = "Dose", Lines = new[] { "Warning: Generated example: the field leaves the body where the CT ends." } })
                .Concat(new[] { new PlanWarningLog { FieldId = fields[0], Category = "Optimization", Lines = new[] { "Warning: Generated example: an objective could not be reached." } } })));
            snapshot.Sources.Add(PlanWarnings.Source(fields.Length, fields.Length));
            return snapshot;
        }

        private static PrescriptionLimit Limit(string structure, string type, string value1, string unit1, string value2, string unit2)
        {
            bool target = structure.StartsWith("PTV", StringComparison.Ordinal);
            return new PrescriptionLimit { Structure = structure, IsTarget = target, TargetDoseGy = target ? structure == "PTV_54" ? 54 : 60 : (double?)null, Type = type, Value1 = value1, Unit1 = unit1, Value2 = value2, Unit2 = unit2 };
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

        private static ReviewPqmRow Configured(string structure, string objective, string comparator, double goal, double? variation, string unit, string priority, IDictionary<string, PrescriptionDoseReader> dose)
        {
            var row = Eclipse(0, structure, objective, comparator, goal, variation, unit, priority, dose);
            row.StableId = "pqm-" + structure + "-" + objective; row.TemplateCode = structure + "-" + objective; row.SourceLabel = "Lung 30 fx (example table)";
            row.MappingDescription = "Exact synthetic structure name"; row.Explanation = "Synthetic demonstration threshold, not a clinical recommendation."; return row;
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
