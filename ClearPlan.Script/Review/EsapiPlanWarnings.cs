using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;
using VMS.TPS.Common.Model.API;

namespace ClearPlan.Review
{
    /// <summary>Reads the calculation logs of the treatment fields, whatever the state of the plan. Read-only.</summary>
    internal static class EsapiPlanWarnings
    {
        public static List<ReviewCheckRow> Read(PlanningItem item, out ReviewSourceStatus source)
        {
            source = null;
            var sum = item as PlanSum;
            var plans = sum != null ? EsapiPlanSumReader.OrderedPlans(sum) : item is PlanSetup ? new List<PlanSetup> { (PlanSetup)item } : new List<PlanSetup>();
            if (plans.Count == 0) return new List<ReviewCheckRow>();
            int fields = 0, withLog = 0;
            try
            {
                var logs = new List<PlanWarningLog>();
                foreach (var plan in plans)
                    foreach (var beam in plan.Beams.Where(beam => beam != null && !beam.IsSetupField).OrderBy(beam => beam.Id, NaturalOrder.Instance))
                    {
                        fields++;
                        var stored = beam.CalculationLogs == null ? new List<BeamCalculationLog>() : beam.CalculationLogs.Where(log => log != null).ToList();
                        if (stored.Count > 0) withLog++;
                        foreach (var log in stored)
                            logs.Add(new PlanWarningLog { FieldId = ClinicalReviewValueMapper.SanitizeClinicalLabel(sum == null ? beam.Id : plan.Id + ": " + beam.Id, "Field " + fields), Category = log.Category,
                                Lines = (log.MessageLines ?? Enumerable.Empty<string>()).ToList() });
                    }
                source = PlanWarnings.Source(withLog, fields);
                var rows = PlanWarnings.Rows(logs);
                // A text with a path or another unsafe part is replaced, never dropped.
                foreach (var row in rows) row.Message = ClinicalReviewValueMapper.SanitizeClinicalLabel(row.Message, "Eclipse warning, text not shown");
                return rows;
            }
            catch (Exception)
            {
                source = PlanWarnings.Source(null, fields);
                return new List<ReviewCheckRow>();
            }
        }
    }
}
