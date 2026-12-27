using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ClearPlan.Core.Localization;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.Tables;

namespace ClearPlan.Reporting.MigraDoc
{
    /// <summary>Plan sum: dose assessment once at the front, then one section per plan.</summary>
    public partial class ReportPdf
    {
        private void AddPlanSumContents(Section section, ReviewReportDocument data, string watermark)
        {
            AddReviewTitle(section, data);
            AddComponentPlanRows(section, data);
            bool summed = data.PlanSum.SummedGoalsApplicable;
            if (summed) AddGoalRows(section, data.VisiblePqmRows(), data.Sources, data.GoalSourceNote());
            if (!string.IsNullOrWhiteSpace(data.VisibilityDisclosure()))
                section.AddParagraph(data.VisibilityDisclosure()).Format.Font.Size = 8;
            if (data.PlanCheckRows != null && data.PlanCheckRows.Count > 0)
                AddCheckTable(section, data.PlanCheckRows, "PlanCheck | Plan sum");
            if (!summed) return;
            AddImagePages(section, data);
            AddDvhPage(section, data, "Dose-volume overview | Plan sum");
            var extraMappings = ExtraMappings(data);
            if (extraMappings.Count > 0) AddMappingRows(section, extraMappings);
        }

        private void AddComponentPlanRows(Section section, ReviewReportDocument data)
        {
            AddHeading(section, "Plans in this sum");
            Table table = CreateTable(section, 1.5, 6.0, 2.2, 2.2, 2.0, 4.0);
            AddHeader(table, "Chapter", "Plan", "Dose/Fx [Gy]", "Total [Gy]", "Fractions", "Target");
            int chapter = 0;
            foreach (var row in data.ComponentPlans ?? new List<ReviewReportPlanRow>())
                SetCells(table.AddRow(), (++chapter).ToString(CultureInfo.InvariantCulture), row.DisplayLabel, FormatNumber(row.DosePerFractionGy),
                    FormatNumber(row.TotalDoseGy), FormatNumber(row.FractionCount), row.TargetDisplayLabel);
            if (data.PlanSum.SummedGoalsApplicable)
            {
                var plans = data.ComponentPlans ?? new List<ReviewReportPlanRow>();
                Row total = table.AddRow();
                total.Format.Font.Bold = true;
                SetCells(total, "", ReviewReportLabels.Text("Plan sum"), "", FormatNumber(data.PlanSum.TotalPrescriptionGy),
                    plans.Count > 0 && plans.All(plan => plan.FractionCount.HasValue) ? FormatNumber(plans.Sum(plan => plan.FractionCount.Value)) : "", "");
            }
            var note = section.AddParagraph(PlanSumReportComposer.DoseNote(data.PlanSum));
            note.Format.Font.Size = 8.5;
            note.Format.SpaceBefore = Unit.FromPoint(3);
        }

        private void AddPlanChapters(Document document, ReviewReportDocument data, string watermark)
        {
            for (int index = 0; index < data.PlanChapters.Count; index++)
            {
                var chapter = data.PlanChapters[index];
                var section = new Section();
                SetUpReviewPage(section);
                AddReviewHeaderAndFooter(section, chapter, watermark);
                Paragraph title = section.AddParagraph(ChapterTitle(index, data.PlanChapters.Count));
                title.Style = StyleNames.Heading1;
                title.Format.Font.Size = 18;
                var label = section.AddParagraph(Safe(chapter.PlanDisplayLabel, ReviewReportLabels.Text("Active plan")));
                label.Format.Font.Size = 13;
                label.Format.Font.Bold = true;
                label.Format.SpaceAfter = Unit.FromMillimeter(2);
                if (chapter.ChapterUnavailable) section.AddParagraph(ChapterUnavailableText());
                else
                {
                    AddPlanTable(section, chapter.Plans, "Prescription");
                    AddPlanDetails(section, chapter, !data.PlanSum.SummedGoalsApplicable);
                }
                document.Add(section);
            }
        }

        internal static string ChapterTitle(int index, int count)
        {
            return string.Format(CultureInfo.InvariantCulture, ReviewLanguage.Label("Plan {0} von {1}", "Plan {0} of {1}"), index + 1, count);
        }

        internal static string ChapterUnavailableText()
        {
            return ReviewLanguage.Label("Dieser Plan der Summe konnte nicht gelesen werden. Er ist nicht geprüft.",
                "This plan of the sum could not be read. It has not been reviewed.");
        }
    }
}
