using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ClearPlan.Core.Review;
using ClearPlan.Core.Localization;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.Tables;
using ClearPlan.Reporting.MigraDoc.Internal;

namespace ClearPlan.Reporting.MigraDoc
{
    public partial class ReportPdf
    {
        /// <summary>Clearance, BAM and dose rate of every field in one table, with one picture per field at its tightest position.</summary>
        private void AddFieldSummary(Section section, IList<FieldSummary> fields, ReviewReportDocument data)
        {
            if (fields.Count == 0) return;
            NewPage(section);
            AddHeading(section, FieldSummary.Heading);
            var tightest = CollisionReportBeam.MinimumBeam(fields.Select(field => field.Clearance));
            var table = CreateTable(section, 3.4, 1.7, 1.6, 1.5, 2.6, 2.6, 2.0, 1.5, 2.1, 2.1, 2.3, 2.1);
            AddHeader(table, FieldSummary.Columns);
            foreach (var field in fields)
            {
                var entry = table.AddRow(); SetFittedCells(entry, field.Cells());
                if (field.Clearance == null) continue;
                entry.Cells[6].Shading.Color = CollisionColor(field.Clearance.Status);
                if (ReferenceEquals(field.Clearance, tightest)) entry.Cells[1].Format.Font.Bold = true;
            }
            foreach (string text in FieldSummary.Notes(data, fields))
            { var note = section.AddParagraph(text); note.Format.Font.Size = 7.5; note.Format.SpaceBefore = Unit.FromMillimeter(0.8); note.Format.SpaceAfter = Unit.FromPoint(0); }
            AddClearanceImages(section, fields.Where(field => field.Clearance != null && field.Clearance.OverviewPng != null && field.Clearance.OverviewPng.Length > 0).ToList());
        }

        private void AddClearanceImages(Section section, IList<FieldSummary> fields)
        {
            if (fields.Count == 0) return;
            int columns = Math.Min(3, fields.Count); double width = columns < 3 ? 13 : 8.8;
            section.AddParagraph().Format.Font.Size = 4;
            var grid = CreateTable(section, Enumerable.Repeat(27.0 / columns, columns).ToArray()); grid.Borders.Visible = false;
            Row row = null;
            for (int index = 0; index < fields.Count; index++)
            {
                if (index % columns == 0) { row = grid.AddRow(); row.VerticalAlignment = VerticalAlignment.Top; }
                var cell = row.Cells[index % columns];
                var caption = cell.AddParagraph(fields[index].Caption()); caption.Format.Font.Bold = true; caption.Format.Font.Size = 8.5; caption.Format.KeepWithNext = true;
                var image = cell.AddImage("base64:" + Convert.ToBase64String(fields[index].Clearance.OverviewPng));
                image.Width = Unit.FromCentimeter(width); image.LockAspectRatio = true;
                if (fields[index].Clearance.OrientationPng == null || fields[index].Clearance.OrientationPng.Length == 0) continue;
                var strip = cell.AddParagraph(); strip.Format.SpaceBefore = Unit.FromMillimeter(1);
                var orientation = strip.AddImage("base64:" + Convert.ToBase64String(fields[index].Clearance.OrientationPng));
                orientation.Width = Unit.FromCentimeter(width * 0.7); orientation.LockAspectRatio = true;
            }
        }
        internal static string CollisionLabel(string status) { return status == "body-clear" || status == "model-clear" || status == "clear" || status == "pass" ? ReviewLanguage.Label("Frei", "Clear") : status == "partial-clear" ? ReviewLanguage.Label("Teilweise geprüft", "Partly assessed") : status == "model-hit" ? ReviewLanguage.Label("Modelltreffer", "Model hit") : status == "hit" ? ReviewLanguage.Label("Treffer", "Hit") : ReviewLanguage.Label("Ungewiss", "Uncertain"); }
        private static Color CollisionColor(string status)
        { return status == "body-clear" ? Color.FromRgb(234,246,238) : status == "pass" || status == "clear" || status == "model-clear" ? Color.FromRgb(218,242,224) : status == "hit" || status == "model-hit" ? Color.FromRgb(253,224,220) : Color.FromRgb(255,241,204); }
    }
}
