using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ClearPlan.Core.Localization;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Rendering;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.Tables;

namespace ClearPlan.Reporting.MigraDoc
{
    /// <summary>First page of the plan report: patient and plan, prescription, couch shift and fields.</summary>
    public partial class ReportPdf
    {
        private void AddSetupBlocks(Section section, ReviewReportDocument data)
        {
            var setup = data.TreatmentSetup;
            var plan = (data.Plans ?? new List<ReviewReportPlanRow>()).FirstOrDefault(row => row != null) ?? new ReviewReportPlanRow();
            AddHeading(section, "Patient and plan");
            AddPairs(section, PatientPairs(data, plan, setup));
            AddHeading(section, "Dose prescription");
            AddPairs(section, PrescriptionPairs(plan, setup));
            AddCouchShift(section, setup);
            AddFieldTable(section, data.PlanAnalysis, setup);
        }

        internal static List<KeyValuePair<string, string>> PatientPairs(ReviewReportDocument data, ReviewReportPlanRow plan, ReviewTreatmentSetup setup)
        {
            var pairs = new List<KeyValuePair<string, string>>();
            Pair(pairs, "Patient:", PatientIdentity(data));
            Pair(pairs, "Plan:", string.IsNullOrWhiteSpace(plan.DisplayLabel) ? data.PlanDisplayLabel : plan.DisplayLabel);
            if (setup != null)
            {
                bool same = setup.ImageOrientation == setup.TreatmentOrientation;
                Pair(pairs, ReviewLanguage.Label("Lagerung CT / Plan:", "Position CT / plan:"), CouchShiftText.Orientation(setup.ImageOrientation) +
                    (same ? ReviewLanguage.Label(" / gleich", " / same") : " / " + CouchShiftText.Orientation(setup.TreatmentOrientation)));
                Pair(pairs, ReviewLanguage.Label("Behandlungsreihe:", "Course:"), setup.CourseId);
                Pair(pairs, ReviewLanguage.Label("Planungs-CT:", "Planning CT:"), setup.ImageId);
                Pair(pairs, ReviewLanguage.Label("Planstatus:", "Plan status:"), CouchShiftText.Approval(setup.ApprovalStatus));
            }
            Pair(pairs, ReviewLanguage.Label("Plan erstellt:", "Plan created:"), FormatLocal(plan.CreatedUtc));
            return pairs;
        }

        internal static List<KeyValuePair<string, string>> PrescriptionPairs(ReviewReportPlanRow plan, ReviewTreatmentSetup setup)
        {
            string missing = ReviewLanguage.Label("nicht verfügbar", "unavailable");
            Func<double?, string> dose = value => value.HasValue ? value.Value.ToString("0.00", CultureInfo.InvariantCulture) + " Gy" : missing;
            var pairs = new List<KeyValuePair<string, string>>();
            Pair(pairs, ReviewLanguage.Label("Zielvolumen:", "Target:"), string.IsNullOrWhiteSpace(plan.TargetDisplayLabel) ? missing : plan.TargetDisplayLabel);
            Pair(pairs, ReviewLanguage.Label("Gesamtdosis:", "Total dose:"), dose(plan.TotalDoseGy) +
                (plan.DosePerFractionGy.HasValue ? " (" + dose(plan.DosePerFractionGy) + ReviewLanguage.Label(" / Fraktion)", " / fraction)") : ""));
            Pair(pairs, ReviewLanguage.Label("Verschreibung:", "Prescription:"), setup == null ? null : setup.PrescriptionName);
            Pair(pairs, ReviewLanguage.Label("Fraktionen:", "Fractions:"), plan.FractionCount.HasValue ? plan.FractionCount.Value.ToString(CultureInfo.InvariantCulture) : missing);
            return pairs;
        }

        internal static string PatientIdentity(ReviewReportDocument data)
        {
            string identity = data.Synthetic
                ? ReviewLanguage.Label("Synthetischer Demo-Patient | ID: DEMO-", "Synthetic demo patient | ID: DEMO-") + (string.IsNullOrWhiteSpace(data.ScenarioId) ? "example" : data.ScenarioId)
                : string.IsNullOrWhiteSpace(data.PatientDisplayLabel) ? ReviewLanguage.Label("Name / ID nicht verfügbar", "Name / ID unavailable") : data.PatientDisplayLabel;
            return System.Text.RegularExpressions.Regex.Replace(identity, @"\s+", " ").Trim();
        }

        private static void Pair(List<KeyValuePair<string, string>> pairs, string label, string value)
        { if (!string.IsNullOrWhiteSpace(value)) pairs.Add(new KeyValuePair<string, string>(label, value)); }

        /// <summary>Label and value twice per line, without grid lines.</summary>
        private void AddPairs(Section section, IList<KeyValuePair<string, string>> pairs)
        {
            Table table = CreateTable(section, 3.6, 6.0, 3.6, 4.8);
            table.TopPadding = table.BottomPadding = Unit.FromMillimeter(0.35);
            table.Format.Font.Size = 9;
            for (int index = 0; index < pairs.Count; index += 2)
            {
                Row row = table.AddRow();
                for (int side = 0; side < 2; side++)
                {
                    bool filled = index + side < pairs.Count;
                    row.Cells[side * 2].AddParagraph(filled ? pairs[index + side].Key : "").Format.Font.Bold = true;
                    row.Cells[side * 2 + 1].AddParagraph(filled ? pairs[index + side].Value : "");
                }
            }
        }

        private void AddCouchShift(Section section, ReviewTreatmentSetup setup)
        {
            AddHeading(section, "Couch shift");
            string unavailable = CouchShiftUnavailable(setup);
            if (unavailable != null) { Note(section, unavailable, 9); return; }
            var hint = section.AddParagraph(CouchShiftHint());
            hint.Format.Font.Bold = true;
            hint.Format.SpaceAfter = Unit.FromPoint(2);
            Note(section, CouchShiftOrigin(setup), 9);
            bool compact = setup.Shifts.Count > 2;
            foreach (var shift in setup.Shifts)
            {
                var title = section.AddParagraph();
                title.AddFormattedText(CouchShiftTitle(shift), TextFormat.Bold);
                title.AddText(CouchShiftFields(shift));
                title.Format.SpaceBefore = Unit.FromPoint(3);
                title.Format.KeepWithNext = true;
                if (!shift.Available) { Note(section, ReviewLanguage.Label("Isozentrum nicht verfügbar; keine Verschiebung angegeben.", "Isocenter unavailable; no shift given."), 9); continue; }
                Table table = CreateTable(section, 1, 1, 1);
                table.TopPadding = table.BottomPadding = Unit.FromMillimeter(0.3);
                table.Format.Font.Size = 9;
                Row pictures = table.AddRow(), texts = table.AddRow();
                pictures.KeepWith = 1;
                int column = 0;
                foreach (var move in Moves(shift))
                {
                    var image = pictures.Cells[column].AddImage("base64:" + Convert.ToBase64String(CouchShiftPictogram.Render(move.Axis, move.Sign)));
                    image.Width = Unit.FromCentimeter(compact ? 1.5 : 2.3);
                    image.LockAspectRatio = true;
                    var text = texts.Cells[column++].AddParagraph();
                    text.AddFormattedText(move.Text, TextFormat.Bold);
                    text.AddText("  " + move.Name);
                }
            }
        }

        internal static string CouchShiftUnavailable(ReviewTreatmentSetup setup)
        {
            if (setup == null) return ReviewLanguage.Label("Tischverschiebung nicht verfügbar: Dieser Datenstand enthält keine Lagerungsdaten.", "Couch shift unavailable: this snapshot contains no positioning data.");
            if (setup.Status == ReviewStatusCodes.Available && setup.Shifts.Count > 0) return null;
            return ReviewLanguage.Label("Tischverschiebung nicht verfügbar. ", "Couch shift unavailable. ") + ReviewLanguage.Text(setup.Reason);
        }

        internal static string CouchShiftHint()
        { return ReviewLanguage.Label("Vor Gebrauch prüfen: Der Benutzerursprung muss auf den CT-Markierungen liegen.", "Check before use: the user origin must lie on the CT markers."); }

        internal static string CouchShiftOrigin(ReviewTreatmentSetup setup)
        {
            string origin = setup.UserOriginCm == null || setup.UserOriginCm.Length != 3 ? "" : string.Format(CultureInfo.InvariantCulture,
                ReviewLanguage.Label("Benutzerursprung (DICOM): X {0:0.00} · Y {1:0.00} · Z {2:0.00} cm. ", "User origin (DICOM): X {0:0.00} · Y {1:0.00} · Z {2:0.00} cm. "), setup.UserOriginCm[0], setup.UserOriginCm[1], setup.UserOriginCm[2]).Replace("-", "−");
            return origin + ReviewLanguage.Label("Tischbewegung ab Benutzerursprung, Blick vom Fußende des Tisches zur Gantry.", "Couch movement from the user origin, seen from the foot end of the couch towards the gantry.");
        }

        internal static string CouchShiftTitle(ReviewCouchShift shift)
        { return ReviewLanguage.Label("Isozentrum ", "Isocenter ") + (shift.Label ?? "").Replace("Iso ", ""); }

        internal static string CouchShiftFields(ReviewCouchShift shift)
        {
            return shift.FieldIds == null || shift.FieldIds.Count == 0 ? "" : " (" + (shift.SetupFieldsOnly ? ReviewLanguage.Label("nur Setupfelder: ", "setup fields only: ")
                : shift.FieldIds.Count == 1 ? ReviewLanguage.Label("Feld: ", "Field: ") : ReviewLanguage.Label("Felder: ", "Fields: ")) + string.Join(", ", shift.FieldIds) + ")";
        }

        internal sealed class CouchMove { public CouchShiftAxis Axis; public int Sign; public string Text, Name; }

        internal static CouchMove[] Moves(ReviewCouchShift shift)
        {
            return new[]
            {
                new CouchMove { Axis = CouchShiftAxis.Lateral, Sign = CouchShiftText.Sign(shift.LateralCm.Value), Text = CouchShiftText.LateralPhrase(shift.LateralCm.Value), Name = "Lateral" },
                new CouchMove { Axis = CouchShiftAxis.Vertical, Sign = CouchShiftText.Sign(shift.VerticalCm.Value), Text = CouchShiftText.VerticalPhrase(shift.VerticalCm.Value), Name = ReviewLanguage.Label("Vertikal", "Vertical") },
                new CouchMove { Axis = CouchShiftAxis.Longitudinal, Sign = CouchShiftText.Sign(shift.LongitudinalCm.Value), Text = CouchShiftText.LongitudinalPhrase(shift.LongitudinalCm.Value), Name = "Longitudinal" }
            };
        }

        internal static readonly string[] FieldHeadings = { "Field", "Machine", "Technique", "Energy", "MU", "Gantry", "Collimator", "Couch", "Iso" };

        private void AddFieldTable(Section section, ReviewPlanAnalysis analysis, ReviewTreatmentSetup setup)
        {
            AddHeading(section, "Fields");
            var rows = FieldLines(analysis, setup);
            if (rows.Count == 0) { Note(section, ReviewLanguage.Label("Keine Felddaten in diesem Datenstand.", "No field data in this snapshot."), 9); return; }
            Table table = CreateTable(section, 3.0, 2.8, 2.2, 1.9, 1.4, 2.7, 1.9, 1.2, 0.9);
            AddHeader(table, FieldHeadings);
            foreach (var row in rows) SetFittedCells(table.AddRow(), row);
        }

        /// <summary>One line per treatment field: machine, technique, energy, MU, angles and isocenter number.</summary>
        internal static List<string[]> FieldLines(ReviewPlanAnalysis analysis, ReviewTreatmentSetup setup)
        {
            var lines = new List<string[]>();
            foreach (var beam in (analysis == null ? null : analysis.Beams) ?? new List<ReviewBeamAnalysis>())
            {
                if (beam == null) continue;
                var points = (beam.ControlPoints ?? new List<ReviewControlPointSample>()).Where(item => item != null).ToList();
                var first = points.FirstOrDefault(); var last = points.LastOrDefault();
                string gantry = first == null ? "–" : Angle(first.GantryAngleDegrees);
                if (last != null && last != first && Angle(last.GantryAngleDegrees) != gantry) gantry += " → " + Angle(last.GantryAngleDegrees);
                var shift = setup == null || setup.Shifts == null ? null : setup.Shifts.FirstOrDefault(item => item.FieldIds != null && item.FieldIds.Contains(beam.BeamId));
                lines.Add(new[] { beam.BeamId, Dash(beam.MachineId), Dash(beam.Technique), Dash(beam.EnergyDisplay),
                    beam.MetersetMu.HasValue ? beam.MetersetMu.Value.ToString("0.0", CultureInfo.InvariantCulture) : "–", gantry,
                    first == null ? "–" : Angle(first.CollimatorAngleDegrees), first == null ? "–" : Angle(first.PatientSupportAngleDegrees),
                    shift == null ? "–" : (shift.Label ?? "").Replace("Iso ", "") });
            }
            return lines;
        }

        private static string Dash(string value) { return string.IsNullOrWhiteSpace(value) ? "–" : value; }
        private static string Angle(double? value) { return value.HasValue ? value.Value.ToString("0.#", CultureInfo.InvariantCulture) + "°" : "–"; }
    }
}
