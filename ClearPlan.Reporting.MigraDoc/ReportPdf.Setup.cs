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
            AddPairs(section, PrescriptionPairs(plan, setup, data.PlanAnalysis));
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
                Pair(pairs, ReviewLanguage.Label("CT-Auflösung:", "CT resolution:"), Resolution(setup.ImageResolutionMm));
                Pair(pairs, ReviewLanguage.Label("Planstatus:", "Plan status:"), CouchShiftText.Approval(setup.ApprovalStatus));
            }
            bool names = !(data.PatientDisplayLabel ?? "").StartsWith("Pseudonym", StringComparison.OrdinalIgnoreCase);
            Pair(pairs, ReviewLanguage.Label("Plan erstellt:", "Plan created:"), Approval(FormatLocal(plan.CreatedUtc), names && setup != null ? setup.Creator : null));
            if (setup != null)
            {
                Pair(pairs, ReviewLanguage.Label("Structure Set:", "Structure set:"), setup.StructureSetId);
                Pair(pairs, ReviewLanguage.Label("Freigabe Planung:", "Planning approval:"), Approval(setup.PlanningApprovalDate, names ? setup.PlanningApprover : null));
                Pair(pairs, ReviewLanguage.Label("Freigabe Behandlung:", "Treatment approval:"), Approval(setup.TreatmentApprovalDate, names ? setup.TreatmentApprover : null));
            }
            Pair(pairs, ReviewLanguage.Label("Eclipse-Warnungen:", "Eclipse warnings:"), PlanWarnings.Summary(Warnings(data).Count, WarningStatus(data)));
            return pairs;
        }

        internal static List<KeyValuePair<string, string>> PrescriptionPairs(ReviewReportPlanRow plan, ReviewTreatmentSetup setup, ReviewPlanAnalysis analysis = null)
        {
            string missing = ReviewLanguage.Label("nicht verfügbar", "unavailable");
            Func<double?, string> dose = value => value.HasValue ? value.Value.ToString("0.00", CultureInfo.InvariantCulture) + " Gy" : missing;
            var pairs = new List<KeyValuePair<string, string>>();
            Pair(pairs, ReviewLanguage.Label("Zielvolumen:", "Target:"), string.IsNullOrWhiteSpace(plan.TargetDisplayLabel) ? missing : ReviewLanguage.Text(plan.TargetDisplayLabel));
            Pair(pairs, ReviewLanguage.Label("Gesamtdosis:", "Total dose:"), dose(plan.TotalDoseGy) +
                (plan.DosePerFractionGy.HasValue ? " (" + dose(plan.DosePerFractionGy) + ReviewLanguage.Label(" / Fraktion)", " / fraction)") : ""));
            Pair(pairs, ReviewLanguage.Label("Verschreibung:", "Prescription:"), setup == null ? null : setup.PrescriptionName);
            Pair(pairs, ReviewLanguage.Label("Fraktionen:", "Fractions:"), plan.FractionCount.HasValue ? plan.FractionCount.Value.ToString(CultureInfo.InvariantCulture) : missing);
            if (analysis != null && analysis.PlanNormalizationPercent.HasValue) Pair(pairs, ReviewLanguage.Label("Normierung:", "Normalization:"), Percent(analysis.PlanNormalizationPercent.Value));
            if (setup == null) return pairs;
            if (setup.PrescribedPercent.HasValue) Pair(pairs, ReviewLanguage.Label("Verordnete Isodose:", "Prescribed isodose:"), Percent(setup.PrescribedPercent.Value));
            Pair(pairs, ReviewLanguage.Label("Referenzpunkt:", "Reference point:"), setup.PrimaryReferencePointId);
            // A dose without an algorithm was not calculated in Eclipse.
            Pair(pairs, ReviewLanguage.Label("Berechnung:", "Calculation:"), !string.IsNullOrWhiteSpace(setup.CalculationModel) ? setup.CalculationModel : setup.DoseResolutionMm != null ? "Imported dose" : null);
            Pair(pairs, ReviewLanguage.Label("Dosisauflösung:", "Dose resolution:"), Resolution(setup.DoseResolutionMm));
            if (setup.BolusIds != null && setup.BolusIds.Count > 0) Pair(pairs, "Bolus:", string.Join(", ", setup.BolusIds));
            if (setup.UseGating) Pair(pairs, "Gating:", ReviewLanguage.Label("ja", "yes"));
            return pairs;
        }

        /// <summary>In-plane spacing and slice thickness; always printed, so a missing value is named.</summary>
        internal static string Resolution(double[] mm)
        {
            if (mm == null || mm.Length != 3 || mm.Any(value => double.IsNaN(value) || double.IsInfinity(value) || value <= 0)) return ReviewLanguage.Label("nicht verfügbar", "unavailable");
            Func<double, string> text = value => value.ToString("0.0#", CultureInfo.InvariantCulture);
            return text(mm[0]) + " × " + text(mm[1]) + ReviewLanguage.Label(" mm, Schichtdicke ", " mm, slice thickness ") + text(mm[2]) + " mm";
        }

        private static string Percent(double value) { return value.ToString("0.0#", CultureInfo.InvariantCulture) + " %"; }
        private static string Approval(string date, string person)
        { return string.IsNullOrWhiteSpace(date) ? null : string.IsNullOrWhiteSpace(person) ? date : date + ", " + person; }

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
            if (setup != null && setup.ShiftHidden) return;
            AddHeading(section, "Couch shift");
            string unavailable = CouchShiftUnavailable(setup);
            if (unavailable != null) { Note(section, unavailable, 9); return; }
            if (CouchShiftText.ReplacesUserOrigin(setup))
            {
                var hint = section.AddParagraph(CouchShiftText.Hint(setup));
                hint.Format.Font.Bold = true;
                hint.Format.SpaceAfter = Unit.FromPoint(2);
            }
            Note(section, CouchShiftOrigin(setup), 9);
            bool compact = setup.Shifts.Count > 2;
            foreach (var shift in setup.Shifts)
            {
                var title = section.AddParagraph();
                title.AddFormattedText(CouchShiftTitle(shift), TextFormat.Bold);
                title.AddText(CouchShiftFields(shift));
                title.Format.SpaceBefore = Unit.FromPoint(3);
                title.Format.KeepWithNext = true;
                string coordinates = CouchShiftCoordinates(setup, shift);
                if (coordinates != null) Note(section, coordinates, 9);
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

        internal static string CouchShiftUnavailable(ReviewTreatmentSetup setup) { return CouchShiftText.Unavailable(setup); }

        internal static string CouchShiftOrigin(ReviewTreatmentSetup setup)
        {
            string origin = setup.UserOriginCm == null || setup.UserOriginCm.Length != 3 ? "" : string.Format(CultureInfo.InvariantCulture,
                ReviewLanguage.Label("Benutzerursprung (DICOM): X {0:0.00} · Y {1:0.00} · Z {2:0.00} cm. ", "User origin (DICOM): X {0:0.00} · Y {1:0.00} · Z {2:0.00} cm. "), setup.UserOriginCm[0], setup.UserOriginCm[1], setup.UserOriginCm[2]).Replace("-", "−");
            return origin + ReviewLanguage.Label("Tischbewegung ab " + CouchShiftText.ReferenceName(setup) + ", Blick vom Fußende des Tisches zur Gantry.", "Couch movement from the " + CouchShiftText.ReferenceName(setup) + ", seen from the foot end of the couch towards the gantry.");
        }

        internal static string CouchShiftCoordinates(ReviewTreatmentSetup setup, ReviewCouchShift shift)
        {
            string values = CouchShiftText.UserCoordinates(shift);
            return values == null ? null : (setup.HasUserOrigin ? ReviewLanguage.Label("Isozentrum in Benutzerkoordinaten: ", "Isocenter in user coordinates: ")
                : ReviewLanguage.Label("Isozentrum ab " + CouchShiftText.ReferenceName(setup) + ": ", "Isocenter from the " + CouchShiftText.ReferenceName(setup) + ": ")) + values;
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

        internal static readonly string[] FieldHeadings = { "Field", "Machine", "Technique", "Energy", "MU", "X × Y [cm]", "Gantry", "Collimator", "Couch", "SSD [cm]", "Iso" };

        private void AddFieldTable(Section section, ReviewPlanAnalysis analysis, ReviewTreatmentSetup setup)
        {
            AddHeading(section, "Fields");
            var rows = FieldLines(analysis, setup);
            if (rows.Count == 0) { Note(section, ReviewLanguage.Label("Keine Felddaten in diesem Datenstand.", "No field data in this snapshot."), 9); return; }
            Table table = CreateTable(section, 2.2, 2.65, 1.5, 1.4, 1.6, 1.95, 2.2, 1.6, 1.1, 1.0, 0.8);
            AddHeader(table, FieldHeadings);
            foreach (var row in rows) SetFittedCells(table.AddRow(), row);
            string note = SetupFieldNote(analysis);
            if (note != null) Note(section, note, 9);
        }

        /// <summary>One line per field, setup fields first: machine, technique, energy, MU, size at field start, angles, SSD and isocenter number.</summary>
        internal static List<string[]> FieldLines(ReviewPlanAnalysis analysis, ReviewTreatmentSetup setup)
        {
            var lines = new List<string[]>();
            foreach (var beam in SetupFields(analysis).Concat((analysis == null ? null : analysis.Beams) ?? new List<ReviewBeamAnalysis>()))
            {
                if (beam == null) continue;
                var points = (beam.ControlPoints ?? new List<ReviewControlPointSample>()).Where(item => item != null).ToList();
                var first = points.FirstOrDefault(); var last = points.LastOrDefault();
                string gantry = first == null ? "–" : Angle(first.GantryAngleDegrees);
                if (last != null && last != first && Angle(last.GantryAngleDegrees) != gantry) gantry += " → " + Angle(last.GantryAngleDegrees);
                var shift = setup == null || setup.Shifts == null ? null : setup.Shifts.FirstOrDefault(item => item.FieldIds != null && item.FieldIds.Contains(beam.BeamId));
                lines.Add(new[] { beam.BeamId, Dash(beam.MachineId), Dash(beam.Technique), Dash(beam.EnergyDisplay),
                    beam.IsSetupField ? ReviewLanguage.Label("Setup-Feld", "Setup field") : beam.MetersetMu.HasValue ? beam.MetersetMu.Value.ToString("0.0", CultureInfo.InvariantCulture) : "–", FieldSize(first), gantry,
                    first == null ? "–" : Angle(first.CollimatorAngleDegrees), first == null ? "–" : Angle(first.PatientSupportAngleDegrees), Ssd(beam),
                    shift == null ? "–" : (shift.Label ?? "").Replace("Iso ", "") });
            }
            return lines;
        }

        internal static List<ReviewBeamAnalysis> SetupFields(ReviewPlanAnalysis analysis)
        { return ((analysis == null ? null : analysis.SetupFields) ?? new List<ReviewBeamAnalysis>()).Where(field => field != null).ToList(); }
        internal static bool HasStoredImage(ReviewBeamAnalysis field)
        {
            var cp = field.ControlPoints == null ? null : field.ControlPoints.FirstOrDefault();
            return cp != null && cp.BevImage != null && BeamEyeViewRenderer.InspectState(field, cp, cp.BevImage, cp.BevImage.Synthetic).ImageAvailable;
        }
        /// <summary>Says why there is no picture page; null when there is one.</summary>
        internal static string SetupFieldNote(ReviewPlanAnalysis analysis)
        {
            if (analysis == null) return null;
            var fields = SetupFields(analysis);
            return fields.Count == 0 ? ReviewLanguage.Label("Der Plan enthält keine Setup-Felder.", "The plan contains no setup fields.")
                : fields.Any(HasStoredImage) ? null : ReviewLanguage.Label("An den Setup-Feldern ist keine DRR hinterlegt.", "No DRR is stored at the setup fields.");
        }
        internal static string SetupFieldHeading() { return ReviewLanguage.Label("Setup-Felder | Isozentrumsverifikation", "Setup fields | Isocenter verification"); }
        internal static string SetupFieldHint()
        {
            return ReviewLanguage.Label("Am Setup-Feld in Eclipse hinterlegte DRR, Maßstab in der Isozentrumsebene. Rechteck: Blenden. Kreis: Isozentrum. Kreuz: Bezugspunkt der Tischverschiebung. Teilung 1 cm.",
                "DRR stored at the setup field in Eclipse, scale in the isocenter plane. Rectangle: jaws. Circle: isocenter. Cross: reference point of the couch shift. Ticks 1 cm.");
        }
        internal static string SetupFieldsWithoutImage(ReviewPlanAnalysis analysis)
        {
            var missing = SetupFields(analysis).Where(field => !HasStoredImage(field)).Select(field => field.BeamId).ToList();
            return missing.Count == 0 ? null : ReviewLanguage.Label("Ohne hinterlegte DRR: ", "Without a stored DRR: ") + string.Join(", ", missing);
        }
        internal static string SetupFieldData(ReviewBeamAnalysis field)
        {
            var cp = field.ControlPoints[0];
            return string.Join(" · ", new[] { field.MachineId, field.EnergyDisplay, "Gantry " + Angle(cp.GantryAngleDegrees), ReviewLanguage.Label("Kollimator ", "Collimator ") + Angle(cp.CollimatorAngleDegrees),
                ReviewLanguage.Label("Tisch ", "Couch ") + Angle(cp.PatientSupportAngleDegrees), "X × Y " + FieldSize(cp) + " cm", field.SsdMm.HasValue ? "SSD " + Ssd(field) + " cm" : null }.Where(text => !string.IsNullOrWhiteSpace(text)));
        }

        /// <summary>Wide pages with two pictures each: what the image at the linac is compared with.</summary>
        private void AddSetupFieldImages(Section section, ReviewReportDocument data)
        {
            var fields = SetupFields(data.PlanAnalysis).Where(HasStoredImage).ToList();
            if (!data.IncludeSetupFields || fields.Count == 0) return;
            for (int index = 0; index < fields.Count; index += 2)
            {
                NewPage(section);
                AddHeading(section, SetupFieldHeading());
                Note(section, SetupFieldHint(), 9);
                string missing = SetupFieldsWithoutImage(data.PlanAnalysis);
                if (missing != null) Note(section, missing, 9);
                Table table = CreateTable(section, 13.6, 13.6);
                table.Borders.Visible = false;
                Row texts = table.AddRow(), pictures = table.AddRow();
                texts.KeepWith = 1;
                for (int side = 0; side < 2 && index + side < fields.Count; side++)
                {
                    var field = fields[index + side];
                    texts.Cells[side].AddParagraph(field.BeamId ?? "–").Format.Font.Bold = true;
                    texts.Cells[side].AddParagraph(SetupFieldData(field)).Format.Font.Size = 8.5;
                    var image = pictures.Cells[side].AddImage("base64:" + Convert.ToBase64String(BeamEyeViewRenderer.RenderSetupField(field, data.Synthetic)));
                    image.Width = Unit.FromCentimeter(12.4);
                    image.LockAspectRatio = true;
                }
            }
        }

        private static string FieldSize(ReviewControlPointSample cp)
        {
            var opening = cp == null || cp.Aperture == null ? null : cp.Aperture.Jaws ?? cp.Aperture.FixedBoundingBox;
            return opening == null ? "–" : ((opening.X2 - opening.X1) / 10).ToString("0.0", CultureInfo.InvariantCulture) + " × " + ((opening.Y2 - opening.Y1) / 10).ToString("0.0", CultureInfo.InvariantCulture);
        }
        private static string Ssd(ReviewBeamAnalysis beam) { return beam.SsdMm.HasValue ? (beam.SsdMm.Value / 10).ToString("0.0", CultureInfo.InvariantCulture) : "–"; }
        private static string Dash(string value) { return string.IsNullOrWhiteSpace(value) ? "–" : value; }
        private static string Angle(double? value) { return value.HasValue ? value.Value.ToString("0.#", CultureInfo.InvariantCulture) + "°" : "–"; }
    }
}
