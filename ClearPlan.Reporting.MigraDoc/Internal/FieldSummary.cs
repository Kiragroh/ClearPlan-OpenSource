using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ClearPlan.Core.Localization;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;

namespace ClearPlan.Reporting.MigraDoc.Internal
{
    /// <summary>One line per treatment field for the clearance, modulation and dose-rate page of PDF and HTML.</summary>
    internal sealed class FieldSummary
    {
        internal const string Heading = "Fields | Clearance, modulation and dose rate";
        internal static readonly string[] Columns = { "Field", "Min. [mm]", "Gantry", "Couch", "Body [mm]", "Table [mm]", "Status¹", "BAM²", "Mean aperture [cm²]", "Dose rate³ mean", "min – max", "Setting [MU/min]" };
        internal string FieldId; internal ReviewBeamAnalysis Beam; internal CollisionReportBeam Clearance; internal FieldDoseRate Rate;

        internal static List<FieldSummary> Create(ReviewReportDocument data)
        {
            var clearances = (data.CollisionBeams ?? new List<CollisionReportBeam>()).Where(item => item != null).ToList();
            var beams = data.PlanAnalysis == null ? new List<ReviewBeamAnalysis>() : (data.PlanAnalysis.Beams ?? new List<ReviewBeamAnalysis>()).Where(item => item != null && !item.IsSetupField).ToList();
            var rows = beams.Select(beam => new FieldSummary { FieldId = beam.BeamId, Beam = beam, Rate = FieldDoseRate.From(beam),
                Clearance = clearances.FirstOrDefault(item => string.Equals(item.BeamId, beam.BeamId, StringComparison.Ordinal)) }).ToList();
            rows.AddRange(clearances.Where(item => rows.All(row => !ReferenceEquals(row.Clearance, item))).Select(item => new FieldSummary { FieldId = item.BeamId, Clearance = item, Rate = new FieldDoseRate() }));
            return rows;
        }

        internal string[] Cells()
        {
            var point = Clearance == null ? null : Clearance.MinimumRow;
            return new[] { FieldId ?? "—", point == null ? "—" : Text(point.MinimumDistanceMm, "0.0"), Clearance == null ? "—" : Clearance.MinimumGantryText, Clearance == null ? "—" : Clearance.MinimumCouchText,
                point == null ? "—" : point.BodyDistance ?? "—", point == null ? "—" : point.TableDistance ?? "—", Clearance == null ? "—" : ReportPdf.CollisionLabel(Clearance.Status),
                Text(Beam == null ? null : Beam.Pam, "0.000"), Text(Beam == null ? null : Beam.MeanApertureAreaCm2, "0.0"), Text(Rate.Mean, "0"),
                Rate.Available ? Text(Rate.Minimum, "0") + " – " + Text(Rate.Maximum, "0") : "—", Text(Rate.Setting, "0") };
        }

        /// <summary>The key figures of this field in one line, for its own page.</summary>
        internal string Line()
        {
            var parts = new List<string>();
            if (Beam != null && Beam.MetersetMu.HasValue) parts.Add(Text(Beam.MetersetMu, "0.#") + " MU");
            if (Beam != null && Beam.Pam.HasValue) parts.Add("BAM " + Text(Beam.Pam, "0.000"));
            if (Beam != null && Beam.MeanApertureAreaCm2.HasValue) parts.Add(ReviewLanguage.Label("mittlere Apertur ", "mean aperture ") + Text(Beam.MeanApertureAreaCm2, "0.0") + " cm²");
            if (Rate.Available) parts.Add(ReviewLanguage.Label("Dosisrate Mittel ", "dose rate mean ") + Text(Rate.Mean, "0") + " (" + Text(Rate.Minimum, "0") + " – " + Text(Rate.Maximum, "0") + ") MU/min");
            var point = Clearance == null ? null : Clearance.MinimumRow;
            if (point != null) parts.Add(ReviewLanguage.Label("Kleinster Abstand ", "Smallest clearance ") + Text(point.MinimumDistanceMm, "0.0") + " mm" +
                (Clearance.SameRadialGap ? "" : ReviewLanguage.Label(" bei Gantry ", " at gantry ") + Clearance.MinimumGantryText));
            return string.Join("  ·  ", parts);
        }

        internal string Caption()
        {
            string id = FieldId ?? "";
            if (Clearance.MinimumRow == null) return id + " · " + ReviewLanguage.Label("Nur zur Orientierung; kein kleinster Abstand verfügbar.", "Orientation only; no minimum-distance result available.");
            return id + " · " + Text(Clearance.MinimumRow.MinimumDistanceMm, "0.0") + " mm · Gantry " + (Clearance.SameRadialGap ? ReviewLanguage.Label("alle Winkel", "all angles") : Clearance.MinimumGantryText) +
                " · " + ReviewLanguage.Label("Tisch ", "Couch ") + Clearance.MinimumCouchText;
        }

        internal static List<string> Notes(ReviewReportDocument data, IList<FieldSummary> rows)
        {
            var notes = new List<string>();
            if (rows.All(row => row.Clearance == null)) notes.Add(ReviewLanguage.Label("¹ Abstand nicht berechnet: Oberflächen oder Gerätemodell nicht verfügbar.", "¹ Clearance not calculated: surfaces or machine model unavailable."));
            else
            {
                notes.Add(ReviewLanguage.Label("¹ Kleinster Abstand zwischen Gerätemodell und Körper oder Tisch, alle 10° und an den Endpunkten geprüft. Bereich: sichere Untergrenze … Wert an der geprüften Stelle. Frei / Treffer / Ungewiss. Keine Freigabe zur Bestrahlung.",
                    "¹ Smallest distance between machine model and body or table, checked every 10° and at the end points. Range: safe lower bound … value at the checked position. Clear / Hit / Uncertain. No treatment clearance."));
                foreach (string scope in rows.Where(row => row.Clearance != null).Select(row => ReviewLanguage.Text(row.Clearance.ScopeNote)).Where(text => !string.IsNullOrWhiteSpace(text)).Distinct()) notes.Add(scope);
            }
            notes.Add(ReviewLanguage.Label("² BAM (0–1): mittlerer Anteil des Zielvolumens, den die Lamellen in diesem Feld verdecken; 0 = offen. ", "² BAM (0–1): mean share of the target covered by the leaves in this field; 0 = open. ") +
                (data.PlanAnalysis == null || string.IsNullOrWhiteSpace(data.PlanAnalysis.TargetStructureId) ? "" : ReviewLanguage.Label("Zielvolumen: ", "Target: ") + data.PlanAnalysis.TargetStructureId.TrimEnd('.') + "."));
            var speeds = rows.Where(row => row.Rate.Estimated && row.Beam.DoseRateEstimateMaxGantrySpeedDegreesPerSecond.HasValue).Select(row => row.Beam.DoseRateEstimateMaxGantrySpeedDegreesPerSecond.Value).Distinct().OrderBy(value => value).ToList();
            notes.Add(speeds.Count > 0 ? string.Format(CultureInfo.InvariantCulture, ReviewLanguage.Label(
                    "³ In MU/min, nach Zeit gemittelt, nur Abschnitte mit Dosis. Aus MU, Gantryweg und höchster Gantrygeschwindigkeit ({0} °/s) geschätzt, ohne Beschleunigung und Lamellenbewegung. Keine gemessene Bestrahlung.",
                    "³ In MU/min, averaged over time, only parts with dose. Estimated from MU, gantry travel and top gantry speed ({0} °/s), without acceleration and leaf motion. Not measured delivery."), string.Join(" / ", speeds.Select(value => value.ToString("0.##", CultureInfo.InvariantCulture))))
                : rows.Any(row => row.Rate.Available) ? ReviewLanguage.Label("³ In MU/min, nach Zeit gemittelt, nur Abschnitte mit Dosis. Keine gemessene Bestrahlung.", "³ In MU/min, averaged over time, only parts with dose. Not measured delivery.")
                : ReviewLanguage.Label("³ Kein Verlauf der Dosisrate verfügbar; gezeigt ist nur die Einstellung.", "³ No course of the dose rate available; only the setting is shown."));
            return notes;
        }

        private static string Text(double? value, string format) { return value.HasValue && !double.IsNaN(value.Value) && !double.IsInfinity(value.Value) ? value.Value.ToString(format, CultureInfo.InvariantCulture) : "—"; }
    }
}
