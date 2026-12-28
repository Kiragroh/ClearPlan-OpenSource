using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.Serialization;
using ClearPlan.Core.Localization;
using Newtonsoft.Json;

namespace ClearPlan.Core.Review
{
    /// <summary>Patient positioning of the plan: user origin, orientations and the couch shift to every isocenter.</summary>
    [JsonObject(MemberSerialization.OptIn)]
    public sealed class ReviewTreatmentSetup
    {
        [JsonProperty("status")] public string Status { get; set; }
        /// <summary>German base text: why no shift is given.</summary>
        [JsonProperty("reason", NullValueHandling = NullValueHandling.Ignore)] public string Reason { get; set; }
        [JsonProperty("treatmentOrientation")] public string TreatmentOrientation { get; set; }
        [JsonProperty("imageOrientation", NullValueHandling = NullValueHandling.Ignore)] public string ImageOrientation { get; set; }
        [JsonProperty("hasUserOrigin")] public bool HasUserOrigin { get; set; }
        /// <summary>User origin in DICOM patient coordinates, cm.</summary>
        [JsonProperty("userOriginCm", NullValueHandling = NullValueHandling.Ignore)] public double[] UserOriginCm { get; set; }
        [JsonProperty("imageId", NullValueHandling = NullValueHandling.Ignore)] public string ImageId { get; set; }
        [JsonProperty("courseId", NullValueHandling = NullValueHandling.Ignore)] public string CourseId { get; set; }
        [JsonProperty("approvalStatus", NullValueHandling = NullValueHandling.Ignore)] public string ApprovalStatus { get; set; }
        [JsonProperty("prescriptionName", NullValueHandling = NullValueHandling.Ignore)] public string PrescriptionName { get; set; }
        [JsonProperty("structureSetId", NullValueHandling = NullValueHandling.Ignore)] public string StructureSetId { get; set; }
        [JsonProperty("calculationModel", NullValueHandling = NullValueHandling.Ignore)] public string CalculationModel { get; set; }
        /// <summary>Column, row and slice spacing of the planning CT and of the dose, mm.</summary>
        [JsonProperty("imageResolutionMm", NullValueHandling = NullValueHandling.Ignore)] public double[] ImageResolutionMm { get; set; }
        [JsonProperty("doseResolutionMm", NullValueHandling = NullValueHandling.Ignore)] public double[] DoseResolutionMm { get; set; }
        /// <summary>Prescribed isodose in percent.</summary>
        [JsonProperty("prescribedPercent", NullValueHandling = NullValueHandling.Ignore)] public double? PrescribedPercent { get; set; }
        [JsonProperty("primaryReferencePointId", NullValueHandling = NullValueHandling.Ignore)] public string PrimaryReferencePointId { get; set; }
        [JsonProperty("useGating", DefaultValueHandling = DefaultValueHandling.Ignore)] public bool UseGating { get; set; }
        [JsonProperty("bolusIds")] public List<string> BolusIds { get; set; } = new List<string>();
        public bool ShouldSerializeBolusIds() { return BolusIds != null && BolusIds.Count > 0; }
        [JsonProperty("planningApprovalDate", NullValueHandling = NullValueHandling.Ignore)] public string PlanningApprovalDate { get; set; }
        [JsonProperty("treatmentApprovalDate", NullValueHandling = NullValueHandling.Ignore)] public string TreatmentApprovalDate { get; set; }
        // Staff names are printed in the local report only and never stored with a snapshot.
        [JsonIgnore] public string Creator { get; set; }
        [JsonIgnore] public string PlanningApprover { get; set; }
        [JsonIgnore] public string TreatmentApprover { get; set; }
        internal void CopyStaffFrom(ReviewTreatmentSetup other) { Creator = other.Creator; PlanningApprover = other.PlanningApprover; TreatmentApprover = other.TreatmentApprover; }
        /// <summary>No user origin is set and the clinic chose the DICOM origin of the CT as reference.</summary>
        [JsonProperty("fromDicomOrigin", DefaultValueHandling = DefaultValueHandling.Ignore)] public bool FromDicomOrigin { get; set; }
        /// <summary>No user origin is set and the clinic chose this structure as reference.</summary>
        [JsonProperty("referenceMarkerId", NullValueHandling = NullValueHandling.Ignore)] public string ReferenceMarkerId { get; set; }
        /// <summary>The clinic does not use the couch shift; overview and report leave it out.</summary>
        [JsonProperty("shiftHidden", DefaultValueHandling = DefaultValueHandling.Ignore)] public bool ShiftHidden { get; set; }
        [JsonProperty("shifts")] public List<ReviewCouchShift> Shifts { get; set; } = new List<ReviewCouchShift>();
        [OnDeserialized] internal void Restore(StreamingContext context) { Shifts = Shifts ?? new List<ReviewCouchShift>(); BolusIds = BolusIds ?? new List<string>(); }
    }

    /// <summary>Movement of the couch from the laser marks to one isocenter, seen from the couch foot towards the gantry.</summary>
    [JsonObject(MemberSerialization.OptIn)]
    public sealed class ReviewCouchShift
    {
        [JsonProperty("label")] public string Label { get; set; }
        [JsonProperty("fieldIds")] public List<string> FieldIds { get; set; } = new List<string>();
        [JsonProperty("setupFieldsOnly")] public bool SetupFieldsOnly { get; set; }
        /// <summary>Positive to the right.</summary>
        [JsonProperty("lateralCm")] public double? LateralCm { get; set; }
        /// <summary>Positive upwards.</summary>
        [JsonProperty("verticalCm")] public double? VerticalCm { get; set; }
        /// <summary>Positive into the gantry.</summary>
        [JsonProperty("longitudinalCm")] public double? LongitudinalCm { get; set; }
        [JsonIgnore] public bool Available { get { return LateralCm.HasValue && VerticalCm.HasValue && LongitudinalCm.HasValue; } }
    }

    public sealed class CouchShiftField
    {
        public string Id { get; set; }
        public bool IsSetupField { get; set; }
        /// <summary>Isocenter in DICOM patient coordinates, mm.</summary>
        public double[] IsocenterMm { get; set; }
    }

    /// <summary>Site setting: the point the couch shift starts from.</summary>
    public static class CouchShiftReference
    {
        public const string UserOrigin = "UserOrigin", UserOriginOrDicomOrigin = "UserOriginOrDicomOrigin", UserOriginOrMarker = "UserOriginOrMarker", Off = "Off";
        /// <summary>Anything unknown keeps the strict rule: no user origin, no shift.</summary>
        public static string Normalize(string value)
        {
            string text = (value ?? string.Empty).Trim();
            return new[] { UserOriginOrDicomOrigin, UserOriginOrMarker, Off }.FirstOrDefault(item => item.Equals(text, StringComparison.OrdinalIgnoreCase)) ?? UserOrigin;
        }
    }

    /// <summary>A structure that marks the laser position, chosen by name in the site settings.</summary>
    public sealed class CouchShiftMarker
    {
        public string Id { get; set; }
        /// <summary>Center in DICOM patient coordinates, mm.</summary>
        public double[] PositionMm { get; set; }
        public string Reason { get; set; }

        /// <summary>First listed name that fits exactly one structure; * stands for any text. Several hits are never resolved by guessing.</summary>
        public static CouchShiftMarker Find(string names, IEnumerable<string> structureIds)
        {
            var list = (names ?? string.Empty).Split(new[] { ';', ',' }).Select(name => name.Trim()).Where(name => name.Length > 0).ToList();
            if (list.Count == 0) return new CouchShiftMarker { Reason = "Kein Markername eingestellt; die Verschiebung wird nicht berechnet." };
            foreach (string name in list)
            {
                string pattern = "^" + System.Text.RegularExpressions.Regex.Escape(name).Replace("\\*", ".*") + "$";
                var hits = (structureIds ?? Enumerable.Empty<string>()).Where(id => id != null && System.Text.RegularExpressions.Regex.IsMatch(id, pattern, System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant)).ToList();
                if (hits.Count == 1) return new CouchShiftMarker { Id = hits[0] };
                if (hits.Count > 1) return new CouchShiftMarker { Reason = "Eingestellter Marker ist nicht eindeutig; die Verschiebung wird nicht berechnet." };
            }
            return new CouchShiftMarker { Reason = NotFound };
        }
        internal const string NotFound = "Eingestellter Marker fehlt im Structure Set; die Verschiebung wird nicht berechnet.";
    }

    public static class CouchShiftCalculator
    {
        private const double SameIsocenterMm = 0.1;

        // Room direction of the DICOM patient axes (x left, y posterior, z superior), table at 0 degrees, as IEC 61217 fixed axes:
        // x to the right seen from the couch foot, y into the gantry, z up. Each entry is the signed axis number (1 to 3).
        private static readonly Dictionary<string, int[]> Room = new Dictionary<string, int[]>(StringComparer.Ordinal)
        {
            { "HeadFirstSupine", new[] { 1, 3, -2 } }, { "HeadFirstProne", new[] { -1, 3, 2 } },
            { "FeetFirstSupine", new[] { -1, -3, -2 } }, { "FeetFirstProne", new[] { 1, -3, 2 } },
            { "HeadFirstDecubitusRight", new[] { 2, 3, 1 } }, { "HeadFirstDecubitusLeft", new[] { -2, 3, -1 } },
            { "FeetFirstDecubitusRight", new[] { -2, -3, 1 } }, { "FeetFirstDecubitusLeft", new[] { 2, -3, -1 } }
        };

        public static ICollection<string> SupportedOrientations { get { return Room.Keys; } }

        /// <summary>Lateral, vertical, longitudinal couch movement in cm; null when any input is missing or not supported.</summary>
        public static double[] Calculate(string orientation, double[] userOriginMm, double[] isocenterMm)
        {
            int[] axes;
            if (orientation == null || !Room.TryGetValue(orientation, out axes) || !Usable(userOriginMm) || !Usable(isocenterMm)) return null;
            // The couch moves the isocenter to the machine isocenter, i.e. against its offset from the marks.
            Func<int, double> room = axis => Clean(-Math.Sign(axis) * (isocenterMm[Math.Abs(axis) - 1] - userOriginMm[Math.Abs(axis) - 1]) / 10.0);
            return new[] { room(axes[0]), room(axes[2]), room(axes[1]) };
        }

        public static ReviewTreatmentSetup Build(string treatmentOrientation, string imageOrientation, bool hasUserOrigin, double[] userOriginMm, IEnumerable<CouchShiftField> fields,
            string reference = null, CouchShiftMarker marker = null)
        {
            reference = CouchShiftReference.Normalize(reference);
            bool hidden = reference == CouchShiftReference.Off, fromDicom = !hasUserOrigin && reference == CouchShiftReference.UserOriginOrDicomOrigin;
            if (fromDicom) userOriginMm = new double[] { 0, 0, 0 };
            bool useMarker = !hasUserOrigin && reference == CouchShiftReference.UserOriginOrMarker, fromMarker = useMarker && marker != null && marker.Id != null && Usable(marker.PositionMm);
            if (fromMarker) userOriginMm = marker.PositionMm;
            bool hasReference = !hidden && (hasUserOrigin || fromDicom || fromMarker);
            var setup = new ReviewTreatmentSetup
            {
                TreatmentOrientation = treatmentOrientation, ImageOrientation = imageOrientation, HasUserOrigin = hasUserOrigin, FromDicomOrigin = fromDicom, ReferenceMarkerId = fromMarker ? marker.Id : null, ShiftHidden = hidden,
                UserOriginCm = hasUserOrigin && Usable(userOriginMm) ? userOriginMm.Select(value => Clean(value / 10.0)).ToArray() : null
            };
            var groups = new List<List<CouchShiftField>>();
            foreach (CouchShiftField field in (fields ?? Enumerable.Empty<CouchShiftField>()).Where(item => item != null))
            {
                var group = groups.FirstOrDefault(items => SamePoint(items[0].IsocenterMm, field.IsocenterMm));
                if (group == null) groups.Add(group = new List<CouchShiftField>());
                group.Add(field);
            }
            foreach (var group in groups)
            {
                double[] shift = hasReference ? Calculate(treatmentOrientation, userOriginMm, group[0].IsocenterMm) : null;
                setup.Shifts.Add(new ReviewCouchShift
                {
                    Label = "Iso " + (setup.Shifts.Count + 1).ToString(CultureInfo.InvariantCulture), FieldIds = group.OrderByDescending(item => item.IsSetupField).ThenBy(item => item.Id, NaturalOrder.Instance).Select(item => item.Id).ToList(),
                    SetupFieldsOnly = group.All(item => item.IsSetupField),
                    LateralCm = shift == null ? (double?)null : shift[0], VerticalCm = shift == null ? (double?)null : shift[1], LongitudinalCm = shift == null ? (double?)null : shift[2]
                });
            }
            setup.Reason = hidden ? "Tischverschiebung ist in den Einstellungen ausgeschaltet."
                : useMarker && !fromMarker ? (marker == null ? null : marker.Reason) ?? (marker == null ? CouchShiftMarker.NotFound : "Eingestellter Marker hat keine lesbare Position; die Verschiebung wird nicht berechnet.")
                : !hasReference ? "Benutzerursprung im CT nicht gesetzt; die Verschiebung wird nicht berechnet."
                : treatmentOrientation == null || !Room.ContainsKey(treatmentOrientation) ? "Lagerung des Plans wird nicht unterstützt; die Verschiebung wird nicht berechnet."
                : setup.Shifts.Count == 0 ? "Der Plan enthält keine Felder."
                : setup.Shifts.Any(shift => !shift.Available) ? "Benutzerursprung oder Isozentrum nicht lesbar." : null;
            setup.Status = setup.Reason == null ? ReviewStatusCodes.Available : ReviewStatusCodes.Unavailable;
            return setup;
        }

        public static List<ReviewCheckRow> Checks(ReviewTreatmentSetup setup)
        {
            var rows = new List<ReviewCheckRow>();
            if (setup == null) return rows;
            bool atZero = setup.HasUserOrigin && setup.UserOriginCm != null && setup.UserOriginCm.All(value => Math.Abs(value) < 0.001);
            if (!setup.ShiftHidden) rows.Add(setup.FromDicomOrigin
                ? Check("user-origin", ReviewStatusCodes.Info, ReviewSeverityCodes.Info, "Kein Benutzerursprung gesetzt. Die Tischverschiebung gilt laut Einstellung ab dem DICOM-Ursprung des CT.")
                : setup.ReferenceMarkerId != null
                ? Check("user-origin", ReviewStatusCodes.Info, ReviewSeverityCodes.Info, "Kein Benutzerursprung gesetzt. Die Tischverschiebung gilt laut Einstellung ab dem Marker im CT.", setup.ReferenceMarkerId)
                : !setup.HasUserOrigin && setup.Reason != null && setup.Reason.Contains("Marker")
                ? Check("user-origin", ReviewStatusCodes.Variation, ReviewSeverityCodes.Warning, setup.Reason)
                : !setup.HasUserOrigin
                ? Check("user-origin", ReviewStatusCodes.Variation, ReviewSeverityCodes.Warning, "Benutzerursprung im CT ist nicht gesetzt. Ohne ihn gibt es keine Tischverschiebung.")
                : atZero ? Check("user-origin", ReviewStatusCodes.Info, ReviewSeverityCodes.Info, "Benutzerursprung liegt genau im DICOM-Ursprung.")
                : Check("user-origin", ReviewStatusCodes.Pass, ReviewSeverityCodes.None, "Benutzerursprung ist gesetzt. Ob er auf den CT-Markierungen liegt, wird nicht geprüft."));
            if (Known(setup.TreatmentOrientation) && Known(setup.ImageOrientation))
            {
                bool same = setup.TreatmentOrientation == setup.ImageOrientation;
                var row = Check("treatment-orientation", same ? ReviewStatusCodes.Pass : ReviewStatusCodes.Variation, same ? ReviewSeverityCodes.None : ReviewSeverityCodes.Warning,
                    same ? "Lagerung im Plan entspricht der Lagerung im CT." : "Lagerung im Plan weicht von der Lagerung im CT ab.");
                row.ObservedValue = setup.TreatmentOrientation; row.ExpectedValue = setup.ImageOrientation;
                rows.Add(row);
            }
            return rows;
        }

        private static bool Known(string orientation) { return orientation != null && Room.ContainsKey(orientation); }
        private static ReviewCheckRow Check(string code, string status, string severity, string message, string observed = null)
        { return new ReviewCheckRow { CheckCode = code, Category = "Setup", Status = status, Severity = severity, Unit = ReviewUnitCodes.Text, Message = message, ObservedValue = observed }; }
        private static bool Usable(double[] point) { return point != null && point.Length == 3 && point.All(value => !double.IsNaN(value) && !double.IsInfinity(value)); }
        private static bool SamePoint(double[] a, double[] b)
        { return Usable(a) && Usable(b) ? a.Zip(b, (x, y) => Math.Abs(x - y)).All(distance => distance <= SameIsocenterMm) : !Usable(a) && !Usable(b); }
        private static double Clean(double value) { double rounded = Math.Round(value, 6); return rounded == 0 ? 0 : rounded; }
    }

    /// <summary>Direction words for the couch movement; anything that prints as 0.00 cm has no direction.</summary>
    public static class CouchShiftText
    {
        /// <summary>Another reference than the user origin is said aloud; with a user origin the origin line already names it.</summary>
        public static bool ReplacesUserOrigin(ReviewTreatmentSetup setup) { return setup != null && (setup.FromDicomOrigin || setup.ReferenceMarkerId != null); }
        /// <summary>States where the values start. A fact, never a request.</summary>
        public static string Hint(ReviewTreatmentSetup setup)
        {
            if (setup != null && setup.FromDicomOrigin)
                return ReviewLanguage.Label("Kein Benutzerursprung gesetzt. Die Werte gelten ab dem DICOM-Ursprung des CT.", "No user origin is set. The values start from the DICOM origin of the CT.");
            if (setup != null && setup.ReferenceMarkerId != null)
                return ReviewLanguage.Label("Kein Benutzerursprung gesetzt. Die Werte gelten ab dem Marker „" + setup.ReferenceMarkerId + "“ im CT.", "No user origin is set. The values start from the marker \"" + setup.ReferenceMarkerId + "\" in the CT.");
            return ReviewLanguage.Label("Die Werte gelten ab dem Benutzerursprung.", "The values start from the user origin.");
        }
        /// <summary>The point the couch shift starts from.</summary>
        public static string ReferenceName(ReviewTreatmentSetup setup)
        {
            return setup.ReferenceMarkerId != null ? ReviewLanguage.Label("Marker „" + setup.ReferenceMarkerId + "“", "marker \"" + setup.ReferenceMarkerId + "\"")
                : setup.FromDicomOrigin ? ReviewLanguage.Label("DICOM-Ursprung", "DICOM origin") : ReviewLanguage.Label("Benutzerursprung", "user origin");
        }
        /// <summary>Why no shift is given; null when there is one.</summary>
        public static string Unavailable(ReviewTreatmentSetup setup)
        {
            if (setup == null) return ReviewLanguage.Label("Tischverschiebung nicht verfügbar: Dieser Datenstand enthält keine Lagerungsdaten.", "Couch shift unavailable: this snapshot contains no positioning data.");
            if (setup.Status == ReviewStatusCodes.Available && setup.Shifts.Count > 0) return null;
            return ReviewLanguage.Label("Tischverschiebung nicht verfügbar. ", "Couch shift unavailable. ") + ReviewLanguage.Text(setup.Reason);
        }
        /// <summary>Isocenter as Eclipse prints it: user coordinates turn with the patient position, exactly against the couch movement.</summary>
        public static string UserCoordinates(ReviewCouchShift shift)
        {
            if (shift == null || !shift.Available) return null;
            Func<double, string> number = value => { double rounded = Math.Round(value, 2, MidpointRounding.AwayFromZero); return (rounded == 0 ? 0 : rounded).ToString("0.00", CultureInfo.InvariantCulture).Replace("-", "−"); };
            return "X " + number(-shift.LateralCm.Value) + " · Y " + number(shift.VerticalCm.Value) + " · Z " + number(-shift.LongitudinalCm.Value) + " cm";
        }
        public static int Sign(double value) { double rounded = Math.Round(value, 2, MidpointRounding.AwayFromZero); return rounded > 0 ? 1 : rounded < 0 ? -1 : 0; }
        public static string Lateral(double value) { return Word(value, "Rechts", "Right", "Links", "Left"); }
        public static string Vertical(double value) { return Word(value, "Aufwärts", "Up", "Abwärts", "Down"); }
        public static string Longitudinal(double value) { return Word(value, "Hinein", "In", "Heraus", "Out"); }
        /// <summary>Amount and direction as printed, e.g. "2.00 cm nach links"; no direction without a shift.</summary>
        public static string LateralPhrase(double value) { return Phrase(value, "nach rechts", "right", "nach links", "left"); }
        public static string VerticalPhrase(double value) { return Phrase(value, "aufwärts", "up", "abwärts", "down"); }
        public static string LongitudinalPhrase(double value) { return Phrase(value, "hinein", "in", "heraus", "out"); }
        /// <summary>Approval state as Eclipse reports it, in the report language.</summary>
        public static string Approval(string value)
        {
            switch (value)
            {
                case "TreatmentApproved": return ReviewLanguage.Label("Behandlung genehmigt", "Treatment approved");
                case "PlanningApproved": return ReviewLanguage.Label("Planung genehmigt", "Planning approved");
                case "UnApproved": case "Unapproved": return ReviewLanguage.Label("Nicht genehmigt", "Unapproved");
                case "Reviewed": return ReviewLanguage.Label("Geprüft", "Reviewed");
                case "Rejected": return ReviewLanguage.Label("Abgelehnt", "Rejected");
                case "Retired": return ReviewLanguage.Label("Zurückgezogen", "Retired");
                case "Completed": case "CompletedEarly": return ReviewLanguage.Label("Abgeschlossen", "Completed");
                default: return string.IsNullOrWhiteSpace(value) ? null : value;
            }
        }
        public static string Amount(double value) { return Math.Abs(Math.Round(value, 2, MidpointRounding.AwayFromZero)).ToString("0.00", CultureInfo.InvariantCulture) + " cm"; }
        public static string Orientation(string value)
        {
            switch (value)
            {
                case "HeadFirstSupine": return ReviewLanguage.Label("Kopf voran, Rückenlage", "Head first, supine");
                case "HeadFirstProne": return ReviewLanguage.Label("Kopf voran, Bauchlage", "Head first, prone");
                case "FeetFirstSupine": return ReviewLanguage.Label("Füße voran, Rückenlage", "Feet first, supine");
                case "FeetFirstProne": return ReviewLanguage.Label("Füße voran, Bauchlage", "Feet first, prone");
                case "HeadFirstDecubitusRight": return ReviewLanguage.Label("Kopf voran, rechte Seitenlage", "Head first, right side");
                case "HeadFirstDecubitusLeft": return ReviewLanguage.Label("Kopf voran, linke Seitenlage", "Head first, left side");
                case "FeetFirstDecubitusRight": return ReviewLanguage.Label("Füße voran, rechte Seitenlage", "Feet first, right side");
                case "FeetFirstDecubitusLeft": return ReviewLanguage.Label("Füße voran, linke Seitenlage", "Feet first, left side");
                default: return ReviewLanguage.Label("nicht angegeben", "not specified");
            }
        }
        private static string Phrase(double value, string plusDe, string plusEn, string minusDe, string minusEn)
        {
            int sign = Sign(value);
            return sign == 0 ? ReviewLanguage.Label("keine Verschiebung", "no shift")
                : Amount(value) + " " + (sign > 0 ? ReviewLanguage.Label(plusDe, plusEn) : ReviewLanguage.Label(minusDe, minusEn));
        }
        private static string Word(double value, string plusDe, string plusEn, string minusDe, string minusEn)
        {
            int sign = Sign(value);
            return sign == 0 ? ReviewLanguage.Label("keine", "none") : sign > 0 ? ReviewLanguage.Label(plusDe, plusEn) : ReviewLanguage.Label(minusDe, minusEn);
        }
    }
}
