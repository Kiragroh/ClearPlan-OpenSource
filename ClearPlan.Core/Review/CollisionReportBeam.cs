using System.Collections.Generic;
using System;
using System.Linq;
using System.Globalization;
using Newtonsoft.Json;

namespace ClearPlan.Core.Review
{
    // Private, detached report projection. Not part of distributable review JSON.
    public sealed class CollisionReportBeam
    {
        public string BeamId { get; set; }
        public string Status { get; set; }
        public bool RadialOnly { get; set; }
        public bool BodyOnly { get; set; }
        /// <summary>C-arm model: gantry head only. The gantry arm is not part of the calculation.</summary>
        public bool HeadModelOnly { get; set; }
        public bool CtCoverageIncomplete { get; set; }
        [JsonIgnore] public string ScopeNote { get { return
            (HeadModelOnly && Rows.Any(row => row != null && Math.Abs(Math.IEEERemainder(row.CouchDegrees, 360)) > 0.5)
                ? ClearPlan.Core.Localization.ReviewLanguage.Label("Gantry-Arm nicht mitgerechnet, bei gedrehtem Tisch nur als Schema gezeichnet. ", "Gantry arm not included in the calculation; drawn as a schematic when the couch is rotated. ") : "") +
            (CtCoverageIncomplete ? ClearPlan.Core.Localization.ReviewLanguage.Label("Außerhalb des CT-Bildfelds bleiben Kollisionen möglich. ", "Outside the CT field of view, collisions remain possible. ") : "") +
            (BodyOnly ? ClearPlan.Core.Localization.ReviewLanguage.Label("Nur Körperkontur; kein eigenes Tischmodell.", "Body only; no separate table model.")
                      : ClearPlan.Core.Localization.ReviewLanguage.Label("Körperkontur und Lagerungshilfen erfasst.", "Captured body and support surfaces.")); } }
        public string Summary { get; set; }
        public byte[] OverviewPng { get; set; }
        // Captured with OverviewPng at MinimumRow; absent in older private sidecars.
        public byte[] OrientationPng { get; set; }
        // Explicit provenance for new captures; older images never acquire a guessed pose.
        public bool FirstCapturedPoseWhenMinimumUnavailable { get; set; }
        public List<CollisionReportRow> Rows { get; set; } = new List<CollisionReportRow>();
        // Nullable for older sidecars: do not infer a minimum from formatted strings.
        [JsonIgnore] public CollisionReportRow MinimumRow { get { return Rows.Where(r => r != null && r.MinimumDistanceMm.HasValue &&
            !double.IsNaN(r.MinimumDistanceMm.Value) && !double.IsInfinity(r.MinimumDistanceMm.Value))
            .OrderBy(r => r.MinimumDistanceMm.Value).FirstOrDefault(); } }
        public static CollisionReportBeam MinimumBeam(IEnumerable<CollisionReportBeam> beams)
        { return beams.Where(b => b != null && b.MinimumRow != null).OrderBy(b => b.MinimumRow.MinimumDistanceMm.Value).FirstOrDefault(); }
        private static bool Finite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
        private static string Angle(double degrees) => Finite(degrees)
            ? degrees.ToString("0.#", CultureInfo.InvariantCulture) + "°" : "—";

        // A radial gap is not a unique gantry pose. Never extend the claim over missing or mixed samples.
        [JsonIgnore] public bool SameRadialGap { get {
            var m = MinimumRow;
            return RadialOnly && m != null && Rows.Count > 1 &&
                Rows.All(r => r != null && r.MinimumDistanceMm.HasValue &&
                    Math.Abs(r.MinimumDistanceMm.Value - m.MinimumDistanceMm.Value) < 1e-6 &&
                    Finite(r.GantryDegrees) && Finite(r.CouchDegrees) &&
                    Math.Abs(Math.IEEERemainder(r.CouchDegrees - m.CouchDegrees, 360)) < 1e-6) &&
                Rows.Any(r => Math.Abs(Math.IEEERemainder(r.GantryDegrees - m.GantryDegrees, 360)) > 1e-6);
        } }
        [JsonIgnore] public string MinimumGantryText { get {
            var m = MinimumRow;
            return m == null ? "—" : SameRadialGap ? "All" : Angle(m.GantryDegrees);
        } }
        [JsonIgnore] public string MinimumCouchText { get {
            var m = MinimumRow;
            return m == null ? "—" : Angle(m.CouchDegrees);
        } }

        public string FormatMinimum(bool english)
        {
            var m = MinimumRow;
            if (m == null) return english ? "Minimum model distance unavailable." : "Kein Modellabstand verfügbar.";
            string label = RadialOnly ? (english ? "Minimum radial gap" : "Kleinster radialer Abstand")
                                      : (english ? "Minimum model distance" : "Kleinster Modellabstand");
            string gantry = SameRadialGap ? (english ? "all sampled angles" : "alle geprüften Winkel") : Angle(m.GantryDegrees);
            string pose = string.Format(english ? CultureInfo.InvariantCulture : CultureInfo.GetCultureInfo("de-DE"),
                "{0}: {1:0.0} mm{2} · Gantry {3} · {4} {5}", label, m.MinimumDistanceMm,
                string.IsNullOrEmpty(BeamId) ? "" : " · " + BeamId, gantry, english ? "Couch" : "Tisch", Angle(m.CouchDegrees));
            if (!SameRadialGap && m.Interpolated) pose += english ? " (interpolated)" : " (interpoliert)";
            return RadialOnly ? pose : pose + (english ? " · conservative lower bound" : " · konservative Untergrenze");
        }
        [JsonIgnore] public string MinimumCaption { get { return FormatMinimum(true); } }
    }
    public sealed class CollisionReportRow
    {
        public double GantryDegrees { get; set; }
        public double CouchDegrees { get; set; }
        public double? MinimumDistanceMm { get; set; }
        public int? CapturedControlPointIndex { get; set; }
        public bool Interpolated { get; set; }
        public string Status { get; set; }
        public string BodyDistance { get; set; }
        public string TableDistance { get; set; }
        public string BodyStatus { get; set; }
        public string TableStatus { get; set; }
        public string Reason { get; set; }
    }
}
