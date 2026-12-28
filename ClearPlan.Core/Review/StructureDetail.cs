using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ClearPlan.Core.Review
{
    /// <summary>What the dose calculation and the DVH take from a structure: its resolution and an assigned HU value.</summary>
    public sealed class StructureDetail
    {
        public string Id { get; set; }
        public bool HighResolution { get; set; }
        /// <summary>Density override; null: the CT values are used.</summary>
        public double? AssignedHu { get; set; }
        /// <summary>Part of the couch model, which always carries assigned values.</summary>
        public bool Couch { get; set; }

        /// <param name="structures">Null: the structures could not be read.</param>
        public static List<ReviewCheckRow> Checks(IEnumerable<StructureDetail> structures)
        {
            if (structures == null) return new List<ReviewCheckRow> { Row("structure-details", ReviewStatusCodes.NotEvaluated, "Structure resolution and density overrides could not be read.") };
            var rows = new List<ReviewCheckRow>(); var all = structures.ToList();
            string fine = string.Join(", ", all.Where(item => item.HighResolution).Select(item => item.Id));
            if (fine.Length > 0) rows.Add(Row("structure-high-resolution", ReviewStatusCodes.Info, "Structures in high resolution: " + fine + "."));
            string own = Densities(all.Where(item => !item.Couch)), couch = Densities(all.Where(item => item.Couch));
            if (own.Length > 0) rows.Add(Row("structure-density", ReviewStatusCodes.Info, "Density override: " + own + (couch.Length > 0 ? ". Couch model: " + couch : string.Empty) + "."));
            else if (couch.Length > 0) rows.Add(Row("structure-density", ReviewStatusCodes.Info, "Density override only in the couch model: " + couch + "."));
            return rows;
        }

        public static string Hu(double value) { return value.ToString("0", CultureInfo.InvariantCulture).Replace('-', '−'); }
        private static string Densities(IEnumerable<StructureDetail> items) { return string.Join(", ", items.Where(item => item.AssignedHu.HasValue).Select(item => item.Id + " (" + Hu(item.AssignedHu.Value) + " HU)")); }
        private static ReviewCheckRow Row(string code, string status, string message)
        { return new ReviewCheckRow { CheckCode = code, Category = "Structures", Status = status, Severity = ReviewSeverityCodes.Info, Unit = ReviewUnitCodes.Text, Message = message }; }

        /// <summary>Words of the DVH table; null when the snapshot does not say.</summary>
        public static string ResolutionText(bool? high)
        { return !high.HasValue ? null : high.Value ? Localization.ReviewLanguage.Label("hoch", "high") : "normal"; }
        public static string DensityText(bool? high, double? hu) { return hu.HasValue ? Hu(hu.Value) : high.HasValue ? "CT" : null; }
    }
}
