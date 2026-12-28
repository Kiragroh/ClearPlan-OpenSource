using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace ClearPlan.Core.Review
{
    /// <summary>
    /// One spelling for the dose metrics that Eclipse, prescriptions and constraint tables write differently,
    /// e.g. "D 95.0 %", "D95%[Gy]" and "D95%". Anything incomplete or unknown is refused, never guessed.
    /// </summary>
    public sealed class GoalMetric
    {
        public const string Maximum = "Dmax";
        public const string Minimum = "Dmin";
        public const string Mean = "Dmean";
        public const string DoseAtVolume = "D";
        public const string VolumeAtDose = "V";

        private static readonly Regex Parametric = new Regex(@"^(?<kind>[dv])(?<value>\d+(?:\.\d+)?)(?<unit>%|cgy|gy|ccm|cc|cm3|cm³)$", RegexOptions.CultureInvariant);

        private GoalMetric(string kind, double? parameter, string unit)
        {
            Kind = kind; Parameter = parameter; ParameterUnit = unit;
            Key = kind + (parameter.HasValue ? parameter.Value.ToString("0.####", CultureInfo.InvariantCulture) + unit : string.Empty);
        }

        public string Kind { get; private set; }
        public double? Parameter { get; private set; }
        public string ParameterUnit { get; private set; }
        public string Key { get; private set; }
        /// <summary>True when the result is a dose, false when it is a volume.</summary>
        public bool ResultIsDose { get { return Kind != VolumeAtDose; } }

        public static GoalMetric Dose(double volume, string unit) { return new GoalMetric(DoseAtVolume, volume, unit); }
        public static GoalMetric Volume(double gray) { return new GoalMetric(VolumeAtDose, gray, "Gy"); }
        public static GoalMetric Simple(string kind) { return new GoalMetric(kind, null, string.Empty); }

        public static bool TryParse(string text, out GoalMetric metric)
        {
            metric = null;
            string value = Regex.Replace(text ?? string.Empty, @"\[[^\]]*\]\s*$", string.Empty);
            value = Regex.Replace(value, @"[\s_]", string.Empty).Replace(',', '.').ToLowerInvariant();
            switch (value)
            {
                case "max": case "dmax": case "maxdose": case "maximumdose": metric = Simple(Maximum); return true;
                case "min": case "dmin": case "mindose": case "minimumdose": metric = Simple(Minimum); return true;
                case "mean": case "dmean": case "meandose": case "mld": case "mhd": metric = Simple(Mean); return true;
            }
            Match match = Parametric.Match(value);
            if (!match.Success) return false;
            double number = double.Parse(match.Groups["value"].Value, CultureInfo.InvariantCulture);
            string unit = match.Groups["unit"].Value;
            bool dose = match.Groups["kind"].Value == "v";
            if (unit == "%") { metric = new GoalMetric(dose ? VolumeAtDose : DoseAtVolume, number, "%"); return true; }
            bool gray = unit == "gy" || unit == "cgy";
            if (gray != dose) return false;
            metric = new GoalMetric(dose ? VolumeAtDose : DoseAtVolume, unit == "cgy" ? number / 100.0 : number, dose ? "Gy" : "cm3");
            return true;
        }
    }
}
