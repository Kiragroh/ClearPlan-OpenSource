using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Newtonsoft.Json;

namespace ClearPlan.Core.Review
{
    /// <summary>Regular expression applied to the complete text of one free-text limit before it is read.</summary>
    [JsonObject(MemberSerialization.OptIn)]
    public sealed class PrescriptionRewrite
    {
        [JsonProperty("pattern")] public string Pattern { get; set; }
        [JsonProperty("replacement")] public string Replacement { get; set; }
    }

    /// <summary>
    /// Local wording rules for free-text limits of the prescription. Eclipse supplies those as two plain text fields;
    /// the typed limits (maximum dose, DVH dose, mean dose) carry their meaning and never use these rules.
    /// </summary>
    [JsonObject(MemberSerialization.OptIn)]
    public sealed class PrescriptionSyntax
    {
        private const int MaximumBytes = 65536;
        private static readonly TimeSpan PatternTimeout = TimeSpan.FromMilliseconds(100);
        private static readonly JsonSerializerSettings Strict = new JsonSerializerSettings { MaxDepth = 6, MissingMemberHandling = MissingMemberHandling.Error,
            TypeNameHandling = TypeNameHandling.None, DateParseHandling = DateParseHandling.None, ObjectCreationHandling = ObjectCreationHandling.Replace };

        [JsonProperty("schemaVersion")] public int SchemaVersion { get; set; }
        /// <summary>Words that mark the desired limit, e.g. "opt."; brackets and a full stop are optional.</summary>
        [JsonProperty("goalWords")] public List<string> GoalWords { get; set; } = new List<string>();
        /// <summary>Words that mark the still tolerated limit, e.g. "max.".</summary>
        [JsonProperty("variationWords")] public List<string> VariationWords { get; set; } = new List<string>();
        /// <summary>Remarks without meaning for the limit; removed before reading.</summary>
        [JsonProperty("ignoredWords")] public List<string> IgnoredWords { get; set; } = new List<string>();
        /// <summary>House names of metrics, e.g. "MLD" for "Dmean".</summary>
        [JsonProperty("metricNames")] public Dictionary<string, string> MetricNames { get; set; } = new Dictionary<string, string>();
        /// <summary>House names of organs, e.g. "Lens" for "Lens_L, Lens_R"; the limit holds for each structure named.</summary>
        [JsonProperty("structureNames")] public Dictionary<string, string> StructureNames { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        /// <summary>Unit of "V20" without a unit: "Gy", "%" or empty for "not evaluated".</summary>
        [JsonProperty("unitForBareV")] public string UnitForBareV { get; set; }
        /// <summary>Unit of "D2" without a unit: "cm3", "%" or empty for "not evaluated".</summary>
        [JsonProperty("unitForBareD")] public string UnitForBareD { get; set; }
        /// <summary>False: an organ limit without a sign means "at most". True: it is not evaluated.</summary>
        [JsonProperty("organLimitNeedsOperator")] public bool OrganLimitNeedsOperator { get; set; }
        [JsonProperty("rewrites")] public List<PrescriptionRewrite> Rewrites { get; set; } = new List<PrescriptionRewrite>();

        public static PrescriptionSyntax Default()
        {
            return new PrescriptionSyntax { SchemaVersion = 1, GoalWords = new List<string> { "optimal", "opt", "aim" }, VariationWords = new List<string> { "maximal", "max" },
                MetricNames = new Dictionary<string, string> { { "MLD", "Dmean" }, { "MHD", "Dmean" } }, UnitForBareV = "", UnitForBareD = "" };
        }

        public string ToJson() { return JsonConvert.SerializeObject(this, Formatting.Indented); }
        public PrescriptionSyntax Clone() { return JsonConvert.DeserializeObject<PrescriptionSyntax>(ToJson(), Strict); }

        /// <exception cref="FormatException">Names what is wrong (German base text).</exception>
        public static PrescriptionSyntax Parse(string json)
        {
            PrescriptionSyntax value;
            try { value = JsonConvert.DeserializeObject<PrescriptionSyntax>(json ?? string.Empty, Strict); }
            catch (JsonException) { throw new FormatException("Schreibweise der Verschreibung: JSON nicht lesbar oder unbekanntes Feld."); }
            if (value == null) throw new FormatException("Schreibweise der Verschreibung: Datei ist leer.");
            value.Validate();
            return value;
        }

        /// <summary>A missing file means the built-in rules. An invalid file also falls back to them, with a message.</summary>
        public static PrescriptionSyntax Load(string path, out string message)
        {
            message = null;
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) return Default();
            try
            {
                if (new FileInfo(path).Length > MaximumBytes) throw new FormatException("Schreibweise der Verschreibung: Datei ist zu groß.");
                return Parse(File.ReadAllText(path));
            }
            catch (Exception ex) when (ex is FormatException || ex is IOException || ex is UnauthorizedAccessException)
            { message = (ex as FormatException)?.Message ?? "Schreibweise der Verschreibung: Datei nicht lesbar."; return Default(); }
        }

        public void Validate()
        {
            GoalWords = Clean(GoalWords); VariationWords = Clean(VariationWords); IgnoredWords = Clean(IgnoredWords);
            MetricNames = MetricNames ?? new Dictionary<string, string>(); Rewrites = Rewrites ?? new List<PrescriptionRewrite>();
            UnitForBareV = (UnitForBareV ?? string.Empty).Trim(); UnitForBareD = (UnitForBareD ?? string.Empty).Trim();
            if (SchemaVersion != 1) throw new FormatException("Schreibweise der Verschreibung: schemaVersion muss 1 sein.");
            if (GoalWords.Concat(VariationWords).Concat(IgnoredWords).GroupBy(word => word, StringComparer.OrdinalIgnoreCase).Any(group => group.Count() > 1))
                throw new FormatException("Schreibweise der Verschreibung: Ein Wort steht in mehreren Listen.");
            if (!new[] { "", "Gy", "%" }.Contains(UnitForBareV)) throw new FormatException("Schreibweise der Verschreibung: Einheit für V ohne Einheit muss Gy, % oder leer sein.");
            if (!new[] { "", "cm3", "%" }.Contains(UnitForBareD)) throw new FormatException("Schreibweise der Verschreibung: Einheit für D ohne Einheit muss cm3, % oder leer sein.");
            GoalMetric metric;
            foreach (var pair in MetricNames)
                if (string.IsNullOrWhiteSpace(pair.Key) || !GoalMetric.TryParse(pair.Value, out metric)) throw new FormatException("Schreibweise der Verschreibung: Unbekannte Messgröße „" + pair.Value + "“.");
            StructureNames = StructureNames ?? new Dictionary<string, string>();
            if (StructureNames.Keys.GroupBy(name => name.Trim(), StringComparer.OrdinalIgnoreCase).Any(group => group.Key.Length == 0 || group.Count() > 1) || StructureNames.Values.Any(value => Split(value).Count == 0))
                throw new FormatException("Schreibweise der Verschreibung: Jeder Organname braucht genau eine Zeile mit mindestens einer Struktur.");
            StructureNames = StructureNames.ToDictionary(pair => pair.Key.Trim(), pair => string.Join(", ", Split(pair.Value)), StringComparer.OrdinalIgnoreCase);
            if (Rewrites.Count > 100) throw new FormatException("Schreibweise der Verschreibung: Höchstens 100 Umschreibregeln.");
            foreach (var rule in Rewrites)
            {
                try { if (string.IsNullOrWhiteSpace(rule?.Pattern) || rule.Replacement == null) throw new ArgumentException(); new Regex(rule.Pattern); }
                catch (ArgumentException) { throw new FormatException("Schreibweise der Verschreibung: Ungültige Umschreibregel „" + rule?.Pattern + "“."); }
            }
        }

        /// <summary>The rewritten complete text, or null when no rule matches.</summary>
        internal string Rewrite(string text)
        {
            foreach (var rule in Rewrites)
            {
                try
                {
                    var pattern = new Regex(rule.Pattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, PatternTimeout);
                    if (pattern.IsMatch(text)) return pattern.Replace(text, rule.Replacement).Trim();
                }
                catch (RegexMatchTimeoutException) { } // An expensive rule leaves the text unread; it stays "not evaluated".
            }
            return null;
        }

        /// <summary>Structures to look for in the plan; without a local name the name itself.</summary>
        internal List<string> PlanStructures(string name)
        {
            string value;
            return name != null && StructureNames.TryGetValue(name.Trim(), out value) ? Split(value) : new List<string> { name };
        }

        private static List<string> Split(string text)
        { return (text ?? string.Empty).Split(',').Select(item => item.Trim()).Where(item => item.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToList(); }

        internal string StripIgnored(string text)
        {
            foreach (string word in IgnoredWords)
                text = Regex.Replace(text ?? string.Empty, @"\(\s*" + Regex.Escape(word) + @"\s*\.?\s*\)|(?<![\p{L}\p{N}])" + Regex.Escape(word) + @"(?![\p{L}\p{N}])\.?", string.Empty, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant).Trim();
            return text;
        }

        internal bool TryMetric(string text, out GoalMetric metric)
        {
            string value = (text ?? string.Empty).Trim();
            string named = MetricNames.Where(pair => string.Equals(pair.Key.Trim(), value, StringComparison.OrdinalIgnoreCase)).Select(pair => pair.Value).FirstOrDefault();
            if (named != null) return GoalMetric.TryParse(named, out metric);
            Match bare = Regex.Match(value, @"^(?<kind>[dv])\s*(?<number>\d+(?:[.,]\d+)?)$", RegexOptions.IgnoreCase);
            string unit = !bare.Success ? string.Empty : bare.Groups["kind"].Value.ToLowerInvariant() == "v" ? UnitForBareV : UnitForBareD;
            return GoalMetric.TryParse(value + unit, out metric);
        }

        private static List<string> Clean(List<string> words)
        { return (words ?? new List<string>()).Where(word => !string.IsNullOrWhiteSpace(word)).Select(word => word.Trim().TrimEnd('.')).Where(word => word.Length > 0).ToList(); }
    }
}
