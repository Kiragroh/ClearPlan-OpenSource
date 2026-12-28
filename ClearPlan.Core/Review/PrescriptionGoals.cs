using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ClearPlan.Core.Localization;

namespace ClearPlan.Core.Review
{
    /// <summary>One limit exactly as the linked prescription stores it (all values are text there).</summary>
    public sealed class PrescriptionLimit
    {
        public string Structure { get; set; }
        public bool IsTarget { get; set; }
        /// <summary>Name of the native constraint type, e.g. MaximumDose, MaximumDvhDose, FreeText.</summary>
        public string Type { get; set; }
        public string Value1 { get; set; }
        public string Unit1 { get; set; }
        public string Value2 { get; set; }
        public string Unit2 { get; set; }
        /// <summary>Total dose prescribed to this target; the reference of percent limits.</summary>
        public double? TargetDoseGy { get; set; }
    }

    /// <summary>A prescription limit read as a goal. <see cref="Unclear"/> names why it cannot be evaluated.</summary>
    public sealed class PrescriptionGoal
    {
        public string Structure { get; set; }
        /// <summary>Name to look for in the plan; differs from <see cref="Structure"/> only by a local organ name.</summary>
        public string PlanStructure { get; set; }
        public bool IsTarget { get; set; }
        public string Priority { get; set; }
        public GoalMetric Metric { get; set; }
        public string Comparator { get; set; }
        public double? Goal { get; set; }
        public double? Variation { get; set; }
        public string Unit { get; set; }
        public double? ReferenceDoseGy { get; set; }
        /// <summary>Dose prescribed to this target, also when the wording itself could not be read.</summary>
        public double? TargetDoseGy { get; set; }
        public string Wording { get; set; }
        public string Unclear { get; set; }
        internal string Level { get; set; }
        internal PrescriptionGoal For(string planStructure) { var copy = (PrescriptionGoal)MemberwiseClone(); copy.PlanStructure = planStructure; return copy; }
    }

    /// <summary>
    /// Reads prescription limits as goals. Departments write "opt." and "max." limits as two rows of the same metric;
    /// they become goal and tolerated variation. Whatever is not unambiguous keeps its wording and is never evaluated.
    /// </summary>
    public static class PrescriptionGoalReader
    {
        private const string Optimal = "opt";
        private const string Maximal = "max";
        private static readonly Regex Limit = new Regex(@"^(?<op><=|>=|<|>|≤|≥)?(?<value>\d+(?:[.,]\d+)?)(?<unit>cGy|Gy|%|ccm|cc|cm3|cm³)?$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex Sentence = new Regex(@"^(?<metric>[^<>≤≥]+?)\s*(?<limit>(?:<=|>=|<|>|≤|≥)\s*\d+(?:[.,]\d+)?\s*(?:cGy|Gy|%|ccm|cc|cm3|cm³)?)$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        public static List<PrescriptionGoal> Read(IEnumerable<PrescriptionLimit> limits, PrescriptionSyntax syntax = null)
        {
            syntax = syntax ?? PrescriptionSyntax.Default();
            var read = (limits ?? Enumerable.Empty<PrescriptionLimit>()).Where(item => item != null && !IsUnfilled(item)).Select(item => ReadOne(item, syntax)).ToList();
            var result = new List<PrescriptionGoal>();
            foreach (var group in read.GroupBy(goal => goal.Unclear != null ? Guid.NewGuid().ToString() :
                string.Join("|", (goal.Structure ?? string.Empty).ToUpperInvariant(), goal.Metric.Key, goal.Unit, Direction(goal.Comparator))))
            {
                PrescriptionGoal goal = Combine(group.ToList());
                // A local name can stand for several structures, e.g. both lenses; the limit then holds for each of them.
                result.AddRange(syntax.PlanStructures(goal.Structure).Select(goal.For));
            }
            return result;
        }

        /// <summary>Eclipse returns the rows of a prescription template that nobody filled in as constraints without a value.</summary>
        private static bool IsUnfilled(PrescriptionLimit item)
        {
            return string.IsNullOrWhiteSpace(item.Value1) && string.IsNullOrWhiteSpace(item.Value2) &&
                (item.Type != "FreeText" || string.IsNullOrWhiteSpace(item.Unit1) && string.IsNullOrWhiteSpace(item.Unit2));
        }

        /// <summary>How one free-text organ limit is read; for the test field of the settings.</summary>
        public static string Explain(string value1, string value2, PrescriptionSyntax syntax)
        {
            PrescriptionGoal goal = ReadOne(new PrescriptionLimit { Structure = "Test", Type = "FreeText", Value1 = value1, Value2 = value2 }, syntax ?? PrescriptionSyntax.Default());
            if (goal.Unclear != null) return ReviewLanguage.Label("Nicht eindeutig, wird nur zitiert: ", "Ambiguous, quoted only: ") + ReviewLanguage.Text(goal.Unclear) + ".";
            return goal.Metric.Key + " " + goal.Comparator.Replace("<=", "≤").Replace(">=", "≥") + " " + goal.Goal.Value.ToString("0.###", CultureInfo.InvariantCulture) + " " + goal.Unit +
                (goal.Level == Optimal ? ReviewLanguage.Label(" · Zielwert", " · goal") : goal.Level == Maximal ? ReviewLanguage.Label(" · zulässige Variation", " · tolerated variation") : string.Empty);
        }

        /// <summary>True when a goal typed by hand is unambiguous.</summary>
        public static bool CanRead(string text, PrescriptionSyntax syntax)
        { return !string.IsNullOrWhiteSpace(text) && ReadOne(new PrescriptionLimit { Structure = "Test", Type = "FreeText", Value1 = text }, syntax ?? PrescriptionSyntax.Default()).Unclear == null; }

        /// <summary>The same prescription line with the goal typed by hand; structure, priority and dose level stay those of the prescription.</summary>
        internal static PrescriptionGoal Retype(PrescriptionGoal goal, string text, PrescriptionSyntax syntax)
        {
            PrescriptionGoal typed = ReadOne(new PrescriptionLimit { Structure = "Test", Type = "FreeText", Value1 = text, IsTarget = goal.IsTarget, TargetDoseGy = goal.ReferenceDoseGy ?? goal.TargetDoseGy }, syntax ?? PrescriptionSyntax.Default());
            typed.Structure = goal.Structure; typed.PlanStructure = goal.PlanStructure; typed.Priority = goal.Priority; typed.Wording = goal.Wording; typed.TargetDoseGy = goal.TargetDoseGy;
            return typed;
        }

        internal static string Direction(string comparator)
        { return string.IsNullOrEmpty(comparator) ? string.Empty : comparator[0] == '>' ? ">" : comparator[0] == '<' ? "<" : "="; }

        private static PrescriptionGoal Combine(List<PrescriptionGoal> group)
        {
            PrescriptionGoal goal = group[0];
            if (group.Count == 1) return goal;
            goal.Wording = string.Join("; ", group.Select(item => item.Wording).Distinct());
            goal.Priority = group.Select(item => item.Priority).FirstOrDefault(item => item != null);
            bool lower = Direction(goal.Comparator) == ">";
            var values = group.Select(item => item.Goal.Value).Distinct().OrderBy(value => lower ? -value : value).ToList();
            var optimal = group.Where(item => item.Level == Optimal).Select(item => item.Goal.Value).Distinct().ToList();
            var maximal = group.Where(item => item.Level == Maximal).Select(item => item.Goal.Value).Distinct().ToList();
            if (values.Count > 2) return Refuse(goal, "mehr als zwei Grenzwerte für dieselbe Größe");
            if (values.Count == 2 && (optimal.Count == 1 && optimal[0] != values[0] || maximal.Count == 1 && maximal[0] != values[1]))
                return Refuse(goal, "optimaler und maximaler Grenzwert widersprechen sich");
            goal.Goal = values[0];
            goal.Variation = values.Count == 2 ? values[1] : (double?)null;
            return goal;
        }

        private static PrescriptionGoal ReadOne(PrescriptionLimit source, PrescriptionSyntax syntax)
        {
            string structure = (source.Structure ?? string.Empty).Trim();
            string nameLevel = null;
            if (!source.IsTarget) structure = StripNameLevel(structure, syntax, out nameLevel);
            Match priority = Regex.Match(structure, @"\s*\((\d+)\)$");
            string first = Join(source.Value1, source.Unit1), second = Join(source.Value2, source.Unit2);
            var goal = new PrescriptionGoal
            {
                Structure = priority.Success ? structure.Substring(0, priority.Index) : structure,
                Priority = priority.Success ? ReviewGoalPresentation.PriorityLabel(priority.Groups[1].Value) : null,
                IsTarget = source.IsTarget, TargetDoseGy = source.TargetDoseGy, Unit = ReviewUnitCodes.Text, Level = nameLevel
            };
            string type = source.Type ?? string.Empty;
            goal.Wording = string.Join(" · ", new[] { TypeWording(type), first, second }.Where(text => text.Length > 0));
            switch (type)
            {
                case "MaximumDose": return Typed(goal, source, GoalMetric.Simple(GoalMetric.Maximum), "<=", first);
                case "MinimumDose": return Typed(goal, source, GoalMetric.Simple(GoalMetric.Minimum), ">=", first);
                case "MaximumMeanDose": return Typed(goal, source, GoalMetric.Simple(GoalMetric.Mean), "<=", first);
                case "MinimumMeanDose": return Typed(goal, source, GoalMetric.Simple(GoalMetric.Mean), ">=", first);
                case "MaximumDvhDose": return DoseVolume(goal, source, "<=", first, second);
                case "MinimumDvhDose": return DoseVolume(goal, source, ">=", first, second);
                case "FreeText": return FreeText(goal, source, first, second, syntax);
                default: return Refuse(goal, "Art der Vorgabe unbekannt");
            }
        }

        /// <summary>Value 1 is the dose, value 2 the volume; swapped only when the units prove it.</summary>
        private static PrescriptionGoal DoseVolume(PrescriptionGoal goal, PrescriptionLimit source, string comparator, string first, string second)
        {
            string comparatorText, volumeUnit; double volume;
            string dose = first, amount = second;
            if (IsVolume(first) || IsDose(second)) { dose = second; amount = first; }
            if (!TryLimit(amount, out comparatorText, out volume, out volumeUnit) || (volumeUnit != ReviewUnitCodes.Percent && volumeUnit != ReviewUnitCodes.CubicCentimeter))
                return Refuse(goal, "Volumenangabe nicht eindeutig");
            return Typed(goal, source, GoalMetric.Dose(volume, volumeUnit), comparator, dose);
        }

        private static PrescriptionGoal FreeText(PrescriptionGoal goal, PrescriptionLimit source, string first, string second, PrescriptionSyntax syntax)
        {
            string rewritten = syntax.Rewrite((first + " " + second).Trim());
            if (rewritten != null) { first = rewritten; second = string.Empty; }
            first = syntax.StripIgnored(first); second = syntax.StripIgnored(second);
            string metricText = first, limitText = second, trailing = null;
            if (first.Length == 0 || second.Length == 0)
            {
                string text = first.Length == 0 ? second : first;
                Match sentence = Sentence.Match(text);
                // "Dmean < 20 Gy (opt.)": the level word may also follow the limit.
                if (!sentence.Success) sentence = Sentence.Match(StripLevel(text, syntax, out trailing));
                if (!sentence.Success) return Refuse(goal, "Freitext");
                metricText = sentence.Groups["metric"].Value; limitText = sentence.Groups["limit"].Value;
            }
            // "V20Gy" | "30 % (max.)": the level word may follow the limit in the second field.
            string level, after, limitOperator, limitUnit; double limitValue; string plain = StripLevel(limitText, syntax, out after);
            if (after != null && TryLimit(plain, out limitOperator, out limitValue, out limitUnit)) limitText = plain; else after = null;
            GoalMetric metric;
            if (!TryMetric(metricText, syntax, out metric, out level))
            {
                if (TryMetric(limitText, syntax, out metric, out level)) { string swap = metricText; metricText = limitText; limitText = swap; }
                else
                {
                    // "30 %" next to "20 Gy": D30% <= 20 Gy and V20Gy <= 30 % are the same statement.
                    string bare = StripLevel(metricText, syntax, out level), op, volumeUnit; double volume;
                    if (IsDose(bare)) { string swap = bare; bare = StripLevel(limitText, syntax, out level); limitText = swap; }
                    if (!IsDose(limitText) || !TryLimit(bare, out op, out volume, out volumeUnit) || op != null ||
                        (volumeUnit != ReviewUnitCodes.Percent && volumeUnit != ReviewUnitCodes.CubicCentimeter))
                        return Refuse(goal, "Freitext nicht eindeutig");
                    metric = GoalMetric.Dose(volume, volumeUnit);
                }
            }
            if (level != null && after != null && level != after) return Refuse(goal, "Freitext nicht eindeutig");
            goal.Level = level ?? after ?? trailing ?? goal.Level;
            // Free-text organ limits are written without a sign and always mean "at most". For targets either is possible.
            string explicitOperator, unit; double value;
            if ((source.IsTarget || syntax.OrganLimitNeedsOperator) && (!TryLimit(limitText, out explicitOperator, out value, out unit) || explicitOperator == null))
                return Refuse(goal, "Richtung der Vorgabe fehlt");
            return Typed(goal, source, metric, "<=", limitText);
        }

        private static PrescriptionGoal Typed(PrescriptionGoal goal, PrescriptionLimit source, GoalMetric metric, string comparator, string limitText)
        {
            string explicitOperator, unit; double value;
            if (!TryLimit(limitText, out explicitOperator, out value, out unit)) return Refuse(goal, "Grenzwert nicht lesbar");
            if (unit == null) return Refuse(goal, "Einheit fehlt");
            if (metric.ResultIsDose && unit == ReviewUnitCodes.CubicCentimeter || !metric.ResultIsDose && unit == ReviewUnitCodes.Gray)
                return Refuse(goal, "Einheit passt nicht zur Größe");
            if (metric.ResultIsDose && unit == ReviewUnitCodes.Percent || metric.Kind == GoalMetric.VolumeAtDose && metric.ParameterUnit == "%")
            {
                if (!source.IsTarget || !source.TargetDoseGy.HasValue || source.TargetDoseGy.Value <= 0) return Refuse(goal, "Bezugsdosis der Prozentangabe fehlt");
                goal.ReferenceDoseGy = source.TargetDoseGy;
            }
            // Written as a dose: with several dose levels a percentage would mean something else for every target.
            if (goal.ReferenceDoseGy.HasValue)
            {
                if (metric.ResultIsDose) { value = Math.Round(value * goal.ReferenceDoseGy.Value / 100.0, 6); unit = ReviewUnitCodes.Gray; }
                else metric = GoalMetric.Volume(Math.Round(metric.Parameter.Value * goal.ReferenceDoseGy.Value / 100.0, 6));
            }
            goal.Metric = metric; goal.Comparator = explicitOperator ?? comparator; goal.Goal = value; goal.Unit = unit;
            return goal;
        }

        private static bool TryMetric(string text, PrescriptionSyntax syntax, out GoalMetric metric, out string level)
        {
            level = null;
            // "Dmax" itself ends in "max"; read the plain metric first.
            return syntax.TryMetric(text, out metric) || syntax.TryMetric(StripLevel(text, syntax, out level), out metric);
        }

        private static string StripLevel(string text, PrescriptionSyntax syntax, out string level)
        {
            level = null;
            string words = string.Join("|", syntax.GoalWords.Concat(syntax.VariationWords).OrderByDescending(word => word.Length).Select(Regex.Escape));
            if (words.Length == 0) return text;
            Match match = Regex.Match(text ?? string.Empty, @"^(?<metric>.*?)\s*\(?\s*(?<level>" + words + @")\s*\.?\s*\)?\s*\.?$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            if (!match.Success) return text;
            level = syntax.VariationWords.Contains(match.Groups["level"].Value, StringComparer.OrdinalIgnoreCase) ? Maximal : Optimal;
            return match.Groups["metric"].Value;
        }

        /// <summary>"Bladder (2) optimal": the level stands behind the organ. It must be a word of its own.</summary>
        private static string StripNameLevel(string text, PrescriptionSyntax syntax, out string level)
        {
            string name = StripLevel(text, syntax, out level);
            if (level == null || name.Length > 0 && Regex.IsMatch(text.Substring(name.Length), @"^[\s(]")) return name;
            level = null; return text;
        }

        private static bool TryLimit(string text, out string comparator, out double value, out string unit)
        {
            comparator = null; unit = null; value = 0;
            Match match = Limit.Match(Regex.Replace(text ?? string.Empty, @"\s", string.Empty));
            if (!match.Success || !double.TryParse(match.Groups["value"].Value.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out value)) return false;
            if (match.Groups["op"].Success) comparator = match.Groups["op"].Value.Replace("≤", "<=").Replace("≥", ">=");
            string raw = match.Groups["unit"].Value.ToLowerInvariant();
            if (raw == "cgy") value /= 100.0;
            unit = raw.Length == 0 ? null : raw == "%" ? ReviewUnitCodes.Percent : raw == "gy" || raw == "cgy" ? ReviewUnitCodes.Gray : ReviewUnitCodes.CubicCentimeter;
            return true;
        }

        private static bool IsDose(string text) { string op, unit; double value; return TryLimit(text, out op, out value, out unit) && unit == ReviewUnitCodes.Gray; }
        private static bool IsVolume(string text) { string op, unit; double value; return TryLimit(text, out op, out value, out unit) && unit == ReviewUnitCodes.CubicCentimeter; }
        private static string Join(string value, string unit) { return ((value ?? string.Empty).Trim() + " " + (unit ?? string.Empty).Trim()).Trim(); }

        private static string TypeWording(string type)
        {
            switch (type)
            {
                case "MaximumDose": return "Maximaldosis";
                case "MinimumDose": return "Minimaldosis";
                case "MaximumMeanDose": return "Mittlere Dosis höchstens";
                case "MinimumMeanDose": return "Mittlere Dosis mindestens";
                case "MaximumDvhDose": return "DVH-Dosis höchstens";
                case "MinimumDvhDose": return "DVH-Dosis mindestens";
                default: return string.Empty;
            }
        }

        private static PrescriptionGoal Refuse(PrescriptionGoal goal, string reason)
        {
            goal.Unclear = reason; goal.Metric = null; goal.Goal = null; goal.Variation = null; goal.Unit = ReviewUnitCodes.Text; goal.Comparator = string.Empty;
            goal.ReferenceDoseGy = null;
            return goal;
        }
    }

    /// <summary>Structure and goal entered by hand for one prescription line that could not be assessed. Applies to this session only.</summary>
    public sealed class PrescriptionGoalSupplement
    {
        public string Structure { get; set; }
        /// <summary>Goal as text, e.g. "D0.1cc &lt; 45 Gy"; empty when only the structure was missing.</summary>
        public string Text { get; set; }
    }

    /// <summary>What the plan supplies to evaluate prescription goals; keeps the rules testable without Eclipse.</summary>
    public sealed class PrescriptionGoalContext
    {
        public string PrescriptionLabel { get; set; }
        public int? PlanFractions { get; set; }
        /// <summary>Null when the prescription levels name different fraction numbers.</summary>
        public int? PrescriptionFractions { get; set; }
        public bool DoseValid { get; set; }
        /// <summary>Structure ID of the plan for a prescription name, or null when none or several match.</summary>
        public Func<string, string> ResolveStructure { get; set; }
        /// <summary>Achieved value in the unit of the goal, or null when unavailable.</summary>
        public Func<string, PrescriptionGoal, double?> Measure { get; set; }
        /// <summary>Known reason for a missing value, for example a structure too small for the DVH sampling; null when unknown.</summary>
        public Func<string, string> MissingReason { get; set; }
        public IList<string> StructureOptions { get; set; }
    }

    /// <summary>Dose queries of the planning system; doses in Gy, volumes in percent or cm3.</summary>
    public sealed class PrescriptionDoseReader
    {
        public Func<double, bool, double?> DoseAtVolumeGy { get; set; }
        public Func<double, bool, double?> VolumeAtDoseGy { get; set; }
        /// <summary>Dmax, Dmin or Dmean.</summary>
        public Func<string, double?> StatisticGy { get; set; }
    }

    public static class PrescriptionGoalMeasure
    {
        /// <summary>Achieved value in the unit of the goal; percent of dose always refers to the prescribed target dose.</summary>
        public static double? Evaluate(PrescriptionGoal goal, PrescriptionDoseReader dose)
        {
            GoalMetric metric = goal == null ? null : goal.Metric;
            if (metric == null || dose == null) return null;
            double? value;
            if (metric.Kind == GoalMetric.VolumeAtDose)
            {
                double? level = metric.ParameterUnit == ReviewUnitCodes.Percent ? metric.Parameter * goal.ReferenceDoseGy / 100.0 : metric.Parameter;
                value = level.HasValue ? dose.VolumeAtDoseGy(level.Value, goal.Unit == ReviewUnitCodes.Percent) : null;
            }
            else
            {
                value = metric.Kind == GoalMetric.DoseAtVolume ? dose.DoseAtVolumeGy(metric.Parameter.Value, metric.ParameterUnit == ReviewUnitCodes.Percent) : dose.StatisticGy(metric.Kind);
                if (goal.Unit == ReviewUnitCodes.Percent) value = goal.ReferenceDoseGy > 0 ? value / goal.ReferenceDoseGy * 100.0 : null;
            }
            return value.HasValue && !double.IsNaN(value.Value) && !double.IsInfinity(value.Value) && value.Value >= 0 ? value : null;
        }
    }

    public static class PrescriptionGoalRows
    {
        public const string StableIdPrefix = "rx-goal-";

        /// <summary>A prescription entry shown by its wording only, because it could not be read as a goal.</summary>
        public static bool IsWordingOnly(ReviewPqmRow row)
        { return row != null && IsWordingOnly(row.StableId, row.Unit); }
        public static bool IsWordingOnly(string stableId, string unit)
        { return stableId != null && stableId.StartsWith(StableIdPrefix, StringComparison.Ordinal) && unit == ReviewUnitCodes.Text; }

        public static List<ReviewPqmRow> Create(IEnumerable<PrescriptionGoal> goals, PrescriptionGoalContext context,
            IDictionary<string, PrescriptionGoalSupplement> supplements = null, PrescriptionSyntax syntax = null)
        {
            if (context == null) throw new ArgumentNullException("context");
            var rows = new List<ReviewPqmRow>();
            var used = new HashSet<string>(StringComparer.Ordinal);
            foreach (PrescriptionGoal original in goals ?? Enumerable.Empty<PrescriptionGoal>())
            {
                PrescriptionGoal goal = original;
                string number = (rows.Count + 1).ToString(CultureInfo.InvariantCulture);
                string structure = context.ResolveStructure == null ? null : context.ResolveStructure(goal.PlanStructure ?? goal.Structure);
                string wording = Safe(goal.Wording, "Vorgabe " + number);
                // The ID always follows the line of the prescription, so that an entry made by hand stays attached to it.
                string id = ClinicalReviewValueMapper.CreateUniqueStableId(StableIdPrefix + (goal.PlanStructure ?? goal.Structure) + "-" +
                    (goal.Metric == null ? wording : goal.Metric.Key + "-" + goal.Unit + "-" + (PrescriptionGoalReader.Direction(goal.Comparator) == ">" ? "min" : "max")),
                    StableIdPrefix + number, used);
                PrescriptionGoalSupplement entry = null; bool supplemented = false;
                if (supplements != null && supplements.TryGetValue(id, out entry) && entry != null && (context.StructureOptions ?? new List<string>()).Contains(entry.Structure))
                {
                    supplemented = true; structure = entry.Structure;
                    if (!string.IsNullOrWhiteSpace(entry.Text)) goal = PrescriptionGoalReader.Retype(goal, entry.Text, syntax);
                }
                string blocked = goal.Unclear != null ? "In der Verschreibung nicht eindeutig: " + goal.Unclear + "."
                    : string.IsNullOrWhiteSpace(structure) ? "Keiner Struktur des Plans eindeutig zugeordnet."
                    : !context.DoseValid ? "Keine gültige Dosis im Plan."
                    : !context.PlanFractions.HasValue || context.PlanFractions != context.PrescriptionFractions
                        ? "Fraktionszahl von Plan und Verschreibung stimmt nicht überein; der Grenzwert gilt für die ganze Verschreibung."
                    : null;
                double? achieved = blocked == null && context.Measure != null ? context.Measure(structure, goal) : null;
                if (blocked == null && !achieved.HasValue) blocked = (context.MissingReason == null ? null : context.MissingReason(structure)) ?? "Istwert nicht verfügbar.";
                ReviewStatusAndSeverity status = blocked != null
                    ? new ReviewStatusAndSeverity(ReviewStatusCodes.NotEvaluated, ReviewSeverityCodes.Info) : Judge(goal, achieved.Value);
                rows.Add(new ReviewPqmRow
                {
                    StableId = id, SupplementedWording = supplemented ? wording : null,
                    TemplateCode = "RX-" + number,
                    TemplateStructure = Safe(goal.Structure, "Struktur " + number),
                    ResolvedStructureId = structure ?? string.Empty,
                    StructureOptions = context.StructureOptions != null ? context.StructureOptions.ToList() : string.IsNullOrWhiteSpace(structure) ? new List<string>() : new List<string> { structure },
                    Objective = goal.Metric == null ? wording : goal.Metric.Key,
                    Comparator = goal.Comparator ?? string.Empty, Goal = goal.Goal, Variation = goal.Variation, AchievedValue = achieved, Unit = goal.Unit,
                    Status = status.Status, Severity = status.Severity, Priority = goal.Priority, ReferenceDoseGy = goal.ReferenceDoseGy,
                    SourceLabel = ReviewGoalPresentation.PrescriptionSourceLabel,
                    MappingDescription = supplemented ? "In ClearPlan von Hand gewählt" : string.IsNullOrWhiteSpace(structure) ? "Nicht zugeordnet"
                        : string.Equals(structure, goal.Structure, StringComparison.OrdinalIgnoreCase) ? "Gleicher Name wie in der Verschreibung" : "Zuordnung über Alias",
                    Explanation = Safe("Vorgabe der Verschreibung: " + wording + "." + (supplemented ? " In ClearPlan nachgetragen." : string.Empty) +
                        (goal.ReferenceDoseGy.HasValue ? " Prozent der Zielvolumendosis " + goal.ReferenceDoseGy.Value.ToString("0.##", CultureInfo.InvariantCulture) + " Gy." : string.Empty) +
                        (blocked == null ? string.Empty : " Nicht bewertet: " + blocked), "Vorgabe der Verschreibung.")
                });
            }
            return rows;
        }

        private static ReviewStatusAndSeverity Judge(PrescriptionGoal goal, double achieved)
        {
            if (Meets(achieved, goal.Comparator, goal.Goal.Value)) return new ReviewStatusAndSeverity(ReviewStatusCodes.Pass, ReviewSeverityCodes.None);
            return goal.Variation.HasValue && Meets(achieved, goal.Comparator, goal.Variation.Value)
                ? new ReviewStatusAndSeverity(ReviewStatusCodes.Variation, ReviewSeverityCodes.Warning)
                : new ReviewStatusAndSeverity(ReviewStatusCodes.Fail, ReviewSeverityCodes.Error);
        }

        private static bool Meets(double achieved, string comparator, double limit)
        {
            switch (comparator)
            {
                case "<": return achieved < limit;
                case "<=": return achieved <= limit;
                case ">": return achieved > limit;
                case ">=": return achieved >= limit;
                default: return false;
            }
        }

        // The publish-safe validation refuses anything that looks like a path, e.g. " /".
        private static string Safe(string value, string fallback)
        { return ClinicalReviewValueMapper.SanitizeClinicalLabel((value ?? string.Empty).Replace(" /", " ∕").Replace("\\", " "), fallback); }
    }
}
