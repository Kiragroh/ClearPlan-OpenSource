using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ClearPlan.Core.Localization;
using Newtonsoft.Json;

namespace ClearPlan.Core.Review
{
    public static class ReviewGoalStates
    {
        public const string Active = "active";
        /// <summary>Taken out by hand for this plan; stays listed in the report.</summary>
        public const string Ignored = "ignored";
        /// <summary>Prescription limit that an active Eclipse or configured goal already checks.</summary>
        public const string Duplicate = "duplicate";
        public const string SourceOff = "source-off";
    }

    /// <summary>Which goal sources a user normally wants. Null keeps the automatic rule. Never holds plan data.</summary>
    [JsonObject(MemberSerialization.OptIn)]
    public sealed class ReviewGoalSourceDefaults
    {
        [JsonProperty("eclipse")] public bool? Eclipse { get; set; }
        [JsonProperty("prescription")] public bool? Prescription { get; set; }
        [JsonProperty("configured")] public bool? Configured { get; set; }
        [JsonProperty("showDuplicates")] public bool ShowDuplicates { get; set; }
    }

    /// <summary>
    /// The reviewer's choice of clinical goals: three sources, and any single goal taken or ignored.
    /// Display, summaries and report only; stored rows and their results never change.
    /// </summary>
    public sealed class ReviewGoalSelection
    {
        private readonly Dictionary<string, bool?> sources = new Dictionary<string, bool?>(StringComparer.Ordinal);
        private readonly Dictionary<string, bool> goals = new Dictionary<string, bool>(StringComparer.Ordinal);
        private readonly Dictionary<string, string> reasons = new Dictionary<string, string>(StringComparer.Ordinal);

        public ReviewGoalSelection() { }
        public ReviewGoalSelection(ReviewGoalSourceDefaults defaults)
        {
            if (defaults == null) return;
            sources[ReviewGoalPresentation.EclipseKind] = defaults.Eclipse;
            sources[ReviewGoalPresentation.PrescriptionKind] = defaults.Prescription;
            sources[ReviewGoalPresentation.ConfiguredKind] = defaults.Configured;
            ShowDuplicates = defaults.ShowDuplicates;
        }

        public bool ShowDuplicates { get; set; }

        /// <summary>Null: automatic (Eclipse and prescription on, configuration only as a substitute for Eclipse goals).</summary>
        public bool? Source(string kind) { bool? value; return sources.TryGetValue(Group(kind), out value) ? value : null; }
        public void SetSource(string kind, bool? on) { sources[Group(kind)] = on; }
        public bool IsSourceOn(string kind, bool hasEclipseGoals)
        { return Source(kind) ?? (Group(kind) != ReviewGoalPresentation.ConfiguredKind || !hasEclipseGoals); }

        public void Include(string stableId) { goals[stableId] = true; reasons.Remove(stableId); }
        public void Ignore(string stableId, string reason)
        {
            goals[stableId] = false; reasons.Remove(stableId);
            if (!string.IsNullOrWhiteSpace(reason)) reasons[stableId] = reason.Trim();
        }
        public void Clear(string stableId) { goals.Remove(stableId); reasons.Remove(stableId); }
        public bool IsIgnored(string stableId) { bool value; return stableId != null && goals.TryGetValue(stableId, out value) && !value; }
        public bool IsIncluded(string stableId) { bool value; return stableId != null && goals.TryGetValue(stableId, out value) && value; }
        public string Reason(string stableId) { string value; return stableId != null && reasons.TryGetValue(stableId, out value) ? value : null; }
        public bool HasSingleDecisions { get { return goals.Count > 0; } }

        public void Reset() { sources.Clear(); goals.Clear(); reasons.Clear(); ShowDuplicates = false; }

        public ReviewGoalSelection Clone()
        {
            var copy = new ReviewGoalSelection { ShowDuplicates = ShowDuplicates };
            foreach (var pair in sources) copy.sources[pair.Key] = pair.Value;
            foreach (var pair in goals) copy.goals[pair.Key] = pair.Value;
            foreach (var pair in reasons) copy.reasons[pair.Key] = pair.Value;
            return copy;
        }

        /// <summary>Only the source switches: a decision about one goal belongs to one plan and is not carried to others.</summary>
        public ReviewGoalSourceDefaults ToDefaults()
        {
            return new ReviewGoalSourceDefaults { Eclipse = Source(ReviewGoalPresentation.EclipseKind), Prescription = Source(ReviewGoalPresentation.PrescriptionKind),
                Configured = Source(ReviewGoalPresentation.ConfiguredKind), ShowDuplicates = ShowDuplicates };
        }

        // The default target rule belongs to the configuration switch.
        private static string Group(string kind) { return kind == ReviewGoalPresentation.DefaultRuleKind ? ReviewGoalPresentation.ConfiguredKind : kind ?? string.Empty; }
    }

    /// <summary>The fields of a goal row that decide about source, duplicate and disclosure; shared by GUI and report.</summary>
    public sealed class ReviewGoalRef
    {
        public string StableId { get; set; }
        public string Kind { get; set; }
        public string Structure { get; set; }
        public string Objective { get; set; }
        public string Comparator { get; set; }
        public double? Goal { get; set; }
        public double? Variation { get; set; }
        public string Unit { get; set; }
        public double? ReferenceDoseGy { get; set; }
        public string Reason { get; set; }

        public static ReviewGoalRef From(ReviewPqmRow row)
        {
            return new ReviewGoalRef { StableId = row.StableId, Kind = ReviewGoalPresentation.SourceKind(row.SourceLabel, row.StableId),
                Structure = string.IsNullOrWhiteSpace(row.ResolvedStructureId) ? row.TemplateStructure : row.ResolvedStructureId, Objective = row.Objective,
                Comparator = row.Comparator, Goal = row.Goal, Variation = row.Variation, Unit = row.Unit, ReferenceDoseGy = row.ReferenceDoseGy };
        }
    }

    public sealed class ReviewGoalSummary
    {
        public List<ReviewGoalRef> Ignored { get; set; } = new List<ReviewGoalRef>();
        public int DuplicateCount { get; set; }
        public int SourceOffCount { get; set; }

        /// <summary>Names every goal taken out by hand, with its reason; empty when there is none.</summary>
        public string IgnoredText()
        {
            if (Ignored.Count == 0) return string.Empty;
            string list = string.Join("; ", Ignored.Select(item => item.Structure + " " + item.Objective + (string.IsNullOrWhiteSpace(item.Reason) ? string.Empty : " (" + item.Reason + ")")));
            return string.Format(CultureInfo.InvariantCulture, Ignored.Count == 1
                ? ReviewLanguage.Label("{0} Ziel von Hand ignoriert, nicht als bestanden gewertet: {1}.", "{0} goal ignored by hand, not counted as passed: {1}.")
                : ReviewLanguage.Label("{0} Ziele von Hand ignoriert, nicht als bestanden gewertet: {1}.", "{0} goals ignored by hand, not counted as passed: {1}."), Ignored.Count, list);
        }

        public string Disclosure()
        {
            var parts = new List<string>();
            if (Ignored.Count > 0) parts.Add(IgnoredText());
            if (DuplicateCount > 0) parts.Add(string.Format(CultureInfo.InvariantCulture, DuplicateCount == 1
                ? ReviewLanguage.Label("{0} Vorgabe der Verschreibung ist schon durch ein gezeigtes Ziel abgedeckt.", "{0} prescription limit is already covered by a listed goal.")
                : ReviewLanguage.Label("{0} Vorgaben der Verschreibung sind schon durch gezeigte Ziele abgedeckt.", "{0} prescription limits are already covered by listed goals."), DuplicateCount));
            if (SourceOffCount > 0) parts.Add(string.Format(CultureInfo.InvariantCulture, SourceOffCount == 1
                ? ReviewLanguage.Label("{0} Ziel aus einer nicht gewählten Quelle ausgeblendet.", "{0} goal of a source that is not selected is hidden.")
                : ReviewLanguage.Label("{0} Ziele aus nicht gewählten Quellen ausgeblendet.", "{0} goals of sources that are not selected are hidden."), SourceOffCount));
            return string.Join(" ", parts);
        }
    }

    public static class ReviewGoalSelector
    {
        private const double Tolerance = 0.005;

        public static Dictionary<string, string> Evaluate(IEnumerable<ReviewPqmRow> rows, ReviewGoalSelection selection, double? planDoseGy)
        { return Evaluate((rows ?? Enumerable.Empty<ReviewPqmRow>()).Where(row => row != null).Select(ReviewGoalRef.From), selection, planDoseGy); }

        /// <param name="planDoseGy">Total plan dose: what "percent" means in Eclipse and configured goals.</param>
        public static Dictionary<string, string> Evaluate(IEnumerable<ReviewGoalRef> rows, ReviewGoalSelection selection, double? planDoseGy)
        {
            var list = (rows ?? Enumerable.Empty<ReviewGoalRef>()).ToList();
            selection = selection ?? new ReviewGoalSelection();
            bool hasEclipse = list.Any(row => row.Kind == ReviewGoalPresentation.EclipseKind);
            var basis = list.Where(row => row.Kind != ReviewGoalPresentation.PrescriptionKind && selection.IsSourceOn(row.Kind, hasEclipse)).ToList();
            var states = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (ReviewGoalRef row in list)
                states[row.StableId ?? string.Empty] = selection.IsIgnored(row.StableId) ? ReviewGoalStates.Ignored
                    : selection.IsIncluded(row.StableId) ? ReviewGoalStates.Active
                    : !selection.IsSourceOn(row.Kind, hasEclipse) ? ReviewGoalStates.SourceOff
                    : row.Kind == ReviewGoalPresentation.PrescriptionKind && !selection.ShowDuplicates && basis.Any(other => Covers(other, row, planDoseGy)) ? ReviewGoalStates.Duplicate
                    : ReviewGoalStates.Active;
            return states;
        }

        public static ReviewGoalSummary Summarize(IEnumerable<ReviewPqmRow> rows, ReviewGoalSelection selection, double? planDoseGy)
        { return Summarize((rows ?? Enumerable.Empty<ReviewPqmRow>()).Where(row => row != null).Select(ReviewGoalRef.From), selection, planDoseGy); }

        public static ReviewGoalSummary Summarize(IEnumerable<ReviewGoalRef> rows, ReviewGoalSelection selection, double? planDoseGy)
        {
            var list = (rows ?? Enumerable.Empty<ReviewGoalRef>()).ToList();
            var states = Evaluate(list, selection, planDoseGy);
            var ignored = list.Where(row => states[row.StableId ?? string.Empty] == ReviewGoalStates.Ignored).ToList();
            foreach (ReviewGoalRef row in ignored) row.Reason = selection.Reason(row.StableId);
            return new ReviewGoalSummary { Ignored = ignored, DuplicateCount = states.Values.Count(state => state == ReviewGoalStates.Duplicate),
                SourceOffCount = states.Values.Count(state => state == ReviewGoalStates.SourceOff) };
        }

        private static bool Covers(ReviewGoalRef listed, ReviewGoalRef prescription, double? planDoseGy)
        {
            GoalMetric left, right;
            if (!prescription.Goal.HasValue || !listed.Goal.HasValue || !string.Equals(listed.Structure, prescription.Structure, StringComparison.OrdinalIgnoreCase) ||
                PrescriptionGoalReader.Direction(listed.Comparator) != PrescriptionGoalReader.Direction(prescription.Comparator) ||
                !GoalMetric.TryParse(listed.Objective, out left) || !GoalMetric.TryParse(prescription.Objective, out right)) return false;
            bool percentOfDose = left.Kind == GoalMetric.VolumeAtDose && left.ParameterUnit == "%";
            if (left.Key != right.Key || percentOfDose && !Same(planDoseGy, prescription.ReferenceDoseGy)) return false;
            var limits = new[] { Comparable(listed.Goal, listed.Unit, left, planDoseGy), Comparable(listed.Variation, listed.Unit, left, planDoseGy) };
            return new[] { Comparable(prescription.Goal, prescription.Unit, right, prescription.ReferenceDoseGy), Comparable(prescription.Variation, prescription.Unit, right, prescription.ReferenceDoseGy) }
                .Where(value => value != null).All(value => limits.Any(limit => limit != null && limit.Item2 == value.Item2 && Same(limit.Item1, value.Item1)));
        }

        // A dose in percent only compares after conversion with its own reference dose; without one it matches nothing.
        private static Tuple<double, string> Comparable(double? value, string unit, GoalMetric metric, double? referenceGy)
        {
            if (!value.HasValue) return null;
            if (!metric.ResultIsDose || unit != ReviewUnitCodes.Percent) return Tuple.Create(value.Value, unit);
            return referenceGy.HasValue ? Tuple.Create(value.Value * referenceGy.Value / 100.0, ReviewUnitCodes.Gray) : Tuple.Create(value.Value, "% ?" + Guid.NewGuid());
        }

        private static bool Same(double? a, double? b) { return a.HasValue && b.HasValue && Math.Abs(a.Value - b.Value) <= Tolerance; }
    }
}
