using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ClearPlan.Core.Review
{
    /// <summary>What is known about the structures of one plan before any curve is shown.</summary>
    public sealed class DvhSelectionFacts
    {
        public IEnumerable<string> StructureIds { get; set; }
        /// <summary>Structures with an active clinical goal.</summary>
        public IEnumerable<string> GoalStructures { get; set; }
        public IEnumerable<string> ReferencePoints { get; set; }
        public IEnumerable<string> PrescriptionTargets { get; set; }
        /// <summary>Ticked in the Eclipse DVH list; only used when the display setting asks for it.</summary>
        public IEnumerable<string> EclipseSelection { get; set; }
    }

    /// <summary>
    /// Curves shown at the start: structures with an active goal or a reference point, prescribed targets, and the groups
    /// switched on in the display settings. Everything else is a click; nothing is forced.
    /// </summary>
    public static class DvhSelectionPolicy
    {
        public const string Goal = "goal";
        public const string ReferencePoint = "reference-point";
        public const string Prescription = "prescription";
        /// <summary>Ticked by the user in the interface.</summary>
        public const string User = "user";
        public const string None = "none";

        private static readonly HashSet<string> HelperTypes = new HashSet<string>(new[] { "SUPPORT", "FIXATION", "CONTROL", "BOLUS", "MARKER", "REGISTRATION", "ISOCENTER", "DOSE_REGION",
            "DOSE_MEASUREMENT", "CONTRAST_AGENT", "TREATED_VOLUME", "IRRAD_VOLUME", "BRACHY_CHANNEL", "BRACHY_ACCESSORY", "BRACHY_SRC_APP" }, StringComparer.OrdinalIgnoreCase);
        public static bool IsHelper(string dicomType) { return HelperTypes.Contains((dicomType ?? string.Empty).Trim()); }

        public static string Reason(string structureId, DvhSelectionFacts facts)
        {
            if (facts == null || string.IsNullOrWhiteSpace(structureId)) return None;
            if (ShouldSelect(structureId, facts.GoalStructures)) return Goal;
            if ((facts.ReferencePoints ?? Enumerable.Empty<string>()).Any(point => string.Equals(StructureOfPoint(point, facts.StructureIds), structureId, StringComparison.Ordinal))) return ReferencePoint;
            return ShouldSelect(structureId, facts.PrescriptionTargets) ? Prescription : None;
        }

        /// <summary>Same name, otherwise the only structure whose name starts with it; spaces and case do not count.</summary>
        private static string StructureOfPoint(string point, IEnumerable<string> structureIds)
        {
            string name = Plain(point);
            if (name.Length == 0) return null;
            var ids = (structureIds ?? Enumerable.Empty<string>()).Where(id => !string.IsNullOrWhiteSpace(id)).ToList();
            var same = ids.Where(id => Plain(id) == name).ToList();
            if (same.Count > 0) return same[0];
            var longer = ids.Where(id => Plain(id).StartsWith(name, StringComparison.Ordinal)).ToList();
            return longer.Count == 1 ? longer[0] : null;
        }
        private static string Plain(string name) { return (name ?? string.Empty).Replace(" ", string.Empty).ToLowerInvariant(); }

        /// <summary>Structures of the goals that are switched on. The automatic coverage rule runs for every PTV and says nothing about a choice.</summary>
        public static List<string> GoalStructures(IEnumerable<ReviewPqmRow> rows, ReviewGoalSourceDefaults sources, double? planDoseGy)
        {
            var all = (rows ?? Enumerable.Empty<ReviewPqmRow>()).Where(row => row != null).ToList();
            var states = ReviewGoalSelector.Evaluate(all, new ReviewGoalSelection(sources), planDoseGy);
            return all.Where(row => !string.IsNullOrWhiteSpace(row.ResolvedStructureId) && CountsAsGoal(row.SourceLabel, row.StableId, row.TemplateCode) &&
                    states[row.StableId ?? string.Empty] == ReviewGoalStates.Active)
                .Select(row => row.ResolvedStructureId).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        }
        public static bool CountsAsGoal(string sourceLabel, string stableId, string templateCode)
        {
            return !string.Equals(templateCode, "target-d98-rx", StringComparison.OrdinalIgnoreCase) &&
                ReviewGoalPresentation.SourceKind(sourceLabel, stableId) != ReviewGoalPresentation.DefaultRuleKind;
        }

        /// <summary>
        /// Targets the prescription gives a dose, by name or by the rule of <see cref="TargetDoseAssignment"/>. Without a
        /// prescription: the target volume of the plan, otherwise the only PTV.
        /// </summary>
        public static List<string> PrescribedTargets(IEnumerable<TargetPrescriptionDose> levels, IEnumerable<string> structureIds,
            IEnumerable<string> limitNames, IEnumerable<string> ptvIds, string planTargetVolumeId)
        {
            var all = (levels ?? Enumerable.Empty<TargetPrescriptionDose>()).Where(level => level != null).ToList();
            var ids = (structureIds ?? Enumerable.Empty<string>()).Where(id => !string.IsNullOrWhiteSpace(id)).ToList();
            var ptvs = (ptvIds ?? Enumerable.Empty<string>()).ToList();
            if (all.Count > 0)
                return ids.Where(id => all.Any(level => Plain(level.TargetId) == Plain(id)) || (ptvs.Contains(id, StringComparer.Ordinal) &&
                    TargetDoseAssignment.ForStructure(all, id, ids, limitNames, ptvs).Any(level => string.Equals(level.TargetId, id, StringComparison.Ordinal)))).ToList();
            var planned = ids.Where(id => string.Equals(id, planTargetVolumeId, StringComparison.Ordinal)).ToList();
            return planned.Count > 0 ? planned : ptvs.Count == 1 ? ptvs : new List<string>();
        }

        /// <summary>Shown at the start under these display settings. Older snapshots carry no reason and keep their stored choice.</summary>
        public static bool IsDefault(ReviewDvhSeries series, Settings.DisplayPreferences preferences)
        {
            if (series == null) return false;
            if (series.SelectionReason == null ? series.Selected : series.SelectionReason != None) return true;
            if (preferences == null) return false;
            string kind = (series.TargetKind ?? string.Empty).ToUpperInvariant();
            return (kind == "PTV" && preferences.DvhAllPtv) || ((kind == "CTV" || kind == "ITV") && preferences.DvhAllCtv) || (kind == "GTV" && preferences.DvhAllGtv) ||
                (kind.Length == 0 && series.Role == ReviewDvhRoleCodes.OrganAtRisk && preferences.DvhAllOrgans) || (series.SelectedInEclipse && preferences.DvhEclipseSelection);
        }

        private static readonly Regex TargetAlias = new Regex(
            @"^\s*(?:EVAL[_. -]+)?(?<kind>PTV|CTV|GTV|ITV)(?=$|[0-9_ .]|-(?=[0-9]))",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex TargetExclusion = new Regex(
            @"(?:^|[^A-Z])(?:MINUS|WITHOUT|OHNE|EXCLUD(?:E|ED|ING))(?=$|[^A-Z])|[-−]\s*[A-Z]",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        public static string ClassifyTarget(string structureId, string dicomType)
        {
            string native = (dicomType ?? string.Empty).Trim().ToUpperInvariant();
            if (native == "EXTERNAL" || native == "SUPPORT") return string.Empty;
            if (TargetTokens.Contains(native)) return native;
            // Name-only inference is intentionally conservative: a leading target token
            // or explicit eval prefix, never an organ/ring/avoid prefix such as Brain-PTV.
            // Explicit exclusion wording and hyphen-to-name subtraction are not targets.
            // Native target types and exact manual/native selections remain authoritative.
            string id = (structureId ?? string.Empty).Trim();
            Match alias = TargetAlias.Match(id);
            if (!alias.Success || TargetExclusion.IsMatch(id.Substring(alias.Length))) return string.Empty;
            string kind = alias.Groups["kind"].Value.ToUpperInvariant();
            return kind;
        }

        /// <summary>
        /// Preserve every nonempty PTV, plus one largest verified contained CTV/GTV/ITV
        /// across all PTVs. Unknown geometry never supplies containment evidence.
        /// </summary>
        public static List<string> SelectTargetStructureIds(IEnumerable<TargetReviewStructure> structures)
        {
            var targets = (structures ?? Enumerable.Empty<TargetReviewStructure>())
                .Where(item => item != null && !item.IsEmpty && !string.IsNullOrWhiteSpace(item.StructureId))
                .ToList();
            var selected = targets.Where(item => ClassifyTarget(item.StructureId, item.DicomType) == "PTV")
                .Select(item => item.StructureId).Distinct(StringComparer.Ordinal).ToList();
            if (selected.Count == 0) return selected;
            var inner = targets.Where(item => new[] { "CTV", "GTV", "ITV" }
                .Contains(ClassifyTarget(item.StructureId, item.DicomType))).ToList();
            var largest = inner.Where(item => item.FullyContainedInPtv == true && ValidVolume(item.VolumeCc))
                .OrderByDescending(item => item.VolumeCc.Value)
                .ThenBy(item => item.StructureId, StringComparer.Ordinal).FirstOrDefault();
            // A larger unknown candidate prevents a claim that a smaller one is the largest.
            if (largest != null && !inner.Any(item => item.FullyContainedInPtv != false &&
                (!ValidVolume(item.VolumeCc) || (!item.FullyContainedInPtv.HasValue && item.VolumeCc >= largest.VolumeCc))))
                selected.Add(largest.StructureId);
            return selected;
        }

        private static bool ValidVolume(double? value)
        {
            return value.HasValue && value.Value > 0.0 && !double.IsNaN(value.Value) && !double.IsInfinity(value.Value);
        }

        private static readonly string[] TargetTokens =
        {
            "PTV",
            "CTV",
            "GTV",
            "ITV"
        };

        /// <summary>Exact explicit requests (constraints or native/manual selections) override naming heuristics.</summary>
        public static bool ShouldSelect(
            string structureId,
            IEnumerable<string> requestedStructureIds)
        {
            string id = (structureId ?? string.Empty).Trim();
            if (id.Length == 0)
            {
                return false;
            }

            return (requestedStructureIds ??
                              Enumerable.Empty<string>())
                .Where(item => !string.IsNullOrWhiteSpace(item))
                .Any(item => string.Equals(
                    item.Trim(),
                    id,
                    StringComparison.OrdinalIgnoreCase));
        }
    }

    /// <summary>Detached target facts; null containment means not established, not false.</summary>
    public sealed class TargetReviewStructure
    {
        public string StructureId { get; set; }
        public string DicomType { get; set; }
        public double? VolumeCc { get; set; }
        public bool IsEmpty { get; set; }
        public bool? FullyContainedInPtv { get; set; }
        public string ContainmentReason { get; set; }
    }
}
