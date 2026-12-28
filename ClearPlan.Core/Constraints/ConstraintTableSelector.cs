using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ClearPlan.Core.Localization;

namespace ClearPlan.Core.Constraints
{
    public static class ConstraintTableSelector
    {
        public static ConstraintTableSelection Select(
            IEnumerable<ConstraintTableDefinition> tables,
            PlanConstraintContext context)
        {
            context = context ?? new PlanConstraintContext();
            var selection = new ConstraintTableSelection();
            var activeTables = (tables ??
                Enumerable.Empty<ConstraintTableDefinition>())
                .Where(item => item != null && item.Active).ToList();
            if (context.Assignment != ConstraintTableAssignment.Automatic) return SelectByAssignment(activeTables, context);
            var labels = new HashSet<string>((context.PrescriptionLabels ?? new List<string>())
                .Where(label => !string.IsNullOrWhiteSpace(label)).Select(label => label.Trim()), StringComparer.OrdinalIgnoreCase);
            var linked = activeTables.Where(table => (table.PrescriptionLabels ?? new List<string>())
                .Any(label => label != null && labels.Contains(label.Trim())) ||
                (!string.IsNullOrEmpty(TableCode(table.DisplayName)) && labels.Any(label => TableCode(label) == TableCode(table.DisplayName)))).ToList();
            foreach (ConstraintTableDefinition table in activeTables)
            {
                ConstraintTableSelectionCandidate candidate = Score(table, context);
                if (candidate != null)
                {
                    if (linked.Contains(table)) { candidate.Score += 200; candidate.Reasons.Add("exact linked prescription label or anchored RefDB table code"); }
                    selection.Candidates.Add(candidate);
                }
            }

            selection.Candidates = selection.Candidates
                .OrderByDescending(candidate => candidate.HasMatchingFractionScope)
                .ThenByDescending(candidate => candidate.StructureHits)
                .ThenByDescending(candidate => candidate.Score)
                .ThenBy(candidate => candidate.Table.DisplayName, StringComparer.OrdinalIgnoreCase)
                .ThenBy(candidate => candidate.Table.TableId, StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (selection.Candidates.Count == 0)
            {
                selection.RequiresConfirmation = true;
                selection.Reason = linked.Count > 0
                    ? "The linked prescription matches RefDB, but its table is incompatible with the active plan fractionation/dose. No full-course goals were applied to a partial plan."
                    : "No compatible constraint table was found.";
                return selection;
            }

            ConstraintTableSelectionCandidate best = selection.Candidates[0];
            if (!context.FractionCount.HasValue &&
                (best.Table.FractionCountMinimum.HasValue || best.Table.FractionCountMaximum.HasValue))
            {
                selection.RequiresConfirmation = true;
                selection.Reason = "Fraction count unavailable: confirm treatment scope before using a fraction-specific table.";
                return selection;
            }
            if (linked.Count > 0 && !selection.Candidates.Any(candidate => linked.Contains(candidate.Table)))
            {
                selection.RequiresConfirmation = true;
                selection.Reason = "The linked prescription table is incompatible with the active plan. Confirm scope before evaluating an alternative.";
                return selection;
            }
            if (linked.Count > 0 && context.FractionCount.HasValue && context.PrescriptionFractionCount.HasValue &&
                context.FractionCount.Value != context.PrescriptionFractionCount.Value)
            {
                selection.RequiresConfirmation = true;
                selection.Reason = "The linked prescription identifies " + best.Table.DisplayName +
                    ", but prescription fractions (" + context.PrescriptionFractionCount + ") differ from active-plan fractions (" + context.FractionCount +
                    "). Confirm the assessment scope; no full-course limits are automatically applied to a partial plan.";
                return selection;
            }
            IList<ConstraintTableSelectionCandidate> tied = selection.Candidates
                .Where(candidate => candidate.HasMatchingFractionScope == best.HasMatchingFractionScope &&
                    candidate.StructureHits == best.StructureHits && candidate.Score == best.Score)
                .ToList();
            int margin = selection.Candidates.Count == 1
                ? int.MaxValue
                : best.Score - selection.Candidates[1].Score;
            bool highConfidence = selection.Candidates.Count == 1 ||
                                  best.StructureHits > selection.Candidates[1].StructureHits ||
                                  margin >= 10 ||
                                  best.Reasons.Any(reason =>
                                      reason.IndexOf("exact fraction", StringComparison.OrdinalIgnoreCase) >= 0);
            if (tied.Count == 1 && highConfidence)
            {
                if (best.Table.RequiresConfirmation)
                {
                    selection.RequiresConfirmation = true;
                    selection.Reason = "The configured table requires explicit confirmation of its clinical scope. " + string.Join("; ", best.Reasons);
                    return selection;
                }
                selection.SelectedTable = best.Table;
                selection.Reason = string.Join("; ", best.Reasons);
                return selection;
            }

            selection.RequiresConfirmation = true;
            selection.Reason = tied.Count > 1
                ? "Multiple constraint tables have the same score."
                : "The best constraint table has low confidence.";
            return selection;
        }

        /// <summary>One detail decides, as chosen by the clinic. No match or several matches are never guessed.</summary>
        private static ConstraintTableSelection SelectByAssignment(IList<ConstraintTableDefinition> activeTables, PlanConstraintContext context)
        {
            var tables = activeTables.Where(table => table.IsPlanSum == context.IsPlanSum).ToList();
            var names = (context.Assignment == ConstraintTableAssignment.CtProtocol ? context.CtProtocols : context.PrescriptionLabels) ?? new List<string>();
            string what, value; List<ConstraintTableDefinition> exact, all;
            if (context.Assignment == ConstraintTableAssignment.Fractions)
            {
                what = ReviewLanguage.Label("Fraktionszahl", "Number of fractions"); value = context.FractionCount.HasValue ? context.FractionCount.Value.ToString(CultureInfo.InvariantCulture) : string.Empty;
                all = tables.Where(table => context.FractionCount.HasValue && (table.FractionCountMinimum.HasValue || table.FractionCountMaximum.HasValue) && FitsFractions(table, context)).ToList();
                exact = all.Where(table => table.FractionCountMinimum == table.FractionCountMaximum).ToList();
            }
            else
            {
                bool protocol = context.Assignment == ConstraintTableAssignment.CtProtocol;
                what = protocol ? ReviewLanguage.Label("CT-Protokoll", "CT protocol") : ReviewLanguage.Label("Verschreibung", "Prescription");
                var known = names.Where(name => !string.IsNullOrWhiteSpace(name)).Select(Spaces).ToList(); value = string.Join(" / ", known);
                Func<ConstraintTableDefinition, IEnumerable<string>> patterns = table => ((protocol ? table.CtProtocols : table.PrescriptionLabels) ?? new List<string>()).Where(item => !string.IsNullOrWhiteSpace(item)).Select(Spaces);
                all = tables.Where(table => patterns(table).Any(pattern => known.Any(name => Wildcard(pattern, name)))).ToList();
                exact = all.Where(table => patterns(table).Any(pattern => known.Contains(pattern, StringComparer.OrdinalIgnoreCase))).ToList();
            }
            var found = exact.Count > 0 ? exact : all;
            var selection = new ConstraintTableSelection { RequiresConfirmation = true, Candidates = found.Select(table => new ConstraintTableSelectionCandidate { Table = table, Score = 100, Reasons = new List<string> { what + ": " + value } }).ToList() };
            string shown = value.Length == 0 ? ReviewLanguage.Label("nicht angegeben", "not given") : value;
            if (found.Count == 0) selection.Reason = string.Format(ReviewLanguage.Label("{0} „{1}“: keine passende Zieltabelle. Bitte auswählen.", "{0} \"{1}\": no matching goal table. Please select one."), what, shown);
            else if (found.Count > 1) selection.Reason = string.Format(ReviewLanguage.Label("{0} „{1}“: mehrere Zieltabellen passen ({2}). Bitte auswählen.", "{0} \"{1}\": several goal tables match ({2}). Please select one."), what, shown, string.Join(", ", found.Select(table => table.DisplayName)));
            else if (!FitsFractions(found[0], context) || (context.PrescriptionFractionCount.HasValue && context.FractionCount.HasValue && context.PrescriptionFractionCount != context.FractionCount))
                selection.Reason = string.Format(ReviewLanguage.Label("Zieltabelle „{0}“ passt nach {1}, aber nicht zur Fraktionszahl des Plans oder der Verschreibung. Bitte prüfen.", "Goal table \"{0}\" matches by {1}, but not the number of fractions of the plan or prescription. Please check."), found[0].DisplayName, what);
            else if (found[0].RequiresConfirmation) selection.Reason = string.Format(ReviewLanguage.Label("Zieltabelle „{0}“ passt, ist aber noch nicht freigegeben. Bitte bestätigen.", "Goal table \"{0}\" matches but is not released yet. Please confirm."), found[0].DisplayName);
            else { selection.SelectedTable = found[0]; selection.RequiresConfirmation = false; selection.Reason = what + ": " + shown; }
            return selection;
        }

        private static bool FitsFractions(ConstraintTableDefinition table, PlanConstraintContext context)
        {
            if (!table.FractionCountMinimum.HasValue && !table.FractionCountMaximum.HasValue) return true;
            return context.FractionCount.HasValue && context.FractionCount.Value >= (table.FractionCountMinimum ?? int.MinValue) && context.FractionCount.Value <= (table.FractionCountMaximum ?? int.MaxValue);
        }

        private static string Spaces(string value) { return Regex.Replace(value, @"\s+", " ").Trim(); }

        private static bool Wildcard(string pattern, string name)
        { return Regex.IsMatch(name, "^" + Regex.Escape(pattern).Replace("\\*", ".*") + "$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant); }

        private static string TableCode(string label)
        {
            var match = Regex.Match(label ?? string.Empty, @"^\s*([A-Za-z][A-Za-z0-9_+\-]{1,31}):");
            return match.Success ? match.Groups[1].Value.ToUpperInvariant() : string.Empty;
        }

        private static ConstraintTableSelectionCandidate Score(
            ConstraintTableDefinition table,
            PlanConstraintContext context)
        {
            if (table.IsPlanSum != context.IsPlanSum)
            {
                return null;
            }

            var candidate = new ConstraintTableSelectionCandidate
            {
                Table = table,
                Score = 100
            };
            candidate.Reasons.Add(context.IsPlanSum
                ? "PlanSum-compatible"
                : "single-plan compatible");

            if (!ScoreIntegerRange(
                context.FractionCount,
                table.FractionCountMinimum,
                table.FractionCountMaximum,
                100,
                70,
                "fraction count",
                candidate))
            {
                return null;
            }
            candidate.HasMatchingFractionScope = context.FractionCount.HasValue &&
                (table.FractionCountMinimum.HasValue || table.FractionCountMaximum.HasValue);

            if (!ScoreDecimalRange(
                context.DosePerFractionGy,
                table.DosePerFractionMinimumGy,
                table.DosePerFractionMaximumGy,
                40,
                "dose per fraction",
                candidate))
            {
                return null;
            }

            if (!ScoreDecimalRange(
                context.TotalDoseGy,
                table.TotalDoseMinimumGy,
                table.TotalDoseMaximumGy,
                30,
                "total dose",
                candidate))
            {
                return null;
            }

            AddStructureCoverage(table, context, candidate);
            AddHintScore(context.SiteHint, table.Site, "site", candidate);
            AddHintScore(context.RegimeHint, table.Regime, "regime", candidate);
            return candidate;
        }

        private static bool ScoreIntegerRange(
            int? actual,
            int? minimum,
            int? maximum,
            int exactScore,
            int rangeScore,
            string label,
            ConstraintTableSelectionCandidate candidate)
        {
            if (!minimum.HasValue && !maximum.HasValue)
            {
                candidate.Score += 10;
                candidate.Reasons.Add("generic " + label);
                return true;
            }

            if (!actual.HasValue)
            {
                candidate.Reasons.Add(label + " unavailable");
                return true;
            }

            int lower = minimum ?? int.MinValue;
            int upper = maximum ?? int.MaxValue;
            if (actual.Value < lower || actual.Value > upper)
            {
                return false;
            }

            if (minimum.HasValue &&
                maximum.HasValue &&
                minimum.Value == maximum.Value &&
                actual.Value == minimum.Value)
            {
                candidate.Score += exactScore;
                candidate.Reasons.Add("exact fraction count");
            }
            else
            {
                candidate.Score += rangeScore;
                candidate.Reasons.Add(label + " within range");
            }

            return true;
        }

        private static bool ScoreDecimalRange(
            decimal? actual,
            decimal? minimum,
            decimal? maximum,
            int score,
            string label,
            ConstraintTableSelectionCandidate candidate)
        {
            if (!minimum.HasValue && !maximum.HasValue)
            {
                return true;
            }

            if (!actual.HasValue)
            {
                candidate.Reasons.Add(label + " unavailable");
                return true;
            }

            decimal lower = minimum ?? decimal.MinValue;
            decimal upper = maximum ?? decimal.MaxValue;
            if (actual.Value < lower || actual.Value > upper)
            {
                return false;
            }

            candidate.Score += score;
            candidate.Reasons.Add(label + " within range");
            return true;
        }

        private static void AddStructureCoverage(
            ConstraintTableDefinition table,
            PlanConstraintContext context,
            ConstraintTableSelectionCandidate candidate)
        {
            var required = (table.Constraints ?? new List<ConstraintDefinition>())
                .Where(constraint => constraint != null)
                .GroupBy(constraint => StructureAliasResolver.NormalizeName(
                    new[] { constraint.StructureName, constraint.RawStructureName, constraint.StructureId }
                        .FirstOrDefault(value => !string.IsNullOrWhiteSpace(value))))
                .Where(group => !string.IsNullOrWhiteSpace(group.Key)).Select(group => group.First()).ToList();
            if (required.Count == 0)
            {
                return;
            }

            var available = (context.StructureIds ?? new List<string>())
                .Where(value => !string.IsNullOrWhiteSpace(value)).Distinct(StringComparer.OrdinalIgnoreCase)
                .Select(id => new StructureCandidate { Id = id }).ToList();
            var hits = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var constraint in required)
            {
                var match = StructureAliasResolver.Resolve(constraint, context.StructureDefinitions, available);
                if (!match.IsAmbiguous && !string.IsNullOrWhiteSpace(match.CandidateId)) hits.Add(match.CandidateId);
                // Legacy tables can specify an ID without a display name or catalog definition.
                if (!match.IsAmbiguous && string.IsNullOrWhiteSpace(match.CandidateId) &&
                    string.IsNullOrWhiteSpace(constraint.StructureName) && string.IsNullOrWhiteSpace(constraint.RawStructureName) &&
                    !(context.StructureDefinitions ?? new List<StructureDefinition>()).Any(definition => definition != null &&
                        string.Equals(definition.StructureId, constraint.StructureId, StringComparison.OrdinalIgnoreCase)))
                {
                    var exact = available.Where(item => StructureAliasResolver.NormalizeName(item.Id) ==
                        StructureAliasResolver.NormalizeName(constraint.StructureId)).ToList();
                    if (exact.Count == 1) hits.Add(exact[0].Id);
                }
            }
            int matches = hits.Count;
            candidate.StructureHits = matches;
            candidate.Reasons.Add(string.Format(
                "distinct structure hits {0}/{1}",
                matches,
                required.Count));
        }

        private static void AddHintScore(
            string hint,
            string value,
            string label,
            ConstraintTableSelectionCandidate candidate)
        {
            if (!string.IsNullOrWhiteSpace(hint) &&
                !string.IsNullOrWhiteSpace(value) &&
                string.Equals(hint.Trim(), value.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                candidate.Score += 8;
                candidate.Reasons.Add(label + " hint match");
            }
        }
    }
}
