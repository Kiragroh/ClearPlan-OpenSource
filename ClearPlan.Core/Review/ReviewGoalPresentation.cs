using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ClearPlan.Core.Localization;
using ClearPlan.Core.ReviewLog;

namespace ClearPlan.Core.Review
{
    /// <summary>
    /// Presentation of clinical-goal rows: origin, priority and display order.
    /// Never changes a stored value, status or comparison; it only decides how
    /// the rows are labelled and ordered for the reader.
    /// </summary>
    public static class ReviewGoalPresentation
    {
        public const string EclipseKind = "eclipse";
        public const string PrescriptionKind = "prescription";
        public const string ConfiguredKind = "configured";
        public const string DefaultRuleKind = "default";

        /// <summary>Stored source label of rows read from Eclipse Clinical Goals.</summary>
        public const string EclipseSourceLabel = ReviewLogRecordBuilder.EclipseGoalSourcePrefix + ": im Plan hinterlegt";

        /// <summary>Stored source label of limits read from the linked prescription.</summary>
        public const string PrescriptionSourceLabel = ReviewLogRecordBuilder.PrescriptionGoalSourcePrefix + ": Vorgabe der verknüpften Verschreibung";

        public static string SourceKind(string sourceLabel, string stableId)
        {
            if (!string.IsNullOrEmpty(stableId) && stableId.StartsWith(PrescriptionGoalRows.StableIdPrefix, StringComparison.Ordinal))
                return PrescriptionKind;
            if (!string.IsNullOrEmpty(stableId) && stableId.StartsWith("eclipse-goal-", StringComparison.Ordinal))
                return EclipseKind;
            switch (ReviewLogRecordBuilder.SourceKind(sourceLabel))
            {
                case "eclipse_clinical_goal": return EclipseKind;
                case "prescription_goal": return PrescriptionKind;
                case "default_rule": return DefaultRuleKind;
                default: return ConfiguredKind;
            }
        }

        public static int SourceOrder(string kind)
        {
            return kind == EclipseKind ? 0 : kind == PrescriptionKind ? 1 : kind == ConfiguredKind ? 2 : 3;
        }

        /// <summary>Says why a plan shows no Eclipse Clinical Goals; null when Eclipse delivered some.</summary>
        public static string NoEclipseGoals(string sourceStatus)
        {
            if (sourceStatus == ReviewStatusCodes.Available) return null;
            if (sourceStatus == ReviewStatusCodes.NotConfigured)
                return ReviewLanguage.Label("In Eclipse sind für diesen Plan keine Clinical Goals hinterlegt.", "No Eclipse Clinical Goals are assigned to this plan.");
            // The interface returned nothing (null): no goals delivered, which is not a read error.
            if (sourceStatus == ReviewStatusCodes.NotEvaluated)
                return ReviewLanguage.Label("Eclipse hat für diesen Plan keine Clinical Goals geliefert.", "Eclipse returned no Clinical Goals for this plan.");
            return ReviewLanguage.Label("Eclipse Clinical Goals konnten nicht gelesen werden; es wurde kein Ergebnis übernommen.",
                "Eclipse Clinical Goals could not be read; no result was taken over.");
        }

        /// <summary>Group caption. Names the kind of source only, never the configured free text (it may cite literature).</summary>
        public static string SourceCaption(string kind)
        {
            switch (kind)
            {
                case EclipseKind:
                    return ReviewLanguage.Label(
                        "Eclipse Clinical Goals des Plans · Ziel, Istwert und Bewertung unverändert aus Eclipse",
                        "Eclipse Clinical Goals of the plan · goal, achieved value and result taken unchanged from Eclipse");
                case PrescriptionKind:
                    return ReviewLanguage.Label(
                        "Vorgaben der Verschreibung · von ClearPlan bewertet",
                        "Prescription limits · evaluated by ClearPlan");
                case DefaultRuleKind:
                    return ReviewLanguage.Label(
                        "ClearPlan-Standardregel · Abdeckung des Zielvolumens",
                        "ClearPlan default rule · target coverage");
                default:
                    return ReviewLanguage.Label(
                        "Zielvorgaben aus der Konfiguration (RefDB / Constraint-Tabelle) · von ClearPlan bewertet",
                        "Configured goals (RefDB / constraint table) · evaluated by ClearPlan");
            }
        }

        /// <summary>
        /// Short source name for the GUI column, as German base text: the GUI translates it live
        /// through the language catalog. The configured free text stays in the tooltip.
        /// </summary>
        public static string SourceShortName(string kind)
        {
            return kind == EclipseKind ? "Eclipse Clinical Goals"
                : kind == PrescriptionKind ? "Verschreibung"
                : kind == DefaultRuleKind ? "ClearPlan-Standardregel"
                : "Konfiguration (RefDB)";
        }

        /// <summary>
        /// P1 to P4 and R (report value only), as in Eclipse. Accepts the ESAPI
        /// GoalPriority name, a configured number or an existing label.
        /// </summary>
        public static string PriorityLabel(string value)
        {
            string text = (value ?? string.Empty).Trim();
            if (text.Length == 0) return null;
            switch (text)
            {
                case "MostImportant": return "P1";
                case "VeryImportant": return "P2";
                case "Important": return "P3";
                case "LessImportant": return "P4";
                case "ReportValueOnly": return "R";
            }
            int number;
            if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out number))
                return number > 0 ? "P" + number.ToString(CultureInfo.InvariantCulture) : null;
            if ((text[0] == 'P' || text[0] == 'p') && int.TryParse(text.Substring(1), NumberStyles.Integer, CultureInfo.InvariantCulture, out number) && number > 0)
                return "P" + number.ToString(CultureInfo.InvariantCulture);
            if (text == "R" || text == "r") return "R";
            return null;
        }

        public static int PriorityRank(string label)
        {
            if (string.IsNullOrEmpty(label)) return int.MaxValue;
            if (label == "R") return 1000;
            int number;
            return label.Length > 1 && label[0] == 'P' &&
                int.TryParse(label.Substring(1), NumberStyles.Integer, CultureInfo.InvariantCulture, out number)
                ? number : int.MaxValue - 1;
        }

        /// <summary>Stable order: Eclipse, prescription, configured goals, default rule; within a source by priority, else as supplied.</summary>
        public static List<T> Order<T>(IEnumerable<T> rows, Func<T, string> sourceLabel, Func<T, string> stableId, Func<T, string> priority)
        {
            return (rows ?? Enumerable.Empty<T>())
                .Select((row, index) => new { row, index })
                .OrderBy(item => SourceOrder(SourceKind(sourceLabel(item.row), stableId(item.row))))
                .ThenBy(item => PriorityRank(priority(item.row)))
                .ThenBy(item => item.index)
                .Select(item => item.row)
                .ToList();
        }

        /// <summary>
        /// Source rule (Max, 22.12.2026): Eclipse Clinical Goals of the plan apply automatically.
        /// Configured goals (RefDB / constraint table) and the default rule only substitute when the
        /// plan has no Eclipse goals, or when the user switches them on in the GUI. Display and
        /// summaries only; stored rows and their results are unchanged.
        /// </summary>
        public static bool IsActive(string kind, bool planHasEclipseGoals, bool includeConfiguredGoals)
        {
            return kind == EclipseKind || !planHasEclipseGoals || includeConfiguredGoals;
        }

        public static bool HasEclipseGoals<T>(IEnumerable<T> rows, Func<T, string> sourceLabel, Func<T, string> stableId)
        {
            return (rows ?? Enumerable.Empty<T>()).Any(row => row != null && SourceKind(sourceLabel(row), stableId(row)) == EclipseKind);
        }

        public static List<ReviewPqmRow> Order(IEnumerable<ReviewPqmRow> rows)
        {
            return Order((rows ?? Enumerable.Empty<ReviewPqmRow>()).Where(row => row != null),
                row => row.SourceLabel, row => row.StableId, row => row.Priority);
        }
    }
}
