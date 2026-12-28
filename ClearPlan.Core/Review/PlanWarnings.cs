using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ClearPlan.Core.Localization;

namespace ClearPlan.Core.Review
{
    /// <summary>One calculation log Eclipse stored for a field (dose, optimization, ...).</summary>
    public sealed class PlanWarningLog
    {
        public string FieldId { get; set; }
        public string Category { get; set; }
        public IEnumerable<string> Lines { get; set; }
    }

    /// <summary>
    /// Warnings and errors from the calculation logs of a plan, quoted unchanged. Everything Eclipse marks as
    /// information is left out. The same message of several fields is listed once with these fields.
    /// </summary>
    public static class PlanWarnings
    {
        public const string Category = "Eclipse warnings";
        public const string SourceStableId = "source-eclipse-calculation";
        /// <summary>Messages of the native approval check; the plan itself is meant, not a field.</summary>
        public const string ValidationCheckId = "ECLIPSE-WARNING";
        private static readonly Regex Marked = new Regex(@"^\s*(?:(?<warning>warning|warnung)|error|fehler)\s*:\s*(?<text>\S.*)$", RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant);

        public static bool Is(string category) { return string.Equals(category, Category, StringComparison.Ordinal); }

        public static List<ReviewCheckRow> Rows(IEnumerable<PlanWarningLog> logs)
        {
            var found = (logs ?? Enumerable.Empty<PlanWarningLog>()).Where(log => log != null).SelectMany(log => (log.Lines ?? Enumerable.Empty<string>()).Where(line => line != null)
                .Select(line => Marked.Match(line)).Where(match => match.Success)
                .Select(match => new { log.FieldId, Check = CheckId(log.Category), Error = !match.Groups["warning"].Success, Text = match.Groups["text"].Value.Trim() }));
            int number = 0;
            return found.GroupBy(item => new { item.Check, item.Error, item.Text }).Select(group => new ReviewCheckRow
            {
                CheckCode = group.Key.Check.ToLowerInvariant() + "-" + (++number).ToString(CultureInfo.InvariantCulture), CheckId = group.Key.Check, Category = Category, Unit = ReviewUnitCodes.Text,
                Status = group.Key.Error ? ReviewStatusCodes.Fail : ReviewStatusCodes.Variation, Severity = group.Key.Error ? ReviewSeverityCodes.Error : ReviewSeverityCodes.Warning,
                ObservedValue = string.Join(", ", group.Select(item => item.FieldId).Where(id => !string.IsNullOrWhiteSpace(id)).Distinct(StringComparer.Ordinal)), Message = group.Key.Text
            }).ToList();
        }

        private static string CheckId(string category)
        {
            string plain = Regex.Replace(category ?? string.Empty, "[^A-Za-z0-9]+", "-").Trim('-').ToUpperInvariant();
            return "ECLIPSE-" + (plain.Length == 0 ? "CALCULATION" : plain);
        }

        /// <summary>Which step of planning the message comes from.</summary>
        public static string Origin(string checkId)
        {
            string kind = (checkId ?? string.Empty).StartsWith("ECLIPSE-", StringComparison.Ordinal) ? checkId.Substring(8) : checkId ?? string.Empty;
            if (kind == "DOSE") return ReviewLanguage.Label("Dosisberechnung", "Dose calculation");
            if (kind.StartsWith("OPTIMI", StringComparison.Ordinal)) return ReviewLanguage.Label("Optimierung", "Optimization");
            if (kind == "WARNING") return ReviewLanguage.Label("Freigabeprüfung", "Approval check");
            if (kind == "CALCULATION") return ReviewLanguage.Label("Berechnung", "Calculation");
            return kind.Length < 2 ? kind : kind.Substring(0, 1) + kind.Substring(1).ToLowerInvariant();
        }

        /// <param name="fieldsWithLog">Null: the logs could not be read.</param>
        public static ReviewSourceStatus Source(int? fieldsWithLog, int fields)
        {
            return new ReviewSourceStatus
            {
                StableId = SourceStableId, SourceCode = "eclipse-calculation-logs", SourceType = "native-calculation-log", Optional = true, PathDisplayLabel = "Eclipse calculation logs",
                Status = !fieldsWithLog.HasValue ? ReviewStatusCodes.Unavailable : fieldsWithLog.Value == 0 ? ReviewStatusCodes.NotConfigured : fieldsWithLog.Value < fields ? ReviewStatusCodes.NotEvaluated : ReviewStatusCodes.Available,
                Message = fieldsWithLog.HasValue ? string.Format(CultureInfo.InvariantCulture, "Calculation logs of {0} of {1} treatment fields read.", fieldsWithLog.Value, fields) : "Calculation logs could not be read."
            };
        }

        /// <summary>What an empty or incomplete list means; null when the rows say everything or nothing was asked for.</summary>
        public static string StateText(int warnings, string status)
        {
            if (status == ReviewStatusCodes.Unavailable) return ReviewLanguage.Label("Die Berechnungsprotokolle konnten nicht gelesen werden.", "The calculation logs could not be read.");
            if (status == ReviewStatusCodes.NotConfigured) return ReviewLanguage.Label("Eclipse hat zu diesem Plan kein Berechnungsprotokoll gespeichert.", "Eclipse stored no calculation log for this plan.");
            string none = warnings > 0 ? string.Empty : ReviewLanguage.Label("Keine Warnungen in den gespeicherten Berechnungsprotokollen.", "No warnings in the stored calculation logs.");
            if (status == ReviewStatusCodes.NotEvaluated) return (none + " " + ReviewLanguage.Label("Eclipse hat nicht für jedes Feld ein Protokoll gespeichert.", "Eclipse has not stored a log for every field.")).Trim();
            return status == ReviewStatusCodes.Available && none.Length > 0 ? none : null;
        }

        /// <summary>Short form for the first page; null when nothing is known.</summary>
        public static string Summary(int warnings, string status)
        {
            if (warnings > 0) return warnings.ToString(CultureInfo.InvariantCulture);
            if (status == ReviewStatusCodes.Available || status == ReviewStatusCodes.NotEvaluated) return ReviewLanguage.Label("keine", "none");
            return status == null ? null : ReviewLanguage.Label("kein Protokoll", "no log");
        }
    }
}
