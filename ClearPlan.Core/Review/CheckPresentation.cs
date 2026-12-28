using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ClearPlan.Core.Review
{
    /// <summary>Priority of a deviation, the same words in report, workspace and documentation.</summary>
    public static class ReviewGrade
    {
        public const string Minor = "Minor", Major = "Major";

        /// <summary>Null when there is no deviation; an open or purely informative result has no grade.</summary>
        public static string Of(string status, string severity)
        {
            string state = (status ?? string.Empty).ToLowerInvariant(), grade = (severity ?? string.Empty).ToLowerInvariant();
            if (state == "fail" || state == "failed") return grade == ReviewSeverityCodes.Warning ? Minor : Major;
            if (state == "variation" || state == "warning") return grade == ReviewSeverityCodes.Error ? Major : Minor;
            return null;
        }

        public static string Text(string status, string severity) { return Of(status, severity) ?? "–"; }

        public static int Rank(string status, string severity)
        {
            string grade = Of(status, severity);
            return grade == Major ? 0 : grade == Minor ? 1 : 2;
        }
    }

    public static class PlanCheckText
    {
        /// <summary>Lasting identifier of a check: the same for every plan and every repeated finding.</summary>
        public static string Id(string checkId, string checkCode)
        {
            return string.IsNullOrWhiteSpace(checkId) ? checkCode ?? string.Empty : checkId.Trim();
        }

        /// <summary>The calculator labels a point "[PRIMARY] name (plan)"; the report says it in words, the plan only for a sum.</summary>
        public static string ReferencePoint(string label, double totalDoseLimitGy, double sessionDoseLimitGy, bool withPlan)
        {
            string name = (label ?? string.Empty).Trim(), plan = string.Empty;
            bool primary = name.StartsWith("[PRIMARY] ", StringComparison.Ordinal);
            if (primary) name = name.Substring(10);
            int open = name.LastIndexOf(" (", StringComparison.Ordinal);
            if (open > 0 && name.EndsWith(")", StringComparison.Ordinal)) { plan = name.Substring(open + 2, name.Length - open - 3); name = name.Substring(0, open); }
            string text = (primary ? "Primary reference point " : "Reference point ") + name + (withPlan && plan.Length > 0 ? ", plan " + plan : string.Empty);
            var doses = new List<string>();
            if (totalDoseLimitGy > 0) doses.Add("total dose limit " + Dose(totalDoseLimitGy));
            if (sessionDoseLimitGy > 0) doses.Add("per session " + Dose(sessionDoseLimitGy));
            return text + (doses.Any() ? ": " + string.Join(", ", doses) : string.Empty) + ".";
        }

        private static string Dose(double value) { return value.ToString("0.###", CultureInfo.InvariantCulture) + " Gy"; }
    }

    /// <summary>
    /// Eclipse's pre-approval validation answers "could this plan be approved now". For an approved plan that question
    /// only returns that its status cannot be changed, which says nothing about the plan. ClearPlan never changes a status.
    /// </summary>
    public static class NativeValidationPolicy
    {
        public static bool Applies(string approvalStatus) { return approvalStatus == "UnApproved" || approvalStatus == "Reviewed"; }
    }
}
