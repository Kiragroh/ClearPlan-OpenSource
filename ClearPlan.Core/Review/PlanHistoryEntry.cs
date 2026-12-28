using System;
using System.Collections.Generic;
using System.Linq;

namespace ClearPlan.Core.Review
{
    /// <summary>One line of the approval history of a plan, read-only copy of what Eclipse delivers.</summary>
    public sealed class PlanHistoryEntry
    {
        public string Status { get; set; }
        public string UserId { get; set; }
        public string UserName { get; set; }
        public DateTime Time { get; set; }

        /// <summary>
        /// Name of the person who created the plan; null when Eclipse does not say. Eclipse often leaves its creator field empty,
        /// but the first unapproved entry of the history is written when the plan is created or imported.
        /// </summary>
        public static string CreatorName(string creatorId, IEnumerable<PlanHistoryEntry> history)
        {
            var entries = (history ?? new PlanHistoryEntry[0]).Where(entry => entry != null).OrderBy(entry => entry.Time).ToList();
            if (!string.IsNullOrWhiteSpace(creatorId))
            {
                var known = entries.FirstOrDefault(entry => string.Equals(entry.UserId, creatorId.Trim(), StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(entry.UserName));
                return known == null ? Account(creatorId) : known.UserName.Trim();
            }
            var first = entries.FirstOrDefault(entry => string.Equals(entry.Status, "UnApproved", StringComparison.OrdinalIgnoreCase));
            return first == null ? null : string.IsNullOrWhiteSpace(first.UserName) ? Account(first.UserId) : first.UserName.Trim();
        }

        private static string Account(string id)
        { return string.IsNullOrWhiteSpace(id) ? null : id.Trim().Substring(id.Trim().LastIndexOf('\\') + 1); }
    }
}
