using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Localization;

namespace ClearPlan.Core.Review
{
    /// <summary>Rules for the lists in which a plan or plan sum of the open patient is chosen.</summary>
    public static class PlanChoiceList
    {
        /// <summary>
        /// Reads every entry on its own, so one incomplete plan cannot empty the list. A null result is
        /// a deliberate filter; entries that throw are counted and must be reported to the user.
        /// </summary>
        public static List<TItem> ReadEach<TSource, TItem>(IEnumerable<TSource> sources, Func<TSource, TItem> read, out int unreadable) where TItem : class
        {
            if (read == null) throw new ArgumentNullException("read");
            var items = new List<TItem>();
            unreadable = 0;
            foreach (var source in sources ?? Enumerable.Empty<TSource>())
            {
                try
                {
                    var item = read(source);
                    if (item != null) items.Add(item);
                }
                catch (Exception) { unreadable++; }
            }
            return items;
        }

        public static string Label(string course, string id, bool isSum, IEnumerable<string> componentIds)
        {
            string label = course + " / " + id + " · ";
            if (!isSum) return label + "Plan";
            string plans = string.Join(" + ", (componentIds ?? Enumerable.Empty<string>()).Where(component => !string.IsNullOrWhiteSpace(component)));
            return label + ReviewLanguage.Label("Plansumme", "Plan sum") + (plans.Length == 0 ? "" : ": " + plans);
        }
    }
}
