using System;
using System.IO;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;

namespace ClearPlan.Core.Tests
{
    internal static class PlanChoiceListTests
    {
        public static void OneUnreadablePlanKeepsTheOthersSelectable()
        {
            int unreadable;
            var rows = PlanChoiceList.ReadEach(new[] { "A", "broken", "Sum" }, id =>
            {
                if (id == "broken") throw new InvalidOperationException("no structure set");
                return id;
            }, out unreadable);
            TestAssert.Equal("A,Sum", string.Join(",", rows));
            TestAssert.Equal(1, unreadable);
        }

        public static void FilteredPlansAreNotCountedAsUnreadable()
        {
            int unreadable;
            var rows = PlanChoiceList.ReadEach(new[] { "A", "verification" }, id => id == "A" ? id : null, out unreadable);
            TestAssert.Equal("A", string.Join(",", rows));
            TestAssert.Equal(0, unreadable);
        }

        public static void SumLabelNamesItsPlans()
        {
            using (ReviewLanguage.Scope("de"))
            {
                TestAssert.Equal("C1 / Gesamt · Plansumme: Basis + Boost", PlanChoiceList.Label("C1", "Gesamt", true, new[] { "Basis", "Boost" }));
                TestAssert.Equal("C1 / Basis · Plan", PlanChoiceList.Label("C1", "Basis", false, null));
            }
            using (ReviewLanguage.Scope("en"))
                TestAssert.Equal("C1 / Total · Plan sum: Base + Boost", PlanChoiceList.Label("C1", "Total", true, new[] { "Base", "Boost" }));
        }

        public static void EveryNativePlanListToleratesUnreadablePlans()
        {
            foreach (string path in new[] { @"ViewModels\PlanningItemListViewModel.cs", @"Calculators\PlanSelectCalculator.cs", @"Calculators\PlanningItemDetailsCalculator.cs" })
                TestAssert.True(File.ReadAllText(Path.Combine("ClearPlan.Script", path)).Contains("PlanChoiceList.ReadEach("), path);
        }
    }
}
