using System.Collections.Generic;
using System.Collections.ObjectModel;
using ClearPlan.Core.Review;
using VMS.TPS.Common.Model.API;

namespace ClearPlan
{
    /// <summary>Plans and plan sums of the open patient. Remembers how many could not be read.</summary>
    public sealed class PlanningItemCollection : ObservableCollection<PlanningItemViewModel>
    {
        public int UnreadableCount { get; internal set; }
    }

    class PlanningItemListViewModel : ViewModelBase
    {
        static public PlanningItemCollection GetPlanningItemList(IEnumerable<PlanSetup> planSetupsInScope, IEnumerable<PlanSum> planSumsInScope)
        {
            int unreadablePlans, unreadableSums;
            var result = new PlanningItemCollection();
            foreach (var item in PlanChoiceList.ReadEach(planSetupsInScope, plan =>
                plan.Course.Id.ToUpper().Contains("VERI") || plan.Id.ToUpper().Contains("PD") || !plan.IsDoseValid
                    ? null : new PlanningItemViewModel(plan), out unreadablePlans))
                result.Add(item);
            foreach (var item in PlanChoiceList.ReadEach(planSumsInScope, sum =>
                sum.Dose == null ? null : new PlanningItemViewModel(sum), out unreadableSums))
                result.Add(item);
            result.UnreadableCount = unreadablePlans + unreadableSums;
            return result;
        }
    }
}
