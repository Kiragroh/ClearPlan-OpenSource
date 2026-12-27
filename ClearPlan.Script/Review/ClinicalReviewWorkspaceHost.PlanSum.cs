using System;
using System.Threading;
using System.Threading.Tasks;
using ClearPlan.Core.Review;
using VMS.TPS.Common.Model.API;

namespace ClearPlan.Review
{
    internal sealed partial class ClinicalReviewWorkspaceHost
    {
        private PreparedPlanSumReport preparedPlanSum;
        private ReviewSnapshot preparedPlanSumSnapshot;
        private bool preparedPlanSumImages;

        internal bool ActiveItemIsPlanSum { get { return !IsSyntheticDemo && source.ActivePlanningItem != null && source.ActivePlanningItem.PlanningItemObject is PlanSum; } }

        /// <summary>Chapters of the active plan sum; null for a single plan. Reused until the snapshot changes.</summary>
        internal async Task<PreparedPlanSumReport> PreparePlanSumAsync(ReviewSnapshot snapshot, bool includeFieldImages)
        {
            if (!ActiveItemIsPlanSum) return null;
            var cached = PreparedPlanSum(snapshot);
            if (cached != null && (preparedPlanSumImages || !includeFieldImages)) return cached;
            var pendingImages = imageCapture;
            if (pendingImages != null && !pendingImages.IsCompleted) await pendingImages;
            if (analysisCancellation != null || !CanExportCurrentSnapshot(snapshot))
                throw new InvalidOperationException("Current plan analysis is busy or stale.");
            var sum = (PlanSum)source.ActivePlanningItem.PlanningItemObject;
            analysisCancellation = new CancellationTokenSource();
            view.IsEnabled = false;
            try
            {
                await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);
                var result = await EsapiPlanSumReportBuilder.BuildAsync(source, sum, settingsProvider(), includeFieldImages, analysisCancellation.Token,
                    () => CanExportCurrentSnapshot(snapshot), (index, count) => owner.ShowAnalysisStatus(
                        ClearPlan.Core.Localization.ReviewLanguage.Label("Report: Kapitel für Plan " + index + " von " + count + " wird gelesen …", "Report: reading the chapter of plan " + index + " of " + count + " …"), MainView.AnalysisStatusSeverity.Info));
                preparedPlanSum = result; preparedPlanSumSnapshot = snapshot; preparedPlanSumImages = includeFieldImages;
                return result;
            }
            finally { analysisCancellation.Dispose(); analysisCancellation = null; if (!disposed) view.IsEnabled = true; }
        }

        internal PreparedPlanSumReport PreparedPlanSum(ReviewSnapshot snapshot)
        {
            return ReferenceEquals(preparedPlanSumSnapshot, snapshot) ? preparedPlanSum : null;
        }
    }
}
