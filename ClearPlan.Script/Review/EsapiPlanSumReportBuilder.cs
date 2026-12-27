using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using ClearPlan.Core.Collision;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Presentation.ViewModels;
using ClearPlan.Presentation.Views;
using ClearPlan.Helpers;
using ClearPlan.Reporting;
using VMS.TPS.Common.Model.API;

namespace ClearPlan.Review
{
    public sealed class PlanSumChapter
    {
        public string Label { get; set; }
        /// <summary>Null when the plan could not be read; the report then shows the chapter as unavailable.</summary>
        public ReviewSnapshot Snapshot { get; set; }
    }

    public sealed class PreparedPlanSumReport
    {
        public PlanSumScope Scope { get; set; }
        public List<PlanSumChapter> Chapters { get; set; } = new List<PlanSumChapter>();

        public void ApplyTo(ReviewReportDocument sum, Action<ReviewReportDocument> applyOptions)
        {
            var documents = new List<ReviewReportDocument>();
            foreach (var chapter in Chapters)
            {
                if (chapter.Snapshot == null) { documents.Add(PlanSumReportComposer.UnavailableChapter(sum, chapter.Label)); continue; }
                var document = new ReviewSnapshotReportMapper().Map(chapter.Snapshot);
                document.LanguageCode = sum.LanguageCode;
                document.PatientDisplayLabel = sum.PatientDisplayLabel;
                if (applyOptions != null) applyOptions(document);
                documents.Add(document);
            }
            PlanSumReportComposer.Compose(sum, documents, Scope);
        }
    }

    /// <summary>
    /// Builds one read-only chapter snapshot per plan of a sum, strictly one after the other on the owning
    /// ESAPI thread. Each plan gets its own adapter, so the active sum, its goals and its view stay untouched.
    /// </summary>
    public static class EsapiPlanSumReportBuilder
    {
        private static readonly TimeSpan PlanBudget = TimeSpan.FromMinutes(3);
        private static readonly TimeSpan CollisionBudget = TimeSpan.FromSeconds(40);

        public static async Task<PreparedPlanSumReport> BuildAsync(MainViewModel source, PlanSum sum, ClearPlanSettings settings,
            bool includeFieldImages, CancellationToken cancellation, Func<bool> isCurrent, Action<int, int> progress = null)
        {
            if (source == null) throw new ArgumentNullException("source");
            if (sum == null) throw new ArgumentNullException("sum");
            var result = new PreparedPlanSumReport { Scope = EsapiPlanSumReader.ReadScope(sum) };
            var profiles = await OptionalAsync(() => NativeMlcProfileFileSource.LoadAsync(settings.ResolvePath(settings.Paths.MlcGeometryProfilesJsonPath), cancellation), cancellation);
            var rates = await OptionalAsync(() => DoseRateProfileFileSource.LoadAsync(Resolve(settings, settings.Paths.DoseRateProfilesJsonPath), cancellation), cancellation);
            RequireCurrent(cancellation, isCurrent);
            var plans = EsapiPlanSumReader.OrderedPlans(sum);
            for (int index = 0; index < plans.Count; index++)
            {
                if (progress != null) progress(index + 1, plans.Count);
                var chapter = new PlanSumChapter { Label = ClinicalReviewValueMapper.SanitizeClinicalLabel(plans[index].Id, "Plan " + (index + 1)) };
                using (var bounded = CancellationTokenSource.CreateLinkedTokenSource(cancellation))
                {
                    bounded.CancelAfter(PlanBudget);
                    try { chapter.Snapshot = await BuildPlanAsync(source, plans[index], settings, profiles, rates, includeFieldImages, !result.Scope.SummedGoalsApplicable, bounded.Token, isCurrent); }
                    catch (Exception)
                    {
                        // A replaced plan context or an explicit cancellation stops the report. Any other failure
                        // concerns this plan only and must stay visible as an unavailable chapter.
                        RequireCurrent(cancellation, isCurrent);
                    }
                }
                result.Chapters.Add(chapter);
            }
            return result;
        }

        private static async Task<ReviewSnapshot> BuildPlanAsync(MainViewModel source, PlanSetup plan, ClearPlanSettings settings,
            NativeMlcProfileCatalog profiles, DoseRateEstimationProfileCatalog rates, bool includeFieldImages, bool withDose,
            CancellationToken cancellation, Func<bool> isCurrent)
        {
            var item = (source.PlanningItemList ?? new ObservableCollection<PlanningItemViewModel>())
                .FirstOrDefault(row => row != null && row.PlanningItemObject is PlanSetup && row.PlanningItemUID == plan.UID) ?? new PlanningItemViewModel(plan);
            var planSource = new MainViewModel(source.User, source.Patient, source.ScriptVersion,
                new ObservableCollection<PlanningItemViewModel> { item }, item, plan);
            planSource.PqmSummaries = new ObservableCollection<PQMSummaryViewModel>();
            if (withDose && planSource.ActiveConstraintPath != null && planSource.ConstraintCatalogStatus != null && planSource.ConstraintCatalogStatus.IsUsable)
                planSource.GetPQMSummaries(planSource.ActiveConstraintPath, item, source.Patient);
            planSource.ApplyDefaultDvhSelections();
            var snapshot = new EsapiReviewSnapshotBuilder().Build(planSource, settings);
            if (withDose && planSource.ConstraintSelectionRequiresConfirmation)
                snapshot.PlanCheckRows.Insert(0, new ReviewCheckRow { CheckCode = "constraint-selection-unconfirmed", Category = "PQM",
                    Status = ReviewStatusCodes.Variation, Severity = ReviewSeverityCodes.Warning, Unit = ReviewUnitCodes.Text,
                    Message = PlanSumScope.UnconfirmedGoalTableMessage });
            var builder = new EsapiPlanAnalysisBuilder(profiles, rates);
            var analysis = builder.Build(plan);
            if (analysis.Beams.Any(beam => beam.ControlPoints.Any(point => point.Aperture != null)))
                analysis = await builder.EnrichTargetProjectionsAsync(plan, analysis, cancellation);
            RequireCurrent(cancellation, isCurrent);
            EsapiBevBuilder.CaptureCollimatorCalibration(plan, analysis);
            if (includeFieldImages && plan.IsDoseValid)
                analysis = await new EsapiBevBuilder().BuildStartsAsync(plan, analysis, cancellation);
            RequireCurrent(cancellation, isCurrent);
            snapshot.PlanAnalysis = analysis;
            if (withDose) snapshot.PlanImages = await EsapiPlanImageBuilder.BuildAsync(plan, snapshot.ActivePlanKey, cancellation, isCurrent);
            await AddCollisionAsync(plan, snapshot, settings, cancellation, isCurrent);
            if (!ReviewSnapshotValidator.Validate(snapshot).IsValid) throw new InvalidOperationException("Plan chapter validation failed.");
            return snapshot;
        }

        private static async Task AddCollisionAsync(PlanSetup plan, ReviewSnapshot snapshot, ClearPlanSettings settings, CancellationToken cancellation, Func<bool> isCurrent)
        {
            using (var bounded = CancellationTokenSource.CreateLinkedTokenSource(cancellation))
            {
                bounded.CancelAfter(CollisionBudget);
                try
                {
                    var profiles = await OptionalAsync(() => CollisionProfileFileSource.LoadAsync(Resolve(settings, settings.Paths.CollisionProfilesJsonPath), bounded.Token), bounded.Token);
                    var models = await OptionalAsync(() => CollisionProfileFileSource.LoadSourceModelsAsync(Resolve(settings, settings.Paths.SourceCollisionModelsJsonPath), bounded.Token), bounded.Token);
                    RequireCurrent(bounded.Token, isCurrent);
                    // Zero pitch/roll is an operator statement per plan; a report never makes it.
                    var scene = EsapiCollisionBuilder.Capture(plan, snapshot.ActivePlanKey, profiles, false, bounded.Token);
                    var evaluation = await Task.Run(() => {
                        SourceCollisionSceneAdapter.Attach(scene, models, bounded.Token);
                        return new { Result = CollisionEvaluator.Evaluate(scene, bounded.Token), Sweep = CollisionSweep.Evaluate(scene, bounded.Token) };
                    }, bounded.Token);
                    RequireCurrent(bounded.Token, isCurrent);
                    var model = new CollisionViewModel(snapshot);
                    model.SetScene(scene, evaluation.Result, evaluation.Sweep);
                    model.IncludeInReport = true;
                    if (model.WorstPoseCommand.CanExecute(null)) model.WorstPoseCommand.Execute(null);
                    CollisionView.CaptureReportSweep(model);
                }
                catch (Exception)
                {
                    RequireCurrent(cancellation, isCurrent);
                    snapshot.CollisionPreviewPng = null; snapshot.CollisionBeams = null;
                }
                if (snapshot.CollisionPreviewPng == null && (snapshot.CollisionBeams == null || snapshot.CollisionBeams.Count == 0))
                    snapshot.PlanCheckRows.Add(new ReviewCheckRow { CheckCode = "collision-unavailable", Category = "Collision",
                        Status = ReviewStatusCodes.NotEvaluated, Severity = ReviewSeverityCodes.Warning, Unit = ReviewUnitCodes.Text,
                        Message = PlanSumScope.CollisionUnavailableMessage });
            }
        }

        private static string Resolve(ClearPlanSettings settings, string path)
        {
            return string.IsNullOrWhiteSpace(path) ? null : settings.ResolvePath(path);
        }

        private static async Task<T> OptionalAsync<T>(Func<Task<T>> load, CancellationToken cancellation) where T : class
        {
            try { return await load(); }
            catch (Exception) { cancellation.ThrowIfCancellationRequested(); return null; }
        }

        private static void RequireCurrent(CancellationToken cancellation, Func<bool> isCurrent)
        {
            cancellation.ThrowIfCancellationRequested();
            if (isCurrent != null && !isCurrent()) throw new OperationCanceledException("The plan context was replaced.");
        }
    }
}
