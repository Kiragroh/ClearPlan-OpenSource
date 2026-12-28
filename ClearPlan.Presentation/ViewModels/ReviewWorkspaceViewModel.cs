using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Windows.Input;
using System.Windows.Data;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Simulation;
using ClearPlan.Presentation.Plot;
using OxyPlot;

namespace ClearPlan.Presentation.ViewModels
{
    public sealed class ReviewWorkspaceViewModel : INotifyPropertyChanged
    {
        private string dvhFilterText;
        private bool showSelectedDvhOnly;
        private bool updatingDvhSelections;
        private bool hideUnmatched = true;
        private bool includeBeamEyeViews = true;
        private bool includeSetupFields = true;
        private bool ariaEnabled, ariaBusy;
        private string ariaStatus = "ARIA-Upload ist nicht eingerichtet. Pfad unter Einstellungen hinterlegen.";
        private readonly Dictionary<string, bool> structureVisibility = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);

        public ReviewWorkspaceViewModel(ReviewSnapshot snapshot)
        {
            if (snapshot == null)
            {
                throw new ArgumentNullException("snapshot");
            }

            IsSynthetic = snapshot.Synthetic;
            ModeBadgeText = snapshot.Synthetic
                ? "SYNTHETIC DEMONSTRATION"
                : "CLINICAL READ-ONLY";
            ModeBadgeDescription = snapshot.Synthetic
                ? "NOT FOR CLINICAL USE"
                : "READ-ONLY PLAN REVIEW";
            ScenarioTitle = ReviewDisplayText.ValueOrDash(
                snapshot.ScenarioTitle);
            ScenarioDescription = ReviewDisplayText.ValueOrDash(
                snapshot.ScenarioDescription);
            ProvenanceText = ReviewDisplayText.ValueOrDash(
                snapshot.ProvenanceText);
            PatientDisplayLabel = ReviewDisplayText.ValueOrDash(
                snapshot.PatientDisplayLabel);
            PlanDisplayLabel = ReviewDisplayText.ValueOrDash(
                snapshot.PlanDisplayLabel);
            ActivePlanKey = snapshot.ActivePlanKey;
            // Scenario identity selects the mathematical phantom, never machine-name inference.
            Func<ReviewBeamAnalysis, ReviewControlPointSample, BeamEyeViewImage> syntheticDrrProvider = null;
            if (snapshot.Synthetic && SyntheticPublicationScenarioFactory.ScenarioIds.Contains(snapshot.ScenarioId, StringComparer.Ordinal))
                syntheticDrrProvider = SyntheticPublicationScenarioFactory.CreateDrr;
            if (snapshot.Synthetic && snapshot.ScenarioId == SyntheticGoalSourceScenario.Id) syntheticDrrProvider = SyntheticThoraxPhantom.CreateDrr;
            if (snapshot.Synthetic && snapshot.ScenarioId == ClearPlan.Core.Simulation.SandboxSnapshotFile.ScenarioIdValue)
                syntheticDrrProvider = (beam, cp) => new BeamEyeViewImage
                {
                    SourceStatus = "unavailable", Synthetic = true,
                    UnavailableReason = "Sandbox: DRR nur am Feldstart gespeichert.",
                    ControlPointIndex = cp.Index, GantryAngleDegrees = cp.GantryAngleDegrees,
                    CollimatorAngleDegrees = cp.CollimatorAngleDegrees, PatientSupportAngleDegrees = cp.PatientSupportAngleDegrees
                };
            Analysis = new PlanAnalysisViewModel(snapshot.PlanAnalysis, snapshot.Synthetic, syntheticDrrProvider);
            Analysis.CapturedProjectionsOnly = snapshot.Synthetic && snapshot.ScenarioId == ClearPlan.Core.Simulation.SandboxSnapshotFile.ScenarioIdValue;
            // Use each explicitly mapped planning target once, in goal-table order.
            // Automatic coverage rows can also describe optimization helpers.
            var mappedTargets = (snapshot.PqmRows ?? new List<ReviewPqmRow>()).Where(row =>
                    row != null && !string.Equals(row.TemplateCode, "target-d98-rx", StringComparison.OrdinalIgnoreCase)
                    && !string.IsNullOrWhiteSpace(row.ResolvedStructureId))
                .Select(row => row.ResolvedStructureId).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            var projected = new HashSet<string>(Analysis.Beams.Where(b => b != null && b.ControlPoints != null)
                .SelectMany(b => b.ControlPoints.Take(1)).Where(p => p != null && p.DisplayTargets != null)
                .SelectMany(p => p.DisplayTargets).Where(t => t != null).Select(t => t.Id), StringComparer.OrdinalIgnoreCase);
            Analysis.BevTargetIds = mappedTargets.Where(id => projected.Contains(id) ||
                DvhSelectionPolicy.ClassifyTarget(id, null) == "PTV").ToArray();
            if (Analysis.BevTargetIds.Length == 0) Analysis.BevTargetIds = null;
            Collision = new CollisionViewModel(snapshot);
            Collision.ReloadRequested += (sender, args) => Raise(CollisionRequested, "collision", null);
            PlanImages = new PlanImagesViewModel(snapshot.Synthetic && (snapshot.PlanImages == null || snapshot.PlanImages.Count == 0)
                ? ClearPlan.Core.Simulation.SyntheticPlanImageFactory.Create(snapshot.ActivePlanKey) : snapshot.PlanImages, snapshot.ActivePlanKey);
            PlanImages.ReloadRequested += (sender, args) => Raise(PlanImagesRequested, "plan-images", null);
            PlanImages.StructureVisibilityChanged += (sender, args) => SetStructureVisibility(args.StructureId, args.IsVisible);
            PlanImages.SetIsodoseConfiguration(snapshot.IsodoseDisplay ?? IsodoseDisplayConfiguration.CreateDefault(), snapshot.IsodoseDisplayMessage, true);
            PlanImages.IsodosesChanged += (sender, args) => snapshot.IsodoseDisplay = PlanImages.IsodoseConfiguration;
            PlanImages.IsodoseDefaultsRequested += (sender, args) => OpenSettingsCommand.Execute(null);
            Comparison = new PlanComparisonViewModel(snapshot);

            Sources = new ObservableCollection<ReviewSourceStatusViewModel>(
                (snapshot.Sources ?? new List<ReviewSourceStatus>())
                    .Select(row => new ReviewSourceStatusViewModel(row)));
            Plans = new ObservableCollection<ReviewPlanRowViewModel>(
                (snapshot.Plans ?? new List<ReviewPlanRow>())
                    .Select(row => new ReviewPlanRowViewModel(row)));
            // Same order as the report: Eclipse Clinical Goals, configured goals, default rule; each by priority.
            PqmRows = new ObservableCollection<ReviewPqmRowViewModel>(
                ReviewGoalPresentation.Order(snapshot.PqmRows ?? new List<ReviewPqmRow>())
                    .Select(row => new ReviewPqmRowViewModel(row)));
            VisiblePqmRows = CollectionViewSource.GetDefaultView(PqmRows);
            Func<ReviewPqmRowViewModel, bool> listed = row => !HideUnmatched || !string.IsNullOrWhiteSpace(row.ResolvedStructureId);
            var goalPlan = (snapshot.Plans ?? new List<ReviewPlanRow>()).FirstOrDefault(row => row != null && row.PlanKey == snapshot.ActivePlanKey);
            HasGoalsToSupplement = new PrescriptionSupplementViewModel(snapshot.PqmRows, null).HasLines;
            var eclipseGoalSource = (snapshot.Sources ?? new List<ReviewSourceStatus>()).FirstOrDefault(item => item != null && item.StableId == "source-eclipse-goals");
            EclipseGoalText = eclipseGoalSource == null || PqmRows.Any(row => row.SourceKind == ReviewGoalPresentation.EclipseKind) ? null : ReviewGoalPresentation.NoEclipseGoals(eclipseGoalSource.Status);
            Goals = new GoalSelectionViewModel(PqmRows, goalPlan == null ? null : goalPlan.TotalDoseGy, listed, OnGoalSelectionChanged);
            VisiblePqmRows.Filter = row => listed((ReviewPqmRowViewModel)row) && ((ReviewPqmRowViewModel)row).IsTaken;
            CouchShift = new CouchShiftViewModel(snapshot.TreatmentSetup);
            PlanCheckRows =
                new ObservableCollection<ReviewCheckRowViewModel>(
                    (snapshot.PlanCheckRows ?? new List<ReviewCheckRow>()).Where(row => !PlanWarnings.Is(row.Category))
                        .Select(row => new ReviewCheckRowViewModel(row)));
            FieldRows = new ObservableCollection<ReviewFieldRowViewModel>(
                (snapshot.FieldRows ?? new List<ReviewFieldRow>())
                    .Select(row => new ReviewFieldRowViewModel(row)));
            WarningRows = new ObservableCollection<ReviewCheckRowViewModel>((snapshot.PlanCheckRows ?? new List<ReviewCheckRow>())
                .Where(row => PlanWarnings.Is(row.Category)).OrderBy(row => ReviewGrade.Rank(row.Status, row.Severity)).Select(row => new ReviewCheckRowViewModel(row)));
            var warningSource = (snapshot.Sources ?? new List<ReviewSourceStatus>()).FirstOrDefault(row => row != null && row.StableId == PlanWarnings.SourceStableId);
            string warningState = PlanWarnings.StateText(WarningRows.Count, warningSource == null ? null : warningSource.Status);
            WarningSourceText = ReviewLanguage.Label("Meldungen, die Eclipse beim Berechnen und Optimieren gespeichert hat, im Wortlaut.", "Messages Eclipse stored during calculation and optimization, quoted.") +
                (warningSource == null && WarningRows.Count == 0 ? ReviewLanguage.Label(" Für diesen Plan nicht gelesen.", " Not read for this plan.") : warningState == null ? string.Empty : " " + warningState);
            WarningNavCount = WarningRows.Count.ToString(CultureInfo.InvariantCulture);
            StructureMappings =
                new ObservableCollection<ReviewStructureMappingViewModel>(
                    (snapshot.StructureMappings ??
                     new List<ReviewStructureMapping>())
                        .Select(
                            row =>
                                new ReviewStructureMappingViewModel(row)));
            VisibleStructureMappings = new ListCollectionView(StructureMappings);
            VisibleStructureMappings.Filter = row => !HideUnmatched || !string.IsNullOrWhiteSpace(((ReviewStructureMappingViewModel)row).SelectedStructureId);
            DvhSeries =
                new ObservableCollection<ReviewDvhSeriesViewModel>(
                    (snapshot.DvhSeries ?? new List<ReviewDvhSeries>())
                        .Select(row => new ReviewDvhSeriesViewModel(row, snapshot.Synthetic)));

            dvhFilterText = string.Empty;
            FilteredDvhSeries =
                CollectionViewSource.GetDefaultView(DvhSeries);
            FilteredDvhSeries.Filter = FilterDvhSeries;
            // Separate view for the DVH statistics table: shown structures only.
            SelectedDvhSeries = new ListCollectionView(DvhSeries);
            SelectedDvhSeries.Filter = row => ((ReviewDvhSeriesViewModel)row).IsSelected;

            goalStructures = StructuresWithGoal(ActivePqmRows());
            foreach (ReviewDvhSeriesViewModel series in DvhSeries)
            {
                series.PropertyChanged += OnDvhSeriesPropertyChanged;
                structureVisibility[series.StructureId] = series.IsSelected;
            }
            PlanImages.SetStructureVisibilities(structureVisibility);

            OverviewPlotModel = ReviewPlotFactory.Create(DvhSeries);
            DetailPlotModel = ReviewPlotFactory.Create(DvhSeries);
            // Native checkbox legends remain visible and keyboard-operable even when a curve is hidden.
            OverviewPlotModel.IsLegendVisible = false;
            DetailPlotModel.IsLegendVisible = false;
            OverviewPlotController = ReviewPlotFactory.CreateHoverController();
            DetailPlotController = ReviewPlotFactory.CreateHoverController();

            SourceStatusSummary = BuildSourceStatusSummary(Sources);
            PqmSummary = BuildStatusSummary(ActivePqmRows().Select(row => row.StatusCode));
            PlanCheckSummary = BuildStatusSummary(
                PlanCheckRows.Select(row => row.StatusCode));
            if (snapshot.DisabledCheckCount > 0) PlanCheckSummary += " · " + snapshot.DisabledCheckCount + " Befunde gemäß Einstellungen nicht einbezogen";
            FieldSummary = string.Format(
                CultureInfo.InvariantCulture,
                "{0}/{1} IDs korrekt · {2}/{3} Namen korrekt",
                FieldRows.Count(row => row.IdStatusCode == ReviewStatusCodes.Pass),
                FieldRows.Count,
                FieldRows.Count(
                    row => row.NameStatusCode == ReviewStatusCodes.Pass),
                FieldRows.Count);

            // Display-only counters for the navigation rail and overview tiles.
            // They count the same rows as the summaries above and change no result.
            PqmNavCount = BuildNavCount(ActivePqmRows().Select(row => row.StatusCode));
            PlanCheckNavCount = BuildNavCount(
                PlanCheckRows.Select(row => row.StatusCode));
            FieldNavCount = string.Format(
                CultureInfo.InvariantCulture,
                "{0}/{1}",
                FieldRows.Count(row =>
                    row.IdStatusCode == ReviewStatusCodes.Pass &&
                    row.NameStatusCode == ReviewStatusCodes.Pass),
                FieldRows.Count);
            IList<string> reviewStatuses = ActivePqmRows().Select(row => row.StatusCode)
                .Concat(PlanCheckRows.Concat(WarningRows).Select(row => row.StatusCode))
                .ToList();
            ReviewHintCount = reviewStatuses.Count(
                value => value == ReviewStatusCodes.Variation ||
                         value == ReviewStatusCodes.Info);
            ReviewFailCount = reviewStatuses.Count(
                value => value == ReviewStatusCodes.Fail);

            ReportCommand = new RelayCommand(
                parameter => Raise(
                    ReportRequested,
                    ReviewWorkspaceActionCodes.Report,
                    parameter));
            HtmlReportCommand = new RelayCommand(
                parameter => Raise(HtmlReportRequested, ReviewWorkspaceActionCodes.HtmlReport, parameter));
            AriaUploadCommand = new RelayCommand(parameter => {
                if(CanUploadToAria) Raise(AriaUploadRequested,ReviewWorkspaceActionCodes.AriaUpload,parameter);
            }, parameter => CanUploadToAria);
            OpenPlanCommand = new RelayCommand(
                parameter => Raise(
                    OpenPlanRequested,
                    ReviewWorkspaceActionCodes.OpenPlan,
                    parameter));
            SelectComparisonPlanCommand = new RelayCommand(parameter => Raise(ComparisonPlanRequested, "select-comparison-plan", parameter),
                parameter => parameter is ReviewPlanRowViewModel && !Comparison.IsLoading);
            ResetDvhCommand = new RelayCommand(
                parameter => Raise(
                    DvhResetRequested,
                    ReviewWorkspaceActionCodes.ResetDvh,
                    parameter));
            ExportDvhCommand = new RelayCommand(
                parameter => Raise(
                    DvhExportRequested,
                    ReviewWorkspaceActionCodes.ExportDvh,
                    parameter));
            SelectAllDvhCommand = new RelayCommand(
                parameter => SetAllDvhSelections(true));
            ClearDvhSelectionCommand = new RelayCommand(
                parameter => SetAllDvhSelections(false));
            NavigateCommand = new RelayCommand(
                parameter => Raise(
                    NavigationRequested,
                    ReviewWorkspaceActionCodes.Navigate,
                    parameter));
            ApplyStructureMappingCommand = new RelayCommand(
                parameter => Raise(
                    StructureMappingRequested,
                    ReviewWorkspaceActionCodes.ApplyStructureMapping,
                    parameter));
            SelectConstraintTableCommand = new RelayCommand(
                parameter => Raise(
                    ConstraintTableRequested,
                    ReviewWorkspaceActionCodes.SelectConstraintTable,
                    parameter));
            SupplementGoalsCommand = new RelayCommand(parameter => Raise(SupplementGoalsRequested, ReviewWorkspaceActionCodes.SupplementGoals, parameter), parameter => HasGoalsToSupplement);
            OpenSettingsCommand = new RelayCommand(
                parameter => Raise(
                    SettingsRequested,
                    ReviewWorkspaceActionCodes.OpenSettings,
                    parameter));
            SelectScenarioCommand = new RelayCommand(
                parameter => Raise(
                    ScenarioSelectionRequested,
                    ReviewWorkspaceActionCodes.SelectScenario,
                    parameter));
            Analysis.ImportPlanDataCommand = new RelayCommand(
                parameter => Raise(ImportPlanDataRequested, "import-plan-data", parameter),
                parameter => !IsSynthetic);
            Analysis.CalculateTargetCommand = new RelayCommand(
                parameter => Raise(CalculateTargetRequested, "calculate-target", Analysis.SelectedTargetStructureId),
                parameter => !IsSynthetic && !string.IsNullOrWhiteSpace(Analysis.SelectedTargetStructureId));
            if (!IsSynthetic)
                Analysis.GenerateDrrCommand = new RelayCommand(
                    parameter => Raise(GenerateDrrRequested, "generate-drr", parameter),
                    parameter => Analysis.SelectedControlPoint != null);
        }

        public event EventHandler<ReviewWorkspaceActionEventArgs>
            ReportRequested;
        public event EventHandler<ReviewWorkspaceActionEventArgs> HtmlReportRequested;
        public event EventHandler<ReviewWorkspaceActionEventArgs> AriaUploadRequested;

        public event EventHandler<ReviewWorkspaceActionEventArgs>
            OpenPlanRequested;

        public event EventHandler<ReviewWorkspaceActionEventArgs>
            DvhResetRequested;

        public event EventHandler<ReviewWorkspaceActionEventArgs>
            DvhExportRequested;

        public event EventHandler<ReviewWorkspaceActionEventArgs>
            NavigationRequested;

        public event EventHandler<ReviewWorkspaceActionEventArgs>
            StructureMappingRequested;

        public event EventHandler<ReviewWorkspaceActionEventArgs>
            ConstraintTableRequested;

        public event EventHandler<ReviewWorkspaceActionEventArgs> SupplementGoalsRequested;

        public event EventHandler<ReviewWorkspaceActionEventArgs>
            SettingsRequested;

        public event EventHandler<ReviewWorkspaceActionEventArgs>
            ScenarioSelectionRequested;

        public event PropertyChangedEventHandler PropertyChanged;

        public event EventHandler<ReviewWorkspaceActionEventArgs> ImportPlanDataRequested;
        public event EventHandler<ReviewWorkspaceActionEventArgs> CalculateTargetRequested;
        public event EventHandler<ReviewWorkspaceActionEventArgs> GenerateDrrRequested;
        public event EventHandler<ReviewWorkspaceActionEventArgs> PlanImagesRequested;
        public event EventHandler<ReviewWorkspaceActionEventArgs> CollisionRequested;
        public event EventHandler<ReviewWorkspaceActionEventArgs> ComparisonPlanRequested;

        public ObservableCollection<ReviewCheckRowViewModel> WarningRows { get; private set; }
        public string WarningSourceText { get; private set; }
        public string WarningNavCount { get; private set; }
        public bool IsSynthetic { get; private set; }

        public string ModeBadgeText { get; private set; }

        public string ModeBadgeDescription { get; private set; }

        public string ScenarioTitle { get; private set; }

        public string ScenarioDescription { get; private set; }

        public string ProvenanceText { get; private set; }

        public string PatientDisplayLabel { get; private set; }

        public string PlanDisplayLabel { get; private set; }

        public string ActivePlanKey { get; private set; }

        public PlanAnalysisViewModel Analysis { get; private set; }
        /// <summary>Draws the open pictures again, for example after colors or frames were changed in the settings.</summary>
        public void RedrawImages() { PlanImages.Redraw(); Analysis.RedrawBev(); }
        public PlanImagesViewModel PlanImages { get; private set; }
        public CollisionViewModel Collision { get; private set; }

        public PlanComparisonViewModel Comparison { get; private set; }

        public string SourceStatusSummary { get; private set; }

        public string PqmSummary { get; private set; }

        public string PlanCheckSummary { get; private set; }

        public string FieldSummary { get; private set; }

        public string PqmNavCount { get; private set; }

        public string PlanCheckNavCount { get; private set; }

        public string FieldNavCount { get; private set; }

        public int ReviewHintCount { get; private set; }

        public int ReviewFailCount { get; private set; }

        public ObservableCollection<ReviewSourceStatusViewModel> Sources
        {
            get;
            private set;
        }

        public ObservableCollection<ReviewPlanRowViewModel> Plans
        {
            get;
            private set;
        }

        public ObservableCollection<ReviewPqmRowViewModel> PqmRows
        {
            get;
            private set;
        }

        public ObservableCollection<ReviewCheckRowViewModel> PlanCheckRows
        {
            get;
            private set;
        }

        public ObservableCollection<ReviewFieldRowViewModel> FieldRows
        {
            get;
            private set;
        }

        public ObservableCollection<ReviewStructureMappingViewModel>
            StructureMappings
        {
            get;
            private set;
        }

        public ObservableCollection<ReviewDvhSeriesViewModel> DvhSeries
        {
            get;
            private set;
        }

        public ICollectionView FilteredDvhSeries { get; private set; }

        public ICollectionView SelectedDvhSeries { get; private set; }

        public string DvhFilterText
        {
            get { return dvhFilterText; }
            set
            {
                string normalizedValue = value ?? string.Empty;
                if (string.Equals(
                    dvhFilterText,
                    normalizedValue,
                    StringComparison.Ordinal))
                {
                    return;
                }

                dvhFilterText = normalizedValue;
                OnPropertyChanged("DvhFilterText");
                FilteredDvhSeries.Refresh();
            }
        }

        public bool ShowSelectedDvhOnly
        {
            get { return showSelectedDvhOnly; }
            set
            {
                if (showSelectedDvhOnly == value)
                {
                    return;
                }

                showSelectedDvhOnly = value;
                OnPropertyChanged("ShowSelectedDvhOnly");
                FilteredDvhSeries.Refresh();
            }
        }

        public PlotModel OverviewPlotModel { get; private set; }

        public PlotModel DetailPlotModel { get; private set; }

        public PlotController OverviewPlotController { get; private set; }

        public PlotController DetailPlotController { get; private set; }

        public ICommand ReportCommand { get; private set; }
        public ICommand HtmlReportCommand { get; private set; }
        public ICommand AriaUploadCommand { get; private set; }
        public bool CanUploadToAria { get { return ariaEnabled && !ariaBusy && !IsSynthetic; } }
        public string AriaUploadText { get { return ariaBusy ? "ARIA · läuft …" : "An ARIA senden"; } }
        public string AriaUploadStatus { get { return IsSynthetic ? "Synthetische Daten werden nicht in klinische Patientenakten hochgeladen." : ariaStatus; } }
        public void SetAriaUploadAvailability(bool enabled,bool busy,string message)
        {
            ariaEnabled=enabled; ariaBusy=busy; ariaStatus=message ?? string.Empty;
            OnPropertyChanged("CanUploadToAria"); OnPropertyChanged("AriaUploadText"); OnPropertyChanged("AriaUploadStatus");
            CommandManager.InvalidateRequerySuggested();
        }

        public ICommand OpenPlanCommand { get; private set; }
        public ICommand SelectComparisonPlanCommand { get; private set; }
        public ICollectionView VisiblePqmRows { get; private set; }
        public ICollectionView VisibleStructureMappings { get; private set; }
        public bool HideUnmatched
        {
            get { return hideUnmatched; }
            set { if (hideUnmatched == value) return; hideUnmatched = value;
                VisiblePqmRows.Refresh(); Goals.Refresh(); VisibleStructureMappings.Refresh();
                OnPropertyChanged("HideUnmatched"); OnPropertyChanged("PqmVisibilityText"); }
        }
        public bool IncludeBeamEyeViews
        {
            get { return includeBeamEyeViews; }
            set { includeBeamEyeViews = value; OnPropertyChanged("IncludeBeamEyeViews"); }
        }
        /// <summary>Report page with the stored setup images.</summary>
        public bool IncludeSetupFields
        {
            get { return includeSetupFields; }
            set { includeSetupFields = value; OnPropertyChanged("IncludeSetupFields"); }
        }
        /// <summary>Goal sources and single goals taken or ignored for this plan.</summary>
        public GoalSelectionViewModel Goals { get; private set; }
        public CouchShiftViewModel CouchShift { get; private set; }
        /// <summary>True when the plan has Eclipse Clinical Goals; configured (RefDB) goals then only show when switched on.</summary>
        public bool HasEclipseGoals { get { return Goals.HasEclipseGoals; } }

        /// <summary>Show configured (RefDB) goals next to Eclipse Clinical Goals, in the GUI and the report.</summary>
        public bool IncludeConfiguredGoals
        {
            get { return Goals.Selection.Source(ReviewGoalPresentation.ConfiguredKind) == true; }
            set { if (IncludeConfiguredGoals != value) Goals.SetSource(ReviewGoalPresentation.ConfiguredKind, value ? true : (bool?)null); }
        }

        /// <summary>Every report page wide; otherwise text pages upright and image pages wide.</summary>
        public bool ReportLandscape
        {
            get { return ClearPlan.Core.Settings.DisplayPreferences.Current.ReportLandscape; }
            set { ClearPlan.Core.Settings.DisplayPreferences.Update(p => p.ReportLandscape = value); OnPropertyChanged("ReportLandscape"); }
        }
        public string ReportPageLayout { get { return ReportLandscape ? "landscape" : "portrait"; } }

        private HashSet<string> goalStructures = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        private void OnGoalSelectionChanged()
        {
            VisiblePqmRows.Refresh();
            UpdateGoalSummaries();
            // A goal that is switched on shows its curve; switching it off never takes a curve away.
            var structures = StructuresWithGoal(ActivePqmRows()); var added = new HashSet<string>(structures.Except(goalStructures, StringComparer.OrdinalIgnoreCase), StringComparer.OrdinalIgnoreCase);
            goalStructures = structures;
            if (added.Count > 0 && DvhSeries != null) SetDvhSelections(series => series.IsSelected || added.Contains(series.StructureId), false);
            OnPropertyChanged("IncludeConfiguredGoals"); OnPropertyChanged("PqmVisibilityText");
        }

        private IEnumerable<ReviewPqmRowViewModel> ActivePqmRows()
        {
            return PqmRows.Where(row => row.IsTaken);
        }

        private void UpdateGoalSummaries()
        {
            PqmSummary = BuildStatusSummary(ActivePqmRows().Select(row => row.StatusCode));
            PqmNavCount = BuildNavCount(ActivePqmRows().Select(row => row.StatusCode));
            var statuses = ActivePqmRows().Select(row => row.StatusCode).Concat(PlanCheckRows.Concat(WarningRows).Select(row => row.StatusCode)).ToList();
            ReviewHintCount = statuses.Count(value => value == ReviewStatusCodes.Variation || value == ReviewStatusCodes.Info);
            ReviewFailCount = statuses.Count(value => value == ReviewStatusCodes.Fail);
            foreach (string name in new[] { "PqmSummary", "PqmNavCount", "ReviewHintCount", "ReviewFailCount" }) OnPropertyChanged(name);
        }

        public string PqmVisibilityText { get { return HideUnmatched ?
            PqmRows.Count(row => string.IsNullOrWhiteSpace(row.ResolvedStructureId)) + " nicht zugeordnete Kriterien ausgeblendet · Zuordnung bleibt unter PQM möglich" : "Alle Kriterien sichtbar"; } }
        public IEnumerable<string> HiddenStructureIds { get { return structureVisibility.Where(pair => !pair.Value).Select(pair => pair.Key).ToArray(); } }

        public void SetStructureVisibility(string structureId, bool visible)
        {
            if (string.IsNullOrWhiteSpace(structureId)) return;
            structureVisibility[structureId] = visible;
            foreach (var row in DvhSeries.Where(item => string.Equals(item.StructureId, structureId, StringComparison.OrdinalIgnoreCase)))
                row.IsSelected = visible;
            PlanImages.SetStructureVisibility(structureId, visible);
        }

        public void RestorePresentationState(ReviewWorkspaceViewModel previous)
        {
            if (previous == null || previous.IsSynthetic != IsSynthetic || previous.ActivePlanKey != ActivePlanKey) return;
            HideUnmatched = previous.HideUnmatched;
            Goals.Restore(previous.Goals.Selection);
            IncludeBeamEyeViews = previous.IncludeBeamEyeViews;
            IncludeSetupFields = previous.IncludeSetupFields;
            foreach (var pair in previous.structureVisibility) SetStructureVisibility(pair.Key, pair.Value);
            PlanImages.ShowStructures = previous.PlanImages.ShowStructures;
            PlanImages.ShowDose = previous.PlanImages.ShowDose;
            PlanImages.FocusIsocenter = previous.PlanImages.FocusIsocenter;
            PlanImages.SetIsodoseConfiguration(previous.PlanImages.IsodoseConfiguration, previous.PlanImages.IsodoseEditorMessage, false);
        }

        public ICommand ResetDvhCommand { get; private set; }

        public ICommand ExportDvhCommand { get; private set; }

        public ICommand SelectAllDvhCommand { get; private set; }

        public ICommand ClearDvhSelectionCommand { get; private set; }

        public ICommand NavigateCommand { get; private set; }

        public ICommand ApplyStructureMappingCommand { get; private set; }

        public ICommand SelectConstraintTableCommand { get; private set; }

        public ICommand OpenSettingsCommand { get; private set; }
        public ICommand SupplementGoalsCommand { get; private set; }
        /// <summary>The prescription holds lines ClearPlan could not assess, or lines already completed by hand.</summary>
        public bool HasGoalsToSupplement { get; private set; }
        public string EclipseGoalText { get; private set; }

        public ICommand SelectScenarioCommand { get; private set; }

        public void ResetDvhSelections()
        {
            SetDvhSelections(series => series.IsInitiallySelected, true);
        }

        /// <summary>After a change of the display settings: only curves whose default changed are ticked or unticked.</summary>
        public void ApplyDvhPreferences()
        {
            var before = DvhSeries.ToDictionary(series => series, series => series.IsInitiallySelected);
            SetDvhSelections(series => { series.ApplyPreferences(); return series.IsInitiallySelected == before[series] ? series.IsSelected : series.IsInitiallySelected; }, false);
        }

        private static HashSet<string> StructuresWithGoal(IEnumerable<ReviewPqmRowViewModel> rows)
        {
            return new HashSet<string>(rows.Where(row => !string.IsNullOrWhiteSpace(row.ResolvedStructureId) && row.SourceKind != ReviewGoalPresentation.DefaultRuleKind)
                .Select(row => row.ResolvedStructureId), StringComparer.OrdinalIgnoreCase);
        }

        public void MarkStructureMappingApplied(
            string stableId,
            string selectedStructureId,
            string message)
        {
            ReviewStructureMappingViewModel mapping =
                StructureMappings.SingleOrDefault(
                    row => string.Equals(
                        row.StableId,
                        stableId,
                        StringComparison.Ordinal));
            if (mapping == null)
            {
                throw new ArgumentException(
                    "The structure mapping is not visible.",
                    "stableId");
            }

            mapping.MarkApplied(
                selectedStructureId,
                message);
        }

        private static string BuildSourceStatusSummary(
            IEnumerable<ReviewSourceStatusViewModel> sources)
        {
            IList<ReviewSourceStatusViewModel> rows = sources.ToList();
            if (rows.Count == 0)
            {
                return "Keine Quellen gemeldet";
            }

            int available = rows.Count(
                row => row.StatusCode == ReviewStatusCodes.Available);
            int fallback = rows.Count(row => row.UsedFallback);
            int unavailable = rows.Count(
                row => row.StatusCode == ReviewStatusCodes.Unavailable);
            return string.Format(
                CultureInfo.InvariantCulture,
                "{0} verfügbar · {1} Fallback · {2} nicht verfügbar",
                available,
                fallback,
                unavailable);
        }

        private static string BuildNavCount(IEnumerable<string> statuses)
        {
            IList<string> values = statuses.ToList();
            return string.Format(
                CultureInfo.InvariantCulture,
                "{0}/{1}",
                values.Count(value => value == ReviewStatusCodes.Pass),
                values.Count);
        }

        private static string BuildStatusSummary(IEnumerable<string> statuses)
        {
            IList<string> values = statuses.ToList();
            int hintCount = values.Count(
                value => value == ReviewStatusCodes.Variation ||
                         value == ReviewStatusCodes.Info);
            return string.Format(
                CultureInfo.InvariantCulture,
                "{0} erfüllt · {1} {2} · {3} nicht erfüllt",
                values.Count(value => value == ReviewStatusCodes.Pass),
                hintCount,
                hintCount == 1 ? "Hinweis" : "Hinweise",
                values.Count(value => value == ReviewStatusCodes.Fail));
        }

        private void OnDvhSeriesPropertyChanged(
            object sender,
            PropertyChangedEventArgs eventArgs)
        {
            if (eventArgs.PropertyName == "IsSelected" && SelectedDvhSeries != null)
            {
                SelectedDvhSeries.Refresh();
            }
            if (eventArgs.PropertyName != "IsSelected" || updatingDvhSelections)
            {
                return;
            }

            ReviewDvhSeriesViewModel series =
                sender as ReviewDvhSeriesViewModel;
            if (series == null)
            {
                return;
            }

            structureVisibility[series.StructureId] = series.IsSelected;
            PlanImages.SetStructureVisibility(series.StructureId, series.IsSelected);

            ReviewPlotFactory.SetSeriesVisibility(
                OverviewPlotModel,
                series.StableId,
                series.IsSelected);
            ReviewPlotFactory.SetSeriesVisibility(
                DetailPlotModel,
                series.StableId,
                series.IsSelected);
            if (ShowSelectedDvhOnly)
            {
                FilteredDvhSeries.Refresh();
            }
        }

        private bool FilterDvhSeries(object item)
        {
            ReviewDvhSeriesViewModel series =
                item as ReviewDvhSeriesViewModel;
            if (series == null)
            {
                return false;
            }

            if (ShowSelectedDvhOnly && !series.IsSelected)
            {
                return false;
            }

            string filter = DvhFilterText.Trim();
            return filter.Length == 0 ||
                   ContainsIgnoreCase(series.DisplayName, filter) ||
                   ContainsIgnoreCase(series.StructureId, filter) ||
                   ContainsIgnoreCase(series.Role, filter);
        }

        private static bool ContainsIgnoreCase(
            string value,
            string searchText)
        {
            return !string.IsNullOrEmpty(value) &&
                   value.IndexOf(
                       searchText,
                       StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private void SetAllDvhSelections(bool isSelected)
        {
            SetDvhSelections(series => isSelected, false);
        }

        private void SetDvhSelections(
            Func<ReviewDvhSeriesViewModel, bool> select,
            bool resetAxes)
        {
            updatingDvhSelections = true;
            try
            {
                foreach (ReviewDvhSeriesViewModel series in DvhSeries)
                    series.IsSelected = select(series);
            }
            finally
            {
                updatingDvhSelections = false;
            }
            ReviewPlotFactory.SetSeriesVisibilities(OverviewPlotModel, DvhSeries, resetAxes);
            ReviewPlotFactory.SetSeriesVisibilities(DetailPlotModel, DvhSeries, resetAxes);
            foreach (var series in DvhSeries) structureVisibility[series.StructureId] = series.IsSelected;
            PlanImages.SetStructureVisibilities(structureVisibility);
            FilteredDvhSeries.Refresh();
        }

        private void OnPropertyChanged(string propertyName)
        {
            PropertyChangedEventHandler handler = PropertyChanged;
            if (handler != null)
            {
                handler(
                    this,
                    new PropertyChangedEventArgs(propertyName));
            }
        }

        private void Raise(
            EventHandler<ReviewWorkspaceActionEventArgs> handler,
            string actionCode,
            object parameter)
        {
            if (handler != null)
            {
                handler(
                    this,
                    new ReviewWorkspaceActionEventArgs(
                        actionCode,
                        parameter));
            }
        }
    }

    public static class ReviewWorkspaceActionCodes
    {
        public const string Report = "report";
        public const string HtmlReport = "html-report";
        public const string AriaUpload = "aria-upload";
        public const string OpenPlan = "open-plan";
        public const string ResetDvh = "reset-dvh";
        public const string ExportDvh = "export-dvh";
        public const string Navigate = "navigate";
        public const string ApplyStructureMapping = "apply-structure-mapping";
        public const string SelectConstraintTable = "select-constraint-table";
        public const string OpenSettings = "open-settings";
        public const string SupplementGoals = "supplement-goals";
        public const string SelectScenario = "select-scenario";
    }

    public sealed class ReviewWorkspaceActionEventArgs : EventArgs
    {
        public ReviewWorkspaceActionEventArgs(
            string actionCode,
            object parameter)
        {
            ActionCode = actionCode;
            Parameter = parameter;
        }

        public string ActionCode { get; private set; }

        public object Parameter { get; private set; }
    }

    public sealed class ReviewSourceStatusViewModel
    {
        public ReviewSourceStatusViewModel(ReviewSourceStatus row)
        {
            StableId = row.StableId;
            SourceCode = row.SourceCode;
            SourceType = row.SourceType;
            StatusCode = row.Status;
            StatusText = ReviewDisplayText.Status(row.Status);
            OptionalText = row.Optional ? "optional" : "erforderlich";
            UsedFallback = row.UsedFallback;
            PathDisplayLabel = ReviewDisplayText.ValueOrDash(
                row.PathDisplayLabel);
            Message = ReviewDisplayText.ValueOrDash(row.Message);
        }

        public string StableId { get; private set; }

        public string SourceCode { get; private set; }

        public string SourceType { get; private set; }

        public string StatusCode { get; private set; }

        public string StatusText { get; private set; }

        public string OptionalText { get; private set; }

        public bool UsedFallback { get; private set; }

        public string PathDisplayLabel { get; private set; }

        public string Message { get; private set; }
    }

    public sealed class ReviewPlanRowViewModel
    {
        public ReviewPlanRowViewModel(ReviewPlanRow row)
        {
            PlanKey = row.PlanKey;
            DisplayLabel = row.DisplayLabel;
            CreatedText = row.CreatedUtc.HasValue
                ? row.CreatedUtc.Value.ToString(
                    "yyyy-MM-dd HH:mm",
                    CultureInfo.InvariantCulture)
                : "—";
            DosePerFractionText = FormatDose(row.DosePerFractionGy);
            TotalDoseText = FormatDose(row.TotalDoseGy);
            FractionCountText = row.FractionCount.HasValue
                ? row.FractionCount.Value.ToString(
                    CultureInfo.InvariantCulture)
                : "—";
            TargetDisplayLabel = ReviewDisplayText.ValueOrDash(
                row.TargetDisplayLabel);
            StatusCode = row.Status;
            StatusText = ReviewDisplayText.Status(row.Status);
        }

        public string PlanKey { get; private set; }

        public string DisplayLabel { get; private set; }

        public string CreatedText { get; private set; }

        public string DosePerFractionText { get; private set; }

        public string TotalDoseText { get; private set; }

        public string FractionCountText { get; private set; }

        public string TargetDisplayLabel { get; private set; }

        public string StatusCode { get; private set; }

        public string StatusText { get; private set; }

        private static string FormatDose(double? value)
        {
            return value.HasValue
                ? value.Value.ToString(
                    "0.###",
                    CultureInfo.InvariantCulture) + " Gy"
                : "—";
        }
    }

    public sealed class ReviewCheckRowViewModel
    {
        public ReviewCheckRowViewModel(ReviewCheckRow row)
        {
            CheckCode = row.CheckCode;
            CheckId = PlanCheckText.Id(row.CheckId, row.CheckCode);
            GradeText = ReviewGrade.Text(row.Status, row.Severity);
            Category = row.Category;
            OriginText = PlanWarnings.Origin(CheckId);
            ObservedValue = ReviewDisplayText.ValueOrDash(
                row.ObservedValue);
            ExpectedValue = ReviewDisplayText.ValueOrDash(
                row.ExpectedValue);
            Unit = ReviewDisplayText.ValueOrDash(row.Unit);
            StatusCode = row.Status;
            StatusText = ReviewDisplayText.Status(row.Status);
            SeverityCode = row.Severity;
            SeverityText = ReviewDisplayText.Severity(row.Severity);
            Message = ReviewDisplayText.ValueOrDash(row.Message);
        }

        public string CheckCode { get; private set; }

        public string CheckId { get; private set; }

        public string GradeText { get; private set; }

        public string Category { get; private set; }

        /// <summary>Eclipse warnings only: the step of planning the message comes from.</summary>
        public string OriginText { get; private set; }

        public string ObservedValue { get; private set; }

        public string ExpectedValue { get; private set; }

        public string Unit { get; private set; }

        public string StatusCode { get; private set; }

        public string StatusText { get; private set; }

        public string SeverityCode { get; private set; }

        public string SeverityText { get; private set; }

        public string Message { get; private set; }
        public string DetailsText { get { return "Kennung " + CheckId + "\nBeobachtet: " + ObservedValue + "\nErwartet: " + ExpectedValue; } }
    }

    public sealed class ReviewFieldRowViewModel
    {
        public ReviewFieldRowViewModel(ReviewFieldRow row)
        {
            StableId = row.StableId;
            TreatmentOrder = row.TreatmentOrder;
            BeamNumber = row.BeamNumber;
            CurrentId = ReviewDisplayText.ValueOrDash(row.CurrentId);
            ExpectedId = ReviewDisplayText.ValueOrDash(row.ExpectedId);
            CurrentName = ReviewDisplayText.ValueOrDash(row.CurrentName);
            SuggestedName = ReviewDisplayText.ValueOrDash(
                row.SuggestedName);
            IdStatusCode = row.IdStatus;
            IdStatusText = row.IdStatus == ReviewStatusCodes.Pass
                ? "ID okay"
                : "ID abweichend";
            NameStatusCode = row.NameStatus;
            NameStatusText = row.NameStatus == ReviewStatusCodes.Pass
                ? "Name okay"
                : "Name abweichend";
        }

        public string StableId { get; private set; }

        public int TreatmentOrder { get; private set; }

        public int BeamNumber { get; private set; }

        public string CurrentId { get; private set; }

        public string ExpectedId { get; private set; }

        public string CurrentName { get; private set; }

        public string SuggestedName { get; private set; }

        public string IdStatusCode { get; private set; }

        public string IdStatusText { get; private set; }

        public string NameStatusCode { get; private set; }

        public string NameStatusText { get; private set; }
    }

    public sealed class ReviewStructureMappingViewModel :
        INotifyPropertyChanged
    {
        private string selectedStructureId;

        public ReviewStructureMappingViewModel(ReviewStructureMapping row)
        {
            StableId = row.StableId;
            TemplateStructure = row.TemplateStructure;
            selectedStructureId = row.SelectedStructureId;
            AvailableStructureIds = new List<string>(
                row.AvailableStructureIds ?? new List<string>());
            StatusCode = row.Status;
            StatusText = MappingStatusText(row.Status);
            Message = ReviewDisplayText.ValueOrDash(row.Message);
        }

        public event PropertyChangedEventHandler PropertyChanged;

        public string StableId { get; private set; }

        public string TemplateStructure { get; private set; }

        public IList<string> AvailableStructureIds { get; private set; }

        public string StatusCode { get; private set; }

        public string StatusText { get; private set; }

        public string Message { get; private set; }

        public string SelectedStructureId
        {
            get { return selectedStructureId; }
            set
            {
                if (selectedStructureId == value)
                {
                    return;
                }

                selectedStructureId = value;
                PropertyChangedEventHandler handler = PropertyChanged;
                if (handler != null)
                {
                    handler(
                        this,
                        new PropertyChangedEventArgs(
                            "SelectedStructureId"));
                }
            }
        }

        public void MarkApplied(
            string selectedStructureIdValue,
            string messageValue)
        {
            SelectedStructureId = selectedStructureIdValue;
            StatusCode = ReviewStatusCodes.Pass;
            StatusText = MappingStatusText(
                ReviewStatusCodes.Pass);
            Message = ReviewDisplayText.ValueOrDash(messageValue);
            OnPropertyChanged("StatusCode");
            OnPropertyChanged("StatusText");
            OnPropertyChanged("Message");
        }

        private static string MappingStatusText(string status)
        {
            if (status == ReviewStatusCodes.Pass) return "Zugeordnet";
            if (status == ReviewStatusCodes.Variation) return "Mehrdeutig";
            return "Nicht zugeordnet";
        }

        private void OnPropertyChanged(string propertyName)
        {
            PropertyChangedEventHandler handler = PropertyChanged;
            if (handler != null)
            {
                handler(
                    this,
                    new PropertyChangedEventArgs(propertyName));
            }
        }
    }

    internal static class ReviewDisplayText
    {
        public static string Status(string status)
        {
            switch (status)
            {
                case ReviewStatusCodes.Pass:
                    return "Erfüllt";
                case ReviewStatusCodes.Variation:
                    return "Abweichung";
                case ReviewStatusCodes.Fail:
                    return "Nicht erfüllt";
                case ReviewStatusCodes.Info:
                    return "Hinweis";
                case ReviewStatusCodes.NotEvaluated:
                    return "Nicht bewertet";
                case ReviewStatusCodes.Available:
                    return "Verfügbar";
                case ReviewStatusCodes.Fallback:
                    return "Fallback";
                case ReviewStatusCodes.Unavailable:
                    return "Nicht verfügbar";
                case ReviewStatusCodes.NotConfigured:
                    return "Nicht konfiguriert";
                default:
                    return ValueOrDash(status);
            }
        }

        public static string Severity(string severity)
        {
            switch (severity)
            {
                case ReviewSeverityCodes.None:
                    return "Keine";
                case ReviewSeverityCodes.Info:
                    return "Info";
                case ReviewSeverityCodes.Warning:
                    return "Warnung";
                case ReviewSeverityCodes.Error:
                    return "Fehler";
                default:
                    return ValueOrDash(severity);
            }
        }

        public static string ValueOrDash(string value)
        {
            return string.IsNullOrWhiteSpace(value) ? "—" : value;
        }
    }
}
