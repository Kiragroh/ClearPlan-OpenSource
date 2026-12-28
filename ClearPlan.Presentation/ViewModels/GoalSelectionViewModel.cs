using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Windows.Data;
using System.Windows.Input;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using ClearPlan.Core.Settings;

namespace ClearPlan.Presentation.ViewModels
{
    /// <summary>
    /// Choice of clinical goals from Eclipse, the prescription and the configuration. Switches whole sources and takes or
    /// ignores single goals; results never change. The choice applies to overview, summary and report of this plan only.
    /// </summary>
    public sealed class GoalSelectionViewModel : INotifyPropertyChanged
    {
        private readonly IList<ReviewPqmRowViewModel> rows;
        private readonly Func<ReviewPqmRowViewModel, bool> listed;
        private readonly Action changed;
        private readonly double? planDoseGy;
        private string search = string.Empty;
        private GoalFilter filter;

        public GoalSelectionViewModel(IList<ReviewPqmRowViewModel> rows, double? planDoseGy, Func<ReviewPqmRowViewModel, bool> listed, Action changed)
        {
            this.rows = rows; this.planDoseGy = planDoseGy; this.listed = listed; this.changed = changed;
            Selection = new ReviewGoalSelection(DisplayPreferences.Current.GoalSources);
            HasEclipseGoals = rows.Any(row => row.SourceKind == ReviewGoalPresentation.EclipseKind);
            Sources = new[] { ReviewGoalPresentation.EclipseKind, ReviewGoalPresentation.PrescriptionKind, ReviewGoalPresentation.ConfiguredKind }
                .Select(kind => new GoalSourceViewModel(this, kind, rows.Count(row => Belongs(row, kind)))).ToList();
            Filters = new[] { new GoalFilter("all", "Alle Ziele"), new GoalFilter("active", "Im Bericht"), new GoalFilter("problem", "Nicht erfüllt oder Variation"),
                new GoalFilter("open", "Nicht bewertet"), new GoalFilter("ignored", "Ignoriert") };
            filter = Filters[0];
            View = new ListCollectionView((IList)rows) { Filter = item => Matches((ReviewPqmRowViewModel)item) };
            // One area per source: Eclipse Clinical Goals first, then prescription and configuration.
            View.GroupDescriptions.Add(new PropertyGroupDescription("SourceAreaText"));
            foreach (var row in rows) row.TakenChanged = SetSingle;
            IgnoreSelectedCommand = Selected(items => { foreach (var row in items) Ignore(row, Reason); });
            TakeSelectedCommand = Selected(items => { foreach (var row in items) Take(row); });
            OnlySelectedCommand = Selected(items => { foreach (var row in rows.Where(listed)) if (items.Contains(row)) Take(row); else Ignore(row, Reason); });
            // An organ of the template may be absent on purpose; a target without a match is a finding and stays.
            IgnoreUnmatchedCommand = new RelayCommand(parameter => Apply(() =>
            {
                foreach (var row in rows.Where(row => string.IsNullOrWhiteSpace(row.ResolvedStructureId) && string.IsNullOrEmpty(DvhSelectionPolicy.ClassifyTarget(row.TemplateStructure, null))))
                    Ignore(row, ReviewLanguage.Label("keine Struktur zugeordnet", "no structure matched"));
            }));
            ResetCommand = new RelayCommand(parameter => Apply(() => Selection.Reset()));
            SaveDefaultsCommand = new RelayCommand(parameter => SaveDefaults(), parameter => DisplayPreferences.Store != null);
            Evaluate();
        }

        public ReviewGoalSelection Selection { get; private set; }
        public bool HasEclipseGoals { get; private set; }
        public IList<GoalSourceViewModel> Sources { get; private set; }
        public IList<GoalFilter> Filters { get; private set; }
        /// <summary>All goals incl. ignored ones, narrowed by search and filter only.</summary>
        public ICollectionView View { get; private set; }
        public ICommand IgnoreSelectedCommand { get; private set; }
        public ICommand TakeSelectedCommand { get; private set; }
        public ICommand OnlySelectedCommand { get; private set; }
        public ICommand IgnoreUnmatchedCommand { get; private set; }
        public ICommand ResetCommand { get; private set; }
        public ICommand SaveDefaultsCommand { get; private set; }
        /// <summary>Optional; printed in the report next to goals ignored by hand.</summary>
        public string Reason { get; set; }
        public string SaveMessage { get; private set; }

        public bool ShowDuplicates
        {
            get { return Selection.ShowDuplicates; }
            set { Apply(() => Selection.ShowDuplicates = value); }
        }

        public string Search { get { return search; } set { search = value ?? string.Empty; View.Refresh(); Raise("Search"); } }
        public GoalFilter Filter { get { return filter; } set { filter = value ?? Filters[0]; View.Refresh(); Raise("Filter"); } }

        public string SummaryText
        {
            get
            {
                var shown = rows.Where(listed).ToList();
                var parts = new List<string> { string.Format(ReviewLanguage.Label("{0} von {1} Zielen in Übersicht und Bericht", "{0} of {1} goals in overview and report"),
                    shown.Count(row => row.State == ReviewGoalStates.Active), shown.Count) };
                Action<string, string> add = (state, text) => { int count = shown.Count(row => row.State == state); if (count > 0) parts.Add(count + " " + text); };
                add(ReviewGoalStates.Ignored, ReviewLanguage.Label("ignoriert", "ignored"));
                add(ReviewGoalStates.Duplicate, ReviewLanguage.Label("schon abgedeckt", "already covered"));
                add(ReviewGoalStates.SourceOff, ReviewLanguage.Label("aus ausgeschalteter Quelle", "from a switched-off source"));
                return string.Join(" · ", parts);
            }
        }

        internal bool IsSourceOn(string kind) { return Selection.IsSourceOn(kind, HasEclipseGoals); }
        internal void SetSource(string kind, bool? on) { Apply(() => Selection.SetSource(kind, on)); }

        /// <summary>Takes over the choice of an earlier view of the same plan.</summary>
        public void Restore(ReviewGoalSelection previous) { if (previous != null) Apply(() => Selection = previous.Clone()); }

        /// <summary>Stores the source switches for this user; other unsaved display changes are left alone.</summary>
        public bool SaveDefaults()
        {
            bool saved = false;
            try
            {
                var preferences = DisplayPreferences.Store.Load();
                preferences.GoalSources = Selection.ToDefaults();
                DisplayPreferences.Store.SaveUser(preferences);
                DisplayPreferences.Update(current => current.GoalSources = Selection.ToDefaults());
                saved = true;
            }
            catch (Exception) { }
            SaveMessage = saved ? ReviewLanguage.Label("Quellen als dein Standard gespeichert.", "Sources saved as your default.")
                : ReviewLanguage.Label("Speichern nicht möglich. Schreibrecht im ClearPlan-Ordner prüfen.", "Could not save. Check write access to the ClearPlan folder.");
            Raise("SaveMessage");
            return saved;
        }

        public void Refresh() { View.Refresh(); Raise("SummaryText"); }

        private ICommand Selected(Action<HashSet<ReviewPqmRowViewModel>> action)
        {
            return new RelayCommand(parameter =>
            {
                var items = new HashSet<ReviewPqmRowViewModel>((parameter as IEnumerable ?? new object[0]).OfType<ReviewPqmRowViewModel>());
                if (items.Count > 0) Apply(() => action(items));
            });
        }

        private void SetSingle(ReviewPqmRowViewModel row, bool taken) { Apply(() => { if (taken) Take(row); else Ignore(row, Reason); }); }

        // A decision is only stored when the automatic rule would do something else.
        private void Take(ReviewPqmRowViewModel row)
        {
            Selection.Clear(row.StableId);
            if (States()[row.StableId] != ReviewGoalStates.Active) Selection.Include(row.StableId);
        }

        private void Ignore(ReviewPqmRowViewModel row, string reason)
        {
            Selection.Clear(row.StableId);
            if (States()[row.StableId] == ReviewGoalStates.Active) Selection.Ignore(row.StableId, reason);
        }

        private void Apply(Action change) { change(); Evaluate(); if (changed != null) changed(); }

        private Dictionary<string, string> States() { return ReviewGoalSelector.Evaluate(rows.Select(row => row.Reference), Selection, planDoseGy); }

        private void Evaluate()
        {
            var states = States();
            foreach (var row in rows) row.SetState(states[row.StableId], Selection.Reason(row.StableId));
            foreach (var source in Sources) source.Refresh();
            View.Refresh();
            Raise("SummaryText"); Raise("ShowDuplicates");
        }

        private bool Matches(ReviewPqmRowViewModel row)
        {
            if (!listed(row)) return false;
            bool kind = filter.Key == "all" || filter.Key == "active" && row.State == ReviewGoalStates.Active || filter.Key == "ignored" && row.State == ReviewGoalStates.Ignored ||
                filter.Key == "problem" && (row.StatusCode == ReviewStatusCodes.Fail || row.StatusCode == ReviewStatusCodes.Variation) ||
                filter.Key == "open" && row.StatusCode == ReviewStatusCodes.NotEvaluated;
            return kind && search.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).All(word => row.SearchText.IndexOf(word, StringComparison.CurrentCultureIgnoreCase) >= 0);
        }

        internal static bool Belongs(ReviewPqmRowViewModel row, string kind)
        { return row.SourceKind == kind || kind == ReviewGoalPresentation.ConfiguredKind && row.SourceKind == ReviewGoalPresentation.DefaultRuleKind; }

        public event PropertyChangedEventHandler PropertyChanged;
        private void Raise(string name) { var handler = PropertyChanged; if (handler != null) handler(this, new PropertyChangedEventArgs(name)); }
    }

    public sealed class GoalFilter
    {
        public GoalFilter(string key, string name) { Key = key; Name = name; }
        public string Key { get; private set; }
        /// <summary>German base text, translated in the view.</summary>
        public string Name { get; private set; }
    }

    public sealed class GoalSourceViewModel : INotifyPropertyChanged
    {
        private readonly GoalSelectionViewModel owner;
        internal GoalSourceViewModel(GoalSelectionViewModel owner, string kind, int count) { this.owner = owner; Kind = kind; Count = count; }
        public string Kind { get; private set; }
        public int Count { get; private set; }
        public string Name { get { return ReviewGoalPresentation.SourceShortName(Kind); } }
        public bool IsAvailable { get { return Count > 0; } }
        public bool IsOn { get { return owner.IsSourceOn(Kind); } set { owner.SetSource(Kind, value); } }
        internal void Refresh() { var handler = PropertyChanged; if (handler != null) handler(this, new PropertyChangedEventArgs("IsOn")); }
        public event PropertyChangedEventHandler PropertyChanged;
    }
}
