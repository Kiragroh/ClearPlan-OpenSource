using System;
using System.Collections.Generic;
using System.Globalization;
using System.ComponentModel;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;

namespace ClearPlan.Presentation.ViewModels
{
    public sealed class ReviewPqmRowViewModel : INotifyPropertyChanged
    {
        public ReviewPqmRowViewModel(ReviewPqmRow row)
        {
            if (row == null)
            {
                throw new ArgumentNullException("row");
            }

            StableId = row.StableId;
            TemplateCode = row.TemplateCode;
            TemplateStructure = row.TemplateStructure;
            ResolvedStructureId = row.ResolvedStructureId;
            StructureOptions = new List<string>(
                row.StructureOptions ?? new List<string>());
            Objective = row.Objective;
            Comparator = row.Comparator;
            Goal = FormatValue(row.Goal);
            Variation = FormatValue(row.Variation);
            AchievedValue = FormatValue(row.AchievedValue);
            Unit = row.Unit;
            StatusCode = row.Status;
            StatusText = ReviewDisplayText.Status(row.Status);
            SeverityCode = row.Severity;
            SeverityText = ReviewDisplayText.Severity(row.Severity);
            Explanation = row.Explanation;
            SourceLabel = row.SourceLabel;
            MappingDescription = row.MappingDescription;
            Priority = row.Priority; GradeText = ReviewGrade.Text(row.Status, row.Severity);
            SourceKind = ReviewGoalPresentation.SourceKind(row.SourceLabel, row.StableId);
            SourceText = ReviewGoalPresentation.SourceShortName(SourceKind);
            Reference = ReviewGoalRef.From(row);
        }

        /// <summary>Heading of the area this goal is listed in; German base text, translated in the view.</summary>
        public string SourceAreaText { get { return SourceKind == ReviewGoalPresentation.EclipseKind ? "Eclipse Clinical Goals" : SourceKind == ReviewGoalPresentation.PrescriptionKind ? "Verschreibung" : "Konfiguration"; } }
        internal ReviewGoalRef Reference { get; private set; }
        internal Action<ReviewPqmRowViewModel, bool> TakenChanged { get; set; }
        internal string SearchText { get { return string.Join(" ", TemplateStructure, ResolvedStructureId, Objective, Priority, SourceText); } }

        /// <summary>One of <see cref="ReviewGoalStates"/>; only active goals count in overview, summary and report.</summary>
        public string State { get; private set; } = ReviewGoalStates.Active;
        public string StateText
        {
            get
            {
                return State == ReviewGoalStates.Ignored ? "Ignoriert" : State == ReviewGoalStates.Duplicate ? "Schon abgedeckt"
                    : State == ReviewGoalStates.SourceOff ? "Quelle aus" : "Im Bericht";
            }
        }
        public string IgnoreReason { get; private set; }
        public bool IsTaken
        {
            get { return State == ReviewGoalStates.Active; }
            set { if (value != IsTaken && TakenChanged != null) TakenChanged(this, value); }
        }
        internal void SetState(string state, string reason)
        {
            State = state; IgnoreReason = reason;
            var handler = PropertyChanged; if (handler != null) handler(this, new PropertyChangedEventArgs(string.Empty));
        }
        public event PropertyChangedEventHandler PropertyChanged;

        /// <summary>P1 to P4 or R, as set in Eclipse or the RefDB; empty when the source has none.</summary>
        public string Priority { get; private set; }
        public string GradeText { get; private set; }
        public string SourceKind { get; private set; }
        /// <summary>Kind of source (Eclipse, configuration, default rule); the configured free text stays in the tooltip.</summary>
        public string SourceText { get; private set; }

        public string StableId { get; private set; }

        public string TemplateCode { get; private set; }

        public string TemplateStructure { get; private set; }

        public string ResolvedStructureId { get; private set; }

        public IList<string> StructureOptions { get; private set; }

        public string Objective { get; private set; }

        public string Comparator { get; private set; }

        public string Goal { get; private set; }

        public string Variation { get; private set; }

        public string AchievedValue { get; private set; }

        public string Unit { get; private set; }

        public string StatusCode { get; private set; }

        public string StatusText { get; private set; }

        public string SeverityCode { get; private set; }

        public string SeverityText { get; private set; }

        public string Explanation { get; private set; }
        public string SourceLabel { get; private set; }
        public string MappingDescription { get; private set; }

        public string GoalText { get { return (string.IsNullOrWhiteSpace(Comparator) ? string.Empty : Comparator.Replace("<=", "≤").Replace(">=", "≥") + " ") + WithUnit(Goal); } }
        public string VariationText { get { return WithUnit(Variation); } }
        public string AchievedText { get { return WithUnit(AchievedValue); } }
        public string StructureText { get { return string.IsNullOrWhiteSpace(ResolvedStructureId) ? "Nicht zugeordnet" : ResolvedStructureId; } }
        public string DetailsText { get { return TemplateCode + " · " + SeverityText + "\n" + ReviewLanguage.Display(MappingDescription) + "\n" + ReviewLanguage.Display(SourceLabel) + "\n" + ReviewLanguage.Display(Explanation); } }

        private string WithUnit(string value)
        { return value == "—" || string.IsNullOrWhiteSpace(Unit) ? value : value + " " + Unit; }

        private static string FormatValue(double? value)
        {
            return value.HasValue
                ? value.Value.ToString("0.###", CultureInfo.InvariantCulture)
                : "—";
        }
    }
}
