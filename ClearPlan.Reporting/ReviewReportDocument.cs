using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using ClearPlan.Core.PlanAnalysis;

namespace ClearPlan.Reporting
{
    public sealed class ReviewReportDocument
    {
        public const string LocalBuildLabel = "3.7.0";
        public const string ReportTitle = "Plan Report";
        public ReviewReportDocument()
        {
            LanguageCode = ClearPlan.Core.Localization.ReviewLanguage.Code;
            var version = (System.Reflection.AssemblyInformationalVersionAttribute)Attribute.GetCustomAttribute(
                typeof(ReviewReportDocument).Assembly, typeof(System.Reflection.AssemblyInformationalVersionAttribute));
            SoftwareVersion = version == null ? typeof(ReviewReportDocument).Assembly.GetName().Version.ToString() : version.InformationalVersion;
            Notes = new List<string>();
            Sources = new List<ReviewReportSourceRow>();
            Plans = new List<ReviewReportPlanRow>();
            PqmRows = new List<ReviewReportPqmRow>();
            PlanCheckRows = new List<ReviewReportCheckRow>();
            FieldRows = new List<ReviewReportFieldRow>();
            StructureMappings =
                new List<ReviewReportStructureMappingRow>();
            DvhSeries = new List<ReviewReportDvhSeries>();
            PlanImages = new List<ReviewPlanImage>();
            IncludeBeamEyeViews = true;
            IncludeSetupFields = true;
            HideUnmatched = true;
            HiddenStructureIds = new List<string>();
        }

        public int SchemaVersion { get; set; }
        public string LanguageCode { get; set; }
        public string SoftwareVersion { get; set; }
        public string ScenarioId { get; set; }
        public string ScenarioTitle { get; set; }
        public string ScenarioDescription { get; set; }
        public int Seed { get; set; }
        public bool Synthetic { get; set; }
        public DateTimeOffset GeneratedUtc { get; set; }
        public string PatientDisplayLabel { get; set; }
        public string PlanDisplayLabel { get; set; }
        public string ProvenanceText { get; set; }
        public string ActivePlanKey { get; set; }
        public string Title { get; set; }
        public string Subtitle { get; set; }
        public string ModeLabel { get; set; }
        public string Watermark { get; set; }
        public string OutputFileLabel { get; set; }
        public List<string> Notes { get; set; }
        public List<ReviewReportSourceRow> Sources { get; set; }
        public List<ReviewReportPlanRow> Plans { get; set; }
        public List<ReviewReportPqmRow> PqmRows { get; set; }
        public List<ReviewReportCheckRow> PlanCheckRows { get; set; }
        public List<ReviewReportFieldRow> FieldRows { get; set; }
        public List<ReviewReportStructureMappingRow> StructureMappings
        {
            get;
            set;
        }

        public List<ReviewReportDvhSeries> DvhSeries { get; set; }
        public List<ReviewPlanImage> PlanImages { get; set; }
        public byte[] CollisionPreviewPng { get; set; }
        public string CollisionPreviewCaption { get; set; }
        public List<ClearPlan.Core.Review.CollisionReportBeam> CollisionBeams { get; set; } = new List<ClearPlan.Core.Review.CollisionReportBeam>();
        public ReviewPlanAnalysis PlanAnalysis { get; set; }
        public bool IncludeBeamEyeViews { get; set; }
        /// <summary>Page with the stored DRR of every setup field for the isocenter verification.</summary>
        public bool IncludeSetupFields { get; set; }
        public string BevDisplayMode { get; set; } = "drr";
        public string[] BevTargetIds { get; set; }
        public bool HideUnmatched { get; set; }
        public List<string> HiddenStructureIds { get; set; }
        public int DisabledCheckCount { get; set; }

        /// <summary>Set only for a plan sum: decides whether dose goals may be read on the summed dose.</summary>
        public PlanSumScope PlanSum { get; set; }
        public List<ReviewReportPlanRow> ComponentPlans { get; set; } = new List<ReviewReportPlanRow>();
        /// <summary>One complete report document per plan of the sum, in treatment order.</summary>
        public List<ReviewReportDocument> PlanChapters { get; set; } = new List<ReviewReportDocument>();
        /// <summary>A chapter that could not be read stays in the report as unavailable.</summary>
        public bool ChapterUnavailable { get; set; }

        /// <summary>User origin, orientation and couch shift per isocenter; null when the source did not supply it.</summary>
        public ReviewTreatmentSetup TreatmentSetup { get; set; }

        /// <summary>"portrait" prints text pages upright and image pages wide; "landscape" prints every page wide.</summary>
        public string PageLayout { get; set; } = "portrait";

        /// <summary>Goal sources and single goals switched on or off in the GUI.</summary>
        public ReviewGoalSelection GoalSelection { get; set; } = new ReviewGoalSelection();

        /// <summary>RefDB/configured goals next to Eclipse Clinical Goals only when switched on in the GUI.</summary>
        public bool IncludeConfiguredGoals
        {
            get { return GoalSelection.Source(ReviewGoalPresentation.ConfiguredKind) == true; }
            set { GoalSelection.SetSource(ReviewGoalPresentation.ConfiguredKind, value ? true : (bool?)null); }
        }

        /// <summary>Rows that can be assessed at all: matched to a structure, or unmatched rows are shown.</summary>
        public List<ReviewReportPqmRow> SelectablePqmRows()
        {
            return (PqmRows ?? new List<ReviewReportPqmRow>()).Where(row => row != null &&
                (!HideUnmatched || !string.IsNullOrWhiteSpace(row.ResolvedStructureId))).ToList();
        }

        public List<ReviewReportPqmRow> VisiblePqmRows()
        {
            var rows = SelectablePqmRows();
            var states = GoalStates(rows);
            return rows.Where((row, index) => states[index] == ReviewGoalStates.Active).ToList();
        }

        public bool HasEclipseGoals()
        {
            return ReviewGoalPresentation.HasEclipseGoals(PqmRows, row => row.SourceLabel, row => row.StableId);
        }

        /// <summary>Names which goal source the report uses when the plan has Eclipse Clinical Goals; null otherwise.</summary>
        public string GoalSourceNote()
        {
            if (!HasEclipseGoals() || GoalSelection.Source(ReviewGoalPresentation.EclipseKind) == false) return null;
            if (GoalSelection.IsSourceOn(ReviewGoalPresentation.ConfiguredKind, true))
                return !SelectablePqmRows().Any(IsConfigured) ? null : ReviewLanguage.Label(
                    "Es gelten die Eclipse Clinical Goals des Plans. Die Zielvorgaben aus der Konfiguration (RefDB) wurden in der GUI zusätzlich zugeschaltet und stehen getrennt darunter.",
                    "The plan's Eclipse Clinical Goals apply. The configured goals (RefDB) were switched on in the GUI and are listed separately below.");
            int hidden = HiddenConfiguredCount();
            return hidden == 0 ? null : string.Format(System.Globalization.CultureInfo.InvariantCulture, ReviewLanguage.Label(
                "Es gelten die Eclipse Clinical Goals des Plans. {0} Zielvorgabe(n) aus der Konfiguration (RefDB) ausgeblendet; sie lassen sich in der GUI zuschalten.",
                "The plan's Eclipse Clinical Goals apply. {0} configured goal(s) (RefDB) hidden; they can be switched on in the GUI."), hidden);
        }

        /// <summary>Goals left out by hand, as duplicates or with their source; empty when nothing was left out.</summary>
        public string GoalSelectionNote()
        {
            var summary = ReviewGoalSelector.Summarize(GoalRefs(SelectablePqmRows()), GoalSelection, PlanDoseGy());
            // The source note already names these.
            if (GoalSourceNote() != null) summary.SourceOffCount -= HiddenConfiguredCount();
            return summary.Disclosure();
        }

        private int HiddenConfiguredCount()
        {
            var rows = SelectablePqmRows();
            var states = GoalStates(rows);
            return rows.Where((row, index) => IsConfigured(row) && states[index] == ReviewGoalStates.SourceOff).Count();
        }

        private static bool IsConfigured(ReviewReportPqmRow row)
        {
            string kind = GoalKind(row);
            return kind != ReviewGoalPresentation.EclipseKind && kind != ReviewGoalPresentation.PrescriptionKind;
        }

        private double? PlanDoseGy()
        {
            var plan = (Plans ?? new List<ReviewReportPlanRow>()).FirstOrDefault(row => row != null);
            return PlanSum != null ? PlanSum.TotalPrescriptionGy : plan == null ? null : plan.TotalDoseGy;
        }

        private List<string> GoalStates(IList<ReviewReportPqmRow> rows)
        {
            var refs = GoalRefs(rows);
            var states = ReviewGoalSelector.Evaluate(refs, GoalSelection, PlanDoseGy());
            return refs.Select(item => states[item.StableId]).ToList();
        }

        private static List<ReviewGoalRef> GoalRefs(IList<ReviewReportPqmRow> rows)
        {
            return rows.Select((row, index) => new ReviewGoalRef { StableId = row.StableId ?? "row-" + index, Kind = GoalKind(row),
                Structure = string.IsNullOrWhiteSpace(row.ResolvedStructureId) ? row.TemplateStructure : row.ResolvedStructureId, Objective = row.Objective,
                Comparator = row.Comparator, Goal = row.Goal, Variation = row.Variation, Unit = row.Unit, ReferenceDoseGy = row.ReferenceDoseGy }).ToList();
        }

        private static string GoalKind(ReviewReportPqmRow row)
        {
            return ClearPlan.Core.Review.ReviewGoalPresentation.SourceKind(row.SourceLabel, row.StableId);
        }

        public List<ReviewReportStructureMappingRow> VisibleStructureMappings()
        {
            return (StructureMappings ?? new List<ReviewReportStructureMappingRow>()).Where(row => row != null &&
                (!HideUnmatched || !string.IsNullOrWhiteSpace(row.SelectedStructureId))).ToList();
        }

        public List<ReviewReportDvhSeries> VisibleDvhSeries()
        {
            return (DvhSeries ?? new List<ReviewReportDvhSeries>()).Where(row => row != null && !IsStructureHidden(row.StructureId)).ToList();
        }

        public bool IsStructureHidden(string structureId)
        {
            return !string.IsNullOrWhiteSpace(structureId) && (HiddenStructureIds ?? new List<string>())
                .Any(id => string.Equals(id, structureId, StringComparison.OrdinalIgnoreCase));
        }

        private static string PrescribedLimit(ReviewReportPqmRow row)
        {
            string limit = !row.Goal.HasValue ? string.Empty : " " + (row.Comparator == "<=" ? "≤" : row.Comparator == ">=" ? "≥" : row.Comparator) + " " +
                row.Goal.Value.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture) + " " + (row.Unit == ReviewUnitCodes.Gray ? "Gy" : row.Unit == ReviewUnitCodes.Percent ? "%" : row.Unit == ReviewUnitCodes.CubicCentimeter ? "cm³" : row.Unit);
            return row.TemplateStructure + " " + row.Objective + limit;
        }

        public string VisibilityDisclosure()
        {
            var unmatched = HideUnmatched ? (PqmRows ?? new List<ReviewReportPqmRow>()).Where(row => row != null && string.IsNullOrWhiteSpace(row.ResolvedStructureId)).ToList() : new List<ReviewReportPqmRow>();
            // Limits written for this patient are named, not only counted: the name in the prescription differs from the structure in the plan.
            var prescribed = unmatched.Where(row => GoalKind(row) == ReviewGoalPresentation.PrescriptionKind).ToList();
            int hidden = unmatched.Count - prescribed.Count;
            var parts = new List<string>();
            if (hidden > 0) parts.Add(hidden + (hidden == 1 ? ReviewLanguage.Label(" nicht zugeordnetes Ziel ausgeblendet", " unmatched goal hidden") : ReviewLanguage.Label(" nicht zugeordnete Ziele ausgeblendet", " unmatched goals hidden")));
            if (prescribed.Count > 0) parts.Add(ReviewLanguage.Label("Vorgaben der Verschreibung ohne passende Struktur: ", "Prescription limits without a matching structure: ") + string.Join(", ", prescribed.Select(PrescribedLimit).Distinct()));
            int hiddenMappings = HideUnmatched ? (StructureMappings ?? new List<ReviewReportStructureMappingRow>())
                .Count(row => row != null && string.IsNullOrWhiteSpace(row.SelectedStructureId)) : 0;
            if (hiddenMappings > 0) parts.Add(hiddenMappings + (hiddenMappings == 1 ? ReviewLanguage.Label(" offene Zuordnung ausgeblendet", " unmatched mapping hidden") : ReviewLanguage.Label(" offene Zuordnungen ausgeblendet", " unmatched mappings hidden")));
            if (DisabledCheckCount > 0) parts.Add(DisabledCheckCount + (DisabledCheckCount == 1 ? ReviewLanguage.Label(" Prüfung abgeschaltet", " check disabled") : ReviewLanguage.Label(" Prüfungen abgeschaltet", " checks disabled")));
            return parts.Count == 0 ? "" : string.Join("; ", parts) + ReviewLanguage.Label(". Nicht als erfüllt gewertet.", ". Not assessed as passed.");
        }
    }

    public sealed class ReviewReportSourceRow
    {
        public string StableId { get; set; }
        public string SourceCode { get; set; }
        public string SourceType { get; set; }
        public string Status { get; set; }
        public bool Optional { get; set; }
        public bool UsedFallback { get; set; }
        public string PathDisplayLabel { get; set; }
        public string Message { get; set; }
    }

    public sealed class ReviewReportPlanRow
    {
        public string PlanKey { get; set; }
        public string DisplayLabel { get; set; }
        public DateTimeOffset? CreatedUtc { get; set; }
        public double? DosePerFractionGy { get; set; }
        public double? TotalDoseGy { get; set; }
        public int? FractionCount { get; set; }
        public string TargetDisplayLabel { get; set; }
        public string Status { get; set; }
    }

    public sealed class ReviewReportPqmRow
    {
        public ReviewReportPqmRow()
        {
            StructureOptions = new List<string>();
        }

        public string StableId { get; set; }
        public string TemplateCode { get; set; }
        public string TemplateStructure { get; set; }
        public string ResolvedStructureId { get; set; }
        public List<string> StructureOptions { get; set; }
        public string Objective { get; set; }
        public string Comparator { get; set; }
        public double? Goal { get; set; }
        public double? Variation { get; set; }
        public double? AchievedValue { get; set; }
        public string Unit { get; set; }
        public string Status { get; set; }
        public string Severity { get; set; }
        public string Explanation { get; set; }
        public string SourceLabel { get; set; }
        public string MappingDescription { get; set; }
        public string Priority { get; set; }
        /// <summary>Dose that 100 % means for a prescription limit; null uses the plan dose.</summary>
        public double? ReferenceDoseGy { get; set; }
        /// <summary>Original wording of a prescription line completed by hand in ClearPlan; null otherwise.</summary>
        public string SupplementedWording { get; set; }
    }

    public sealed class ReviewReportCheckRow
    {
        public string CheckCode { get; set; }
        /// <summary>Lasting identifier shown in the report; repeated findings share it.</summary>
        public string CheckId { get; set; }
        public string Category { get; set; }
        public string Status { get; set; }
        public string Severity { get; set; }
        public string ObservedValue { get; set; }
        public string ExpectedValue { get; set; }
        public string Unit { get; set; }
        public string Message { get; set; }
    }

    public sealed class ReviewReportFieldRow
    {
        public string StableId { get; set; }
        public int TreatmentOrder { get; set; }
        public int BeamNumber { get; set; }
        public string CurrentId { get; set; }
        public string ExpectedId { get; set; }
        public string CurrentName { get; set; }
        public string SuggestedName { get; set; }
        public string IdStatus { get; set; }
        public string NameStatus { get; set; }
    }

    public sealed class ReviewReportStructureMappingRow
    {
        public ReviewReportStructureMappingRow()
        {
            AvailableStructureIds = new List<string>();
        }

        public string StableId { get; set; }
        public string TemplateStructure { get; set; }
        public string SelectedStructureId { get; set; }
        public List<string> AvailableStructureIds { get; set; }
        public string Status { get; set; }
        public string Message { get; set; }
    }

    public sealed class ReviewReportDvhSeries
    {
        public ReviewReportDvhSeries()
        {
            Points = new List<ReviewReportDvhPoint>();
            Statistics = new ReviewDvhStatistics();
        }

        public string StableId { get; set; }
        public string StructureId { get; set; }
        public string DisplayName { get; set; }
        public string Role { get; set; }
        public string ColorHex { get; set; }
        public string LineStyle { get; set; }
        public bool Selected { get; set; }
        public double? VolumeCc { get; set; }
        public string DoseUnit { get; set; }
        public string VolumeUnit { get; set; }
        public List<ReviewReportDvhPoint> Points { get; set; }
        public ReviewDvhStatistics Statistics { get; set; }
        public string TargetKind { get; set; }
        public bool RequiredForTargetReview { get; set; }
        public string TargetSelectionReason { get; set; }
        public bool? HighResolution { get; set; }
        public double? AssignedHu { get; set; }
    }

    public sealed class ReviewReportDvhPoint
    {
        public double DoseGy { get; set; }
        public double VolumePercent { get; set; }
    }
}
