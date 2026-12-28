using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.Tables;
using MigraDoc.Rendering;
using ClearPlan.Reporting.MigraDoc.Internal;
using ClearPlan.Core.Review;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Localization;

namespace ClearPlan.Reporting.MigraDoc
{
    // Fixed presentation labels only. Do not call this on identity cells or free clinical text.
    internal static class ReviewReportLabels
    {
        private static readonly IDictionary<string, string> German = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            { "Patient and plan", "Patient und Plan" }, { "Dose prescription", "Dosisverordnung" }, { "Couch shift", "Tischverschiebung" },
            { "Fields", "Felder" }, { "Machine", "Gerät" }, { "Technique", "Technik" }, { "Energy", "Energie" }, { "Collimator", "Kollimator" },
            { "Active plan", "Aktiver Plan" }, { "Current plan", "Aktueller Plan" },
            { "Plans in this sum", "Pläne dieser Summe" }, { "Chapter", "Kapitel" }, { "Prescription", "Verschreibung" }, { "Plan sum", "Plansumme" },
            { "Dose-volume overview | Plan sum", "Dosis-Volumen-Übersicht | Plansumme" },
            { "PlanCheck | Plan sum", "PlanCheck | Plansumme" },
            { "Clinical goals | Prescription and configuration", "Klinische Ziele | Verschreibung und Konfiguration" },
            { "Clinical goals", "Klinische Ziele" }, { "Plan quality metrics (PQM)", "Planqualitätsmetriken (PQM)" },
            { "Delivery and modulation summary", "Applikations- und Modulationsübersicht" },
            { "PTV quality | Conformity, gradient and homogeneity", "PTV-Qualität | Konformität, Gradient und Homogenität" },
            { "Target quality", "Zielvolumenqualität" }, { "Plan parameters", "Planparameter" },
            { "CT overview", "CT-Übersicht" }, { "Coronal (orthogonal)", "Koronal (orthogonal)" },
            { "Dose-volume overview | Active plan", "Dosis-Volumen-Übersicht | Aktiver Plan" },
            { "Review details | Active plan", "Prüfdetails | Aktiver Plan" },
            { "DVH statistics | Dose in Gy", "DVH-Statistik | Dosis in Gy" },
            { "Field identifiers and names", "Feldkennungen und -namen" }, { "Structure mapping", "Strukturzuordnung" },
            { "Field reviews | Unavailable inputs", "Feldübersichten | Nicht verfügbare Daten" },
            { "Collision / 3D | Sampled geometry review", "Kollision / 3D | Stichprobenartige Geometrieprüfung" },
            { "Collision / 3D | Minimum model distance", "Kollision / 3D | Kleinster Modellabstand" },
            { "Beam's-eye views and control-point trajectories", "Beam's-Eye-Views und Kontrollpunktverläufe" },
            { "Fields | Clearance, modulation and dose rate", "Felder | Abstand, Modulation und Dosisrate" }, { "Dose rate³ mean", "Dosisrate³ Mittel" }, { "min – max", "Min. – Max." }, { "Setting [MU/min]", "Einstellung [MU/min]" },
            { "Control-point trajectories", "Kontrollpunktverläufe" },
            { "Created", "Erstellt" }, { "Dose/Fx [Gy]", "Dosis/Fx [Gy]" },
            { "Total [Gy]", "Gesamt [Gy]" }, { "Total dose [Gy]", "Gesamtdosis [Gy]" },
            { "Dose / fraction [Gy]", "Dosis / Fraktion [Gy]" }, { "Fractions", "Fraktionen" }, { "Target", "Zielvolumen" },
            { "Total MU", "Gesamt-MU" }, { "MU / Gy per fraction", "MU / Gy je Fraktion" },
            { "Mean aperture [cm2]", "Mittlere Apertur [cm2]" }, { "Mean aperture [cm²]", "Mittlere Apertur [cm²]" },
            { "Beam", "Feld" }, { "Field", "Feld" }, { "MLC model", "MLC-Modell" }, { "Layers", "Lagen" },
            { "Geometry", "Geometrie" }, { "Availability note", "Verfügbarkeitshinweis" },
            { "Geometry / availability", "Geometrie / Verfügbarkeit" }, { "Availability / scope", "Verfügbarkeit / Geltungsbereich" },
            { "Technique / energy", "Technik / Energie" }, { "Normalization [%]", "Normierung [%]" },
            { "Template", "Vorlage" }, { "Template structure", "Vorlagenstruktur" },
            { "Resolved structure", "Zugeordnete Struktur" }, { "Matched structure", "Zugeordnete Struktur" },
            { "Template structure → matched structure", "Vorlagenstruktur → zugeordnete Struktur" },
            { "Objective", "Kriterium" }, { "Rule", "Regel" }, { "Goal", "Ziel" }, { "Achieved", "Erreicht" },
            { "Eclipse warnings", "Warnungen aus Eclipse" }, { "Origin", "Herkunft" },
            { "Result", "Ergebnis" }, { "Message", "Meldung" }, { "Check ID", "Kennung" }, { "Resolution", "Auflösung" }, { "Density [HU]", "Dichte [HU]" }, { "Line", "Linie" },
            { "Order", "Reihenfolge" }, { "Beam #", "Feld #" }, { "Current ID", "Aktuelle ID" }, { "Expected ID", "Erwartete ID" },
            { "Current name", "Aktueller Name" }, { "Suggested name", "Namensvorschlag" },
            { "ID status", "ID-Status" }, { "Name status", "Namensstatus" }, { "Structure", "Struktur" },
            { "Volume [cm3]", "Volumen [cm3]" }, { "Volume [cm³]", "Volumen [cm³]" },
            { "Target / body", "Zielvolumen / Körper" }, { "Target [cm³]", "Zielvolumen [cm³]" },
            { "PTV [cc]", "PTV [cc]" }, { "PTV dose volume [cc]", "PTV-Dosisvolumen [cc]" },
            { "Body dose volume [cc]", "Körper-Dosisvolumen [cc]" }, { "Couch", "Tisch" },
            { "Status (whole field)", "Status (gesamtes Feld)" }, { "Body [mm]", "Körper [mm]" }, { "Table [mm]", "Tisch [mm]" }
        };
        public static string Text(string label)
        {
            string german;
            return label != null && German.TryGetValue(label, out german) ? ReviewLanguage.Label(german, label) : label;
        }
        public static string Status(string code)
        {
            switch ((code ?? string.Empty).ToLowerInvariant())
            {
                case "pass": case "passed": return ReviewLanguage.Label("Erfüllt", "Met");
                case "fail": case "failed": return ReviewLanguage.Label("Nicht erfüllt", "Not met");
                case "variation": return ReviewLanguage.Label("Abweichung", "Variation");
                case "warning": return ReviewLanguage.Label("Warnung", "Warning");
                case "error": return ReviewLanguage.Label("Fehler", "Error");
                case "info": return ReviewLanguage.Label("Hinweis", "Note");
                case "available": return ReviewLanguage.Label("Verfügbar", "Available");
                case "unavailable": return ReviewLanguage.Label("Nicht verfügbar", "Unavailable");
                case "not-evaluated": return ReviewLanguage.Label("Nicht bewertet", "Not evaluated");
                case "unmatched": return ReviewLanguage.Label("Nicht zugeordnet", "Unmatched");
                case "uncertain": return ReviewLanguage.Label("Ungewiss", "Uncertain");
                case "hit": return ReviewLanguage.Label("Treffer", "Intersection");
                case "model-hit": return ReviewLanguage.Label("Modelltreffer", "Model intersection");
                default: return ReviewLanguage.Text(code);
            }
        }
    }

    public partial class ReportPdf : IReport
    {
        public void Export(string path, ReportData data)
        {
            ExportPdf(path, CreateReport(data));
        }

        public void Export(string path, ReviewReportDocument data)
        {
            if (data == null)
            {
                throw new ArgumentNullException("data");
            }

            ExportPdf(path, CreateReviewReport(data), data.Synthetic
                ? ReviewSnapshotReportMapper.SyntheticWatermark : Safe(data.ModeLabel, "ACTIVE PLAN REVIEW - NOT AN APPROVAL"));
        }

        private void ExportPdf(string path, Document report, string pageMark = null)
        {
            using(var pdf=RenderPdf(report,pageMark)) pdf.Save(path);
        }

        public byte[] RenderToBytes(ReviewReportDocument data)
        {
            if(data==null) throw new ArgumentNullException("data");
            using(var pdf=RenderPdf(CreateReviewReport(data),data.Synthetic ? ReviewSnapshotReportMapper.SyntheticWatermark :
                Safe(data.ModeLabel,"ACTIVE PLAN REVIEW - NOT AN APPROVAL")))
            using(var stream=new System.IO.MemoryStream())
            {pdf.Save(stream,false);return stream.ToArray();}
        }

        private PdfSharp.Pdf.PdfDocument RenderPdf(Document report, string pageMark)
        {
            // Unicode: arrows, minus sign and units (→, −, ≥) would otherwise drop out of the WinAnsi encoding.
            var pdfRenderer = new PdfDocumentRenderer(true);
            pdfRenderer.Document = report;
            pdfRenderer.RenderDocument();
            // Source/simulation status repeats in the neutral footer, not as a red page stamp.
            return pdfRenderer.PdfDocument;
        }

        private Document CreateReport(ReportData data)
        {
            var doc = new Document();
            CustomStyles.Define(doc);
            doc.Add(CreateMainSection(data));
            return doc;
        }

        private Document CreateReviewReport(ReviewReportDocument data)
        {
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope(data.LanguageCode ?? "de"))
                return CreateLocalizedReviewReport(data);
        }

        private Document CreateLocalizedReviewReport(ReviewReportDocument data)
        {
            var document = new Document();
            CustomStyles.Define(document);
            document.Styles[StyleNames.Normal].Font.Name = "Arial";
            document.Styles[StyleNames.Normal].Font.Size = 9;
            document.Styles[StyleNames.Heading1].Font.Color = Colors.Black;
            document.Styles[StyleNames.Heading2].Font.Color = Colors.Black;
            document.Styles[StyleNames.Heading2].ParagraphFormat.Shading.Color = Colors.White;
            document.Styles[StyleNames.Heading2].Font.Size = 12;
            document.Styles[StyleNames.Heading2].ParagraphFormat.KeepWithNext = true;
            document.Styles[StyleNames.Heading2].ParagraphFormat.SpaceBefore = Unit.FromPoint(9);
            document.Styles[StyleNames.Heading2].ParagraphFormat.SpaceAfter = Unit.FromPoint(3);
            document.Styles[StyleNames.Heading2].ParagraphFormat.Borders.Distance = Unit.FromPoint(0);
            document.Styles[StyleNames.Heading2].ParagraphFormat.LeftIndent = Unit.FromPoint(0);
            document.Styles[StyleNames.Heading2].ParagraphFormat.RightIndent = Unit.FromPoint(0);
            string watermark = data.Synthetic
                ? ReviewSnapshotReportMapper.SyntheticWatermark
                : data.Watermark;

            document.Info.Title = ReviewReportDocument.ReportTitle;
            document.Info.Subject = ReviewLanguage.Text(Safe(watermark, data.ModeLabel));

            var section = new Section();
            document.Add(section);
            SetUpReviewPage(section, data.PageLayout == "landscape");
            AddReviewHeaderAndFooter(section, data, watermark);
            if (data.PlanSum == null) AddReviewContents(section, data, watermark);
            else AddPlanSumContents(section, data, watermark);
            if (data.PlanSum != null) AddPlanChapters(document, data, watermark);
            return document;
        }

        private Section CreateMainSection(ReportData data)
        {
            var section = new Section();
            SetUpPage(section);
            AddHeaderAndFooter(section, data);
            AddContents(section, data);
            return section;
        }

        private void SetUpPage(Section section)
        {
            section.PageSetup.PageFormat = PageFormat.Letter;
            //section.PageSetup.Orientation = Orientation.Landscape;
            section.PageSetup.LeftMargin = Size.LeftRightPageMargin;
            section.PageSetup.TopMargin = Size.TopBottomPageMargin;
            section.PageSetup.RightMargin = Size.LeftRightPageMargin;
            section.PageSetup.BottomMargin = Size.TopBottomPageMargin;

            section.PageSetup.HeaderDistance = Size.HeaderFooterMargin;
            section.PageSetup.FooterDistance = Size.HeaderFooterMargin;
        }

        private void SetUpReviewPage(Section section, bool landscape)
        {
            section.PageSetup.PageFormat = PageFormat.A4;
            section.PageSetup.Orientation = landscape ? Orientation.Landscape : Orientation.Portrait;
            section.PageSetup.LeftMargin = Unit.FromCentimeter(landscape ? 1.2 : 1.6);
            section.PageSetup.TopMargin = Unit.FromCentimeter(landscape ? 1.3 : 1.5);
            section.PageSetup.RightMargin = Unit.FromCentimeter(landscape ? 1.2 : 1.6);
            // Reserve the complete identity/version/status footer plus separation
            // from a table that fills the last available body line.
            section.PageSetup.BottomMargin = Unit.FromCentimeter(2.1);
            section.PageSetup.HeaderDistance = Unit.FromCentimeter(0.6);
            section.PageSetup.FooterDistance = Unit.FromCentimeter(0.6);
        }

        /// <summary>Images, DVH and beam views need the wide page; a portrait report continues them in a landscape section.</summary>
        private Section WideSection(Section section, ReviewReportDocument data)
        {
            if (section.PageSetup.Orientation == Orientation.Landscape) return section;
            var wide = new Section();
            section.Document.Add(wide);
            SetUpReviewPage(wide, true);
            AddReviewHeaderAndFooter(wide, data, data.Synthetic ? ReviewSnapshotReportMapper.SyntheticWatermark : data.Watermark);
            return wide;
        }

        private static void NewPage(Section section)
        {
            if (section.Elements.Count > 0) section.AddPageBreak();
        }

        private void AddReviewHeaderAndFooter(
            Section section,
            ReviewReportDocument data,
            string watermark)
        {
            var running = section.Headers.Primary.AddParagraph(ReviewReportDocument.ReportTitle + "  /  " + Safe(data.PlanDisplayLabel, ReviewReportLabels.Text("Active plan")));
            running.Format.Font.Size = 8;
            running.Format.Borders.Bottom.Width = 0.5;
            running.Format.Borders.DistanceFromBottom = Unit.FromPoint(2);
            Unit right = Unit.FromCentimeter(ContentWidthCentimeter(section));
            string plan = Safe(data.PlanDisplayLabel, ReviewReportLabels.Text("Active plan"));
            string approval = data.TreatmentSetup == null ? null : CouchShiftText.Approval(data.TreatmentSetup.ApprovalStatus);
            var patient = FooterLine(section, right, "Patient: " + PatientIdentity(data), data.GeneratedUtc == default(DateTimeOffset) ? "" :
                ReviewLanguage.Label("Erstellt: ", "Generated: ") + FormatLocal(data.GeneratedUtc));
            patient.Format.Font.Bold = true;
            patient.Format.Borders.Top.Width = 0.5;
            patient.Format.Borders.DistanceFromTop = Unit.FromPoint(2);
            FooterLine(section, right, "Plan: " + plan + (approval == null ? "" : " – " + approval),
                "ClearPlan · " + Safe(data.SoftwareVersion, ReviewLanguage.Label("Version nicht verfügbar", "version unavailable")));
            var footer = FooterLine(section, right, ModeText(Safe(watermark, data.ModeLabel)), ReviewLanguage.Label("Seite ", "Page "));
            footer.AddPageField();
            footer.AddText(ReviewLanguage.Label(" von ", " of "));
            footer.AddNumPagesField();
        }

        private static Paragraph FooterLine(Section section, Unit right, string leftText, string rightText)
        {
            var line = section.Footers.Primary.AddParagraph();
            line.Format.Font.Size = 7.5;
            line.Format.AddTabStop(right, TabAlignment.Right);
            line.AddText(leftText ?? "");
            line.AddTab();
            line.AddText(rightText);
            return line;
        }

        private void AddReviewContents(
            Section section,
            ReviewReportDocument data,
            string watermark)
        {
            AddReviewTitle(section, data);
            AddSetupBlocks(section, data);
            AddPlanDetails(section, data, true);
        }

        private void AddReviewTitle(Section section, ReviewReportDocument data)
        {
            Paragraph title = section.AddParagraph(
                ReviewReportDocument.ReportTitle);
            title.Style = StyleNames.Heading1;
            title.Format.Font.Size = 20;
            title.Format.Font.Bold = true;
            title.Format.SpaceBefore = Unit.FromPoint(2);
            title.Format.SpaceAfter = Unit.FromPoint(2);
            title.Format.Borders.Bottom.Width = 1.25;
            title.Format.Borders.DistanceFromBottom = Unit.FromPoint(3);
            if (!data.Synthetic && data.PlanSum == null) return;
            var subtitle = section.AddParagraph(data.Synthetic ? Safe(data.Subtitle, data.ScenarioTitle) : Safe(data.PlanDisplayLabel, Safe(data.Subtitle, data.ScenarioTitle)));
            subtitle.Format.Font.Bold = !data.Synthetic;
            subtitle.Format.SpaceBefore = Unit.FromPoint(3);
        }

        private void AddPlanDetails(Section section, ReviewReportDocument data, bool withDose)
        {
            if (withDose) AddGoals(section, data);
            AddEclipseWarnings(section, data);
            var checks = Checks(data);
            if (checks.Count > 0) AddPlanCheckRows(section, checks);
            AddTargetQuality(section, data.PlanAnalysis);
            AddTargetQualityInputs(section, data.PlanAnalysis);
            AddPlanAnalysis(section, data.PlanAnalysis);
            if (!string.IsNullOrWhiteSpace(data.VisibilityDisclosure())) Note(section, data.VisibilityDisclosure());
            // Goal rows already show template -> resolved structure. Only retain
            // additional mappings here, avoiding a second copy of the same data.
            var extraMappings = !withDose ? new List<ReviewReportStructureMappingRow>() : ExtraMappings(data);
            if (extraMappings.Count > 0) AddMappingRows(section, extraMappings);
            bool wide = withDose || data.PlanAnalysis != null && data.PlanAnalysis.Beams != null && data.PlanAnalysis.Beams.Count > 0 ||
                data.CollisionBeams != null && data.CollisionBeams.Count > 0 || data.CollisionPreviewPng != null && data.CollisionPreviewPng.Length > 0;
            if (wide) section = AddDosePages(section, data, withDose, "Dose-volume overview | Active plan");
            AddFieldsAndCollision(section, data);
        }

        private Section AddDosePages(Section section, ReviewReportDocument data, bool withDose, string dvhHeading)
        {
            bool images = withDose && HasPlanImages(data);
            if (withDose && !images) Note(section, ReviewLanguage.Label("CT-Ansichten nicht verfügbar; keine Bildseiten erzeugt.", "CT views unavailable; no image pages generated."));
            section = WideSection(section, data);
            if (images) AddImagePages(section, data);
            if (withDose) AddDvhPage(section, data, dvhHeading);
            return section;
        }

        private static bool HasPlanImages(ReviewReportDocument data)
        { return ReviewImageRenderer.VisiblePlanImages(data).Any(image => image != null && image.SourceStatus == ReviewStatusCodes.Available); }

        /// <summary>Goals the GUI selection leaves active, then what was left out and why.</summary>
        private void AddGoals(Section section, ReviewReportDocument data)
        {
            var rows = data.VisiblePqmRows();
            if (rows.Count == 0 && data.SelectablePqmRows().Count > 0)
            {
                AddHeading(section, "Clinical goals");
                Note(section, NoGoalSelectedText());
            }
            else AddGoalRows(section, rows, data.Sources, data.GoalSourceNote());
            if (data.GoalSelectionNote().Length > 0) Note(section, data.GoalSelectionNote());
        }

        internal static string NoGoalSelectedText()
        {
            return ReviewLanguage.Label("Kein klinisches Ziel ausgewählt: Alle vorhandenen Ziele sind in der GUI abgewählt. Das ist keine bestandene Prüfung.",
                "No clinical goal selected: all existing goals are switched off in the GUI. This is not a passed review.");
        }

        /// <summary>Free text of the prescription, quoted without an assessment; null when there is none.</summary>
        internal static string GoalWordingText(IEnumerable<ReviewReportPqmRow> rows)
        {
            var wording = rows.Where(row => PrescriptionGoalRows.IsWordingOnly(row.StableId, row.Unit))
                .Select(row => (string.IsNullOrWhiteSpace(row.ResolvedStructureId) ? row.TemplateStructure : row.ResolvedStructureId) + ": " + row.Objective).ToList();
            var notes = new List<string>();
            if (wording.Count > 0) notes.Add(ReviewLanguage.Label("Wortlaut der Verschreibung, nicht bewertet – ", "Wording of the prescription, not assessed – ") + string.Join("; ", wording));
            notes.Add(UserTargetCoverageRule.WithoutPrescriptionNote(rows.Where(row => UserTargetCoverageRule.IsWithoutPrescription(row.StableId)).Select(row => row.ResolvedStructureId ?? row.TemplateStructure)));
            string text = string.Join("\n", notes.Where(note => note != null));
            return text.Length == 0 ? null : text;
        }

        /// <summary>Rows that say nothing about the plan as a table line and are gathered in one note below the table.</summary>
        internal static bool IsFoldedGoal(ReviewReportPqmRow row)
        { return PrescriptionGoalRows.IsWordingOnly(row.StableId, row.Unit) || UserTargetCoverageRule.IsWithoutPrescription(row.StableId); }

        private static List<ReviewReportStructureMappingRow> ExtraMappings(ReviewReportDocument data)
        {
            return data.VisibleStructureMappings().Where(mapping =>
                !data.VisiblePqmRows().Any(goal => goal.TemplateStructure == mapping.TemplateStructure &&
                    goal.ResolvedStructureId == mapping.SelectedStructureId)).ToList();
        }

        private void AddImagePages(Section section, ReviewReportDocument data)
        {
            NewPage(section);
            AddDosePlate(section, ReviewImageRenderer.VisiblePlanImages(data), data.Synthetic,
                data.Synthetic && Core.Simulation.SyntheticPublicationScenarioFactory.HasSharedPhantom(data.ScenarioId), data.PlanSum != null);
        }

        private static List<ReviewReportDvhSeries> DvhTableRows(IEnumerable<ReviewReportDvhSeries> rows)
        {
            return (rows ?? new List<ReviewReportDvhSeries>()).Where(row => row != null && row.Selected)
                .OrderBy(row => row.TargetKind == "PTV" ? 0 : string.IsNullOrEmpty(row.TargetKind) ? 2 : 1)
                .ThenBy(row => row.DisplayName, StringComparer.OrdinalIgnoreCase).ToList();
        }

        private void AddDvhPage(Section section, ReviewReportDocument data, string heading)
        {
            NewPage(section);
            AddHeading(section, heading);
            var dvhCurves = data.VisibleDvhSeries().Where(row => row.Selected &&
                row.Points != null && row.Points.Count > 1).OrderByDescending(row => !string.IsNullOrEmpty(row.TargetKind)).ToList();
            {
                string dvhPng = ReviewImageRenderer.Dvh(new ReviewReportDocument {
                    DvhSeries = dvhCurves });
                var dvhImage = section.AddImage(dvhPng);
                // Always the full page width; a long table runs on to the next page and repeats its header.
                using (var stream = new System.IO.MemoryStream(Convert.FromBase64String(dvhPng.Substring(7))))
                using (var image = System.Drawing.Image.FromStream(stream))
                    dvhImage.Width = Unit.FromCentimeter(Math.Min(ContentWidthCentimeter(section), 14.5 * image.Width / image.Height));
                dvhImage.LockAspectRatio = true;
            }
            AddDvhRows(section, data.VisibleDvhSeries());
        }

        private void AddFieldsAndCollision(Section section, ReviewReportDocument data)
        {
            AddSetupFieldImages(section, data);
            var fields = FieldSummary.Create(data);
            AddFieldSummary(section, fields, data);
            AddFieldReviewsWithNames(section, data.PlanAnalysis, data.Synthetic, data.IncludeBeamEyeViews, data.FieldRows, data.BevDisplayMode, data.BevTargetIds,
                data.ScenarioId == Core.Simulation.SandboxSnapshotFile.ScenarioIdValue, fields);
            if ((data.CollisionBeams == null || data.CollisionBeams.Count == 0) && data.CollisionPreviewPng != null && data.CollisionPreviewPng.Length > 0)
            {
                NewPage(section);
                AddHeading(section, "Collision / 3D | Sampled geometry review");
                var collisionImage = section.AddImage("base64:" + Convert.ToBase64String(data.CollisionPreviewPng));
                collisionImage.LockAspectRatio = true;
                using (var stream = new System.IO.MemoryStream(data.CollisionPreviewPng))
                using (var image = System.Drawing.Image.FromStream(stream))
                    collisionImage.Width = Unit.FromCentimeter(Math.Min(22, 12.0 * image.Width / image.Height));
                var caption = section.AddParagraph(ReviewLanguage.Text(data.CollisionPreviewCaption) ?? ReviewLanguage.Label(
                    "Nur lesende Geometriedarstellung; keine klinische Freigabe.", "Read-only geometry illustration; not clinical clearance."));
                caption.Format.Font.Size = 9;
                caption.Format.SpaceBefore = Unit.FromMillimeter(3);
            }
        }

        private void AddPlanAnalysis(Section section, ReviewPlanAnalysis analysis)
        {
            AddHeading(section, "Delivery and modulation summary");
            if (analysis == null)
            {
                section.AddParagraph(ReviewLanguage.Label("Planauswertung nicht verfügbar – es wurden keine Werte ersetzt.", "Plan analysis unavailable - no values have been substituted."));
                return;
            }
            string missing = ReviewLanguage.Label("Nicht verfügbar", "Unavailable");
            Table table = CreateTable(section, 5.8, 5.8, 5.8, 5.9);
            AddHeader(table, "Total MU", "MU / Gy per fraction", "PAM [0-1]", "Mean aperture [cm2]");
            SetCells(table.AddRow(), Safe(FormatNumber(analysis.TotalMetersetMu), missing), Safe(FormatNumber(analysis.MuPerGy), missing),
                analysis.Pam.HasValue ? FormatNumber(analysis.Pam) : missing,
                Safe(FormatNumber(analysis.MeanApertureAreaCm2), missing));
            Paragraph note = section.AddParagraph(ReviewImageRenderer.PamTargetSummary(analysis) +
                (analysis.PamWeightingMode == "BeamWeightFactor"
                    ? ReviewLanguage.Label(" | Feldgewichtung wie PlanCheck. ", " | PlanCheck beam weighting. ")
                    : ReviewLanguage.Label(" | Feldgewichtung nach MU. ", " | MU beam weighting. ")) +
                ReviewLanguage.Label("Beschreibende Kennzahlen.", "Descriptive metrics."));
            note.Format.Font.Size = 8;
            note.Format.SpaceAfter = Unit.FromPoint(0);
            if (!analysis.Pam.HasValue)
            {
                var unavailable = section.AddParagraph(ReviewLanguage.Label("PAM nicht verfügbar: ", "PAM unavailable: ") + ReviewLanguage.GermanMessage(ReviewImageRenderer.PamUnavailableReason(analysis)));
                unavailable.Format.Font.Size = 8;
                unavailable.Format.SpaceAfter = Unit.FromPoint(0);
            }
            var normalization = section.AddParagraph(ReviewLanguage.Label("Plannormierung: ", "Plan normalization: ") +
                (analysis.PlanNormalizationPercent.HasValue ? FormatNumber(analysis.PlanNormalizationPercent) + " %" : missing) +
                ReviewLanguage.Label(". Einstellung im TPS.", ". TPS setting."));
            normalization.Format.Font.Size = 8;
            normalization.Format.SpaceAfter = Unit.FromPoint(6);
            Table beams = CreateTable(section, 5.2, 6.4, 5.0, 2.8, 3.4);
            AddHeader(beams, "Beam", "Technique / energy", "MLC model", "Layers", "MU");
            foreach (var beam in analysis.Beams ?? new List<ReviewBeamAnalysis>())
                SetFittedCells(beams.AddRow(), beam.BeamId, string.Join(" / ", new[] { beam.Technique, beam.EnergyDisplay }.Where(text => !string.IsNullOrWhiteSpace(text))), beam.MlcModel,
                    beam.GeometryStatus=="available" ? beam.MlcLayerCount.ToString(CultureInfo.InvariantCulture) : ReviewLanguage.Label("Nicht geprüft", "Unverified"), FormatNumber(beam.MetersetMu));
        }

        private void AddTargetQuality(Section section, ReviewPlanAnalysis analysis)
        {
            AddHeading(section, "PTV quality | Conformity, gradient and homogeneity");
            var rows = analysis == null ? new List<ReviewTargetQuality>() : analysis.TargetQuality ?? new List<ReviewTargetQuality>();
            if (!rows.Any(HasQualityInput))
            {
                string missing = TargetsWithoutDose(rows); if (missing != null) { section.AddParagraph(missing); return; }
                section.AddParagraph(ReviewLanguage.Label("PTV-Qualität nicht verfügbar: keine ausgewerteten DVH-Daten des Zielvolumens.", "PTV quality unavailable: no evaluated target DVH inputs."));
                return;
            }
            else
            {
                Table table = CreateTable(section, 5.6, 1.9, 2.5, 2.9, 4.8, 3.6);
                table.TopPadding = table.BottomPadding = Unit.FromMillimeter(0.65);
            AddHeader(table, "PTV", "Rx [Gy]", "Paddick CI", "1 / Paddick CI", "GI", "HI (D2%−D98%)/Rx");
                foreach (var row in rows.Where(HasQualityInput))
                {
                    SetFittedCells(table.AddRow(), row.StructureId, QualityNumber(row.ReferenceDoseGy), QualityNumber(row.PaddickCi),
                        QualityNumber(row.PlanCheckCi), Gradient(row), QualityNumber(row.HomogeneityIndex));
                    if (!string.IsNullOrWhiteSpace(row.Note)) section.AddParagraph(row.StructureId + ": " + ReviewLanguage.Text(row.Note)).Format.Font.Size = 8;
                }
            }
            string without = TargetsWithoutDose(rows); if (without != null) section.AddParagraph(without).Format.Font.Size = 8;
            section.AddParagraph(QualityNote(rows)).Format.Font.Size = 8;
        }

        private static bool HasQualityInput(ReviewTargetQuality row) { return row != null && !IsWithoutDose(row); }
        private static bool IsWithoutDose(ReviewTargetQuality row) { return !row.ReferenceDoseGy.HasValue && !row.PaddickCi.HasValue && !row.HomogeneityIndex.HasValue; }

        /// <summary>One line instead of empty rows; null when every PTV has a dose.</summary>
        internal static string TargetsWithoutDose(IEnumerable<ReviewTargetQuality> rows)
        {
            var names = rows.Where(row => row != null && IsWithoutDose(row)).Select(row => row.StructureId).ToList();
            return names.Count == 0 ? null : ReviewLanguage.Label("Ohne eigene Dosis in der Verschreibung, daher ohne Kennzahlen: ", "No dose of its own in the prescription, therefore no metrics: ") + string.Join(", ", names) + ".";
        }

        /// <summary>States what 100 % means; the dose comes from the prescription of the target, never from another level.</summary>
        internal static string QualityNote(IEnumerable<ReviewTargetQuality> rows)
        {
            bool plan = rows.Any(row => row != null && row.ReferenceDoseSource == "plan");
            return (plan ? ReviewLanguage.Label("Rx = Plandosis, weil keine Verschreibung mit dem Plan verknüpft ist.", "Rx = plan dose, because no prescription is linked to the plan.") :
                ReviewLanguage.Label("Rx = Dosis dieses PTV laut Verschreibung.", "Rx = dose of this PTV in the prescription.")) +
                ReviewLanguage.Label(" GI: Körpervolumen mit halber Dosis Rx geteilt durch Körpervolumen mit Dosis Rx; die Dosen stehen in Klammern.",
                    " GI: body volume receiving half of Rx divided by the body volume receiving Rx; the doses are given in parentheses.");
        }

        private static string DoseName(double gray) { return "V" + gray.ToString("0.##", CultureInfo.InvariantCulture) + "Gy"; }

        /// <summary>"V50Gy: 95.2": the dose itself, because every PTV may have a different one.</summary>
        internal static string DoseVolume(double? gray, double? volume)
        { return !gray.HasValue || !volume.HasValue ? "-" : DoseName(gray.Value) + ": " + QualityNumber(volume); }

        internal static string BodyVolumes(ReviewTargetQuality row)
        { return row.BodyV100Cm3.HasValue || row.BodyV50Cm3.HasValue ? DoseVolume(row.ReferenceDoseGy, row.BodyV100Cm3) + "; " + DoseVolume(row.ReferenceDoseGy / 2, row.BodyV50Cm3) : "-"; }

        internal static string Gradient(ReviewTargetQuality row)
        { return row.GradientIndex.HasValue && row.ReferenceDoseGy.HasValue ? QualityNumber(row.GradientIndex) + " (" + DoseName(row.ReferenceDoseGy.Value / 2) + "/" + DoseName(row.ReferenceDoseGy.Value) + ")" : QualityNumber(row.GradientIndex); }

        private void AddTargetQualityInputs(Section section, ReviewPlanAnalysis analysis)
        {
            var rows = analysis == null || analysis.TargetQuality == null ? new List<ReviewTargetQuality>() : analysis.TargetQuality.Where(HasQualityInput).ToList();
            if (rows.Count == 0) return;
            AddHeading(section, ReviewLanguage.Label("Eingangswerte der Zielvolumenmetriken", "Target quality inputs"));
            Table inputs = CreateTable(section, 5.3, 2.4, 3.7, 5.9, 2.0, 2.0);
            inputs.TopPadding = inputs.BottomPadding = Unit.FromMillimeter(0.65);
            AddHeader(inputs, "PTV", "PTV [cc]", "PTV dose volume [cc]", "Body dose volume [cc]", "D2%[Gy]", "D98%[Gy]");
            foreach (var row in rows) SetFittedCells(inputs.AddRow(), row.StructureId, QualityNumber(row.TargetVolumeCm3),
                DoseVolume(row.ReferenceDoseGy, row.CoveredTargetVolumeCm3), BodyVolumes(row), QualityNumber(row.D2Gy), QualityNumber(row.D98Gy));
        }

        private void AddPlanImagePlate(Section section, IList<ReviewPlanImage> images, bool synthetic, bool sharedAnalyticalPhantom)
        {
            AddDosePlate(section, images, synthetic, sharedAnalyticalPhantom, false);
        }

        private void AddDosePlate(Section section, IList<ReviewPlanImage> images, bool synthetic, bool sharedAnalyticalPhantom, bool summedDose)
        {
            AddHeading(section, "CT overview");
            if (!synthetic && images.Any(item => item != null && item.CenteredOnSummedMaximum))
                section.AddParagraph(ReviewLanguage.Label("Ebenen durch das Maximum der Summendosis, weil die Pläne verschiedene Isozentren haben. Strukturen: dünne Linien; Isodosen: dicke Linien.",
                    "Planes through the highest summed dose, because the plans use different isocenters. Structures: thin lines; isodoses: thick lines.")).Format.Font.Size = 8;
            else section.AddParagraph(synthetic ? ReviewLanguage.Label("Synthetisches CT; kein klinisches Bild.", "Synthetic CT fixture; not a clinical image.") :
                ReviewLanguage.Label("Isozentrumsebenen aus dem Planungs-CT. Strukturen: dünne Linien; Isodosen: dicke Linien.",
                    "Isocenter planes from the planning CT. Structures: thin lines; isodoses: thick lines.")).Format.Font.Size = 8;
            var plate = CreateTable(section, 1, 1, 1);
            plate.Borders.Visible = false;
            var titles = plate.AddRow(); var panels = plate.AddRow(); var captions = plate.AddRow();
            string[] kinds = { "transversal", "coronal", "sagittal" };
            string[] labels = { "Transversal", "Coronal (orthogonal)", "Sagittal" };
            for (int i = 0; i < kinds.Length; i++)
            {
                titles.Cells[i].AddParagraph(ReviewReportLabels.Text(labels[i])).Format.Font.Bold = true;
                var source = images.FirstOrDefault(item => item != null && item.Kind == kinds[i]);
                if (!ClearPlan.Rendering.PlanImageRenderer.IsRenderable(source))
                {
                    panels.Cells[i].AddParagraph(ReviewLanguage.Label("Bild nicht verfügbar", "Image unavailable"));
                    captions.Cells[i].AddParagraph(source == null ? ReviewLanguage.Label("Kein Planungsbild geliefert.", "No planning-image snapshot supplied.")
                        : ReviewLanguage.Text(source.UnavailableReason) ?? ReviewLanguage.Label("Ungültige Bildgeometrie.", "Invalid detached geometry."));
                    continue;
                }
                var raster = ClearPlan.Rendering.PlanImageRenderer.RenderFiltered(source, true, true, true, null, false, true);
                var image = panels.Cells[i].AddImage("base64:" + Convert.ToBase64String(raster));
                image.Width = Unit.FromCentimeter(plate.Columns[i].Width.Centimeter - 0.3);
                image.LockAspectRatio = true;
                captions.Cells[i].AddParagraph(ReviewImageRenderer.CtSummary(source)).Format.Font.Size = 7.5;
                string missing = ReviewImageRenderer.CtUnavailableOverlays(source);
                if (!string.IsNullOrWhiteSpace(missing)) captions.Cells[i].AddParagraph(missing).Format.Font.Size = 7.5;
            }
            var visible = images.Where(image => image != null).SelectMany(image => image.Overlays ?? new List<ReviewImageOverlay>())
                .Where(overlay => overlay != null && overlay.SourceStatus == ReviewStatusCodes.Available && overlay.Paths != null && overlay.Paths.Count > 0)
                .GroupBy(overlay => new { overlay.Kind, overlay.Label, overlay.ColorHex }).Select(group => group.First()).ToList();
            foreach (string kind in new[] { "isodose", "structure" })
            {
                var keys = kind == "isodose" ? visible.Where(overlay => overlay.Kind == "isodose").OrderBy(overlay => overlay.DoseGy) :
                    visible.Where(overlay => overlay.Kind != "isodose");
                var line = section.AddParagraph();
                line.Format.Font.Size = 8.5;
                line.Format.SpaceBefore = Unit.FromPoint(6);
                line.AddFormattedText(kind == "isodose" ? (summedDose ? ReviewLanguage.Label("Isodosen in Gy (% der Summe der Verschreibungen):  ", "Isodoses in Gy (% of the summed prescriptions):  ") : ReviewLanguage.Label("Isodosen in Gy (% der Plandosis):  ", "Isodoses in Gy (% of plan dose):  "))
                    : ReviewLanguage.Label("Strukturen:  ", "Structures:  "), TextFormat.Bold);
                if (!keys.Any()) line.AddText(ReviewLanguage.Label("nicht eingeblendet", "not shown"));
                foreach (var key in keys)
                {
                    var swatch = line.AddFormattedText("\u2014 ", TextFormat.Bold);
                    try { swatch.Color = Color.Parse(key.ColorHex); } catch (ArgumentException) { swatch.Color = Colors.Black; }
                    line.AddText(key.Label + (kind == "isodose" && key.DoseGy.HasValue &&
                        (key.Label ?? "").IndexOf("Gy", StringComparison.OrdinalIgnoreCase) < 0 ? " / " + FormatNumber(key.DoseGy) + " Gy" : "") + "    ");
                }
            }
            section.AddParagraph(ReviewLanguage.Label(
                "Gemeinsame Legende: Stufen, die in mindestens einer Ebene vorkommen. Fehlt eine Dosisstufe, wird keine Linie ergänzt. Isodosen in Konturfarbe erhalten eine Ausweichfarbe.",
                "Shared legend: levels present in at least one plane. No line is added where that dose level is absent. Isodoses sharing a contour colour get a substitute colour.")).Format.Font.Size = 8;
            if (synthetic) section.AddParagraph(sharedAnalyticalPhantom ?
                ReviewLanguage.Label("Gemeinsames analytisches Phantom für CT, DVH und BEV; keine aus Aperturen berechnete Dosis.", "Shared analytical phantom for CT, DVH and BEV; not dose calculated from apertures.") :
                ReviewLanguage.Label("Synthetisches CT; nicht das Quellvolumen der BEV-DRRs.", "Synthetic CT fixture; not the source volume for the BEV DRRs.")).Format.Font.Size = 8;
        }

        private static string QualityNumber(double? value)
        { return value.HasValue ? value.Value.ToString("0.###", CultureInfo.InvariantCulture) : ReviewLanguage.Label("Nicht verfügbar", "Unavailable"); }

        private void AddPlanImages(Section section, IList<ReviewPlanImage> images, bool synthetic)
        { AddPlanImagesWithSource(section, images, synthetic, false); }

        private void AddPlanImagesWithSource(Section section, IList<ReviewPlanImage> images, bool synthetic, bool sharedAnalyticalPhantom)
        {
            string[] kinds = { "transversal", "coronal", "sagittal" };
            string[] labels = { "Transversal", "Coronal (orthogonal)", "Sagittal" };
            for (int index = 0; index < 3; index++)
            {
                if (index > 0) section.AddPageBreak();
                AddHeading(section, (synthetic ? ReviewLanguage.Label("Synthetisches CT | ", "Synthetic CT | ") : ReviewLanguage.Label("Isozentrums-CT | ", "Isocenter CT | ")) + ReviewReportLabels.Text(labels[index]));
                Table table = CreateTable(section, 17.4, 9.9);
                table.Borders.Visible = false;
                Row panel = table.AddRow();
                var legend = panel.Cells[1];
                var source = (images ?? new List<ReviewPlanImage>()).FirstOrDefault(item => item.Kind == kinds[index]);
                if (source == null || source.SourceStatus != ReviewStatusCodes.Available)
                {
                    panel.Cells[0].AddParagraph("IMAGE UNAVAILABLE");
                    legend.AddParagraph(source == null ? ReviewLanguage.Label("Kein Planungsbild geliefert.", "No planning-image snapshot was supplied.")
                    : Safe(ReviewLanguage.Text(source.UnavailableReason), ReviewLanguage.Label("Die Bildübernahme lieferte keine verwendbaren Pixel.", "Image extraction did not provide usable pixels.")));
                    continue;
                }
                try
                {
                    var image = panel.Cells[0].AddImage(ReviewImageRenderer.Ct(source));
                    // The shared scale sits below the CT, never over anatomy. Bound total print
                    // height including scale and synthetic marker above the patient footer.
                    image.Width = Unit.FromCentimeter(15.5 * 720.0 / ClearPlan.Rendering.PlanImageRenderer.CanvasHeight(source, true));
                    image.LockAspectRatio = true;
                    legend.AddParagraph(ReviewImageRenderer.CtSummary(source));
                }
                catch (ArgumentException)
                {
                    panel.Cells[0].AddParagraph("IMAGE UNAVAILABLE - invalid detached pixel geometry.");
                }
                legend.Format.Font.Size = 8.5;
                legend.Format.SpaceAfter = Unit.FromPoint(0);
                string missingOverlays = ReviewImageRenderer.CtUnavailableOverlays(source);
                if (!string.IsNullOrWhiteSpace(missingOverlays)) legend.AddParagraph(missingOverlays).Format.Font.Size = 8;
                var visible = (source.Overlays ?? new List<ReviewImageOverlay>()).Where(item => item != null &&
                    item.SourceStatus == ReviewStatusCodes.Available && item.Paths != null && item.Paths.Count > 0).ToList();
                if (visible.Count > 0)
                {
                    legend.AddParagraph("Contours: thin | Isodoses: thick").Format.Font.Bold = true;
                    foreach (var overlay in visible.Where(item => item.Kind != "isodose"))
                    {
                        var line = legend.AddParagraph(); line.Format.SpaceAfter = Unit.FromPoint(0);
                        var key = line.AddFormattedText("\u2014 ", TextFormat.Bold);
                        try { key.Color = Color.Parse(overlay.ColorHex); } catch (Exception) { key.Color = Colors.Black; }
                        line.AddText(overlay.Label);
                        line.Format.Font.Size = 8.5;
                    }
                    if (visible.Any(item => item.Kind == "isodose"))
                        legend.AddParagraph("Isodose scale below the image: % of plan Rx and Gy. Only lines present in this plane are shown.").Format.SpaceBefore = Unit.FromPoint(5);
                }
                if (synthetic) legend.AddParagraph(sharedAnalyticalPhantom ?
                    "Shared analytical phantom for CT, DVH and BEV; not dose calculated from apertures." :
                    "Synthetic CT fixture; not the source volume for the BEV DRRs.");
            }
        }

        private void AddFieldReviews(Section section, ReviewPlanAnalysis analysis, bool synthetic, bool includeBeamEyeViews)
        { AddFieldReviewsWithNames(section, analysis, synthetic, includeBeamEyeViews, null); }

        private void AddFieldReviewsWithNames(Section section, ReviewPlanAnalysis analysis, bool synthetic, bool includeBeamEyeViews,
            IList<ReviewReportFieldRow> fieldRows, string layerMode = "drr", string[] targetIds = null, bool capturedOnly = false, IList<FieldSummary> summaries = null)
        {
            bool showDrr = ClearPlan.Rendering.BeamEyeViewRenderer.ShowsImage(layerMode);
            var beams = analysis == null ? new List<ReviewBeamAnalysis>() : analysis.Beams ?? new List<ReviewBeamAnalysis>();
            if (beams.Count == 0)
            {
                if (includeBeamEyeViews) section.AddParagraph(ReviewLanguage.Label("BEV nicht verfügbar – keine Feldgeometrie.", "BEV unavailable - no detached beam geometry.")).Format.Font.Size = 8;
                if (fieldRows != null && fieldRows.Count > 0) AddFieldRows(section, fieldRows);
                return;
            }
            var unavailable = new List<string>();
            bool namingPrinted = false; Row pair = null; int used = 2;
            if (fieldRows != null && fieldRows.Count > 4)
            {
                // A long table would push the first picture to the next page, away from its heading.
                NewPage(section); AddFieldRows(section, fieldRows); namingPrinted = true;
            }
            foreach (var beam in beams.Where(item => item != null))
            {
                var cp = ReviewImageRenderer.StartControlPoint(beam);
                var drr = cp == null ? null : cp.BevImage;
                if (includeBeamEyeViews && showDrr && synthetic && !capturedOnly && cp != null && drr == null && (cp.DisplayTargets == null || cp.DisplayTargets.Count == 0))
                    drr = ClearPlan.Core.Simulation.SyntheticDrrFactory.Create(beam, cp);
                var state = ClearPlan.Rendering.BeamEyeViewRenderer.InspectState(beam, cp, drr, synthetic);
                bool hasTraces = HasRateTrajectory(beam) || (beam.ControlPoints ?? new List<ReviewControlPointSample>())
                    .Any(sample => sample != null && IsFiniteNonnegative(sample.ApertureAreaCm2));
                bool canShow = cp != null && (showDrr ? state.ImageAvailable : state.GeometryAvailable ||
                    (layerMode == "ptv" && cp.DisplayTargets != null && cp.DisplayTargets.Count > 0));
                if (!hasTraces && (!includeBeamEyeViews || !canShow))
                {
                    if (includeBeamEyeViews) unavailable.Add(Safe(beam.BeamId, ReviewReportLabels.Text("Beam")) + " · " + ReviewImageRenderer.StartAngles(cp) +
                        ReviewLanguage.Label(" DRR und Verläufe nicht verfügbar.", " DRR and trajectories unavailable."));
                    continue;
                }
                var facts = summaries == null ? null : summaries.FirstOrDefault(item => ReferenceEquals(item.Beam, beam));
                if (includeBeamEyeViews && canShow && IsStaticField(beam))
                {
                    if (used == 2)
                    {
                        NewPage(section);
                        if (!namingPrinted && fieldRows != null && fieldRows.Count > 0) { AddFieldRows(section, fieldRows); namingPrinted = true; }
                        var shared = CreateTable(section, 1, 1); shared.Borders.Visible = false; pair = shared.AddRow(); pair.VerticalAlignment = VerticalAlignment.Top; used = 0;
                    }
                    AddStaticField(pair.Cells[used++], beam, cp, facts, ClearPlan.Rendering.BeamEyeViewRenderer.RenderReport(beam, cp, drr, synthetic, displayMode: layerMode, targetIds: targetIds));
                    continue;
                }
                used = 2;
                NewPage(section); AddHeading(section, ReviewLanguage.Label("Feldübersicht | ", "Field review | ") + Safe(beam.BeamId, "Beam"));
                if (!namingPrinted && fieldRows != null && fieldRows.Count > 0)
                {
                    AddFieldRows(section, fieldRows);
                    namingPrinted = true;
                }
                var introduction = section.AddParagraph(includeBeamEyeViews
                    ? ReviewLanguage.Label("Beam's-Eye-View: Feldstart · exakt CP 0 · keine über den Bogen integrierte Fluenz. Kontrollpunktverläufe: gesamtes Feld.",
                        "Beam's-eye view: field start · Exact CP 0 · Not arc-integrated fluence. Control-point trajectories: whole field.")
                    : ReviewLanguage.Label("Kontrollpunktverläufe | Gesamtes Feld", "Control-point trajectories | Whole field"));
                if (facts != null && facts.Line().Length > 0) { var line = section.AddParagraph(facts.Line()); line.Format.Font.Bold = true; line.Format.KeepWithNext = true; line.Format.SpaceAfter = Unit.FromMillimeter(2); }
                introduction.Format.Font.Size = 8;
                introduction.Format.KeepWithNext = true;
                introduction.Format.SpaceAfter = Unit.FromMillimeter(2);
                Table panel = CreateTable(section, 17.0, 10.3);
                panel.Borders.Visible = false;
                panel.TopPadding = panel.BottomPadding = Unit.FromPoint(0);
                Row row = panel.AddRow();
                row.VerticalAlignment = VerticalAlignment.Top;
                var left = row.Cells[0]; var right = row.Cells[1];
                left.Format.SpaceAfter = right.Format.SpaceAfter = Unit.FromPoint(2);
                if (includeBeamEyeViews && canShow)
                {
                    byte[] png = ClearPlan.Rendering.BeamEyeViewRenderer.RenderReport(beam, cp, drr, synthetic, displayMode:layerMode, targetIds:targetIds);
                    var image = left.AddImage("base64:" + Convert.ToBase64String(png));
                    image.Width = Unit.FromCentimeter(panel.Columns[0].Width.Centimeter - 0.3);
                    image.LockAspectRatio = true;
                }
                else left.AddParagraph(includeBeamEyeViews
                    ? ReviewLanguage.Label("DRR nicht verfügbar – kein gültiges Bild zum Feldstart.", "DRR unavailable - no valid field-start image supplied.")
                    : ReviewLanguage.Label("Feldbilder per Reportoption ausgelassen.", "Beam imagery omitted by report option."));
                if (includeBeamEyeViews) left.AddParagraph(ReviewImageRenderer.StartAngles(cp)).Format.Font.Size = 8;
                var traces = right.AddImage(ReviewImageRenderer.ControlPointTraces(beam));
                traces.Width = Unit.FromCentimeter(panel.Columns[1].Width.Centimeter - 0.3);
                traces.LockAspectRatio = true;
                right.AddParagraph(ReviewLanguage.Label("Dosisrate gestrichelt = geschätzt, durchgezogen = Planwerte.", "Dose rate dashed = estimated, solid = plan values.")).Format.Font.Size = 7.5;
            }
            if (!namingPrinted && fieldRows != null && fieldRows.Count > 0) AddFieldRows(section, fieldRows);
            if (unavailable.Count > 0)
            {
                AddHeading(section, "Field reviews | Unavailable inputs");
                foreach (string message in unavailable) section.AddParagraph(message).Format.Font.Size = 8;
            }
        }

        /// <summary>Fixed gantry and one unchanged aperture without a dose-rate course: a trajectory would only show flat lines.</summary>
        internal static bool IsStaticField(ReviewBeamAnalysis beam)
        {
            var points = (beam.ControlPoints ?? new List<ReviewControlPointSample>()).Where(item => item != null).ToList();
            if (points.Count == 0 || HasRateTrajectory(beam)) return false;
            var areas = points.Where(item => item.ApertureAreaCm2.HasValue).Select(item => item.ApertureAreaCm2.Value).ToList();
            return points.All(item => Math.Abs(item.GantryAngleDegrees - points[0].GantryAngleDegrees) < 0.05) && (areas.Count == 0 || areas.Max() - areas.Min() < 0.01);
        }

        private void AddStaticField(Cell cell, ReviewBeamAnalysis beam, ReviewControlPointSample cp, FieldSummary facts, byte[] png)
        {
            var title = cell.AddParagraph(ReviewLanguage.Label("Feldübersicht | ", "Field review | ") + Safe(beam.BeamId, "Beam"));
            title.Format.Font.Size = 13; title.Format.Font.Bold = true; title.Format.SpaceAfter = Unit.FromMillimeter(1.5);
            if (facts != null && facts.Line().Length > 0) { var line = cell.AddParagraph(facts.Line()); line.Format.Font.Bold = true; line.Format.SpaceAfter = Unit.FromMillimeter(2); }
            var image = cell.AddImage("base64:" + Convert.ToBase64String(png)); image.Width = Unit.FromCentimeter(cell.Column.Width.Centimeter - 0.3); image.LockAspectRatio = true;
            cell.AddParagraph(ReviewImageRenderer.StartAngles(cp)).Format.Font.Size = 8;
        }

        private static bool IsFiniteNonnegative(double? value)
        {
            return value.HasValue && value.Value >= 0 && !double.IsNaN(value.Value) && !double.IsInfinity(value.Value);
        }

        private static bool HasRateTrajectory(ReviewBeamAnalysis beam)
        {
            return beam != null && (beam.ControlPoints ?? new List<ReviewControlPointSample>()).Any(cp => cp != null &&
                (IsFiniteNonnegative(cp.PlannedDoseRateMuPerMin) ||
                 beam.DoseRateEstimateStatus == "Estimated" && IsFiniteNonnegative(cp.EstimatedDoseRateMuPerMin)));
        }

        private void AddPlanRows(
            Section section,
            IList<ReviewReportPlanRow> rows)
        {
            AddPlanTable(section, rows, "Active plan");
        }

        private void AddPlanTable(Section section, IList<ReviewReportPlanRow> rows, string heading)
        {
            AddHeading(section, heading);
            Table table = CreateTable(
                section,
                4.0,
                3.0,
                2.0,
                2.0,
                1.8,
                3.0);
            AddHeader(
                table,
                "Plan",
                "Created",
                "Dose/Fx [Gy]",
                "Total [Gy]",
                "Fractions",
                "Target");
            foreach (ReviewReportPlanRow row in rows ??
                     new List<ReviewReportPlanRow>())
            {
                Row target = table.AddRow();
                SetCells(
                    target,
                    row.DisplayLabel,
                    FormatLocal(row.CreatedUtc),
                    FormatNumber(row.DosePerFractionGy),
                    FormatNumber(row.TotalDoseGy),
                    FormatNumber(row.FractionCount),
                    row.TargetDisplayLabel);
            }
        }

        private void AddPqmRows(
            Section section,
            IList<ReviewReportPqmRow> rows)
        {
            AddGoalRows(section, rows, null, null);
        }

        /// <summary>
        /// Clinical goals grouped by origin (Eclipse Clinical Goals, configured goals, default rule),
        /// ordered by priority within each group. Values and statuses are printed as supplied.
        /// </summary>
        private void AddGoalRows(
            Section section,
            IList<ReviewReportPqmRow> rows,
            IList<ReviewReportSourceRow> sources,
            string sourceNote)
        {
            var all = ReviewGoalPresentation.Order((rows ?? new List<ReviewReportPqmRow>()).Where(row => row != null),
                row => row.SourceLabel, row => row.StableId, row => row.Priority);
            string eclipseNote = EclipseGoalNote(all, sources);
            var eclipse = all.Where(IsEclipseGoal).ToList(); var ordered = all.Where(row => !IsEclipseGoal(row)).ToList();
            // Eclipse Clinical Goals keep a section of their own, also to say that the plan has none.
            bool ownSection = eclipse.Count > 0 || eclipseNote != null;
            if (ownSection)
            {
                AddHeading(section, EclipseGoalHeading);
                if (!string.IsNullOrWhiteSpace(sourceNote)) Note(section, sourceNote);
                if (eclipse.Count > 0) AddGoalTable(section, eclipse); else Note(section, eclipseNote + (ordered.Count == 0 ? "" : GoalFallbackSuffix()));
                if (eclipse.Count > 0 && ordered.Count == 0) return;
            }
            AddHeading(section, ownSection ? OtherGoalHeading : "Clinical goals");
            if (!ownSection && !string.IsNullOrWhiteSpace(sourceNote)) Note(section, sourceNote);
            if (ordered.Count == 0)
            {
                Note(section, ReviewLanguage.Label(
                    "Keine klinischen Ziele vorhanden: weder in Eclipse hinterlegt noch aus der Konfiguration zugeordnet. Das ist keine bestandene Prüfung.",
                    "No clinical goals: none assigned in Eclipse and none matched from the configuration. This is not a passed review."));
                return;
            }
            AddGoalTable(section, ordered);
        }

        internal const string EclipseGoalHeading = "Eclipse Clinical Goals", OtherGoalHeading = "Clinical goals | Prescription and configuration";
        internal static bool IsEclipseGoal(ReviewReportPqmRow row) { return ReviewGoalPresentation.SourceKind(row.SourceLabel, row.StableId) == ReviewGoalPresentation.EclipseKind; }

        /// <summary>Says which lines were completed by hand and what the prescription says there; null when there are none.</summary>
        internal static string SupplementText(IEnumerable<ReviewReportPqmRow> rows)
        {
            var lines = rows.Where(row => row.SupplementedWording != null).Select(row => row.ResolvedStructureId + " " + row.Objective + " ← " + row.TemplateStructure + ": " + row.SupplementedWording).ToList();
            return lines.Count == 0 ? null : ReviewLanguage.Label("In ClearPlan von Hand nachgetragen (← Wortlaut der Verschreibung): ", "Completed by hand in ClearPlan (← wording of the prescription): ") + string.Join("; ", lines);
        }

        private void AddGoalTable(Section section, List<ReviewReportPqmRow> ordered)
        {
            string wording = GoalWordingText(ordered);
            ordered = ordered.Where(row => !IsFoldedGoal(row)).ToList();
            if (ordered.Count == 0) { Note(section, wording); return; }
            bool hasPriority = ordered.Any(row => !string.IsNullOrWhiteSpace(row.Priority));
            bool hasVariation = ordered.Any(row => row.Variation.HasValue);
            var widths = new List<double>();
            var headings = new List<string>();
            if (hasPriority) { widths.Add(1.6); headings.Add("Prio."); }
            widths.AddRange(new[] { 7.0, 3.4, 4.0 });
            headings.AddRange(new[] { "Template structure → matched structure", "Objective", "Goal" });
            if (hasVariation) { widths.Add(3.2); headings.Add("Variation"); }
            widths.Add(3.2); headings.Add("Achieved");
            widths.Add(4.4); headings.Add("Status");
            Table table = CreateTable(section, widths.ToArray());
            AddHeader(table, headings.ToArray());
            string group = null; var reasons = new List<string>();
            foreach (ReviewReportPqmRow row in ordered)
            {
                string kind = ReviewGoalPresentation.SourceKind(row.SourceLabel, row.StableId);
                if (kind != group)
                {
                    // Origin as a quiet group line: bold text, no shading.
                    group = kind;
                    Row caption = table.AddRow();
                    caption.KeepWith = 1;
                    caption.Cells[0].MergeRight = headings.Count - 1;
                    var text = caption.Cells[0].AddParagraph();
                    text.AddFormattedText(ReviewGoalPresentation.SourceCaption(kind), TextFormat.Bold);
                    text.Format.SpaceBefore = Unit.FromPoint(2);
                }
                Row target = table.AddRow();
                var values = new List<string>();
                if (hasPriority) values.Add(Safe(row.Priority, "–"));
                values.Add(row.TemplateStructure == row.ResolvedStructureId ? row.TemplateStructure :
                    Safe(row.TemplateStructure, "-") + " → " + Safe(row.ResolvedStructureId, ReviewReportLabels.Status("unmatched")));
                values.Add(row.Objective);
                values.Add(row.Goal.HasValue ? Sign(row.Comparator) + " " + FormatValue(row.Goal, row.Unit) :
                    ReviewLanguage.Label("Nicht festgelegt", "Not configured"));
                if (hasVariation) values.Add(row.Variation.HasValue ? FormatValue(row.Variation, row.Unit) : "–");
                values.Add(FormatValue(row.AchievedValue, row.Unit));
                string reason = ReviewLanguage.Text(ReviewImageRenderer.PqmUnavailableReason(row));
                if (!string.IsNullOrWhiteSpace(reason) && !reasons.Contains(reason)) reasons.Add(reason);
                values.Add(ReviewReportLabels.Status(row.Status) +
                    (string.IsNullOrWhiteSpace(reason) ? "" : " " + Footnote(reasons.IndexOf(reason))));
                int statusCell = values.Count - 1;
                SetFittedCells(target, values.ToArray());
                MarkStatus(target.Cells[statusCell], row.Status);
            }
            for (int index = 0; index < reasons.Count; index++) Note(section, Footnote(index) + " " + reasons[index]);
            if (wording != null) Note(section, wording);
            string supplement = SupplementText(ordered); if (supplement != null) Note(section, supplement);
            if (ordered.Any(row => row.Status == ReviewStatusCodes.NotEvaluated))
                Note(section, ReviewLanguage.Label(
                    "„Nicht bewertet“ gilt nicht als erfüllt. Messwerte beziehen sich auf die aktuelle Plandosis ohne Skalierung.",
                    "Not evaluated is not passed. Available measurements use the current plan dose without scaling."));
        }

        private static string Footnote(int index) { return new string("¹²³⁴⁵⁶⁷⁸⁹"[Math.Min(index, 8)], 1); }
        internal static string Sign(string comparator)
        { return (comparator ?? "").Replace("<=", "≤").Replace(">=", "≥"); }

        internal static string GoalFallbackSuffix()
        {
            return ReviewLanguage.Label(" Ersatzweise gelten die übrigen Zielvorgaben unten.", " The remaining goals below apply instead.");
        }

        internal static string EclipseGoalNote(IList<ReviewReportPqmRow> rows, IList<ReviewReportSourceRow> sources)
        {
            if (rows.Any(row => ReviewGoalPresentation.SourceKind(row.SourceLabel, row.StableId) == ReviewGoalPresentation.EclipseKind)) return null;
            var eclipse = (sources ?? new List<ReviewReportSourceRow>()).FirstOrDefault(source => source != null &&
                (source.StableId == "source-eclipse-goals" || source.SourceCode == "eclipse-clinical-goals"));
            // "available" with no visible row means the rows are hidden by the report filter, not absent.
            return eclipse == null ? null : ReviewGoalPresentation.NoEclipseGoals(eclipse.Status);
        }

        private static void Note(Section section, string text, double size = 8)
        {
            var note = section.AddParagraph(text);
            note.Format.Font.Size = size;
            note.Format.SpaceAfter = Unit.FromPoint(2);
        }

        internal static List<ReviewReportCheckRow> Warnings(ReviewReportDocument data) { return OrderedChecks(data.PlanCheckRows).Where(row => PlanWarnings.Is(row.Category)).ToList(); }
        internal static List<ReviewReportCheckRow> Checks(ReviewReportDocument data) { return OrderedChecks(data.PlanCheckRows).Where(row => !PlanWarnings.Is(row.Category)).ToList(); }
        internal static string WarningStatus(ReviewReportDocument data)
        {
            var source = (data.Sources ?? new List<ReviewReportSourceRow>()).FirstOrDefault(row => row != null && row.StableId == PlanWarnings.SourceStableId);
            return source == null ? null : source.Status;
        }

        /// <summary>Warnings of the planning system stand apart from the ClearPlan checks, so that none is overlooked.</summary>
        private void AddEclipseWarnings(Section section, ReviewReportDocument data)
        {
            var rows = Warnings(data); string state = PlanWarnings.StateText(rows.Count, WarningStatus(data));
            if (rows.Count == 0 && state == null) return;
            AddHeading(section, "Eclipse warnings");
            if (rows.Count > 0)
            {
                Table table = CreateTable(section, 1.9, 14.6, 5.4, 3.5);
                table.TopPadding = table.BottomPadding = Unit.FromMillimeter(0.6);
                table.Format.Font.Size = 8;
                AddHeader(table, "Prio.", "Message", "Fields", "Origin");
                foreach (var row in rows)
                {
                    Row target = table.AddRow();
                    SetCells(target, ReviewGrade.Text(row.Status, row.Severity), row.Message, WarningFields(row), PlanWarnings.Origin(row.CheckId));
                    EmphasizeGrade(target.Cells[0], row.Status, row.Severity);
                }
            }
            if (state != null) Note(section, state);
        }
        /// <summary>Messages of the approval check concern the plan; their code is no field.</summary>
        internal static string WarningFields(ReviewReportCheckRow row) { return row.CheckId == PlanWarnings.ValidationCheckId ? "" : row.ObservedValue; }

        private void AddPlanCheckRows(
            Section section,
            IList<ReviewReportCheckRow> rows)
        {
            AddCheckTable(section, rows, "PlanCheck");
        }

        private void AddCheckTable(Section section, IList<ReviewReportCheckRow> rows, string heading)
        {
            AddHeading(section, heading);
            Table table = CreateTable(section, 1.9, 15.6, 4.4, 3.5);
            table.TopPadding = table.BottomPadding = Unit.FromMillimeter(0.6);
            table.Format.Font.Size = 8;
            AddHeader(table, "Prio.", "Message", "Status", "Check ID");
            foreach (ReviewReportCheckRow row in OrderedChecks(rows))
            {
                Row target = table.AddRow();
                SetCells(
                    target,
                    ReviewGrade.Text(row.Status, row.Severity),
                    ReviewLanguage.Text(row.Message),
                    ReviewReportLabels.Status(row.Status),
                    PlanCheckText.Id(row.CheckId, row.CheckCode));
                MarkStatus(target.Cells[2], row.Status);
                EmphasizeGrade(target.Cells[0], row.Status, row.Severity);
            }
        }

        /// <summary>Major first, then minor, then everything without a deviation; the order within a group is kept.</summary>
        internal static IEnumerable<ReviewReportCheckRow> OrderedChecks(IEnumerable<ReviewReportCheckRow> rows)
        {
            return (rows ?? new List<ReviewReportCheckRow>()).Where(row => row != null).OrderBy(row => ReviewGrade.Rank(row.Status, row.Severity));
        }

        private static void EmphasizeGrade(Cell cell, string status, string severity)
        {
            string grade = ReviewGrade.Of(status, severity);
            if (grade == null) return;
            cell.Format.Font.Bold = true;
            cell.Format.Font.Color = grade == ReviewGrade.Major ? Color.FromRgb(176, 28, 28) : Color.FromRgb(130, 85, 0);
        }

        private void AddFieldRows(
            Section section,
            IList<ReviewReportFieldRow> rows)
        {
            AddHeading(section, "Field identifiers and names");
            Table table = CreateTable(
                section,
                1.5,
                1.5,
                2.5,
                2.5,
                4.0,
                4.0,
                2.0,
                2.0);
            AddHeader(
                table,
                "Order",
                "Beam #",
                "Current ID",
                "Expected ID",
                "Current name",
                "Suggested name",
                "ID status",
                "Name status");
            foreach (ReviewReportFieldRow row in rows ??
                     new List<ReviewReportFieldRow>())
            {
                Row target = table.AddRow();
                SetCells(
                    target,
                    row.TreatmentOrder.ToString(
                        CultureInfo.InvariantCulture),
                    row.BeamNumber.ToString(CultureInfo.InvariantCulture),
                    row.CurrentId,
                    row.ExpectedId,
                    row.CurrentName,
                    row.SuggestedName,
                    ReviewReportLabels.Status(row.IdStatus),
                    ReviewReportLabels.Status(row.NameStatus));
                MarkStatus(target.Cells[6], row.IdStatus);
                MarkStatus(target.Cells[7], row.NameStatus);
            }
        }

        private void AddMappingRows(
            Section section,
            IList<ReviewReportStructureMappingRow> rows)
        {
            AddHeading(section, "Structure mapping");
            if(rows==null || rows.Count==0)
            {
                section.AddParagraph(ReviewLanguage.Label("Keine bestätigten Zuordnungen von Zielen zu Strukturen in diesem Report.", "No confirmed objective-to-structure assignments in this report."));
                return;
            }
            Table table = CreateTable(section, 10.0, 10.0, 7.3);
            AddHeader(
                table,
                "Template structure",
                "Resolved structure",
                "Status");
            foreach (ReviewReportStructureMappingRow row in rows ??
                     new List<ReviewReportStructureMappingRow>())
            {
                Row target = table.AddRow();
                SetCells(
                    target,
                    row.TemplateStructure,
                    row.SelectedStructureId,
                    ReviewReportLabels.Status(row.Status));
                MarkStatus(target.Cells[2], row.Status);
            }
        }

        private void AddDvhRows(Section section, IList<ReviewReportDvhSeries> rows)
        {
            AddHeading(section, "DVH statistics | Dose in Gy");
            // One column per value, same order as the GUI table (2026-11-20). The line mark replaces a legend in the picture.
            var displayed = DvhTableRows(rows);
            bool details = displayed.Any(row => row.HighResolution.HasValue || row.AssignedHu.HasValue);
            Table table = details ? CreateTable(section, 1.4, 5.6, 2.6, 2.2, 2.2, 2.2, 2.2, 2.2, 2.2, 2.1, 2.3) : CreateTable(section, 1.4, 6.2, 2.6, 2.8, 2.8, 2.8, 2.8, 2.8, 2.8);
            table.Format.Font.Size = 7.5;
            table.TopPadding = table.BottomPadding = Unit.FromMillimeter(0.2);
            var headings = new List<string> { "Line", "Structure", "Volume [cm3]", "Dmin", "D98%", "D50%", "Dmean", "D2%", "Dmax" };
            if (details) headings.AddRange(new[] { "Resolution", "Density [HU]" });
            AddHeader(table, headings.ToArray());
            foreach (var row in displayed)
            {
                var stats = row.Statistics; var target = table.AddRow();
                var values = new List<string> { "", row.DisplayName, FormatNumber(row.VolumeCc),
                    stats == null ? "-" : DvhValue(stats.MinimumDoseGy, stats.MinimumDoseEstimated),
                    stats == null ? "-" : DvhValue(stats.D98Gy, false),
                    stats == null ? "-" : DvhValue(stats.MedianDoseGy, false),
                    stats == null ? "-" : DvhValue(stats.MeanDoseGy, stats.MeanDoseEstimated),
                    stats == null ? "-" : DvhValue(stats.D2Gy, false),
                    stats == null ? "-" : DvhValue(stats.MaximumDoseGy, stats.MaximumDoseEstimated) };
                if (details) { values.Add(StructureDetail.ResolutionText(row.HighResolution) ?? "-"); values.Add(StructureDetail.DensityText(row.HighResolution, row.AssignedHu) ?? "-"); }
                SetFittedCells(target, values.ToArray());
                if (row.AssignedHu.HasValue) target.Cells[10].Format.Font.Bold = true;
                if (row.HighResolution == true) target.Cells[9].Format.Font.Bold = true;
                if (!ReviewImageRenderer.IsPlotted(row)) continue;
                var mark = ((Paragraph)target.Cells[0].Elements[0]).AddImage(ReviewImageRenderer.DvhLineMarkPng(row));
                mark.Width = Unit.FromCentimeter(0.95); mark.LockAspectRatio = true;
            }
            bool estimates = displayed.Any(row => row.Statistics != null && (row.Statistics.MinimumDoseEstimated || row.Statistics.MeanDoseEstimated || row.Statistics.MaximumDoseEstimated));
            var note = section.AddParagraph(ReviewLanguage.Label(
                "Dosis in Gy. D98% / D50% / D2%: Dosis bei 98 % / 50 % / 2 % Volumen. " + (estimates ? "~: geschätzter Wert; " : "") + "-: nicht verfügbar." + (details ? " Dichte: CT = Werte aus dem CT, Zahl = zugewiesene HU (Dichteüberschreibung)." : ""),
                "Dose in Gy. D98% / D50% / D2%: dose at 98% / 50% / 2% volume. " + (estimates ? "~: estimated statistic; " : "") + "-: unavailable." + (details ? " Density: CT = values from the CT, number = assigned HU (density override)." : "")));
            note.Format.Font.Size = 8;
        }

        private string DvhValue(double? value, bool estimated)
        {
            return value.HasValue ? (estimated ? "~" : "") + FormatNumber(value) : "-";
        }

        private string DvhPair(double? first, double? second, bool estimated)
        {
            return (estimated ? "approx. " : "") + (first.HasValue ? FormatNumber(first) : "-") + " / " +
                (second.HasValue ? FormatNumber(second) : "-");
        }

        private void AddHeading(Section section, string text)
        {
            section.AddParagraph(ReviewReportLabels.Text(text), StyleNames.Heading2);
        }

        private Table CreateTable(
            Section section,
            params double[] columnWidthsCentimeter)
        {
            Table table = section.AddTable();
            // Plain print style: no grid and no fills, only a line below the column heads.
            table.Rows.LeftIndent = 0;
            table.Format.Font.Size = 8.5;
            table.LeftPadding = Unit.FromMillimeter(1.2);
            table.RightPadding = Unit.FromMillimeter(1.2);
            table.TopPadding = Unit.FromMillimeter(0.6);
            table.BottomPadding = Unit.FromMillimeter(0.6);
            // Call-site values are relative width weights; every review table spans the same content box.
            double totalWeight = columnWidthsCentimeter.Sum();
            double availableWidth = ContentWidthCentimeter(section);
            if (totalWeight <= 0 || columnWidthsCentimeter.Any(width => width <= 0))
                throw new ArgumentException("Review table column weights must be positive.");
            foreach (double width in columnWidthsCentimeter)
            {
                table.AddColumn(Unit.FromCentimeter(width / totalWeight * availableWidth));
            }

            return table;
        }

        private static double ContentWidthCentimeter(Section section)
        {
            Unit width, height;
            PageSetup.GetPageSize(section.PageSetup.PageFormat, out width, out height);
            double pageWidth = section.PageSetup.Orientation == Orientation.Landscape ? height.Centimeter : width.Centimeter;
            return pageWidth - section.PageSetup.LeftMargin.Centimeter - section.PageSetup.RightMargin.Centimeter;
        }

        private void AddHeader(Table table, params string[] labels)
        {
            Row row = table.AddRow();
            row.HeadingFormat = true;
            row.Borders.Bottom.Width = 0.75;
            SetCells(row, labels.Select(ReviewReportLabels.Text).ToArray());
        }

        private void SetCells(Row row, params string[] values)
        {
            int columnCount = row.Table == null
                ? row.Cells.Count
                : row.Table.Columns.Count;
            for (int index = 0;
                 index < values.Length && index < columnCount;
                 index++)
            {
                row.Cells[index].AddParagraph(
                    Safe(values[index], string.Empty));
            }
        }

        /// <summary>Identifiers have no space to wrap at: a long one continues after an underscore on the next line; without one it is set smaller.</summary>
        private void SetFittedCells(Row row, params string[] values)
        {
            double size = row.Table.Format.Font.Size.Point;
            using (var bitmap = new System.Drawing.Bitmap(1, 1))
            using (var graphics = System.Drawing.Graphics.FromImage(bitmap))
            using (var font = new System.Drawing.Font("Arial", 10f, System.Drawing.GraphicsUnit.Point))
            {
                graphics.PageUnit = System.Drawing.GraphicsUnit.Point;
                Func<string, double> measure = text => graphics.MeasureString(text, font, int.MaxValue, System.Drawing.StringFormat.GenericTypographic).Width / 10.0;
                for (int index = 0; index < values.Length && index < row.Table.Columns.Count; index++)
                {
                    double available = row.Table.Columns[index].Width.Point - 8.0, widest = 0;
                    var paragraph = row.Cells[index].AddParagraph(); string[] words = Safe(values[index], string.Empty).Split(' ');
                    for (int word = 0; word < words.Length; word++)
                    {
                        if (word > 0) paragraph.AddText(" ");
                        foreach (string line in WrapIdentifier(words[word], text => measure(text) * size <= available))
                        {
                            if (line.Length == 0) { paragraph.AddLineBreak(); continue; }
                            paragraph.AddText(line); widest = Math.Max(widest, measure(line));
                        }
                    }
                    if (widest * size > available) paragraph.Format.Font.Size = Unit.FromPoint(Math.Max(5.0, Math.Floor(available / widest * 10.0) / 10.0));
                }
            }
        }

        /// <summary>The parts of one word; an empty part is a line break. Breaks only after "_", "+" or "/".</summary>
        internal static IEnumerable<string> WrapIdentifier(string word, Func<string, bool> fits)
        {
            while (!fits(word))
            {
                int cut = word.Length - 1;
                while (cut > 0 && !("_+/".IndexOf(word[cut - 1]) >= 0 && fits(word.Substring(0, cut)))) cut--;
                if (cut <= 0) break;
                yield return word.Substring(0, cut); yield return string.Empty; word = word.Substring(cut);
            }
            if (word.Length > 0) yield return word;
        }

        /// <summary>Status cell: symbol and colour, so the result also reads in greyscale print.</summary>
        private void MarkStatus(Cell cell, string status)
        {
            string glyph = StatusGlyphs.For(status);
            if (glyph == null) return;
            var paragraph = cell.Elements.Count > 0 ? cell.Elements[0] as Paragraph : null;
            if (paragraph == null) paragraph = cell.AddParagraph();
            ColourStatus(paragraph, status);
            var image = new global::MigraDoc.DocumentObjectModel.Shapes.Image(glyph);
            image.Height = Unit.FromMillimeter(2.7);
            image.LockAspectRatio = true;
            paragraph.Elements.InsertObject(0, image);
            paragraph.Elements.InsertObject(1, new Text("\u00a0"));
        }

        /// <summary>Text colour instead of a cell fill; deviations are bold, so they stand out in greyscale too.</summary>
        private static void ColourStatus(Paragraph paragraph, string status)
        {
            string kind = StatusGlyphs.Kind(status);
            if (kind == null) return;
            paragraph.Format.Font.Color = kind == StatusGlyphs.Check ? Color.FromRgb(27, 110, 50) : kind == StatusGlyphs.Cross ? Color.FromRgb(176, 28, 28) : Color.FromRgb(130, 85, 0);
            paragraph.Format.Font.Bold = kind != StatusGlyphs.Check;
        }

        private string FormatValue(double? value, string unit)
        {
            string formatted = FormatNumber(value);
            if (formatted.Length == 0)
            {
                return formatted;
            }

            return string.IsNullOrWhiteSpace(unit)
                ? formatted
                : formatted + " " + unit;
        }

        private string FormatNumber(double? value)
        {
            return value.HasValue
                ? value.Value.ToString("0.###", CultureInfo.InvariantCulture)
                : string.Empty;
        }

        private string FormatNumber(int? value)
        {
            return value.HasValue
                ? value.Value.ToString(CultureInfo.InvariantCulture)
                : string.Empty;
        }

        /// <summary>
        /// Local date and time as the reader expects it. A value without a time of day
        /// (00:00 in UTC or local time) shows the date only, never a placeholder time.
        /// </summary>
        internal static string FormatLocal(DateTimeOffset? value)
        {
            if (!value.HasValue || value.Value == default(DateTimeOffset)) return string.Empty;
            DateTimeOffset local = value.Value.ToLocalTime();
            bool english = ReviewLanguage.Code == "en";
            string date = local.ToString(english ? "yyyy-MM-dd" : "dd.MM.yyyy", CultureInfo.InvariantCulture);
            bool dateOnly = value.Value.UtcDateTime.TimeOfDay == TimeSpan.Zero || local.TimeOfDay == TimeSpan.Zero;
            return dateOnly ? date : date + (english ? " " : ", ") + local.ToString("HH:mm", CultureInfo.InvariantCulture);
        }

        /// <summary>Report mode and watermark constants are English in the data; show them in the report language.</summary>
        internal static string ModeText(string value)
        {
            if (string.Equals(value, ReviewSnapshotReportMapper.SyntheticWatermark, StringComparison.Ordinal))
                return ReviewLanguage.Label("SYNTHETISCHE DEMONSTRATION – NICHT FÜR DEN KLINISCHEN EINSATZ", value);
            if (string.Equals(value, "ACTIVE PLAN REVIEW - NOT AN APPROVAL", StringComparison.Ordinal))
                return ReviewLanguage.Label("PRÜFUNG DES AKTIVEN PLANS – KEINE FREIGABE", value);
            return ReviewLanguage.Text(value);
        }

        private string Safe(string value, string fallback)
        {
            return string.IsNullOrWhiteSpace(value)
                ? (fallback ?? string.Empty)
                : value;
        }
        

        private void AddHeaderAndFooter(Section section, ReportData data)
        {
            new HeaderAndFooter().Add(section, data);
        }

        private void AddContents(Section section, ReportData data)
        {

            AddPatientInfo(section, data.ReportPatient, data.ReportPlanningItem);
            AddRefs(section, data.ReportStructureSet, data.ReportPlanningItem, data.ReportPQMs, data.ReportRefs, data.ReportDVH);
            AddPCs(section, data.ReportPCs, data.ReportPlanningItem);
            //section.AddPageBreak();
            AddPQMs(section, data.ReportStructureSet, data.ReportPlanningItem, data.ReportPQMs, data.ReportPatient);
            AddDVHstats(section, data.ReportDVHstats);
        }

        private void AddPatientInfo(Section section, ReportPatient patient, ReportPlanningItem reportPlanningItem)
        {
            new PatientInfo().Add(section, patient, reportPlanningItem);
        }

        private void AddPQMs(Section section, ReportStructureSet structureSet, ReportPlanningItem reportPlanningItem, ReportPQMs reportPQMs, ReportPatient reportPatient)
        {
            new PQMsContent().Add(section, structureSet, reportPlanningItem, reportPQMs, reportPatient);
        }

        private void AddRefs(Section section, ReportStructureSet structureSet, ReportPlanningItem reportPlanningItem, ReportPQMs reportPQMs, ReportRefs reportRefs, ReportDVH reportDVH)
        {
            new RefsContent().Add(section, structureSet, reportPlanningItem, reportPQMs, reportRefs, reportDVH);
        }

        private void AddPCs(Section section, ReportPCs reportPCs,ReportPlanningItem reportPlanningItem)
        {
            if (reportPlanningItem.PrintPC_CheckboxState == true)
            { new PCsContent().Add(section, reportPCs); }
        }
        private void AddDVHstats(Section section, ReportDVHstats reportDVHstats)
        {
            new DVHstatsContent().Add(section, reportDVHstats);
        }

    }
}
