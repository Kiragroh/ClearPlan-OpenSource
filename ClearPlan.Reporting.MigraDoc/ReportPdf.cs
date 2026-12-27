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
            { "Active plan", "Aktiver Plan" }, { "Current plan", "Aktueller Plan" },
            { "Plans in this sum", "Pläne dieser Summe" }, { "Chapter", "Kapitel" }, { "Prescription", "Verschreibung" }, { "Plan sum", "Plansumme" },
            { "Dose-volume overview | Plan sum", "Dosis-Volumen-Übersicht | Plansumme" },
            { "PlanCheck | Plan sum", "PlanCheck | Plansumme" },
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
            { "Result", "Ergebnis" }, { "Message", "Meldung" }, { "Check", "Prüfung" }, { "Category", "Kategorie" },
            { "Order", "Reihenfolge" }, { "Beam #", "Feld #" }, { "Current ID", "Aktuelle ID" }, { "Expected ID", "Erwartete ID" },
            { "Current name", "Aktueller Name" }, { "Suggested name", "Namensvorschlag" },
            { "ID status", "ID-Status" }, { "Name status", "Namensstatus" }, { "Structure", "Struktur" },
            { "Volume [cm3]", "Volumen [cm3]" }, { "Volume [cm³]", "Volumen [cm³]" },
            { "Target / body", "Zielvolumen / Körper" }, { "Target [cm³]", "Zielvolumen [cm³]" },
            { "PTV / inputs", "PTV / Eingangswerte" }, { "Body V100 [cm3]", "Körper V100 [cm3]" },
            { "Body V50 [cm3]", "Körper V50 [cm3]" }, { "Couch", "Tisch" },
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

        /// <summary>Two grades of deviation: minor stays within the variation limit, major does not.</summary>
        public static string Graded(string status, string severity)
        {
            string state = (status ?? string.Empty).ToLowerInvariant(), grade = (severity ?? string.Empty).ToLowerInvariant();
            if (state == "variation" && grade == "warning") return ReviewLanguage.Label("Abweichung (gering)", "Variation (minor)");
            if ((state == "fail" || state == "failed") && grade == "error") return ReviewLanguage.Label("Nicht erfüllt (erheblich)", "Not met (major)");
            return grade.Length == 0 || grade == "none" || grade == state ? Status(status) :
                string.Format(CultureInfo.InvariantCulture, "{0} ({1})", Status(status), Status(severity));
        }

        public static string GoalGradeNote()
        {
            return ReviewLanguage.Label(
                "Gering: Ziel verfehlt, aber innerhalb der Variationsgrenze. Erheblich: auch die Variationsgrenze verfehlt oder keine festgelegt.",
                "Minor: goal missed but within the variation limit. Major: variation limit also missed, or none set.");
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
            document.Styles[StyleNames.Normal].Font.Name = "Segoe UI";
            document.Styles[StyleNames.Normal].Font.Size = 9;
            document.Styles[StyleNames.Heading1].Font.Color = Color.FromRgb(18, 48, 70);
            document.Styles[StyleNames.Heading2].Font.Color = Color.FromRgb(18, 92, 112);
            document.Styles[StyleNames.Heading2].ParagraphFormat.Shading.Color = Colors.White;
            document.Styles[StyleNames.Heading2].Font.Size = 12;
            document.Styles[StyleNames.Heading2].ParagraphFormat.KeepWithNext = true;
            document.Styles[StyleNames.Heading2].ParagraphFormat.SpaceBefore = Unit.FromPoint(6);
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
            SetUpReviewPage(section);
            AddReviewHeaderAndFooter(section, data, watermark);
            if (data.PlanSum == null) AddReviewContents(section, data, watermark);
            else AddPlanSumContents(section, data, watermark);
            document.Add(section);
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

        private void SetUpReviewPage(Section section)
        {
            section.PageSetup.PageFormat = PageFormat.A4;
            section.PageSetup.Orientation = Orientation.Landscape;
            section.PageSetup.LeftMargin = Unit.FromCentimeter(1.2);
            section.PageSetup.TopMargin = Unit.FromCentimeter(1.3);
            section.PageSetup.RightMargin = Unit.FromCentimeter(1.2);
            // Reserve the complete identity/version/status footer plus separation
            // from a table that fills the last available body line.
            section.PageSetup.BottomMargin = Unit.FromCentimeter(2.1);
            section.PageSetup.HeaderDistance = Unit.FromCentimeter(0.6);
            section.PageSetup.FooterDistance = Unit.FromCentimeter(0.6);
        }

        private void AddReviewHeaderAndFooter(
            Section section,
            ReviewReportDocument data,
            string watermark)
        {
            var running = section.Headers.Primary.AddParagraph(ReviewReportDocument.ReportTitle + "  /  " + Safe(data.PlanDisplayLabel, ReviewReportLabels.Text("Active plan")));
            running.Format.Font.Size = 8;
            running.Format.Font.Color = Color.FromRgb(86, 103, 121);
            string identity = data.Synthetic
                ? ReviewLanguage.Label("Synthetischer Demo-Patient | ID: DEMO-", "Synthetic demo patient | ID: DEMO-") + Safe(data.ScenarioId, "example")
                : Safe(data.PatientDisplayLabel, ReviewLanguage.Label("Name / ID nicht verfügbar", "Name / ID unavailable"));
            var patient = section.Footers.Primary.AddParagraph("Patient: " +
                System.Text.RegularExpressions.Regex.Replace(identity, @"\s+", " ").Trim());
            patient.Format.Font.Size = 8;
            patient.Format.Font.Bold = true;
            patient.Format.SpaceAfter = Unit.FromPoint(1);
            var footer = section.Footers.Primary.AddParagraph();
            footer.Format.Font.Size = 8;
            footer.Format.AddTabStop(
                Unit.FromCentimeter(25.0),
                TabAlignment.Right);
            footer.AddText(
                "ClearPlan · " +
                Safe(data.SoftwareVersion, ReviewLanguage.Label("Version nicht verfügbar", "version unavailable")));
            footer.AddTab();
            footer.AddText(ReviewLanguage.Label("Seite ", "Page "));
            footer.AddPageField();
            footer.AddText(ReviewLanguage.Label(" von ", " of "));
            footer.AddNumPagesField();
            var status = section.Footers.Primary.AddParagraph(ModeText(Safe(watermark, data.ModeLabel)));
            status.Format.Font.Size = 7;
            status.Format.Font.Color = Color.FromRgb(86, 103, 121);
        }

        private void AddReviewContents(
            Section section,
            ReviewReportDocument data,
            string watermark)
        {
            AddReviewTitle(section, data);
            AddPlanRows(section, data.Plans);
            AddPlanDetails(section, data, true);
        }

        private void AddReviewTitle(Section section, ReviewReportDocument data)
        {
            Paragraph title = section.AddParagraph(
                ReviewReportDocument.ReportTitle);
            title.Style = StyleNames.Heading1;
            title.Format.Font.Size = 22;
            title.Format.SpaceBefore = Unit.FromPoint(4);
            // The plan is the headline (course · plan ID); an empty plan name never shows an error text.
            var subtitle = section.AddParagraph(data.Synthetic
                ? Safe(data.Subtitle, data.ScenarioTitle)
                : Safe(data.PlanDisplayLabel, Safe(data.Subtitle, data.ScenarioTitle)));
            subtitle.Format.Font.Size = data.Synthetic ? 11 : 14;
            subtitle.Format.Font.Bold = !data.Synthetic;
            subtitle.Format.SpaceAfter = Unit.FromMillimeter(3);

            Paragraph provenance = section.AddParagraph();
            provenance.AddFormattedText(data.Synthetic ? ReviewLanguage.Label("Szenario: ", "Scenario: ") : ReviewLanguage.Label("Kontext: ", "Context: "), TextFormat.Bold);
            provenance.AddText(Safe(data.ScenarioId, ReviewLanguage.Label("losgelöste Prüfung", "detached review")));
            provenance.AddText(" · ");
            provenance.AddFormattedText(ReviewLanguage.Label("Erstellt: ", "Generated: "), TextFormat.Bold);
            provenance.AddText(data.GeneratedUtc == default(DateTimeOffset)
                ? ReviewLanguage.Label("nicht verfügbar", "unavailable") : FormatLocal(data.GeneratedUtc));
        }

        private void AddPlanDetails(Section section, ReviewReportDocument data, bool withDose)
        {
            if (withDose) AddGoalRows(section, data.VisiblePqmRows(), data.Sources, data.GoalSourceNote());
            // Keep the index table and its underlying volumes together when a long goal
            // list would otherwise leave only a few rows of the first table on the page.
            var targetRows = data.PlanAnalysis == null ? null : data.PlanAnalysis.TargetQuality;
            if (targetRows != null && targetRows.Count >= 5 && data.VisiblePqmRows().Count >= 16)
                section.AddPageBreak();
            AddTargetQuality(section, data.PlanAnalysis);
            AddTargetQualityInputs(section, data.PlanAnalysis);
            AddPlanAnalysis(section, data.PlanAnalysis);
            if (!string.IsNullOrWhiteSpace(data.VisibilityDisclosure()))
                section.AddParagraph(data.VisibilityDisclosure()).Format.Font.Size = 8;
            // Summaries flow together. PlanCheck follows directly instead of opening
            // a page of its own (fewer, fuller pages); every result keeps its status.
            if (data.PlanCheckRows != null && data.PlanCheckRows.Count > 0) AddPlanCheckRows(section, data.PlanCheckRows);
            if (withDose) { AddImagePages(section, data); AddDvhPage(section, data, "Dose-volume overview | Active plan"); }
            AddFieldsAndCollision(section, data);
            // Goal rows already show template -> resolved structure. Only retain
            // additional mappings here, avoiding a second copy of the same data.
            var extraMappings = !withDose ? new List<ReviewReportStructureMappingRow>() : ExtraMappings(data);
            if (extraMappings.Count > 0) AddMappingRows(section, extraMappings);
        }

        private static List<ReviewReportStructureMappingRow> ExtraMappings(ReviewReportDocument data)
        {
            return data.VisibleStructureMappings().Where(mapping =>
                !data.VisiblePqmRows().Any(goal => goal.TemplateStructure == mapping.TemplateStructure &&
                    goal.ResolvedStructureId == mapping.SelectedStructureId)).ToList();
        }

        private void AddImagePages(Section section, ReviewReportDocument data)
        {
            var planImages = ReviewImageRenderer.VisiblePlanImages(data);
            if (planImages.Any(image => image != null && image.SourceStatus == ReviewStatusCodes.Available))
            {
                section.AddPageBreak();
                AddDosePlate(section, planImages, data.Synthetic,
                    data.Synthetic && Core.Simulation.SyntheticPublicationScenarioFactory.ScenarioIds.Contains(data.ScenarioId, StringComparer.Ordinal), data.PlanSum != null);
            }
            else section.AddParagraph(ReviewLanguage.Label("CT-Ansichten nicht verfügbar; keine Bildseiten erzeugt.", "CT views unavailable; no image pages generated.")).Format.Font.Size = 8;
        }

        private void AddDvhPage(Section section, ReviewReportDocument data, string heading)
        {
            section.AddPageBreak();
            AddHeading(section, heading);
            var dvhCurves = data.VisibleDvhSeries().Where(row => (row.Selected || row.RequiredForTargetReview) &&
                row.Points != null && row.Points.Count > 1).OrderByDescending(row => row.RequiredForTargetReview).ToList();
            {
                string dvhPng = ReviewImageRenderer.Dvh(new ReviewReportDocument {
                    DvhSeries = dvhCurves });
                var dvhImage = section.AddImage(dvhPng);
                using (var stream = new System.IO.MemoryStream(Convert.FromBase64String(dvhPng.Substring(7))))
                using (var image = System.Drawing.Image.FromStream(stream))
                    dvhImage.Width = Unit.FromCentimeter(Math.Min(25.5, 9.0 * image.Width / image.Height));
                dvhImage.LockAspectRatio = true;
            }
            AddDvhRows(section, data.VisibleDvhSeries());
        }

        private void AddFieldsAndCollision(Section section, ReviewReportDocument data)
        {
            AddFieldReviewsWithNames(section, data.PlanAnalysis, data.Synthetic, data.IncludeBeamEyeViews, data.FieldRows, data.BevDisplayMode, data.BevTargetIds,
                data.ScenarioId == Core.Simulation.SandboxSnapshotFile.ScenarioIdValue);
            if (data.CollisionBeams != null && data.CollisionBeams.Count > 0) AddCollisionSweeps(section, data.CollisionBeams);
            else if (data.CollisionPreviewPng != null && data.CollisionPreviewPng.Length > 0)
            {
                section.AddPageBreak();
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
            normalization.Format.SpaceAfter = Unit.FromPoint(0);
            Table beams = CreateTable(section, 3.0, 3.0, 2.0, 2.0, 3.5, 3.0, 7.0);
            AddHeader(beams, "Beam", "MLC model", "Layers", "MU", "Nominal MU/min", "Geometry", "Availability note");
            foreach (var beam in analysis.Beams ?? new List<ReviewBeamAnalysis>())
                SetCells(beams.AddRow(), beam.BeamId, beam.MlcModel, beam.GeometryStatus=="available" ? beam.MlcLayerCount.ToString(CultureInfo.InvariantCulture) : ReviewLanguage.Label("Nicht geprüft", "Unverified"),
                    FormatNumber(beam.MetersetMu), FormatNumber(beam.NominalDoseRateMuPerMin), ReviewReportLabels.Status(beam.GeometryStatus),
                    beam.GeometryStatus == "available" ? ReviewLanguage.Label("Geometrie geliefert.", "Geometry supplied.") : ReviewLanguage.Label("Physische Geometrie nicht geprüft.", "Physical geometry unverified."));
            Paragraph doseRate = section.AddParagraph(ReviewLanguage.Label("Nominale MU/min: Planeinstellung, keine gemessene Bestrahlung.", "Nominal MU/min: plan setting, not measured delivery."));
            doseRate.Format.Font.Size = 8;
            doseRate.Format.SpaceAfter = Unit.FromPoint(0);
            if (!(analysis.Beams ?? new List<ReviewBeamAnalysis>()).Any(HasRateTrajectory))
                section.AddParagraph(ReviewLanguage.Label("Kein gültiger Dosisratenverlauf geliefert oder geschätzt; leere Verlaufsdiagramme entfallen.",
                    "No valid rate trajectory supplied or estimated; empty trajectory plots omitted.")).Format.Font.Size = 8;
        }

        private void AddTargetQuality(Section section, ReviewPlanAnalysis analysis)
        {
            AddHeading(section, "PTV quality | Conformity, gradient and homogeneity");
            var rows = analysis == null ? new List<ReviewTargetQuality>() : analysis.TargetQuality ?? new List<ReviewTargetQuality>();
            if (rows.Count == 0)
            {
                section.AddParagraph(ReviewLanguage.Label("PTV-Qualität nicht verfügbar: keine ausgewerteten DVH-Daten des Zielvolumens.", "PTV quality unavailable: no evaluated target DVH inputs."));
                return;
            }
            else
            {
                Table table = CreateTable(section, 5.3, 2.4, 3.0, 3.3, 3.0, 4.3);
                table.TopPadding = table.BottomPadding = Unit.FromMillimeter(0.65);
            AddHeader(table, "PTV", "Plan Rx [Gy]", "Paddick CI", "1 / Paddick CI", "GI V50/V100", "HI (PlanCheck)");
                foreach (var row in rows)
                {
                    SetCells(table.AddRow(), row.StructureId, QualityNumber(row.ReferenceDoseGy), QualityNumber(row.PaddickCi),
                        QualityNumber(row.PlanCheckCi), QualityNumber(row.GradientIndex), QualityNumber(row.HomogeneityIndex));
                    if (!string.IsNullOrWhiteSpace(row.Note)) section.AddParagraph(row.StructureId + ": " + ReviewLanguage.Text(row.Note)).Format.Font.Size = 8;
                }
            }
            section.AddParagraph(ReviewLanguage.Label("GI: gesamtes EXTERNAL V50 / V100. HI: (D2 − D98) / Plan-Rx. Rx ist die angezeigte Planverordnung.",
                "GI: whole EXTERNAL V50 / V100. HI: (D2 - D98) / plan Rx. Rx is the displayed plan prescription.")).Format.Font.Size = 8;
        }

        private void AddTargetQualityInputs(Section section, ReviewPlanAnalysis analysis)
        {
            var rows = analysis == null ? null : analysis.TargetQuality;
            if (rows == null || rows.Count == 0) return;
            AddHeading(section, ReviewLanguage.Label("Eingangswerte der Zielvolumenmetriken", "Target quality inputs"));
            Table inputs = CreateTable(section, 5.3, 3.0, 3.0, 3.0, 3.0, 2.0, 2.0);
            inputs.TopPadding = inputs.BottomPadding = Unit.FromMillimeter(0.65);
            AddHeader(inputs, "PTV / inputs", "TV [cm3]", "TV at Rx [cm3]", "Body V100 [cm3]", "Body V50 [cm3]", "D2 [Gy]", "D98 [Gy]");
            foreach (var row in rows) SetCells(inputs.AddRow(), row.StructureId, QualityNumber(row.TargetVolumeCm3),
                QualityNumber(row.CoveredTargetVolumeCm3), QualityNumber(row.BodyV100Cm3), QualityNumber(row.BodyV50Cm3), QualityNumber(row.D2Gy), QualityNumber(row.D98Gy));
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
                var raster = ClearPlan.Rendering.PlanImageRenderer.RenderFiltered(source, true, true, true, null, false);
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
                line.AddFormattedText(kind == "isodose" ? (summedDose ? ReviewLanguage.Label("Isodosen / Summe der Verschreibungen:  ", "Isodoses / sum of prescriptions:  ") : ReviewLanguage.Label("Isodosen / Plan-Rx:  ", "Isodoses / plan Rx:  "))
                    : ReviewLanguage.Label("Strukturen:  ", "Structures:  "), TextFormat.Bold);
                foreach (var key in keys)
                {
                    var swatch = line.AddFormattedText("\u2014 ", TextFormat.Bold);
                    try { swatch.Color = Color.Parse(key.ColorHex); } catch (ArgumentException) { swatch.Color = Colors.Black; }
                    line.AddText(key.Label + (kind == "isodose" && key.DoseGy.HasValue &&
                        (key.Label ?? "").IndexOf("Gy", StringComparison.OrdinalIgnoreCase) < 0 ? " / " + FormatNumber(key.DoseGy) + " Gy" : "") + "    ");
                }
            }
            section.AddParagraph(ReviewLanguage.Label(
                "Gemeinsame Legende: Stufen, die in mindestens einer Ebene vorkommen. Fehlt eine Dosisstufe, wird keine Linie ergänzt. Isodosen in Konturfarbe erhalten eine Ausweichfarbe. Anatomie, Dosis und Konturen im TPS prüfen.",
                "Shared legend: levels present in at least one plane. No line is added where that dose level is absent. Isodoses sharing a contour colour get a substitute colour. Verify anatomy, dose and contours in the TPS.")).Format.Font.Size = 8;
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
                legend.AddParagraph(sharedAnalyticalPhantom ?
                "Shared analytical phantom for CT, DVH and BEV; not dose calculated from apertures." : synthetic ?
                "Synthetic CT fixture; not the source volume for the BEV DRRs." :
                "Verify anatomy, dose and contours in the TPS.");
            }
        }

        private void AddFieldReviews(Section section, ReviewPlanAnalysis analysis, bool synthetic, bool includeBeamEyeViews)
        { AddFieldReviewsWithNames(section, analysis, synthetic, includeBeamEyeViews, null); }

        private void AddFieldReviewsWithNames(Section section, ReviewPlanAnalysis analysis, bool synthetic, bool includeBeamEyeViews,
            IList<ReviewReportFieldRow> fieldRows, string layerMode = "drr", string[] targetIds = null, bool capturedOnly = false)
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
            bool namingPrinted = false;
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
                section.AddPageBreak(); AddHeading(section, ReviewLanguage.Label("Feldübersicht | ", "Field review | ") + Safe(beam.BeamId, "Beam"));
                if (!namingPrinted && fieldRows != null && fieldRows.Count > 0)
                {
                    AddFieldRows(section, fieldRows);
                    namingPrinted = true;
                }
                var introduction = section.AddParagraph(includeBeamEyeViews
                    ? ReviewLanguage.Label("Beam's-Eye-View: Feldstart · exakt CP 0 · keine über den Bogen integrierte Fluenz. Kontrollpunktverläufe: gesamtes Feld.",
                        "Beam's-eye view: field start · Exact CP 0 · Not arc-integrated fluence. Control-point trajectories: whole field.")
                    : ReviewLanguage.Label("Kontrollpunktverläufe | Gesamtes Feld", "Control-point trajectories | Whole field"));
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
                right.AddParagraph(RateEstimateNote(beam)).Format.Font.Size = 7.5;
                var note = section.AddParagraph(ReviewLanguage.Label(
                    "Nominale MU/min ist eine Feldeinstellung, kein Verlauf. Geschätzter Planverlauf: gestrichelt; gelieferte Planwerte: durchgezogen. Keine gemessene Bestrahlung. " +
                    "Die Schätzung nutzt Segmentmittelwerte wie PlanCheck; ohne Beschleunigung, Lamellen- und Blendenbewegung, Rampen und Pausen. Der CP-Index ist keine Zeit.",
                    "Nominal MU/min is a field setting, not a trajectory. Estimated plan trajectory: dashed; supplied plan values: solid. Not measured delivery. " +
                    "Estimate uses PlanCheck-style segment averages; excludes acceleration, leaf/jaw motion, ramping and holds. CP index is not time."));
                note.Format.Font.Size = 7.5;
                note.Format.SpaceBefore = Unit.FromMillimeter(1);
                note.Format.SpaceAfter = Unit.FromPoint(0);
            }
            if (!namingPrinted && fieldRows != null && fieldRows.Count > 0) AddFieldRows(section, fieldRows);
            if (unavailable.Count > 0)
            {
                AddHeading(section, "Field reviews | Unavailable inputs");
                foreach (string message in unavailable) section.AddParagraph(message).Format.Font.Size = 8;
            }
        }

        private string RateEstimateNote(ReviewBeamAnalysis beam)
        {
            var samples = beam.ControlPoints ?? new List<ReviewControlPointSample>();
            bool estimated = beam.DoseRateEstimateStatus == "Estimated" && samples.Any(cp => cp != null && IsFiniteNonnegative(cp.EstimatedDoseRateMuPerMin));
            return estimated
                ? string.Format(CultureInfo.InvariantCulture, ReviewLanguage.Label(
                        "Schätzprofil: {0}; Gantry-Annahme: {1:0.##} °/s; geschätzte Dauer: {2:0.0} s. Konfigurierte Annahmen lokal prüfen.",
                        "Estimate profile: {0}; gantry assumption: {1:0.##} deg/s; estimated duration: {2:0.0} s. Configured assumptions require local verification."),
                    Safe(beam.DoseRateEstimateProfile, ReviewLanguage.Label("nicht angegeben", "unspecified")), beam.DoseRateEstimateMaxGantrySpeedDegreesPerSecond, beam.EstimatedBeamDurationSeconds)
                : samples.Any(cp => cp != null && IsFiniteNonnegative(cp.PlannedDoseRateMuPerMin))
                    ? ReviewLanguage.Label("Gelieferte Planwerte; keine gemessenen Bestrahlungszeiten.", "Supplied plan values; no measured delivery timing.")
                    : ReviewLanguage.Label("Dosisratenschätzung nicht verfügbar; Maschinenprofil und Vollständigkeit der Eingangsdaten prüfen.",
                        "Rate estimate unavailable; check machine profile and native input completeness.");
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
            AddHeading(section, "Clinical goals");
            if (!string.IsNullOrWhiteSpace(sourceNote)) Note(section, sourceNote);
            var ordered = ReviewGoalPresentation.Order((rows ?? new List<ReviewReportPqmRow>()).Where(row => row != null),
                row => row.SourceLabel, row => row.StableId, row => row.Priority);
            string eclipseNote = EclipseGoalNote(ordered, sources);
            if (ordered.Count == 0)
            {
                Note(section, ReviewLanguage.Label(
                    "Keine klinischen Ziele vorhanden: weder in Eclipse hinterlegt noch aus der Konfiguration zugeordnet. Das ist keine bestandene Prüfung.",
                    "No clinical goals: none assigned in Eclipse and none matched from the configuration. This is not a passed review."));
                if (eclipseNote != null) Note(section, eclipseNote);
                return;
            }
            if (eclipseNote != null)
                Note(section, eclipseNote + GoalFallbackSuffix());
            bool hasPriority = ordered.Any(row => !string.IsNullOrWhiteSpace(row.Priority));
            bool hasVariation = ordered.Any(row => row.Variation.HasValue);
            var widths = new List<double>();
            var headings = new List<string>();
            if (hasPriority) { widths.Add(1.5); headings.Add("Prio."); }
            widths.AddRange(new[] { 7.2, 3.4, 4.0 });
            headings.AddRange(new[] { "Template structure → matched structure", "Objective", "Goal" });
            if (hasVariation) { widths.Add(3.2); headings.Add("Variation"); }
            widths.Add(3.2); headings.Add("Achieved");
            widths.Add(6.3); headings.Add("Status");
            Table table = CreateTable(section, widths.ToArray());
            AddHeader(table, headings.ToArray());
            string group = null;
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
                    text.Format.Font.Size = 8;
                    text.Format.Font.Color = Color.FromRgb(18, 48, 70);
                }
                Row target = table.AddRow();
                var values = new List<string>();
                if (hasPriority) values.Add(Safe(row.Priority, "–"));
                values.Add(row.TemplateStructure == row.ResolvedStructureId ? row.TemplateStructure :
                    Safe(row.TemplateStructure, "-") + " → " + Safe(row.ResolvedStructureId, ReviewReportLabels.Status("unmatched")));
                values.Add(row.Objective);
                values.Add(row.Goal.HasValue ? Safe(row.Comparator, "") + " " + FormatValue(row.Goal, row.Unit) :
                    ReviewLanguage.Label("Nicht festgelegt", "Not configured"));
                if (hasVariation) values.Add(FormatValue(row.Variation, row.Unit));
                values.Add(FormatValue(row.AchievedValue, row.Unit));
                values.Add(StatusWithSeverity(row.Status, row.Severity == "info" ? null : row.Severity) +
                    (string.IsNullOrWhiteSpace(ReviewImageRenderer.PqmUnavailableReason(row)) ? "" : "\n" + ReviewLanguage.Text(ReviewImageRenderer.PqmUnavailableReason(row))));
                SetCells(target, values.ToArray());
                MarkStatus(target.Cells[values.Count - 1], row.Status);
            }
            if (ordered.Any(row => row.Status == ReviewStatusCodes.Variation || row.Status == ReviewStatusCodes.Fail))
                Note(section, ReviewReportLabels.GoalGradeNote());
            if (ordered.Any(row => row.Status == ReviewStatusCodes.NotEvaluated))
                Note(section, ReviewLanguage.Label(
                    "„Nicht bewertet“ gilt nicht als erfüllt. Messwerte beziehen sich auf die aktuelle Plandosis ohne Skalierung.",
                    "Not evaluated is not passed. Available measurements use the current plan dose without scaling."));
        }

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
            if (eclipse == null || eclipse.Status == ReviewStatusCodes.Available) return null;
            if (eclipse.Status == ReviewStatusCodes.NotConfigured)
                return ReviewLanguage.Label("In Eclipse sind für diesen Plan keine Clinical Goals hinterlegt.", "No Eclipse Clinical Goals are assigned to this plan.");
            // The interface returned nothing (null): no goals delivered, which is not a read error.
            if (eclipse.Status == ReviewStatusCodes.NotEvaluated)
                return ReviewLanguage.Label("Eclipse hat für diesen Plan keine Clinical Goals geliefert.", "Eclipse returned no Clinical Goals for this plan.");
            return ReviewLanguage.Label("Eclipse Clinical Goals konnten nicht gelesen werden; es wurde kein Ergebnis übernommen.",
                "Eclipse Clinical Goals could not be read; no result was taken over.");
        }

        private static void Note(Section section, string text)
        {
            var note = section.AddParagraph(text);
            note.Format.Font.Size = 8;
            note.Format.SpaceAfter = Unit.FromPoint(2);
        }

        private void AddPlanCheckRows(
            Section section,
            IList<ReviewReportCheckRow> rows)
        {
            AddCheckTable(section, rows, "PlanCheck");
        }

        private void AddCheckTable(Section section, IList<ReviewReportCheckRow> rows, string heading)
        {
            AddHeading(section, heading);
            Table table = CreateTable(section, 18.5, 3.0, 2.8, 3.0);
            table.TopPadding = table.BottomPadding = Unit.FromMillimeter(0.6);
            table.Format.Font.Size = 8;
            AddHeader(
                table,
                "Message",
                "Status",
                "Check",
                "Category");
            foreach (ReviewReportCheckRow row in rows ??
                     new List<ReviewReportCheckRow>())
            {
                Row target = table.AddRow();
                SetCells(
                    target,
                    ReviewLanguage.Text(row.Message),
                    StatusWithSeverity(row.Status, row.Severity),
                    row.CheckCode,
                    ReviewLanguage.Text(row.Category));
                MarkStatus(target.Cells[1], row.Status);
            }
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
            // One column per value, same order as the GUI table (2026-11-20).
            Table table = CreateTable(section, 7.0, 2.8, 2.9, 2.9, 2.9, 2.9, 2.9, 2.9);
            AddHeader(table, "Structure", "Volume [cm3]", "Dmin", "D98", "D50", "Dmean", "D2", "Dmax");
            var displayed = (rows ?? new List<ReviewReportDvhSeries>()).Where(row => row != null &&
                (row.Selected || row.RequiredForTargetReview))
                .OrderBy(row => row.TargetKind == "PTV" ? 0 : row.RequiredForTargetReview ? 1 : 2)
                .ThenBy(row => row.DisplayName, StringComparer.OrdinalIgnoreCase);
            foreach (var row in displayed)
            {
                var stats = row.Statistics;
                SetCells(table.AddRow(), row.DisplayName, FormatNumber(row.VolumeCc),
                    stats == null ? "-" : DvhValue(stats.MinimumDoseGy, stats.MinimumDoseEstimated),
                    stats == null ? "-" : DvhValue(stats.D98Gy, false),
                    stats == null ? "-" : DvhValue(stats.MedianDoseGy, false),
                    stats == null ? "-" : DvhValue(stats.MeanDoseGy, stats.MeanDoseEstimated),
                    stats == null ? "-" : DvhValue(stats.D2Gy, false),
                    stats == null ? "-" : DvhValue(stats.MaximumDoseGy, stats.MaximumDoseEstimated));
            }
            bool estimates = displayed.Any(row => row.Statistics != null && (row.Statistics.MinimumDoseEstimated || row.Statistics.MeanDoseEstimated || row.Statistics.MaximumDoseEstimated));
            var note = section.AddParagraph(ReviewLanguage.Label(
                "Dosis in Gy. D98 / D50 / D2: Dosis bei 98 % / 50 % / 2 % Volumen. " + (estimates ? "~: geschätzter Wert; " : "") + "-: nicht verfügbar. Dargestellt sind die ausgewählten Kurven.",
                "Dose in Gy. D98 / D50 / D2: dose at 98% / 50% / 2% volume. " + (estimates ? "~: estimated statistic; " : "") + "-: unavailable. Selected curves are plotted."));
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
            table.Borders.Width = 0.25;
            table.Borders.Color = Color.FromRgb(212, 225, 233);
            table.Rows.LeftIndent = 0;
            table.Format.Font.Size = 8.5;
            table.LeftPadding = Unit.FromMillimeter(1.2);
            table.RightPadding = Unit.FromMillimeter(1.2);
            table.TopPadding = Unit.FromMillimeter(1.0);
            table.BottomPadding = Unit.FromMillimeter(1.0);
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
            row.Format.Font.Bold = true;
            row.Shading.Color = Color.FromRgb(233, 241, 244);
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

        /// <summary>Status cell: symbol and colour, so the result also reads in greyscale print.</summary>
        private void MarkStatus(Cell cell, string status)
        {
            ShadeStatus(cell, status);
            string glyph = StatusGlyphs.For(status);
            if (glyph == null) return;
            var paragraph = cell.Elements.Count > 0 ? cell.Elements[0] as Paragraph : null;
            if (paragraph == null) paragraph = cell.AddParagraph();
            var image = new global::MigraDoc.DocumentObjectModel.Shapes.Image(glyph);
            image.Height = Unit.FromMillimeter(2.7);
            image.LockAspectRatio = true;
            paragraph.Elements.InsertObject(0, image);
            paragraph.Elements.InsertObject(1, new Text("\u00a0"));
        }

        private void ShadeStatus(Cell cell, string status)
        {
            switch ((status ?? string.Empty).ToLowerInvariant())
            {
                case "pass":
                case "available":
                    cell.Shading.Color = Color.FromRgb(218, 242, 224);
                    break;
                case "variation":
                case "fallback":
                    cell.Shading.Color = Color.FromRgb(255, 239, 184);
                    break;
                case "fail":
                case "unavailable":
                    cell.Shading.Color = Color.FromRgb(255, 214, 214);
                    break;
            }
        }

        private string StatusWithSeverity(string status, string severity)
        {
            return Safe(ReviewReportLabels.Graded(status, severity), string.Empty);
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
