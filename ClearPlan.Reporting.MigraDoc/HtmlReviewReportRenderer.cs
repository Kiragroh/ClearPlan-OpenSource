using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Core.Localization;
using ClearPlan.Rendering;
using ClearPlan.Reporting.MigraDoc.Internal;

namespace ClearPlan.Reporting.MigraDoc
{
    /// <summary>
    /// Offline, script-free quicklook over the caller's already privacy-projected document.
    /// Does not acquire TPS data, calculate metrics, project CT volumes or alter the document.
    /// Only bounded, already detached raster/geometry inputs are rendered.
    /// </summary>
    public sealed class HtmlReviewReportRenderer
    {
        private static string Missing { get { return ReviewLanguage.Label("Nicht verfügbar", "Unavailable"); } }

        public string Render(ReviewReportDocument document)
        {
            if (document == null) throw new ArgumentNullException("document");
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope(document.LanguageCode ?? "de"))
                return RenderLocalized(document);
        }

        private string RenderLocalized(ReviewReportDocument document)
        {
            if (document == null) throw new ArgumentNullException("document");
            var html = new StringBuilder(32768);
            html.Append("<!DOCTYPE html>\n<html lang=\"").Append(ReviewLanguage.Code).Append("\"><head><meta charset=\"utf-8\"><meta http-equiv=\"X-UA-Compatible\" content=\"IE=edge\"><meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">");
            html.Append("<title>Plan Report — ").Append(E(document.PlanDisplayLabel)).Append("</title><style>").Append(Styles).Append(CompactStyles).Append(PlanReportStyles).Append("</style></head><body>");
            html.Append("<!-- THESIS: inspect the current detached review without reacquiring plan data. OWN-WORLD: Clinical Blueprint navy headings, teal wayfinding, white evidence tables. STORY: identify the plan, inspect goals and checks, then dose and image evidence. FIRST VIEWPORT: report identity and timestamp above a compact plan table and clinical goals. FORM: precisely scoped report extension of DESIGN.md, code-led. FINISH: regression tests and bounded desktop/mobile review; incumbent DESIGN.md retained. -->");
            html.Append("<div class=\"report\"><header><h1>Plan Report</h1><p class=\"identity\">").Append(E(document.PatientDisplayLabel)).Append(" <span class=\"separator\">/</span> ").Append(E(document.PlanDisplayLabel)).Append("</p>");
            html.Append("<p class=\"snapshot\">").Append(E(ReviewLanguage.Label("Aktueller Datenstand · ", "Current snapshot · "))).Append(document.GeneratedUtc == default(DateTimeOffset) ? Missing : E(ReportPdf.FormatLocal(document.GeneratedUtc))).Append("</p>");
            if (document.Synthetic) html.Append("<p class=\"simulation\">").Append(E(ReviewLanguage.Label("SYNTHETISCHE DEMONSTRATION – NICHT FÜR DEN KLINISCHEN EINSATZ", "SYNTHETIC DEMONSTRATION — NOT FOR CLINICAL USE"))).Append("</p>");
            else if (!string.IsNullOrWhiteSpace(document.ModeLabel)) Paragraph(html, ReportPdf.ModeText(document.ModeLabel), "note");
            html.Append("<p class=\"note\">").Append(E(ReviewLanguage.Label("Erfasste Prüfdaten · Nur lesend · Keine Behandlungsfreigabe.", "Captured review data · Read-only · Not treatment approval."))).Append("</p></header>");
            if (document.PlanSum != null) PlanSumNavigation(html, document);
            else
            {
            html.Append("<nav aria-label=\"").Append(E(ReviewLanguage.Label("Reportabschnitte", "Report sections"))).Append("\"><a href=\"#setup\">").Append(E(ReviewReportLabels.Text("Couch shift"))).Append("</a><a href=\"#goals\">").Append(E(ReviewReportLabels.Text("Clinical goals"))).Append("</a><a href=\"#checks\">PlanCheck</a><a href=\"#dvh\">DVH</a><a href=\"#parameters\">").Append(E(ReviewReportLabels.Text("Plan parameters"))).Append("</a><a href=\"#ct\">CT</a>");
            if (document.IncludeBeamEyeViews) html.Append("<a href=\"#bev\">BEV / DRR</a>");
            html.Append("</nav>");
            }
            if (!string.IsNullOrWhiteSpace(document.VisibilityDisclosure())) Paragraph(html, document.VisibilityDisclosure(), "note");
            if (document.PlanSum == null) PlanDetails(html, document, true, "Current plan");
            else PlanSum(html, document);
            html.Append("<footer>ClearPlan · ").Append(E(document.SoftwareVersion)).Append(" · ").Append(E(ReviewLanguage.Label("Nicht verfügbar bedeutet nicht bestanden.", "Unavailable is not passed."))).Append("</footer></div></body></html>");
            return html.ToString();
        }

        private static void PlanSumNavigation(StringBuilder html, ReviewReportDocument document)
        {
            html.Append("<nav aria-label=\"").Append(E(ReviewLanguage.Label("Reportabschnitte", "Report sections"))).Append("\"><a href=\"#plans\">").Append(E(ReviewReportLabels.Text("Plans in this sum"))).Append("</a>");
            if (document.PlanSum.SummedGoalsApplicable)
                html.Append("<a href=\"#goals\">").Append(E(ReviewReportLabels.Text("Clinical goals"))).Append("</a><a href=\"#dvh\">DVH</a><a href=\"#ct\">CT</a>");
            for (int index = 0; index < document.PlanChapters.Count; index++)
                html.Append("<a href=\"#plan").Append(index + 1).Append("\">").Append(E(ReportPdf.ChapterTitle(index, document.PlanChapters.Count))).Append("</a>");
            html.Append("</nav>");
        }

        private static void PlanSum(StringBuilder html, ReviewReportDocument document)
        {
            bool summed = document.PlanSum.SummedGoalsApplicable;
            Section(html, "plans", "Plans in this sum");
            var plans = Rows(document.ComponentPlans).ToList();
            Table(html, "Chapter", "Plan", "Target", "Fractions", "Dose / fraction [Gy]", "Total dose [Gy]");
            for (int index = 0; index < plans.Count; index++)
                Row(html, (index + 1).ToString(CultureInfo.InvariantCulture), plans[index].DisplayLabel, plans[index].TargetDisplayLabel,
                    plans[index].FractionCount.HasValue && plans[index].FractionCount > 0 ? plans[index].FractionCount.Value.ToString(CultureInfo.InvariantCulture) : Missing,
                    N(plans[index].DosePerFractionGy), N(plans[index].TotalDoseGy));
            // Chapter, target and dose per fraction have no meaning for the sum; empty is not "unavailable".
            if (summed) html.Append("<tr><td></td><td>").Append(E(ReviewReportLabels.Text("Plan sum"))).Append("</td><td></td><td>")
                .Append(plans.Count > 0 && plans.All(plan => plan.FractionCount.HasValue) ? plans.Sum(plan => plan.FractionCount.Value).ToString(CultureInfo.InvariantCulture) : "")
                .Append("</td><td></td><td>").Append(E(N(document.PlanSum.TotalPrescriptionGy))).Append("</td></tr>");
            EndTable(html, plans.Count, 6);
            Paragraph(html, PlanSumReportComposer.DoseNote(document.PlanSum), "note");
            html.Append("</section>");
            if (summed) Goals(html, document);
            Warnings(html, document);
            if (ReportPdf.Checks(document).Any()) Checks(html, document);
            if (summed) { Mappings(html, document); Dvh(html, document); Images(html, document); }
            for (int index = 0; index < document.PlanChapters.Count; index++)
            {
                var chapter = document.PlanChapters[index];
                string anchor = "plan" + (index + 1).ToString(CultureInfo.InvariantCulture);
                html.Append("<div class=\"plan-chapter\" id=\"").Append(anchor).Append("\"><h2>").Append(E(ReportPdf.ChapterTitle(index, document.PlanChapters.Count)))
                    .Append("</h2><p class=\"identity\">").Append(E(chapter.PlanDisplayLabel)).Append("</p>");
                if (chapter.ChapterUnavailable) Paragraph(html, ReportPdf.ChapterUnavailableText(), "empty");
                else
                {
                    var body = new StringBuilder(32768);
                    if (!string.IsNullOrWhiteSpace(chapter.VisibilityDisclosure())) Paragraph(body, chapter.VisibilityDisclosure(), "note");
                    PlanDetails(body, chapter, !summed, "Prescription");
                    // All values are HTML-encoded, so an attribute quote can only come from this renderer.
                    html.Append(body.Replace("<section id=\"", "<section id=\"" + anchor + "-"));
                }
                html.Append("</div>");
            }
        }

        private static void PlanDetails(StringBuilder html, ReviewReportDocument document, bool withDose, string heading)
        {
            Plans(html, document, heading);
            Setup(html, document);
            if (withDose) Goals(html, document);
            Warnings(html, document);
            Checks(html, document);
            if (withDose) { Mappings(html, document); Dvh(html, document); }
            Parameters(html, document.PlanAnalysis);
            if (withDose) Images(html, document);
            FieldOverview(html, document);
            FieldReviews(html, document);
            if ((document.CollisionBeams == null || document.CollisionBeams.Count == 0) && document.CollisionPreviewPng != null && document.CollisionPreviewPng.Length > 0)
            {
                Section(html, "collision-view", "Collision / 3D | Sampled geometry review");
                html.Append("<img style=\"max-width:100%;max-height:70vh;object-fit:contain\" alt=\"Read-only 3D geometry illustration, not clinical clearance\" src=\"data:image/png;base64,")
                    .Append(Convert.ToBase64String(document.CollisionPreviewPng)).Append("\"/>");
                Paragraph(html, ReviewLanguage.Text(document.CollisionPreviewCaption), "note");
                html.Append("</section>");
            }
        }

        public void Export(string path, ReviewReportDocument document)
        {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("An HTML output path is required.", "path");
            File.WriteAllText(path, Render(document), new UTF8Encoding(false));
        }

        /// <summary>Creates a new adjacent HTML report; never opens or overwrites the PDF or an existing HTML file.</summary>
        public string ExportCompanion(string pdfPath, ReviewReportDocument document)
        {
            if (string.IsNullOrWhiteSpace(pdfPath)) throw new ArgumentException("A PDF path is required.", "pdfPath");
            string original = Path.GetFullPath(pdfPath);
            if (!string.Equals(Path.GetExtension(original), ".pdf", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Companion reports require a .pdf path.", "pdfPath");
            string html = Render(document);
            string preferred = Path.ChangeExtension(original, ".html");
            for (int attempt = 0; attempt < 5; attempt++)
            {
                string candidate = attempt == 0 ? preferred : Path.Combine(Path.GetDirectoryName(preferred),
                    Path.GetFileNameWithoutExtension(preferred) + "-" + DateTime.UtcNow.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture) + "-" + Guid.NewGuid().ToString("N") + ".html");
                FileStream stream;
                try { stream = new FileStream(candidate, FileMode.CreateNew, FileAccess.Write, FileShare.None); }
                catch (IOException) { if (File.Exists(candidate)) continue; throw; }
                using (stream)
                using (var writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.Write(html);
                return candidate;
            }
            throw new IOException("No unused HTML companion filename could be created.");
        }

        /// <summary>Clearance, BAM and dose rate of every field, then one picture per field at its tightest position.</summary>
        private static void FieldOverview(StringBuilder html, ReviewReportDocument document)
        {
            var fields = FieldSummary.Create(document);
            if (fields.Count == 0) return;
            Section(html, "collision", FieldSummary.Heading);
            Table(html, FieldSummary.Columns);
            foreach (var field in fields)
            {
                html.Append("<tr>"); var cells = field.Cells();
                for (int index = 0; index < cells.Length; index++)
                    if (index == 6 && field.Clearance != null) CollisionCell(html, cells[index], field.Clearance.Status); else Cell(html, cells[index]);
                html.Append("</tr>");
            }
            EndTable(html, fields.Count, FieldSummary.Columns.Length);
            foreach (string note in FieldSummary.Notes(document, fields)) Paragraph(html, note, "note");
            html.Append("<div style=\"display:grid;grid-template-columns:repeat(auto-fit,minmax(420px,1fr));gap:16px\">");
            foreach (var field in fields.Where(item => item.Clearance != null))
            {
                html.Append("<div><h3>").Append(E(field.Caption())).Append("</h3>");
                Picture(html, field.Clearance.OverviewPng, "Captured position identified in the preceding caption", 1050);
                if (field.Clearance.OrientationPng == null || field.Clearance.OrientationPng.Length == 0) Paragraph(html, "Orientation strip unavailable; no substitute pose shown.", "note");
                Picture(html, field.Clearance.OrientationPng, "Gantry and couch orientation at the captioned position", 600);
                html.Append("</div>");
            }
            html.Append("</div></section>");
        }

        private static void Picture(StringBuilder html, byte[] png, string description, int width)
        {
            if (png == null || png.Length == 0) return;
            html.Append("<img style=\"display:block;width:100%;max-width:").Append(width).Append("px;margin-bottom:8px;object-fit:contain\" alt=\"").Append(E(description)).Append("\" src=\"data:image/png;base64,").Append(Convert.ToBase64String(png)).Append("\"/>");
        }
        private static string CollisionLabel(string status) { return status == "body-clear" || status == "model-clear" || status == "clear" || status == "pass" ? "Clear" : status == "partial-clear" ? "Partly assessed" : status == "model-hit" ? "Model hit" : status == "hit" ? "Hit" : "Uncertain"; }
        private static void CollisionCell(StringBuilder html, string value, string status)
        {
            html.Append("<td style=\"background:").Append(status == "body-clear" ? "#eaf6ee" : status == "pass" || status == "clear" || status == "model-clear" ? "#daf2e0" : status == "hit" || status == "model-hit" ? "#fde0dc" : "#fff1cc")
                .Append(";color:#202b38\">").Append(E(value)).Append("</td>");
        }

        private static void Plans(StringBuilder html, ReviewReportDocument document, string heading)
        {
            Section(html, "plan", heading);
            var plans = Rows(document.Plans).Where(p => string.Equals(p.PlanKey, document.ActivePlanKey, StringComparison.Ordinal)).ToList();
            Table(html, "Plan", "Target", "Fractions", "Dose / fraction [Gy]", "Total dose [Gy]");
            foreach (var plan in plans) Row(html, plan.DisplayLabel, plan.TargetDisplayLabel, plan.FractionCount.HasValue && plan.FractionCount > 0 ? plan.FractionCount.Value.ToString(CultureInfo.InvariantCulture) : Missing, N(plan.DosePerFractionGy), N(plan.TotalDoseGy));
            EndTable(html, plans.Count, 5); html.Append("</section>");
        }

        /// <summary>Same first block as the PDF: positioning, prescription, couch shift and fields.</summary>
        private static void Setup(StringBuilder html, ReviewReportDocument document)
        {
            var setup = document.TreatmentSetup;
            var plan = Rows(document.Plans).FirstOrDefault() ?? new ReviewReportPlanRow();
            bool hidden = setup != null && setup.ShiftHidden;
            Section(html, "setup", hidden ? "Patient and plan" : "Couch shift");
            html.Append("<dl class=\"pairs\">");
            foreach (var pair in ReportPdf.PatientPairs(document, plan, setup).Concat(ReportPdf.PrescriptionPairs(plan, setup, document.PlanAnalysis)).Skip(2))
                html.Append("<div><dt>").Append(E(pair.Key)).Append("</dt><dd>").Append(E(pair.Value)).Append("</dd></div>");
            html.Append("</dl>");
            string unavailable = ReportPdf.CouchShiftUnavailable(setup);
            if (unavailable != null) { if (!hidden) Paragraph(html, unavailable, "empty"); }
            else
            {
                if (CouchShiftText.ReplacesUserOrigin(setup)) Paragraph(html, CouchShiftText.Hint(setup), "check-first");
                Paragraph(html, ReportPdf.CouchShiftOrigin(setup), "note");
                foreach (var shift in setup.Shifts)
                {
                    html.Append("<h3>").Append(E(ReportPdf.CouchShiftTitle(shift) + ReportPdf.CouchShiftFields(shift))).Append("</h3>");
                    string coordinates = ReportPdf.CouchShiftCoordinates(setup, shift);
                    if (coordinates != null) Paragraph(html, coordinates, "note");
                    if (!shift.Available) { Paragraph(html, ReviewLanguage.Label("Isozentrum nicht verfügbar; keine Verschiebung angegeben.", "Isocenter unavailable; no shift given."), "note"); continue; }
                    html.Append("<div class=\"moves\">");
                    foreach (var move in ReportPdf.Moves(shift))
                        html.Append("<div><img alt=\"\" width=\"110\" src=\"data:image/png;base64,").Append(Convert.ToBase64String(CouchShiftPictogram.Render(move.Axis, move.Sign)))
                            .Append("\"><br><strong>").Append(E(move.Text)).Append("</strong> ").Append(E(move.Name)).Append("</div>");
                    html.Append("</div>");
                }
            }
            html.Append("</section>");
            Section(html, "fields", "Fields");
            var fields = ReportPdf.FieldLines(document.PlanAnalysis, setup);
            Table(html, ReportPdf.FieldHeadings);
            foreach (var field in fields) Row(html, field);
            EndTable(html, fields.Count, ReportPdf.FieldHeadings.Length);
            string setupNote = ReportPdf.SetupFieldNote(document.PlanAnalysis);
            if (setupNote != null) Paragraph(html, setupNote, "note");
            html.Append("</section>");
            SetupFieldImages(html, document);
        }

        private static void SetupFieldImages(StringBuilder html, ReviewReportDocument document)
        {
            var fields = ReportPdf.SetupFields(document.PlanAnalysis).Where(ReportPdf.HasStoredImage).ToList();
            if (!document.IncludeSetupFields || fields.Count == 0) return;
            Section(html, "setup-fields", ReportPdf.SetupFieldHeading());
            Paragraph(html, ReportPdf.SetupFieldHint(), "note");
            string missing = ReportPdf.SetupFieldsWithoutImage(document.PlanAnalysis);
            if (missing != null) Paragraph(html, missing, "note");
            html.Append("<div class=\"setup-images\">");
            foreach (var field in fields)
            {
                html.Append("<article><h3>").Append(E(field.BeamId)).Append("</h3>");
                Paragraph(html, ReportPdf.SetupFieldData(field), "note");
                Image(html, "base64:" + Convert.ToBase64String(BeamEyeViewRenderer.RenderSetupField(field, document.Synthetic)), T(field.BeamId) + " DRR", "setup-image");
                html.Append("</article>");
            }
            html.Append("</div></section>");
        }

        private static void Goals(StringBuilder html, ReviewReportDocument document)
        {
            var all = ReviewGoalPresentation.Order(document.VisiblePqmRows().Where(row => row != null),
                row => row.SourceLabel, row => row.StableId, row => row.Priority);
            bool deselected = all.Count == 0 && document.SelectablePqmRows().Count > 0;
            string eclipseNote = deselected ? null : ReportPdf.EclipseGoalNote(all, Rows(document.Sources).ToList()), sourceNote = document.GoalSourceNote();
            var eclipse = all.Where(ReportPdf.IsEclipseGoal).ToList(); var rows = all.Where(row => !ReportPdf.IsEclipseGoal(row)).ToList();
            bool ownSection = eclipse.Count > 0 || eclipseNote != null;
            Section(html, "goals", ownSection ? ReportPdf.EclipseGoalHeading : "Clinical goals");
            if (!string.IsNullOrWhiteSpace(sourceNote)) Paragraph(html, sourceNote, "note");
            if (ownSection)
            {
                if (eclipse.Count > 0) GoalTable(html, eclipse); else Paragraph(html, eclipseNote + (rows.Count == 0 ? "" : ReportPdf.GoalFallbackSuffix()), "note");
                if (eclipse.Count == 0 || rows.Count > 0) { html.Append("</section>"); Section(html, "other-goals", ReportPdf.OtherGoalHeading); }
            }
            if (deselected) Paragraph(html, ReportPdf.NoGoalSelectedText(), "empty");
            else if (rows.Count > 0) GoalTable(html, rows);
            else if (eclipse.Count == 0)
                Paragraph(html, ReviewLanguage.Label(
                    "Keine klinischen Ziele vorhanden: weder in Eclipse hinterlegt noch aus der Konfiguration zugeordnet. Das ist keine bestandene Prüfung.",
                    "No clinical goals: none assigned in Eclipse and none matched from the configuration. This is not a passed review."), "empty");
            if (document.GoalSelectionNote().Length > 0) Paragraph(html, document.GoalSelectionNote(), "note");
            html.Append("</section>");
        }

        private static void GoalTable(StringBuilder html, List<ReviewReportPqmRow> rows)
        {
            string wording = ReportPdf.GoalWordingText(rows);
            rows = rows.Where(row => !ReportPdf.IsFoldedGoal(row)).ToList();
            if (rows.Count == 0) { if (wording != null) Paragraph(html, wording, "note"); return; }
            bool hasPriority = rows.Any(row => !string.IsNullOrWhiteSpace(row.Priority));
            bool hasVariation = rows.Any(row => row.Variation.HasValue);
            var headings = new List<string>();
            if (hasPriority) headings.Add("Prio.");
            headings.AddRange(new[] { "Template structure → matched structure", "Objective", "Goal" });
            if (hasVariation) headings.Add("Variation");
            headings.Add("Achieved"); headings.Add("Status");
            Table(html, headings.ToArray());
            string group = null;
            foreach (var row in rows)
            {
                string kind = ReviewGoalPresentation.SourceKind(row.SourceLabel, row.StableId);
                if (kind != group)
                {
                    group = kind;
                    html.Append("<tr class=\"goal-source\"><th scope=\"rowgroup\" colspan=\"").Append(headings.Count).Append("\">")
                        .Append(E(ReviewGoalPresentation.SourceCaption(kind))).Append("</th></tr>");
                }
                html.Append("<tr>");
                if (hasPriority) Cell(html, T(row.Priority, "–"));
                Cell(html, row.TemplateStructure == row.ResolvedStructureId ? T(row.TemplateStructure) : T(row.TemplateStructure) + " → " + T(row.ResolvedStructureId));
                Cell(html, row.Objective);
                Cell(html, row.Goal.HasValue ? ReportPdf.Sign(T(row.Comparator)) + " " + WithUnit(row.Goal, row.Unit) : ReviewLanguage.Label("Nicht festgelegt", "Not configured"));
                if (hasVariation) Cell(html, row.Variation.HasValue ? WithUnit(row.Variation, row.Unit) : "–");
                Cell(html, WithUnit(row.AchievedValue, row.Unit));
                StatusCell(html, row.Status, ReviewImageRenderer.PqmUnavailableReason(row)); html.Append("</tr>");
            }
            EndTable(html, rows.Count, headings.Count);
            if (wording != null) Paragraph(html, wording, "note");
            if (ReportPdf.SupplementText(rows) != null) Paragraph(html, ReportPdf.SupplementText(rows), "note");
        }

        private static void Warnings(StringBuilder html, ReviewReportDocument document)
        {
            var rows = ReportPdf.Warnings(document); string state = PlanWarnings.StateText(rows.Count, ReportPdf.WarningStatus(document));
            if (rows.Count == 0 && state == null) return;
            Section(html, "warnings", "Eclipse warnings");
            if (rows.Count > 0)
            {
                Table(html, "Prio.", "Message", "Fields", "Origin");
                foreach (var row in rows)
                {
                    html.Append("<tr>"); Cell(html, ReviewGrade.Text(row.Status, row.Severity)); Cell(html, row.Message); Cell(html, ReportPdf.WarningFields(row));
                    Cell(html, PlanWarnings.Origin(row.CheckId)); html.Append("</tr>");
                }
                EndTable(html, rows.Count, 4);
            }
            if (state != null) Paragraph(html, state, "note");
            html.Append("</section>");
        }

        private static void Checks(StringBuilder html, ReviewReportDocument document)
        {
            Section(html, "checks", "PlanCheck");
            var rows = ReportPdf.Checks(document);
            Table(html, "Prio.", "Message", "Status", "Check ID");
            foreach (var row in rows)
            {
                html.Append("<tr>"); Cell(html, ReviewGrade.Text(row.Status, row.Severity)); Cell(html, ReviewLanguage.Text(row.Message)); StatusCell(html, row.Status);
                Cell(html, PlanCheckText.Id(row.CheckId, row.CheckCode)); html.Append("</tr>");
            }
            EndTable(html, rows.Count, 4); html.Append("</section>");
        }

        private static void Mappings(StringBuilder html, ReviewReportDocument document)
        {
            Section(html, "mapping", "Structure mapping");
            var rows = document.VisibleStructureMappings();
            Table(html, "Template structure", "Matched structure", "Result");
            foreach (var row in rows)
            {
                html.Append("<tr>"); Cell(html, row.TemplateStructure); Cell(html, row.SelectedStructureId);
                StatusCell(html, row.Status); html.Append("</tr>");
            }
            EndTable(html, rows.Count, 3); html.Append("</section>");
        }

        private static void Dvh(StringBuilder html, ReviewReportDocument document)
        {
            Section(html, "dvh", "DVH");
            var rows = document.VisibleDvhSeries().Where(row => row.Selected).ToList();
            var curves = rows.Where(ValidCurve).OrderByDescending(row => !string.IsNullOrEmpty(row.TargetKind)).Select(row => new ReviewReportDvhSeries {
                DisplayName = T(row.DisplayName), ColorHex = SafeColor(row.ColorHex), LineStyle = row.LineStyle,
                Selected = true, Points = row.Points
            }).ToList();
            if (curves.Count > 0)
                Image(html, ReviewImageRenderer.Dvh(new ReviewReportDocument { DvhSeries = curves }), ReviewLanguage.Label("DVH · Dosis [Gy] / Volumen [%]", "DVH · Dose [Gy] / volume [%]"), "plot");
            if (curves.Count == 0) Paragraph(html, ReviewLanguage.Label("Nicht verfügbar – keine gültige ausgewählte DVH-Kurve in diesem Datenstand.", "Unavailable — no valid selected DVH curve in this snapshot."), "empty");
            Paragraph(html, ReviewLanguage.Label("D98% / D50% / D2%: Dosis bei 98 % / 50 % / 2 % Volumen. ~: gespeicherter Schätzwert.", "D98% / D50% / D2%: dose at 98% / 50% / 2% volume. ~: stored estimate."), "note");
            if (rows.Count > curves.Count) Paragraph(html, ReviewLanguage.Label("Einige Kurven sind nicht verfügbar; die verfügbaren Werte stehen unten.", "Some curves are unavailable; available statistics remain below."), "note");
            bool details = rows.Any(row => row.HighResolution.HasValue || row.AssignedHu.HasValue);
            var headings = new List<string> { "Line", "Structure", "Volume [cm³]", "Dmin [Gy]", "D98%[Gy]", "Dmean [Gy]", "D50%[Gy]", "Dmax [Gy]", "D2%[Gy]" };
            if (details) headings.AddRange(new[] { "Resolution", "Density [HU]" });
            Table(html, headings.ToArray());
            foreach (var row in rows)
            {
                var stats = row.Statistics ?? new ReviewDvhStatistics();
                html.Append("<tr><td>");
                if (ValidCurve(row)) html.Append("<svg class=\"line-mark\" width=\"38\" height=\"6\" aria-hidden=\"true\"><line x1=\"0\" y1=\"3\" x2=\"38\" y2=\"3\" stroke=\"").Append(SafeColor(row.ColorHex)).Append("\" stroke-width=\"3\"")
                    .Append(row.LineStyle == "dash" ? " stroke-dasharray=\"9 4\"" : row.LineStyle == "dot" ? " stroke-dasharray=\"3 3\"" : "").Append("/></svg>");
                html.Append("</td>");
                foreach (string value in new[] { T(row.DisplayName ?? row.StructureId), N(row.VolumeCc), Estimate(stats.MinimumDoseGy, stats.MinimumDoseEstimated), N(stats.D98Gy), Estimate(stats.MeanDoseGy, stats.MeanDoseEstimated), N(stats.MedianDoseGy), Estimate(stats.MaximumDoseGy, stats.MaximumDoseEstimated), N(stats.D2Gy) }) Cell(html, value);
                if (details) { Cell(html, StructureDetail.ResolutionText(row.HighResolution) ?? "–"); Cell(html, StructureDetail.DensityText(row.HighResolution, row.AssignedHu) ?? "–"); }
                html.Append("</tr>");
            }
            EndTable(html, rows.Count, headings.Count);
            if (details) Paragraph(html, ReviewLanguage.Label("Dichte: CT = Werte aus dem CT, Zahl = zugewiesene HU (Dichteüberschreibung).", "Density: CT = values from the CT, number = assigned HU (density override)."), "note");
            html.Append("</section>");
        }

        private static void Parameters(StringBuilder html, ReviewPlanAnalysis analysis)
        {
            Section(html, "parameters", "Plan parameters");
            var plan = analysis ?? new ReviewPlanAnalysis();
            Table(html, "Total MU", "MU / Gy", "PAM", "Mean aperture [cm²]", "Normalization [%]");
            Row(html, N(plan.TotalMetersetMu), N(plan.MuPerGy), N(plan.Pam), N(plan.MeanApertureAreaCm2), N(plan.PlanNormalizationPercent));
            EndTable(html, 1, 5);
            Paragraph(html, ReviewImageRenderer.PamTargetSummary(plan) + " · " + T(plan.PamWeightingMode) +
                (N(plan.Pam) == Missing ? " · " + ReviewLanguage.GermanMessage(ReviewLanguage.Text(ReviewImageRenderer.PamUnavailableReason(plan))) : ""), "note");
            var beams = Rows(plan.Beams).ToList();
            Table(html, "Beam", "Technique / energy", "MU", "Geometry / availability");
            foreach (var beam in beams) Row(html, beam.BeamId, Join(beam.Technique, beam.EnergyDisplay), N(beam.MetersetMu), Join(ReviewLanguage.Text(beam.GeometryStatus), ReviewLanguage.Text(beam.GeometryReason)));
            EndTable(html, beams.Count, 4);
            html.Append("<h3>").Append(E(ReviewReportLabels.Text("Target quality"))).Append("</h3>");
            var targets = Rows(plan.TargetQuality).ToList();
            Table(html, "Target / body", "Rx [Gy]", "Paddick CI", "1 / Paddick CI", "GI", "HI (D2%−D98%)/Rx", "PTV [cc]", "PTV dose volume [cc]", "Body dose volume [cc]", "D2%[Gy]", "D98%[Gy]", "Availability / scope");
            foreach (var target in targets) Row(html, Join(target.StructureId, target.BodyStructureId), N(target.ReferenceDoseGy), N(target.PaddickCi), N(target.PlanCheckCi), ReportPdf.Gradient(target), N(target.HomogeneityIndex),
                N(target.TargetVolumeCm3), ReportPdf.DoseVolume(target.ReferenceDoseGy, target.CoveredTargetVolumeCm3), ReportPdf.BodyVolumes(target), N(target.D2Gy), N(target.D98Gy), ReviewLanguage.Text(target.AvailabilityScope));
            EndTable(html, targets.Count, 12);
            Paragraph(html, ReportPdf.QualityNote(targets), "note");
            foreach (var warning in Rows(plan.Warnings)) Paragraph(html, ReviewLanguage.Text(warning), "note");
            html.Append("</section>");
        }

        private static void Images(StringBuilder html, ReviewReportDocument document)
        {
            Section(html, "ct", "CT overview");
            Paragraph(html, ReviewLanguage.Label("Gespeicherte orthogonale Ansichten. Konturen: dünn; Isodosen: dick. Isodosen in Konturfarbe erhalten eine Ausweichfarbe.", "Cached orthogonal views. Contours: thin; isodoses: thick. Isodoses sharing a contour colour get a substitute colour."), "note");
            var images = ReviewImageRenderer.VisiblePlanImages(document);
            html.Append("<div class=\"ct-images\">");
            foreach (string kind in new[] { "transversal", "coronal", "sagittal" })
            {
                var img = images.FirstOrDefault(item => string.Equals(item.Kind, kind, StringComparison.OrdinalIgnoreCase));
                html.Append("<div class=\"ct-image\"><h3>").Append(E(img == null ? CultureInfo.InvariantCulture.TextInfo.ToTitleCase(kind) : ReviewLanguage.Text(img.Title))).Append("</h3>");
                if (ValidCt(img, document.Synthetic))
                {
                    Image(html, ReviewImageRenderer.Ct(img), T(ReviewLanguage.Text(img.Title)), "ct-raster");
                    CtLegend(html, img);
                    Paragraph(html, ReviewImageRenderer.CtSummary(img), "note");
                    string missingOverlays = ReviewImageRenderer.CtUnavailableOverlays(img);
                    if (!string.IsNullOrWhiteSpace(missingOverlays)) Paragraph(html, missingOverlays, "note");
                }
                else Paragraph(html, ReviewLanguage.Label("Nicht verfügbar – ", "Unavailable — ") + (img == null ? ReviewLanguage.Label("keine gespeicherte Ansicht in diesem Datenstand.", "no cached view in this snapshot.") : T(ReviewLanguage.Text(img.UnavailableReason), ReviewLanguage.Label("ungültiges oder nicht verfügbares Bild.", "invalid or unavailable cached image."))), "empty");
                html.Append("</div>");
            }
            html.Append("</div></section>");
        }

        private static void FieldReviews(StringBuilder html, ReviewReportDocument document)
        {
            Section(html, "bev", document.IncludeBeamEyeViews ? "Beam's-eye views and control-point trajectories" : "Control-point trajectories");
            if (document.Synthetic && document.IncludeBeamEyeViews) Paragraph(html,
                Core.Simulation.SyntheticPublicationScenarioFactory.HasSharedPhantom(document.ScenarioId) ?
                ReviewLanguage.Label("Gemeinsames analytisches Phantom für CT, DVH und BEV; keine aus Aperturen berechnete Dosis.", "Shared analytical phantom for CT, DVH and BEV; not dose calculated from apertures.") :
                ReviewLanguage.Label("Synthetische Schnittbilder sind eigene Testbilder, nicht das Quellvolumen der BEV-DRRs.", "Synthetic orthogonal slices are separate fixtures, not the source volume for the BEV DRRs."), "note");
            var beams = document.PlanAnalysis == null ? new List<ReviewBeamAnalysis>() : Rows(document.PlanAnalysis.Beams).ToList();
            var summaries = FieldSummary.Create(document);
            foreach (var beam in beams)
            {
                var cp = ReviewImageRenderer.StartControlPoint(beam);
                html.Append("<article class=\"field-review\"><h3>").Append(E(ReviewLanguage.Label("Feldübersicht | ", "Field review | "))).Append(E(beam.BeamId)).Append("</h3>");
                var facts = summaries.FirstOrDefault(item => ReferenceEquals(item.Beam, beam));
                if (facts != null && facts.Line().Length > 0) html.Append("<p><strong>").Append(E(facts.Line())).Append("</strong></p>");
                if (document.IncludeBeamEyeViews) Paragraph(html, ReviewLanguage.Label("Feldstart · exakt CP 0 · keine über den Bogen integrierte Fluenz. Kontrollpunktverläufe: gesamtes Feld.", "Field start · Exact CP 0 · Not arc-integrated fluence. Control-point trajectories: whole field."), "note");
                html.Append("<div class=\"field-layout\"><div class=\"field-bev\">");
                if (document.IncludeBeamEyeViews && cp != null && ValidBev(beam, cp, document.Synthetic, document.BevDisplayMode))
                {
                    Image(html, "base64:" + Convert.ToBase64String(BeamEyeViewRenderer.RenderReport(beam, cp, cp.BevImage, document.Synthetic, 1500, 1000, displayMode:document.BevDisplayMode, targetIds:document.BevTargetIds)), T(beam.BeamId) + " · CP " + cp.Index, "bev-raster");
                    Paragraph(html, ReviewImageRenderer.StartAngles(cp), "note");
                }
                else Paragraph(html, document.IncludeBeamEyeViews ? T(beam.BeamId) + ReviewLanguage.Label(" · Feldstart · CP 0 – DRR nicht verfügbar.", " · Field start · CP 0 — DRR unavailable.") : ReviewLanguage.Label("Feldbilder per Reportoption ausgelassen.", "Beam imagery omitted by report option."), "note");
                html.Append("</div><div class=\"field-traces\">");
                Image(html, ReviewImageRenderer.ControlPointTraces(beam), ReviewLanguage.Label("Dosisrate über effektiver Aperturfläche, je Kontrollpunktindex", "Dose rate above effective aperture area, by control-point index"), "parameter-traces");
                Paragraph(html, ReviewLanguage.Label("Dosisrate gestrichelt = geschätzt, durchgezogen = Planwerte.", "Dose rate dashed = estimated, solid = plan values."), "note");
                if (!string.IsNullOrWhiteSpace(beam.DoseRateEstimateReason))
                    html.Append("<details><summary>").Append(E(ReviewLanguage.Label("Modellannahmen / Verfügbarkeit", "Model assumptions / availability"))).Append("</summary><p class=\"note rate-assumptions\" tabindex=\"0\">").Append(E(ReviewLanguage.Text(beam.DoseRateEstimateReason))).Append("</p></details>");
                html.Append("</div></div>");
                html.Append("</article>");
            }
            if (beams.Count == 0) Paragraph(html, ReviewLanguage.Label("Nicht verfügbar – keine Feldauswertung in diesem Datenstand.", "Unavailable — no detached beam analysis in this snapshot."), "empty");
            html.Append("</section>");
        }

        private static void CtLegend(StringBuilder html, ReviewPlanImage image)
        {
            // The caller supplies the same visibility-filtered image used for the raster.
            var visible = Rows(image.Overlays).Where(overlay => overlay.SourceStatus == ReviewStatusCodes.Available &&
                (overlay.Kind == "structure" || overlay.Kind == "isodose") && Rows(overlay.Paths).Any(path =>
                    path.Points != null && path.Points.Count >= 2 && path.Points.All(point => point != null && Finite(point.X) && Finite(point.Y)))).ToList();
            if (visible.Count == 0) return;
            html.Append("<div class=\"ct-legend\" role=\"group\" aria-label=\"Visible CT overlays\">");
            foreach (string kind in new[] { "structure", "isodose" })
            {
                var group = visible.Where(overlay => overlay.Kind == kind).ToList();
                if (group.Count == 0) continue;
                html.Append("<div class=\"ct-legend-group\"><span class=\"ct-legend-heading\">").Append(kind == "structure" ? ReviewLanguage.Label("Konturen", "Contours") : ReviewLanguage.Label("Isodosen", "Isodoses")).Append("</span><ul>");
                foreach (var overlay in group)
                    html.Append("<li><span aria-hidden=\"true\" class=\"ct-legend-key ").Append(kind)
                        .Append("\" style=\"border-top-color:").Append(SafeColor(overlay.ColorHex)).Append("\"></span>")
                        .Append(E(overlay.Label)).Append("</li>");
                html.Append("</ul></div>");
            }
            html.Append("</div>");
        }

        private static bool ValidCt(ReviewPlanImage img, bool synthetic)
        {
            if (img == null || img.Synthetic != synthetic || !string.Equals(img.SourceStatus, "available", StringComparison.OrdinalIgnoreCase) ||
                img.WidthPixels < 2 || img.HeightPixels < 2 || img.WidthPixels > 2048 || img.HeightPixels > 2048 ||
                img.GrayscalePixels == null || img.GrayscalePixels.LongLength != (long)img.WidthPixels * img.HeightPixels ||
                !Positive(img.PixelSpacingXMillimeters) || !Positive(img.PixelSpacingYMillimeters)) return false;
            long points = 0;
            if (img.Overlays != null && img.Overlays.Count > 1000) return false;
            foreach (var overlay in Rows(img.Overlays))
                foreach (var path in Rows(overlay.Paths))
                {
                    points += path.Points == null ? 0 : path.Points.Count;
                    if (points > 200000) return false;
                    if (Rows(path.Points).Any(point => !Finite(point.X) || !Finite(point.Y) || Math.Abs(point.X) > 100000 || Math.Abs(point.Y) > 100000)) return false;
                }
            return true;
        }

        private static bool ValidBev(ReviewBeamAnalysis beam, ReviewControlPointSample cp, bool synthetic, string layerMode)
        {
            if ((cp.BevImage != null && (cp.BevImage.WidthPixels > 2048 || cp.BevImage.HeightPixels > 2048)) ||
                (cp.Aperture != null && cp.Aperture.EffectiveOpenings != null && cp.Aperture.EffectiveOpenings.Count > 10000)) return false;
            var state = BeamEyeViewRenderer.InspectState(beam, cp, cp.BevImage, synthetic);
            return BeamEyeViewRenderer.ShowsImage(layerMode) ? state.ImageAvailable : state.GeometryAvailable ||
                (layerMode == "ptv" && cp.DisplayTargets != null && cp.DisplayTargets.Count > 0);
        }

        private static bool ValidCurve(ReviewReportDvhSeries row)
        {
            if (row.Points == null || row.Points.Count < 2 || row.Points.Count > 10000 ||
                (!string.IsNullOrWhiteSpace(row.DoseUnit) && row.DoseUnit != "Gy") ||
                (!string.IsNullOrWhiteSpace(row.VolumeUnit) && row.VolumeUnit != "%")) return false;
            ReviewReportDvhPoint previous = null;
            foreach (var point in row.Points)
            {
                if (point == null || !Finite(point.DoseGy) || point.DoseGy < 0 || point.DoseGy > 1000000 || !Finite(point.VolumePercent) || point.VolumePercent < 0 || point.VolumePercent > 100 ||
                    (previous != null && (point.DoseGy < previous.DoseGy || point.VolumePercent > previous.VolumePercent))) return false;
                previous = point;
            }
            return true;
        }

        private static IEnumerable<TItem> Rows<TItem>(IEnumerable<TItem> rows) where TItem : class { return (rows ?? Enumerable.Empty<TItem>()).Where(row => row != null); }
        private static bool Finite(double value) { return !double.IsNaN(value) && !double.IsInfinity(value); }
        private static bool Positive(double value) { return Finite(value) && value > 0; }
        private static string N(double? value) { return value.HasValue && Finite(value.Value) && value >= 0 ? value.Value.ToString("0.###", CultureInfo.InvariantCulture) : Missing; }
        private static string Estimate(double? value, bool estimated) { return N(value) == Missing ? Missing : (estimated ? "~" : "") + N(value); }
        private static string WithUnit(double? value, string unit) { return N(value) == Missing ? Missing : N(value) + (string.IsNullOrWhiteSpace(unit) ? "" : " " + unit); }
        private static string T(string value, string fallback = null) { return string.IsNullOrWhiteSpace(value) ? (fallback ?? Missing) : value; }
        private static string E(string value) { return WebUtility.HtmlEncode(T(value)); }
        private static string Join(params string[] values) { return T(string.Join(" · ", values.Where(value => !string.IsNullOrWhiteSpace(value)))); }
        private static string SafeColor(string value) { return value != null && value.Length == 7 && value[0] == '#' && value.Skip(1).All(Uri.IsHexDigit) ? value : "#0F766E"; }
        private static void Section(StringBuilder html, string id, string title) { html.Append("<section id=\"").Append(id).Append("\"><h2>").Append(E(ReviewReportLabels.Text(title))).Append("</h2>"); }
        private static void Paragraph(StringBuilder html, string value, string css) { html.Append("<p class=\"").Append(css).Append("\">").Append(E(value)).Append("</p>"); }
        private static void Cell(StringBuilder html, string value) { html.Append("<td>").Append(E(value)).Append("</td>"); }
        private static void Row(StringBuilder html, params string[] values) { html.Append("<tr>"); foreach (string value in values) Cell(html, value); html.Append("</tr>"); }
        private static void StatusCell(StringBuilder html, string value, string reason = null)
        {
            string status = (value ?? "").ToLowerInvariant();
            string css = status == "pass" || status == "passed" ? "pass" : status == "fail" || status == "failed" ? "fail" : status == "variation" || status == "warning" ? "variation" : "info";
            // Symbol plus colour: green check, red cross, yellow warning triangle (readable without colour).
            string kind = StatusGlyphs.Kind(value);
            string glyph = kind == StatusGlyphs.Check ? "\u2714" : kind == StatusGlyphs.Cross ? "\u2716" : kind == StatusGlyphs.Warning ? "\u26A0" : null;
            html.Append("<td><span class=\"status ").Append(css).Append("\">");
            if (glyph != null) html.Append("<span class=\"glyph\" aria-hidden=\"true\">").Append(glyph).Append("</span> ");
            html.Append(E(ReviewReportLabels.Status(value))).Append("</span>");
            if (!string.IsNullOrWhiteSpace(reason)) html.Append("<br>").Append(E(ReviewLanguage.Text(reason)));
            html.Append("</td>");
        }
        private static void Table(StringBuilder html, params string[] headings) { html.Append("<div class=\"table-scroll\" tabindex=\"0\"><table><thead><tr>"); foreach (string heading in headings) html.Append("<th scope=\"col\">").Append(E(ReviewReportLabels.Text(heading))).Append("</th>"); html.Append("</tr></thead><tbody>"); }
        private static void EndTable(StringBuilder html, int count, int columns) { if (count == 0) html.Append("<tr><td colspan=\"").Append(columns).Append("\">").Append(E(ReviewLanguage.Label("Nicht verfügbar — keine Einträge in diesem Datenstand.", "Unavailable — no entries in this snapshot."))).Append("</td></tr>"); html.Append("</tbody></table></div>"); }
        private static void Image(StringBuilder html, string encoded, string label, string css)
        {
            // Only the internal PNG encoders supply image bytes; no caller-controlled URL or MIME type is accepted.
            if (!encoded.StartsWith("base64:", StringComparison.Ordinal)) throw new InvalidOperationException("Expected an embedded PNG.");
            html.Append("<img loading=\"lazy\" class=\"").Append(css).Append("\" src=\"data:image/png;base64,").Append(encoded.Substring(7)).Append("\" alt=\"").Append(E(label)).Append("\">");
        }

        // Reading-oriented report density; preserve the incumbent Clinical Blueprint palette.
        // Plain print look shared with the PDF: Arial, black headings, one line below the column heads, no fills.
        private const string PlanReportStyles = @"
html,.report{background:#FFFFFF}body{font-family:Arial,sans-serif;color:#1A1A1A}h1,h2,h3{color:#000000}h1{border-bottom:2px solid #000000;padding-bottom:6px}thead th{background:none;color:#1A1A1A;font-weight:400;border-bottom:1px solid #000000}th,td{border-color:transparent}thead th{border-bottom-color:#000000}tbody tr:nth-child(even){background:none}.table-scroll{border:0}.goal-source th{color:#000000;border-bottom:0}.status{background:none;padding:0}.pairs{margin:0 0 12px;columns:2}.pairs div{break-inside:avoid;margin-bottom:3px}.pairs dt{display:inline;font-weight:700}.pairs dd{display:inline;margin:0 0 0 8px}.check-first{font-weight:700;margin:8px 0 2px}.moves{display:table;width:100%;table-layout:fixed;margin:4px 0 12px}.moves>div{display:table-cell}
";
        private const string CompactStyles = @"
.plan-chapter{margin-top:40px;padding-top:20px;border-top:2px solid #0F766E}.plan-chapter>h2{font-size:26px}section[id$=-dvh] .plot{max-height:540px;object-fit:contain}@media print{.plan-chapter{page-break-before:always;border-top:0;margin-top:0}section[id$=-dvh] .plot{max-height:100mm}}
.report{max-width:1280px;padding:28px 36px}header{padding-bottom:16px}h1{font-size:32px;margin-bottom:8px}.identity{font-size:18px}.snapshot{font-size:13px}section{margin-top:24px}h2{font-size:20px;margin-bottom:8px}h3{margin-top:16px}.table-scroll{margin:8px 0 12px}table{font-size:13px}th,td{padding:7px 10px}.note{font-size:12px;line-height:1.45;margin:6px 0}nav a{text-underline-offset:4px}table{font-variant-numeric:tabular-nums}nav{padding:10px 0}.status{font-weight:600}#dvh .plot{max-height:540px;object-fit:contain}@media(max-width:800px){.report{padding:20px 16px}.identity{font-size:16px}#dvh .plot{min-width:0}#dvh{overflow-x:visible}}@media print{.report{padding:0}section{margin-top:16px}h2{font-size:14pt}.note{font-size:8pt}th,td{padding:4px 6px}#dvh .plot{max-height:100mm}}
";
        private const string Styles = @"
.field-review{margin-top:24px}.field-layout{display:table;table-layout:fixed;width:100%}.field-bev,.field-traces{display:table-cell;vertical-align:top}.field-bev{width:62.3%;padding-right:12px}.field-traces{width:37.7%}.parameter-traces{width:100%}.field-review h3{margin:0 0 8px}.field-review .note{font-size:12px;margin:6px 0}@media(max-width:800px){.field-layout,.field-bev,.field-traces{display:block;width:100%;padding:0}.field-traces{max-width:620px;margin-top:16px}}@media print{.field-review{page-break-before:always;page-break-inside:avoid;margin-top:0}.field-layout{display:table}.field-bev,.field-traces{display:table-cell}.field-bev{width:62.3%;padding-right:3mm}.field-traces{width:37.7%;margin-top:0}.field-review .note{font-size:8pt}.field-review details{display:none}.field-review h3{font-size:14pt}}
.goal-source th{background:#FFFFFF;color:#16324A;font-size:12px;font-weight:600;padding-top:12px;border-bottom:1px solid #D6DDE4}.glyph{font-weight:700;margin-right:2px}.pass .glyph{color:#2E7D32}.fail .glyph{color:#C62828}.variation .glyph{color:#B07A00}
.ct-legend{margin:10px 0;font-size:12px;line-height:1.4;color:#202B38}.ct-legend-group{margin:0 0 7px}.ct-legend-heading{display:block;font-size:11px;font-weight:600;color:#526474;margin-bottom:3px}.ct-legend ul{list-style:none;padding:0;margin:0}.ct-legend li{display:inline-block;max-width:100%;margin:0 12px 4px 0;overflow-wrap:break-word;word-wrap:break-word}.ct-legend-key{display:inline-block;vertical-align:middle;width:18px;margin-right:5px;border-top:1px solid}.ct-legend-key.isodose{border-top-width:3px}
.rate-assumptions{max-height:6em;overflow-y:auto;padding-right:8px}.rate-assumptions:focus{outline:2px solid #0F766E;outline-offset:2px}@media print{.rate-assumptions{max-height:none;overflow:visible}}
*{box-sizing:border-box}html{background:#F3F5F7;color:#202B38}body{margin:0;font-family:'Segoe UI',Arial,sans-serif;font-size:14px;line-height:1.5}::selection{background:#D9ECE9;color:#16324A}.report{max-width:1440px;margin:0 auto;padding:32px;background:#FFFFFF}header{padding-bottom:20px;border-bottom:1px solid #D6DDE4}h1{margin:0 0 12px;font-size:30px;line-height:1.15;color:#16324A;font-weight:600}h2{margin:0 0 12px;font-size:22px;line-height:1.25;color:#16324A;font-weight:600}h3{margin:22px 0 10px;font-size:17px;font-weight:600;color:#16324A}.identity{font-size:20px;margin:0 0 8px;overflow-wrap:break-word;word-wrap:break-word}.separator{color:#0F766E;padding:0 6px}.snapshot{margin:0;color:#526474}.simulation{display:inline-block;padding:6px 10px;background:#FFF5DD;color:#704B12;border:1px solid #D99B36;font-weight:600}.note{max-width:100ch;margin:10px 0;color:#526474}.empty{padding:12px;background:#EEF1F4;color:#526474}.note,.empty{overflow-wrap:break-word;word-wrap:break-word}nav{padding:14px 0;border-bottom:1px solid #D6DDE4}nav a{display:inline-block;margin-right:22px;padding:4px 0;color:#0F766E;text-decoration:underline}a:hover{color:#16324A}a:focus,.table-scroll:focus{outline:2px solid #0F766E;outline-offset:2px}section{margin-top:32px;page-break-inside:auto}.table-scroll{width:100%;overflow-x:auto;margin:12px 0 16px;border:1px solid #D6DDE4}table{width:100%;min-width:760px;border-collapse:collapse;font-size:13px;font-variant-numeric:tabular-nums}th{text-align:left;vertical-align:top;font-weight:600;background:#EEF1F4;color:#16324A}th,td{padding:9px 11px;border-bottom:1px solid #D6DDE4;word-wrap:break-word;overflow-wrap:break-word;max-width:360px}td{vertical-align:top}tbody tr:nth-child(even){background:#F7F9FA}tbody tr:last-child td{border-bottom:0}.status{display:inline-block;padding:2px 7px;border-radius:4px;font-size:12px}.pass{background:#EAF6EE;color:#116632}.fail{background:#FDEDEC;color:#B42318}.variation{background:#FFF5DD;color:#704B12}.info{background:#EAF2F7;color:#38546B}img{max-width:100%;height:auto;display:block}.plot{width:100%;min-width:0}.ct-images{font-size:0}.ct-image{display:inline-block;vertical-align:top;width:33.333%;padding:0 10px 0 0;font-size:14px}.ct-raster{width:100%}.bev-image{max-width:1200px;page-break-inside:avoid}.bev-raster{width:100%}footer{margin-top:36px;padding-top:16px;border-top:1px solid #D6DDE4;color:#526474;font-size:12px}@media(max-width:800px){.report{padding:20px 16px}h1{font-size:26px}.identity{font-size:18px}.ct-image{width:100%;max-width:640px;padding:0}nav a{margin-right:14px}.plot{min-width:680px}#dvh{overflow-x:auto}}@media print{@page{size:A4 landscape;margin:12mm}html,body{background:#FFFFFF}.report{max-width:none;padding:0;font-size:11px}nav{display:none}section{margin-top:22px}h2,h3{page-break-after:avoid}.table-scroll{overflow:visible}table{min-width:0;font-size:10px}th,td{padding:5px 6px}thead{display:table-header-group}tr{page-break-inside:avoid}.plot{width:100%;min-width:0;max-height:135mm;object-fit:contain}.ct-image{width:33.333%;font-size:11px}.bev-image{max-width:225mm}.note{font-size:11px}a{color:#16324A;text-decoration:none}}
";
    }
}
