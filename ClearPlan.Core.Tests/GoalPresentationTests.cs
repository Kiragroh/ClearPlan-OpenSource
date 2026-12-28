using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Core.ReviewLog;
using ClearPlan.Core.Simulation;
using ClearPlan.Reporting;
using ClearPlan.Reporting.MigraDoc;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.IO;
using MigraDoc.DocumentObjectModel.Tables;
using Newtonsoft.Json;

namespace ClearPlan.Core.Tests
{
    /// <summary>Learnings from the brachytherapy plan report (22.12.2026): goal origin, priority, symbols, German text.</summary>
    internal static class GoalPresentationTests
    {
        public static void PriorityLabelsFollowEclipse()
        {
            TestAssert.Equal("P1", ReviewGoalPresentation.PriorityLabel("MostImportant"));
            TestAssert.Equal("P2", ReviewGoalPresentation.PriorityLabel("VeryImportant"));
            TestAssert.Equal("P3", ReviewGoalPresentation.PriorityLabel("Important"));
            TestAssert.Equal("P4", ReviewGoalPresentation.PriorityLabel("LessImportant"));
            TestAssert.Equal("R", ReviewGoalPresentation.PriorityLabel("ReportValueOnly"));
            TestAssert.Equal("P2", ReviewGoalPresentation.PriorityLabel("2"), "A configured RefDB priority number reads like Eclipse.");
            TestAssert.Equal("P3", ReviewGoalPresentation.PriorityLabel("P3"));
            TestAssert.Equal(null, ReviewGoalPresentation.PriorityLabel("0"));
            TestAssert.Equal(null, ReviewGoalPresentation.PriorityLabel(""));
            TestAssert.Equal(null, ReviewGoalPresentation.PriorityLabel("unknown"), "No invented priority for unknown values.");
        }

        public static void GoalsAreOrderedBySourceThenPriority()
        {
            var rows = new List<ReviewPqmRow>
            {
                Row("refdb-a", "RefDB: Table", "P1"),
                Row("default", UserTargetCoverageRule.SourceLabel, null),
                Row("eclipse-goal-b", ReviewGoalPresentation.EclipseSourceLabel, "P3"),
                Row("refdb-b", "RefDB: Table", null),
                Row("eclipse-goal-a", ReviewGoalPresentation.EclipseSourceLabel, "P1"),
                Row("eclipse-goal-r", ReviewGoalPresentation.EclipseSourceLabel, "R"),
                Row("refdb-c", "RefDB: Table", "P1")
            };
            string before = JsonConvert.SerializeObject(rows);
            var ordered = ReviewGoalPresentation.Order(rows).Select(row => row.StableId).ToArray();
            TestAssert.Equal("eclipse-goal-a,eclipse-goal-b,eclipse-goal-r,refdb-a,refdb-c,refdb-b,default", string.Join(",", ordered));
            TestAssert.Equal(before, JsonConvert.SerializeObject(rows), "Ordering is presentation only; stored rows stay unchanged.");
        }

        public static void EclipseLabelKeepsReviewLogKind()
        {
            TestAssert.Equal("eclipse_clinical_goal", ReviewLogRecordBuilder.SourceKind(ReviewGoalPresentation.EclipseSourceLabel),
                "The German source label must keep the review-log classification.");
            TestAssert.Equal(ReviewGoalPresentation.EclipseKind,
                ReviewGoalPresentation.SourceKind("Eclipse Clinical Goals: assigned plan objectives", "x"), "Older snapshots stay Eclipse rows.");
        }

        public static void PriorityIsOptionalInStoredJson()
        {
            var row = Row("a", "RefDB", null);
            TestAssert.False(JsonConvert.SerializeObject(row).Contains("priority"), "Snapshots without priority stay byte-identical.");
            row.Priority = "P2";
            var copy = JsonConvert.DeserializeObject<ReviewPqmRow>(JsonConvert.SerializeObject(row));
            TestAssert.Equal("P2", copy.Priority);
            var snapshot = SyntheticScenarioFactory.Create("baseline-pass");
            snapshot.PqmRows[0].Priority = "P1";
            TestAssert.Equal("P1", new ReviewSnapshotReportMapper().Map(snapshot).PqmRows[0].Priority);
        }

        public static void PdfGoalTableShowsSourcePrioritySymbols()
        {
            var rows = new List<ReviewReportPqmRow>
            {
                Report("refdb-1", "RefDB: ExampleTable; Reference test paper 2024", null, "pass", "Heart"),
                Report("eclipse-goal-2", ReviewGoalPresentation.EclipseSourceLabel, "P2", "variation", "Rectum"),
                Report("eclipse-goal-1", ReviewGoalPresentation.EclipseSourceLabel, "P1", "fail", "PTV"),
            };
            string ddl = RenderGoals("de", rows, Sources("available"), out List<Table> tables);
            TestAssert.True(ddl.Contains("Eclipse Clinical Goals") && ddl.Contains("Zielvorgaben aus der Konfiguration"),
                "Eclipse and configured goals are shown in separate, labelled groups.");
            TestAssert.False(ddl.Contains("Reference test paper"), "Configured source free text (literature) stays out of the report.");
            TestAssert.True(ddl.Contains("Prio."), "Priority column when a source supplies priorities.");
            TestAssert.True(ddl.IndexOf("PTV", System.StringComparison.Ordinal) < ddl.IndexOf("Rectum", System.StringComparison.Ordinal) &&
                ddl.IndexOf("Rectum", System.StringComparison.Ordinal) < ddl.IndexOf("Heart", System.StringComparison.Ordinal),
                "Eclipse first, ordered by priority, then configured goals.");
            TestAssert.Equal(2, tables.Count, "Eclipse goals have a table of their own.");
            int symbols = tables.SelectMany(table => table.Rows.Cast<Row>()).SelectMany(r => r.Cells.Cast<Cell>())
                .SelectMany(c => c.Elements.Cast<DocumentObject>().OfType<Paragraph>())
                .SelectMany(p => p.Elements.Cast<DocumentObject>().OfType<MigraDoc.DocumentObjectModel.Shapes.Image>()).Count();
            TestAssert.Equal(3, symbols, "Each met, variation and failed status carries a symbol, not colour alone.");
            TestAssert.True(ddl.Contains("Erfüllt") && ddl.Contains("Nicht erfüllt") && ddl.Contains("Abweichung"));
        }

        public static void GoalsHaveOnePriorityColumn()
        {
            var rows = new List<ReviewReportPqmRow> { Report("eclipse-goal-1", ReviewGoalPresentation.EclipseSourceLabel, "P1", "fail", "PTV"), Report("eclipse-goal-2", ReviewGoalPresentation.EclipseSourceLabel, null, "variation", "Rectum") };
            string ddl = RenderGoals("de", rows, Sources("available"), out List<Table> tables); var table = tables[0];
            System.Func<Cell, string> text = cell => DdlWriter.WriteToString(cell);
            TestAssert.False(ddl.Contains("Ziel-Prio") || ddl.Contains("Major") || ddl.Contains("Minor"), "The status already says how far a goal is missed.");
            TestAssert.True(text(table.Rows[0].Cells[0]).Contains("Prio."));
            var goals = table.Rows.Cast<Row>().Where(row => text(row.Cells[1]).Contains("PTV") || text(row.Cells[1]).Contains("Rectum")).ToList(); TestAssert.Equal(2, goals.Count);
            TestAssert.True(text(goals[0].Cells[0]).Contains("P1") && text(goals[1].Cells[0]).Contains("–"));
            foreach (var row in goals) TestAssert.True(row.Cells[0].Format.Font.Color.IsEmpty, "Only the status carries a colour.");
            rows.ForEach(row => row.Priority = null); ddl = RenderGoals("de", rows, Sources("available"), out tables);
            TestAssert.False(text(tables[0].Rows[0].Cells[0]).Contains("Prio."), "No priorities, no column.");
            string view = System.IO.File.ReadAllText(System.IO.Path.Combine("ClearPlan.Presentation", "Views", "ReviewWorkspaceView.xaml"));
            TestAssert.False(view.Contains("Ziel-Prio"), "The workspace uses the same single column.");
        }

        public static void PdfWithoutGoalsDoesNotReadAsPassed()
        {
            string ddl = RenderGoals("de", new List<ReviewReportPqmRow>(), Sources("not-configured"), out List<Table> tables);
            TestAssert.True(ddl.Contains("Keine klinischen Ziele"), "An empty goal list must be named.");
            TestAssert.True(ddl.Contains("In Eclipse sind für diesen Plan keine Clinical Goals hinterlegt"));
            TestAssert.False(ddl.Contains("Erfüllt") || ddl.Contains("bestanden\""), "No goals is never shown as passed.");
            string english = RenderGoals("en", new List<ReviewReportPqmRow>(), Sources("not-configured"), out tables);
            TestAssert.True(english.Contains("No clinical goals") && english.Contains("No Eclipse Clinical Goals are assigned"));
        }

        public static void PdfNamesRefDbAsChosenSourceWithoutEclipseGoals()
        {
            var rows = new List<ReviewReportPqmRow> { Report("refdb-1", "RefDB: Table", "P1", "pass", "Heart") };
            string ddl = RenderGoals("de", rows, Sources("not-configured"), out List<Table> tables);
            TestAssert.True(ddl.Contains("In Eclipse sind für diesen Plan keine Clinical Goals hinterlegt") &&
                ddl.Contains("Zielvorgaben aus der Konfiguration"), "Without Eclipse goals the report names the chosen source.");
            string unreadable = RenderGoals("de", rows, Sources("unavailable"), out tables);
            TestAssert.True(unreadable.Contains("konnten nicht gelesen werden"));
            string notDelivered = RenderGoals("de", rows, Sources("not-evaluated"), out tables);
            TestAssert.True(notDelivered.Contains("Eclipse hat für diesen Plan keine Clinical Goals geliefert") && !notDelivered.Contains("nicht gelesen"),
                "A null goal list from Eclipse is reported as none delivered, not as a read error.");
            TestAssert.True(notDelivered.Contains("Ersatzweise gelten die übrigen Zielvorgaben"));
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("de"))
            {
                TestAssert.Equal("Mehrere Constraint-Tabellen sind gleich gut bewertet.", ClearPlan.Core.Localization.ReviewLanguage.GermanMessage("Multiple constraint tables have the same score."));
                var beam = new CollisionReportBeam { BodyOnly = true, CtCoverageIncomplete = true };
                TestAssert.True(beam.ScopeNote.Contains("Außerhalb des CT-Bildfelds") && beam.ScopeNote.Contains("Nur Körperkontur"), beam.ScopeNote);
            }
        }

        public static void GermanReportHasNoFixedEnglishSentences()
        {
            string[] english =
            {
                "Plan analysis unavailable", "Plan normalization:", "Not measured delivery.", "Shared legend:",
                "Not evaluated is not passed", "Dose in Gy. D98", "GI: whole EXTERNAL", "Generated:", "Descriptive metrics.",
                "Isodoses / plan Rx:", "Structures:  ", "Context: ", "PQM not evaluated", "Estimated plan trajectory", "Synthetic demo patient"
            };
            string german = FullDdl("de");
            foreach (string phrase in english)
                TestAssert.False(german.Contains(phrase), "German report still prints: " + phrase);
            TestAssert.False(german.Contains(" UTC"), "Times are shown in local time, without a UTC placeholder.");
            string en = FullDdl("en");
            foreach (string phrase in new[] { "Plan normalization:", "Shared legend:", "Not measured delivery.", "Generated:" })
                TestAssert.True(en.Contains(phrase), "English report must stay complete: " + phrase);
        }

        public static void HtmlGoalsShowSourcePriorityAndSymbols()
        {
            var snapshot = SyntheticScenarioFactory.Create("mixed-review");
            var document = new ReviewSnapshotReportMapper().Map(snapshot);
            document.LanguageCode = "de";
            document.PqmRows.Add(Report("eclipse-goal-1", ReviewGoalPresentation.EclipseSourceLabel, "P1", "fail", "PTV_HTML"));
            string html = new HtmlReviewReportRenderer().Render(document);
            TestAssert.True(html.Contains("Eclipse Clinical Goals des Plans") && html.Contains("Prio.") && html.Contains(">P1<"));
            TestAssert.True(html.Contains("class=\"glyph\""), "HTML status carries a symbol.");
            int eclipse = html.IndexOf("PTV_HTML", System.StringComparison.Ordinal);
            int configured = html.IndexOf("Zielvorgaben aus der Konfiguration", System.StringComparison.Ordinal);
            TestAssert.True(eclipse > 0 && (configured < 0 || eclipse < configured), "Eclipse goals come first.");
            document.PqmRows.Clear();
            html = new HtmlReviewReportRenderer().Render(document);
            TestAssert.True(html.Contains("Keine klinischen Ziele"));
        }

        public static void IsodoseAvoidsStructureColour()
        {
            var image = new ReviewPlanImage { Kind = "transversal", WidthPixels = 10, HeightPixels = 10, SourceStatus = ReviewStatusCodes.Available };
            var path = new ReviewImagePath { Points = new List<ReviewImagePoint> { new ReviewImagePoint { X = 1, Y = 1 }, new ReviewImagePoint { X = 5, Y = 5 } } };
            image.Overlays = new List<ReviewImageOverlay>
            {
                new ReviewImageOverlay { Kind = "structure", Label = "PTV_60", ColorHex = "#E01010", SourceStatus = ReviewStatusCodes.Available, Paths = new List<ReviewImagePath> { path } },
                new ReviewImageOverlay { Kind = "isodose", PrescriptionPercent = 95, Label = "95% Rx", ColorHex = "#E01010", SourceStatus = ReviewStatusCodes.Available, Paths = new List<ReviewImagePath> { path } },
                new ReviewImageOverlay { Kind = "isodose", PrescriptionPercent = 50, Label = "50% Rx", ColorHex = "#1040F0", SourceStatus = ReviewStatusCodes.Available, Paths = new List<ReviewImagePath> { path } }
            };
            var config = new IsodoseDisplayConfiguration { Levels = new List<IsodoseDisplayLevel> {
                new IsodoseDisplayLevel { Percent = 95, ColorHex = "#E01010" }, new IsodoseDisplayLevel { Percent = 50, ColorHex = "#1040F0" } } };
            var result = config.Apply(image);
            var ninetyFive = result.Overlays.Single(o => o.Kind == "isodose" && o.PrescriptionPercent == 95);
            var fifty = result.Overlays.Single(o => o.Kind == "isodose" && o.PrescriptionPercent == 50);
            TestAssert.False(string.Equals(ninetyFive.ColorHex, "#E01010", System.StringComparison.OrdinalIgnoreCase),
                "An isodose must not share the colour of a contour in the same view.");
            TestAssert.Equal("#1040F0", fifty.ColorHex.ToUpperInvariant(), "Distinct isodose colours stay as configured.");
            TestAssert.Equal("#E01010", result.Overlays.Single(o => o.Kind == "structure").ColorHex, "Contour colours are never changed.");
            TestAssert.Equal("#E01010", config.Levels[0].ColorHex, "The configured level colour stays unchanged.");
        }

        // Max, 22.12.2026: Eclipse Clinical Goals apply automatically. RefDB/configured goals only
        // step in when the plan has none, or when the user switches them on in the GUI.
        public static void ConfiguredGoalsOnlySubstituteForEclipseGoals()
        {
            TestAssert.True(ReviewGoalPresentation.IsActive(ReviewGoalPresentation.EclipseKind, true, false));
            TestAssert.False(ReviewGoalPresentation.IsActive(ReviewGoalPresentation.ConfiguredKind, true, false), "RefDB hidden next to Eclipse goals.");
            TestAssert.True(ReviewGoalPresentation.IsActive(ReviewGoalPresentation.ConfiguredKind, true, true), "Switched on manually.");
            TestAssert.True(ReviewGoalPresentation.IsActive(ReviewGoalPresentation.ConfiguredKind, false, false), "Substitute without Eclipse goals.");

            var snapshot = SyntheticScenarioFactory.Create("mixed-review");
            var document = new ReviewSnapshotReportMapper().Map(snapshot);
            document.HideUnmatched = false;
            TestAssert.False(document.IncludeConfiguredGoals, "Default: Eclipse goals alone when present.");
            int configured = document.PqmRows.Count;
            TestAssert.Equal(configured, document.VisiblePqmRows().Count, "Without Eclipse goals the configured goals are the source.");
            TestAssert.True(document.GoalSourceNote() == null);
            document.PqmRows.Add(Report("eclipse-goal-1", ReviewGoalPresentation.EclipseSourceLabel, "P1", "pass", "PTV_ECL"));
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("de"))
            {
                TestAssert.Equal(1, document.VisiblePqmRows().Count, "Only the Eclipse goal counts while RefDB is not switched on.");
                string note = document.GoalSourceNote();
                TestAssert.True(note.Contains("Eclipse Clinical Goals") && note.Contains(configured + " ") && note.Contains("ausgeblendet"), note);
                string html = new HtmlReviewReportRenderer().Render(document);
                TestAssert.True(html.Contains("ausgeblendet") && html.Contains("PTV_ECL"));
                TestAssert.False(html.Contains("Zielvorgaben aus der Konfiguration (RefDB / Constraint-Tabelle)"), "Hidden RefDB goals get no group.");
                document.IncludeConfiguredGoals = true;
                TestAssert.Equal(configured + 1, document.VisiblePqmRows().Count);
                TestAssert.True(document.GoalSourceNote().Contains("zugeschaltet"), document.GoalSourceNote());
            }
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("en"))
            {
                document.IncludeConfiguredGoals = false;
                TestAssert.True(document.GoalSourceNote().Contains("hidden"), document.GoalSourceNote());
            }
            string ddl = RenderGoals("de", new List<ReviewReportPqmRow> { Report("eclipse-goal-1", ReviewGoalPresentation.EclipseSourceLabel, "P1", "pass", "PTV") },
                Sources("available"), out List<Table> tables, "HINWEIS_QUELLE");
            TestAssert.True(ddl.Contains("HINWEIS_QUELLE"), "The PDF prints the source note under the goals heading.");
        }

        public static void GuiSwitchesConfiguredGoalsOnRequest()
        {
            var snapshot = SyntheticScenarioFactory.Create("mixed-review");
            foreach (var row in snapshot.PqmRows) if (string.IsNullOrWhiteSpace(row.ResolvedStructureId)) row.ResolvedStructureId = "Matched";
            int all = snapshot.PqmRows.Count;
            snapshot.PqmRows[0].StableId = "eclipse-goal-1";
            snapshot.PqmRows[0].SourceLabel = ReviewGoalPresentation.EclipseSourceLabel;
            snapshot.PqmRows[0].Status = ReviewStatusCodes.Pass;
            var workspace = new ClearPlan.Presentation.ViewModels.ReviewWorkspaceViewModel(snapshot);
            TestAssert.True(workspace.HasEclipseGoals && !workspace.IncludeConfiguredGoals);
            var shown = workspace.VisiblePqmRows.Cast<ClearPlan.Presentation.ViewModels.ReviewPqmRowViewModel>().ToList();
            TestAssert.Equal(1, shown.Count, "GUI shows only the Eclipse goals by default.");
            string onlyEclipse = workspace.PqmSummary;
            workspace.IncludeConfiguredGoals = true;
            TestAssert.Equal(all, workspace.VisiblePqmRows.Cast<object>().Count(), "Switching on shows the RefDB goals too.");
            TestAssert.False(onlyEclipse == workspace.PqmSummary, "Summary follows the active goals.");
            string xaml = System.IO.File.ReadAllText(System.IO.Path.Combine("ClearPlan.Presentation", "Views", "ReviewWorkspaceView.xaml"));
            TestAssert.True(xaml.Contains("Goals.Sources"), "The source switches are in the GUI.");
        }
        private static ReviewPqmRow Row(string id, string source, string priority)
        {
            return new ReviewPqmRow { StableId = id, SourceLabel = source, Priority = priority, TemplateStructure = id, Status = "pass", Severity = "none" };
        }

        private static ReviewReportPqmRow Report(string id, string source, string priority, string status, string structure)
        {
            return new ReviewReportPqmRow
            {
                StableId = id, SourceLabel = source, Priority = priority, Status = status,
                Severity = status == "fail" ? "error" : status == "variation" ? "warning" : "none",
                TemplateStructure = structure, ResolvedStructureId = structure, Objective = "Dmax", Comparator = "<=",
                Goal = 50, AchievedValue = 49, Unit = "Gy"
            };
        }

        private static List<ReviewReportSourceRow> Sources(string eclipseStatus)
        {
            return new List<ReviewReportSourceRow> { new ReviewReportSourceRow { StableId = "source-eclipse-goals", SourceCode = "eclipse-clinical-goals", Status = eclipseStatus } };
        }

        private static string RenderGoals(string language, List<ReviewReportPqmRow> rows, List<ReviewReportSourceRow> sources, out List<Table> tables, string sourceNote = null)
        {
            var document = new Document(); var section = document.AddSection();
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope(language))
                typeof(ReportPdf).GetMethod("AddGoalRows", BindingFlags.Instance | BindingFlags.NonPublic)
                    .Invoke(new ReportPdf(), new object[] { section, rows, sources, sourceNote });
            tables = section.Elements.Cast<DocumentObject>().OfType<Table>().ToList();
            return DdlWriter.WriteToString(document);
        }

        public static void StoredEnglishMessagesReadGermanInGermanReports()
        {
            const string note = "Reference prescription dose unavailable; indices not evaluated.";
            string pam = "No eligible PTV has a complete finite available PAM. Automatic lowest complete available PAM among 0 of 2 eligible PTV candidates. " +
                "Equal PAM values use ordinal target-ID order. This numerical minimum is not a claim of clinical superiority; no TPS target assignment was changed.";
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("de"))
            {
                TestAssert.Equal("Referenz-Verordnungsdosis nicht verfügbar; Indizes nicht bewertet.", ClearPlan.Core.Localization.ReviewLanguage.Text(note));
                string german = ClearPlan.Core.Localization.ReviewLanguage.GermanMessage(pam);
                TestAssert.True(german.Contains("unter 0 von 2 infrage kommenden PTVs") && german.Contains("keine klinische Wertung"), german);
                TestAssert.False(german.Contains("eligible") || german.Contains("superiority"), german);
                TestAssert.Equal("Freitext bleibt", ClearPlan.Core.Localization.ReviewLanguage.GermanMessage("Freitext bleibt"));
            }
            using (ClearPlan.Core.Localization.ReviewLanguage.Scope("en"))
            {
                TestAssert.Equal(note, ClearPlan.Core.Localization.ReviewLanguage.Text(note));
                TestAssert.Equal(pam, ClearPlan.Core.Localization.ReviewLanguage.GermanMessage(pam));
            }
        }

        public static void GuiRowsShowPriorityAndSourceKind()
        {
            var eclipse = new ClearPlan.Presentation.ViewModels.ReviewPqmRowViewModel(new ReviewPqmRow
                { StableId = "eclipse-goal-1", SourceLabel = ReviewGoalPresentation.EclipseSourceLabel, Priority = "P1" });
            var configured = new ClearPlan.Presentation.ViewModels.ReviewPqmRowViewModel(new ReviewPqmRow
                { StableId = "refdb-1", SourceLabel = "Reference test paper 2019", Priority = "P2" });
            TestAssert.Equal("P1", eclipse.Priority);
            TestAssert.Equal("Eclipse Clinical Goals", eclipse.SourceText);
            TestAssert.Equal("Konfiguration (RefDB)", configured.SourceText);
            TestAssert.Equal("Reference test paper 2019", configured.SourceLabel, "The configured source text stays available for the tooltip.");
        }
        private static string FullDdl(string language)
        {
            var snapshot = SyntheticScenarioFactory.Create("mixed-review");
            snapshot.PlanImages = SyntheticPlanImageFactory.Create(snapshot.ActivePlanKey);
            snapshot.PlanAnalysis = SyntheticPlanAnalysisFactory.Create(true, true);
            var data = new ReviewSnapshotReportMapper().Map(snapshot);
            data.LanguageCode = language;
            var document = (Document)typeof(ReportPdf).GetMethod("CreateReviewReport", BindingFlags.Instance | BindingFlags.NonPublic)
                .Invoke(new ReportPdf(), new object[] { data });
            return DdlWriter.WriteToString(document);
        }
    }
}
