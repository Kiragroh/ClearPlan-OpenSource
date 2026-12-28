using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using ClearPlan.Core.Settings;
using ClearPlan.Core.Constraints;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using ClearPlan.Helpers;

namespace ClearPlan
{
    public sealed class SettingsViewModel : ViewModelBase
    {
        public SettingsViewModel()
        {
            SourceModes = new[]
            {
                ConstraintSourceMode.Automatic,
                ConstraintSourceMode.RefDb,
                ConstraintSourceMode.Excel
            };
            StructureAliases = new ObservableCollection<StructureAliasRowViewModel>();
            PlanCheckSelectionRows = new ObservableCollection<PlanCheckSelectionRowViewModel>();
        }

        public List<KeyValuePair<ConstraintSourceMode, string>> SourceModeNames
        {
            get
            {
                return new List<KeyValuePair<ConstraintSourceMode, string>>
                {
                    new KeyValuePair<ConstraintSourceMode, string>(ConstraintSourceMode.Excel, ReviewLanguage.Label("Excel mit Zieltabellen", "Excel workbook with goal tables")),
                    new KeyValuePair<ConstraintSourceMode, string>(ConstraintSourceMode.RefDb, "RefDB"),
                    new KeyValuePair<ConstraintSourceMode, string>(ConstraintSourceMode.Automatic, ReviewLanguage.Label("RefDB, ersatzweise Excel", "RefDB, otherwise Excel"))
                };
            }
        }
        public IEnumerable<ConstraintSourceMode> SourceModes { get; private set; }
        public ConstraintSourceMode SourceMode { get; set; }
        public string RefDbJsonPath { get; set; }
        public string ExcelWorkbookPath { get; set; }
        public string StructureAliasesJsonPath { get; set; }
        public string MlcGeometryProfilesJsonPath { get; set; }
        public string DoseRateProfilesJsonPath { get; set; }
        public string CollisionProfilesJsonPath { get; set; }
        public string SourceCollisionModelsJsonPath { get; set; }
        public string AriaUploadConfigJsonPath { get; set; }
        public string DefaultReviewRulesJsonPath { get; set; }
        public string PlanCheckSelectionJsonPath { get; set; }
        public string CtCompatibilityJsonPath { get; set; }
        public string LocalPlanRulesJsonPath { get; set; }
        public string PrescriptionSyntaxJsonPath { get; set; }
        public ConstraintTableAssignment TableAssignment { get; set; }
        public List<KeyValuePair<ConstraintTableAssignment, string>> TableAssignments
        {
            get
            {
                return new List<KeyValuePair<ConstraintTableAssignment, string>>
                {
                    new KeyValuePair<ConstraintTableAssignment, string>(ConstraintTableAssignment.Prescription, ReviewLanguage.Label("Name der Verschreibung", "prescription name")),
                    new KeyValuePair<ConstraintTableAssignment, string>(ConstraintTableAssignment.Fractions, ReviewLanguage.Label("Zahl der Fraktionen", "number of fractions")),
                    new KeyValuePair<ConstraintTableAssignment, string>(ConstraintTableAssignment.CtProtocol, ReviewLanguage.Label("CT-Protokoll (Beschreibung der CT-Serie)", "CT protocol (description of the CT series)")),
                    new KeyValuePair<ConstraintTableAssignment, string>(ConstraintTableAssignment.Automatic, ReviewLanguage.Label("alle Angaben zusammen, ClearPlan schlägt vor", "all details together, ClearPlan suggests"))
                };
            }
        }
        public string CouchShiftReference { get; set; }
        public string CouchShiftMarker { get; set; }
        public List<KeyValuePair<string, string>> CouchShiftReferences
        {
            get
            {
                return new List<KeyValuePair<string, string>>
                {
                    new KeyValuePair<string, string>(ClearPlan.Core.Review.CouchShiftReference.UserOrigin, ReviewLanguage.Label("nur mit gesetztem Benutzerursprung", "only with a user origin that is set")),
                    new KeyValuePair<string, string>(ClearPlan.Core.Review.CouchShiftReference.UserOriginOrDicomOrigin, ReviewLanguage.Label("sonst ab DICOM-Ursprung des CT", "otherwise from the DICOM origin of the CT")),
                    new KeyValuePair<string, string>(ClearPlan.Core.Review.CouchShiftReference.UserOriginOrMarker, ReviewLanguage.Label("sonst ab Marker im CT", "otherwise from a marker in the CT")),
                    new KeyValuePair<string, string>(ClearPlan.Core.Review.CouchShiftReference.Off, ReviewLanguage.Label("nicht anzeigen", "do not show"))
                };
            }
        }
        public ClearPlan.Presentation.ViewModels.PrescriptionSyntaxEditorViewModel PrescriptionSyntaxEditor { get; private set; }
        public string FieldNamingRulesJsonPath { get; set; }
        public string IsodoseDisplayJsonPath { get; set; }
        public string ConfigurationDirectory { get; set; }
        public ConfigurationWorkspaceViewModel Configuration { get; private set; }
        public bool IncludeInactiveTables { get; set; }
        public string ConstraintTemplatesDirectory { get; set; }
        public string DefaultConventionalTemplate { get; set; }
        public string DefaultHypofractionatedTemplate { get; set; }
        public string DefaultPlanSumTemplate { get; set; }
        public string LogsDirectory { get; set; }
        public string ReportsDirectory { get; set; }
        public string ExportsDirectory { get; set; }
        public string StateDirectory { get; set; }
        public string UsageLogFile { get; set; }
        public string ActivityLogFile { get; set; }
        public string VersionSeenUsersFile { get; set; }
        public string ChangeLogFile { get; set; }
        public string FeedbackFile { get; set; }
        public string PrescriptionSettingsPath { get; set; }
        public string PlanCheckResourcesPath { get; set; }
        /// <summary>Evaluation log (docs/REVIEW_LOG.md): on or off, folder and pseudonym key.</summary>
        public bool ReviewLogEnabled { get; set; }
        public bool ReviewLogMessages { get; set; }
        public string ReviewLogDirectory { get; set; }
        public string ReviewLogKeyFile { get; set; }
        /// <summary>Full path of the active setting, so that a relative entry leaves no doubt.</summary>
        public string ReviewLogLocation { get; private set; }
        public bool LogPatientIdentifiers { get; set; }
        public bool LogUserIdentifiers { get; set; }
        public bool UsePatientIdentifiersInFilenames { get; set; }
        public ConstraintSourceStatusViewModel SourceStatus { get; set; }
        public ObservableCollection<StructureAliasRowViewModel> StructureAliases { get; private set; }
        public ObservableCollection<PlanCheckSelectionRowViewModel> PlanCheckSelectionRows { get; private set; }
        public string PlanCheckSelectionStatus { get; private set; }
        public bool PlanCheckSelectionDirty { get; private set; }
        private ClearPlanSettings _configurationSettings;

        public void InitializeCheckSelection(IEnumerable<ReviewCheckRow> rows)
        {
            string path = string.IsNullOrWhiteSpace(PlanCheckSelectionJsonPath) ? null :
                _configurationSettings == null ? PlanCheckSelectionJsonPath : _configurationSettings.ResolvePath(PlanCheckSelectionJsonPath);
            var config = PlanCheckSelectionConfiguration.Load(path);
            var groups = (rows ?? Enumerable.Empty<ReviewCheckRow>()).Where(PlanCheckSelectionConfiguration.CanConfigure)
                .GroupBy(row => PlanCheckSelectionConfiguration.BaseCheckCode(row.CheckCode), StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.Ordinal);
            PlanCheckSelectionRows.Clear();
            foreach (string code in groups.Keys.Concat(config.Checks.Select(check => check.Code)).Distinct(StringComparer.Ordinal).OrderBy(value => value, StringComparer.Ordinal))
            {
                List<ReviewCheckRow> findings;
                groups.TryGetValue(code, out findings);
                PlanCheckSelectionRows.Add(new PlanCheckSelectionRowViewModel {
                    Code = code, Enabled = config.IsEnabled(code), FindingCount = findings == null ? 0 : findings.Count,
                    Description = findings == null ? "Konfigurierte Check-Familie; kein Befund im übergebenen Review." :
                        string.Join(" · ", findings.Select(row => row.Message).Where(message => !string.IsNullOrWhiteSpace(message)).Distinct().Take(3)),
                    Changed = () => { PlanCheckSelectionDirty = true; NotifyPropertyChanged("PlanCheckSelectionDirty"); } });
            }
            PlanCheckSelectionDirty = false;
            PlanCheckSelectionStatus = config.Message + " Übersicht: " + PlanCheckSelectionRows.Count + " Check-Familien. Beschreibungen bleiben nur im Arbeitsspeicher.";
            NotifyPropertyChanged("PlanCheckSelectionStatus");
            NotifyPropertyChanged("PlanCheckSelectionDirty");
        }

        public string CheckSelectionJson()
        {
            // Never serialize the row view models: descriptions can contain current clinical context.
            return PlanCheckSelectionConfiguration.Serialize(PlanCheckSelectionRows.Select(row => new PlanCheckSelectionEntry { Code = row.Code, Enabled = row.Enabled }));
        }

        public void ShowPrescriptionSyntaxDefaults()
        {
            PrescriptionSyntaxEditor = new ClearPlan.Presentation.ViewModels.PrescriptionSyntaxEditorViewModel(PrescriptionSyntax.Default());
            NotifyPropertyChanged("PrescriptionSyntaxEditor");
        }

        public void LoadPrescriptionSyntax(ClearPlanSettings settings)
        {
            string message;
            var syntax = PrescriptionSyntax.Load(string.IsNullOrWhiteSpace(PrescriptionSyntaxJsonPath) ? null : settings.ResolvePath(PrescriptionSyntaxJsonPath), out message);
            PrescriptionSyntaxEditor = new ClearPlan.Presentation.ViewModels.PrescriptionSyntaxEditorViewModel(syntax, message);
            NotifyPropertyChanged("PrescriptionSyntaxEditor");
        }

        public void SetAliases(IEnumerable<StructureDefinition> definitions)
        {
            StructureAliases.Clear();
            foreach (StructureDefinition row in definitions ?? Enumerable.Empty<StructureDefinition>())
                StructureAliases.Add(StructureAliasRowViewModel.From(row));
        }

        public IList<StructureDefinition> GetAliases()
        {
            return StructureAliases.Select(row => row.ToDefinition()).ToList();
        }

        public static SettingsViewModel From(
            ClearPlanSettings settings,
            ConstraintCatalogLoadResult loadResult)
        {
            return new SettingsViewModel
            {
                SourceMode = settings.ConstraintSource.Mode,
                RefDbJsonPath = settings.ConstraintSource.RefDbJsonPath,
                ExcelWorkbookPath = settings.ConstraintSource.ExcelWorkbookPath,
                StructureAliasesJsonPath = settings.ConstraintSource.StructureAliasesJsonPath,
                MlcGeometryProfilesJsonPath = settings.Paths.MlcGeometryProfilesJsonPath,
                DoseRateProfilesJsonPath = settings.Paths.DoseRateProfilesJsonPath,
                CollisionProfilesJsonPath = settings.Paths.CollisionProfilesJsonPath,
                SourceCollisionModelsJsonPath = settings.Paths.SourceCollisionModelsJsonPath,
                AriaUploadConfigJsonPath = settings.Paths.AriaUploadConfigJsonPath,
                DefaultReviewRulesJsonPath = settings.Paths.DefaultReviewRulesJsonPath,
                PlanCheckSelectionJsonPath = settings.Paths.PlanCheckSelectionJsonPath,
                CtCompatibilityJsonPath = settings.Paths.CtCompatibilityJsonPath,
                LocalPlanRulesJsonPath = settings.Paths.LocalPlanRulesJsonPath,
                PrescriptionSyntaxJsonPath = settings.Paths.PrescriptionSyntaxJsonPath,
                CouchShiftReference = ClearPlan.Core.Review.CouchShiftReference.Normalize(settings.Paths.CouchShiftReference),
                CouchShiftMarker = settings.Paths.CouchShiftMarker,
                FieldNamingRulesJsonPath = settings.Paths.FieldNamingRulesJsonPath,
                IsodoseDisplayJsonPath = settings.Paths.IsodoseDisplayJsonPath,
                ConfigurationDirectory = settings.Paths.ConfigurationDirectory,
                IncludeInactiveTables = settings.ConstraintSource.IncludeInactiveTables,
                TableAssignment = settings.ConstraintSource.TableAssignment,
                ConstraintTemplatesDirectory =
                    settings.Paths.ConstraintTemplatesDirectory,
                DefaultConventionalTemplate =
                    settings.Paths.DefaultConventionalTemplate,
                DefaultHypofractionatedTemplate =
                    settings.Paths.DefaultHypofractionatedTemplate,
                DefaultPlanSumTemplate =
                    settings.Paths.DefaultPlanSumTemplate,
                LogsDirectory = settings.Paths.LogsDirectory,
                ReportsDirectory = settings.Paths.ReportsDirectory,
                ExportsDirectory = settings.Paths.CsvExportDirectory,
                StateDirectory = settings.Paths.StateDirectory,
                UsageLogFile = settings.Paths.UsageLogFile,
                ActivityLogFile = settings.Paths.ActivityLogFile,
                VersionSeenUsersFile = settings.Paths.VersionSeenUsersFile,
                ChangeLogFile = settings.Paths.ChangeLogFile,
                FeedbackFile = settings.Paths.FeedbackFile,
                PrescriptionSettingsPath =
                    settings.ClinicalPaths.PrescriptionSettingsPath,
                PlanCheckResourcesPath =
                    settings.ClinicalPaths.PlanCheckResourcesPath,
                ReviewLogEnabled = settings.ReviewLog.Enabled,
                ReviewLogMessages = settings.ReviewLog.LogMessages,
                ReviewLogDirectory = settings.Paths.ReviewLogDirectory,
                ReviewLogKeyFile = settings.Paths.ReviewLogKeyFile,
                ReviewLogLocation = ReviewLanguage.Label(settings.ReviewLog.Enabled ? "Aktiv, schreibt nach: " : "Derzeit aus. Ordner wäre: ",
                    settings.ReviewLog.Enabled ? "Active, writes to: " : "Currently off. Folder would be: ") + settings.ResolvePath(settings.Paths.ReviewLogDirectory),
                LogPatientIdentifiers =
                    settings.Privacy.LogPatientIdentifiers,
                LogUserIdentifiers =
                    settings.Privacy.LogUserIdentifiers,
                UsePatientIdentifiersInFilenames =
                    settings.Privacy.UsePatientIdentifiersInFilenames,
                SourceStatus = ConstraintSourceStatusViewModel.From(
                    loadResult,
                    !string.IsNullOrWhiteSpace(
                        settings.ConstraintSource.RefDbJsonPath))
            };
        }

        public void ApplyTo(ClearPlanSettings settings)
        {
            settings.ConstraintSource.Mode = SourceMode;
            settings.ConstraintSource.TableAssignment = TableAssignment;
            settings.Paths.MlcGeometryProfilesJsonPath = MlcGeometryProfilesJsonPath ?? string.Empty;
            settings.Paths.DoseRateProfilesJsonPath = DoseRateProfilesJsonPath ?? string.Empty;
            settings.Paths.CollisionProfilesJsonPath = CollisionProfilesJsonPath ?? string.Empty;
            settings.Paths.SourceCollisionModelsJsonPath = SourceCollisionModelsJsonPath ?? string.Empty;
            settings.Paths.AriaUploadConfigJsonPath = AriaUploadConfigJsonPath ?? string.Empty;
            settings.Paths.DefaultReviewRulesJsonPath = DefaultReviewRulesJsonPath ?? string.Empty;
            settings.Paths.PlanCheckSelectionJsonPath = PlanCheckSelectionJsonPath ?? string.Empty;
            settings.Paths.CtCompatibilityJsonPath = CtCompatibilityJsonPath ?? string.Empty;
            settings.Paths.LocalPlanRulesJsonPath = LocalPlanRulesJsonPath ?? string.Empty;
            settings.Paths.PrescriptionSyntaxJsonPath = PrescriptionSyntaxJsonPath ?? string.Empty;
            settings.Paths.CouchShiftReference = ClearPlan.Core.Review.CouchShiftReference.Normalize(CouchShiftReference);
            settings.Paths.CouchShiftMarker = CouchShiftMarker;
            settings.Paths.FieldNamingRulesJsonPath = FieldNamingRulesJsonPath ?? string.Empty;
            settings.Paths.IsodoseDisplayJsonPath = IsodoseDisplayJsonPath ?? string.Empty;
            settings.Paths.ConfigurationDirectory = ConfigurationDirectory ?? "Configuration";
            settings.ConstraintSource.RefDbJsonPath =
                RefDbJsonPath ?? string.Empty;
            settings.ConstraintSource.ExcelWorkbookPath =
                ExcelWorkbookPath ?? string.Empty;
            settings.ConstraintSource.StructureAliasesJsonPath =
                StructureAliasesJsonPath ?? string.Empty;
            settings.ConstraintSource.IncludeInactiveTables =
                IncludeInactiveTables;
            settings.Paths.ConstraintTemplatesDirectory =
                ConstraintTemplatesDirectory ?? string.Empty;
            settings.Paths.DefaultConventionalTemplate =
                DefaultConventionalTemplate ?? string.Empty;
            settings.Paths.DefaultHypofractionatedTemplate =
                DefaultHypofractionatedTemplate ?? string.Empty;
            settings.Paths.DefaultPlanSumTemplate =
                DefaultPlanSumTemplate ?? string.Empty;
            settings.Paths.LogsDirectory = LogsDirectory ?? string.Empty;
            settings.Paths.ReportsDirectory = ReportsDirectory ?? string.Empty;
            settings.Paths.CsvExportDirectory = ExportsDirectory ?? string.Empty;
            settings.Paths.StateDirectory = StateDirectory ?? string.Empty;
            settings.Paths.UsageLogFile = UsageLogFile ?? string.Empty;
            settings.Paths.ActivityLogFile = ActivityLogFile ?? string.Empty;
            settings.Paths.VersionSeenUsersFile =
                VersionSeenUsersFile ?? string.Empty;
            settings.Paths.ChangeLogFile = ChangeLogFile ?? string.Empty;
            settings.Paths.FeedbackFile = FeedbackFile ?? string.Empty;
            settings.ClinicalPaths.PrescriptionSettingsPath =
                PrescriptionSettingsPath ?? string.Empty;
            settings.ClinicalPaths.PlanCheckResourcesPath =
                PlanCheckResourcesPath ?? string.Empty;
            settings.ReviewLog.Enabled = ReviewLogEnabled;
            settings.ReviewLog.LogMessages = ReviewLogMessages;
            settings.Paths.ReviewLogDirectory = ReviewLogDirectory ?? string.Empty;
            settings.Paths.ReviewLogKeyFile = ReviewLogKeyFile ?? string.Empty;
            settings.Privacy.LogPatientIdentifiers = LogPatientIdentifiers;
            settings.Privacy.LogUserIdentifiers = LogUserIdentifiers;
            settings.Privacy.UsePatientIdentifiersInFilenames =
                UsePatientIdentifiersInFilenames;
        }

        public void InitializeConfiguration(ClearPlanSettings settings, Action<string, string> activate)
        {
            _configurationSettings = settings;
            string root = settings.ResolvePath(string.IsNullOrWhiteSpace(ConfigurationDirectory) ? "Configuration" : ConfigurationDirectory);
            var entries = new[]
            {
                Entry("default-rules", "Abdeckung der Zielvolumen", "Zieltypen, DVH-Metriken und Verordnungsanteile. Deaktivierte oder entfernte Regeln werden nicht ersetzt.", ".json", () => DefaultReviewRulesJsonPath),
                Entry("isodose-display", "Isodosen", "Anzeige in Schnittbildern und Reports: Prozent der Plan-Gesamtverordnung, Farbe #RRGGBB und Aktivierung. Nur Darstellung, keine Änderung der Plandosis oder Goals. Änderungen und Rückkehr zu älteren Versionen werden protokolliert.", ".json", () => IsodoseDisplayJsonPath),
                Entry("plancheck-selection", "PlanCheck · Auswahl der Prüfungen", "Einbeziehen bestehender PlanCheck-Befunde in Review und Bericht. Die externe Berechnung läuft weiterhin; native Eclipse-Warnungen bleiben sichtbar. Nur Check-Codes und Aktivierung werden gespeichert.", ".json", () => PlanCheckSelectionJsonPath),
                Entry("ct-compatibility", "CT · freigegebene Kombinationen", "Exakte lokale Freigaben für Hersteller, Modell, Seriennummer und HU-Kalibrierung. Alle vier Werte und enabled sind Pflicht; keine Platzhalter. Nur Rand-Leerzeichen und Groß-/Kleinschreibung werden normalisiert. Leere, deaktivierte oder ungültige Freigaben ergeben kein Grün. Derzeit wird ausschließlich der vollständige Legacy-CT-Befund 19 neu bewertet; andere Checks bleiben unverändert. Änderungen und Wiederherstellungen werden versioniert; keine Änderung an CT, Kalibrierung oder Plan im TPS.", ".json", () => CtCompatibilityJsonPath),
                Entry("local-plan-rules", "Lokale Planregeln", "Termin auf anderem Gerät, Gating, Herzimplantat und Tischstruktur. Jede Regel wird einzeln eingeschaltet; Namen, Grenzen und Terminexport sind lokal. Fehlende Daten ergeben nie ein bestandenes Ergebnis.", ".json", () => LocalPlanRulesJsonPath),
                Entry("prescription-syntax", "Verschreibung · Schreibweise", "Wörter für Zielwert und zulässige Variation, eigene Namen für Messgrößen und fehlende Einheiten in Freitextgrenzen der ARIA-Verschreibung. Was die Regeln nicht eindeutig lesen, wird nur zitiert und nie bewertet.", ".json", () => PrescriptionSyntaxJsonPath),
                Entry("constraints", "Zieltabellen · Excel", "Excel mit einem Blatt je Zieltabelle. Im Kopf jedes Blatts steht, für welche Verschreibung, Fraktionszahl oder welches CT-Protokoll sie gilt. Über „Vorlage …“ speichern, ausfüllen und importieren. ClearPlan nennt unklare Zellen und übernimmt die Datei erst, wenn alles lesbar ist.", ".xlsx", () => ExcelWorkbookPath),
                Entry("aliases", "Strukturnamen & Aliase", "Explizite alternative Strukturnamen. Keine Umbenennung von Strukturen im Planungssystem.", ".json", () => StructureAliasesJsonPath),
                Entry("field-naming", "Feldnamen", "Nomenklatur, z. B. 120-30 T300 GUZ: Tisch vorletzter Bestandteil, Richtung letzter. Reihenfolge, Trennzeichen und Richtungstoken sind konfigurierbar. Nur Namensvorschau; keine Änderung an Bestrahlungsfeldern.", ".json", () => FieldNamingRulesJsonPath),
                Entry("mlc-profiles", "MLC-Geometrieprofile", "Exakte Modellnamen, Blattgrenzen und bestätigte Lagenzuordnung. Keine klinische Kommissionierung durch die Dateiprüfung.", ".json", () => MlcGeometryProfilesJsonPath),
                Entry("collision-profiles", "Kollision · Gerätehüllen", "Vermessene Kopf-/Bore-Hüllen mit exakter Geräte-ID, Revision und Kommissionierungsnachweis. Keine Geräteabmessungen aus MLC-Typen ableiten. Fehlende Profile bleiben nicht bewertbar; Versionen sind wiederherstellbar.", ".json", () => CollisionProfilesJsonPath),
                Entry("collision-source-models", "Kollision · Quellmodelle", "Analytische Quellmodelle und exakte lokale Gerätezuordnungen für ein Punkt-Screening. Herkunft und Messangaben werden dokumentiert; keine klinische Freigabe, keine kommissionierte Abstandsberechnung.", ".json", () => SourceCollisionModelsJsonPath),
                Entry("dose-rate-profiles", "Dosisrate · Schätzmodell", "PlanCheck-Schätzung mit expliziten Maschinenzuordnungen und angenommener Gantry-Geschwindigkeit. Keine gemessene Abgabe; Beschleunigung, MLC-/Blendenbewegung und Beam-Holds sind nicht modelliert. Versionen können geprüft und wiederhergestellt werden.", ".json", () => DoseRateProfilesJsonPath),
                Entry("aria-upload", "ARIA · Berichtversand", "Lokale HTTPS-Endpunkte, Dokumenttyp und Verweis auf externe Zugangsdaten. Keine Secrets im JSON. Jeder Upload wird bestätigt; kein Schreiben am Bestrahlungsplan.", ".json", () => AriaUploadConfigJsonPath),
                Entry("refdb", "RefDB · eigene Kopie", "Externe RefDB bleibt unverändert. Ein ausdrücklicher Import erzeugt eine getrennte Momentaufnahme; spätere RefDB-Aktualisierungen werden nicht automatisch übernommen.", ".json", () => RefDbJsonPath)
            };
            foreach (var entry in entries)
            {
                var captured = entry;
                var source = captured.SourcePath;
                captured.SourcePath = () =>
                {
                    string path = source();
                    return string.IsNullOrWhiteSpace(path) ? string.Empty : settings.ResolvePath(path);
                };
                captured.Validate = bytes => ConfigurationContentValidator.Validate(captured.Key, bytes, root);
            }
            var general = Entry(SettingsSnapshot.Key, "Allgemeine Einstellungen", "Ordner, Quelle der Ziele, Tischverschiebung, Protokolle und Datenschutz.", ".json", null);
            general.CurrentText = () => SettingsSnapshot.Write(ClearPlanSettings.Load());
            general.Validate = bytes => SettingsSnapshot.Read(ConfigurationWorkspaceViewModel.Decode(bytes), ClearPlanSettings.Load());
            var display = Entry(SettingsSnapshot.DisplayKey, "Anzeige · Standard für alle", "Bildausschnitt, BEV-Ebenen und Zielquellen, solange niemand eigene Werte gespeichert hat.", ".json", null);
            display.CurrentText = () => Newtonsoft.Json.JsonConvert.SerializeObject((DisplayPreferences.Store == null ? new DisplayPreferences() : DisplayPreferences.Store.LoadGlobalOrDefault()), Newtonsoft.Json.Formatting.Indented);
            display.Validate = bytes => { try { if (Newtonsoft.Json.JsonConvert.DeserializeObject<DisplayPreferences>(ConfigurationWorkspaceViewModel.Decode(bytes)) == null) throw new FormatException("Leere Datei."); }
                catch (Newtonsoft.Json.JsonException exception) { throw new FormatException("Kein gültiges JSON: " + exception.Message); } };
            general.Group = "Allgemein und Anzeige"; display.Group = general.Group;
            foreach (var entry in entries)
            {
                entry.Group = GroupOf(entry.Key); string example = ExampleFile(entry.Key);
                if (example != null) entry.Example = () => { string file = settings.ResolvePath(example); return File.Exists(file) ? File.ReadAllText(file) : "{}"; };
            }
            entries.Single(entry => entry.Key == "constraints").TemplateFile = () => settings.ResolvePath(Path.Combine("ConstraintTemplates", ReviewLanguage.Label("ClearPlan_Zieltabellen_Vorlage.xlsx", "ClearPlan_GoalTables_Template.xlsx")));
            entries.Single(entry => entry.Key == "ct-compatibility").Template = "{\"combinations\":[{\"id\":\"\",\"enabled\":true,\"manufacturer\":\"\",\"model\":\"\",\"serialNumber\":\"\",\"calibration\":\"\"}]}";
            Configuration = new ConfigurationWorkspaceViewModel(root, new[] { general, display }.Concat(entries).OrderBy(entry => Array.IndexOf(Groups, entry.Group)), (key, path) =>
            {
                if (activate != null) activate(key, path);
                var saved = ClearPlanSettings.Load();
                if (key == "default-rules") DefaultReviewRulesJsonPath = saved.Paths.DefaultReviewRulesJsonPath;
                else if (key == "isodose-display") IsodoseDisplayJsonPath = saved.Paths.IsodoseDisplayJsonPath;
                else if (key == "plancheck-selection") PlanCheckSelectionJsonPath = saved.Paths.PlanCheckSelectionJsonPath;
                else if (key == "ct-compatibility") CtCompatibilityJsonPath = saved.Paths.CtCompatibilityJsonPath;
                else if (key == "local-plan-rules") LocalPlanRulesJsonPath = saved.Paths.LocalPlanRulesJsonPath;
                else if (key == "prescription-syntax") PrescriptionSyntaxJsonPath = saved.Paths.PrescriptionSyntaxJsonPath;
                else if (key == "constraints") ExcelWorkbookPath = saved.ConstraintSource.ExcelWorkbookPath;
                else if (key == "aliases") StructureAliasesJsonPath = saved.ConstraintSource.StructureAliasesJsonPath;
                else if (key == "field-naming") FieldNamingRulesJsonPath = saved.Paths.FieldNamingRulesJsonPath;
                else if (key == "mlc-profiles") MlcGeometryProfilesJsonPath = saved.Paths.MlcGeometryProfilesJsonPath;
                else if (key == "collision-profiles") CollisionProfilesJsonPath = saved.Paths.CollisionProfilesJsonPath;
                else if (key == "collision-source-models") SourceCollisionModelsJsonPath = saved.Paths.SourceCollisionModelsJsonPath;
                else if (key == "dose-rate-profiles") DoseRateProfilesJsonPath = saved.Paths.DoseRateProfilesJsonPath;
                else if (key == "aria-upload") AriaUploadConfigJsonPath = saved.Paths.AriaUploadConfigJsonPath;
                else if (key == "refdb") RefDbJsonPath = saved.ConstraintSource.RefDbJsonPath;
                NotifyPropertyChanged(string.Empty);
            });
            NotifyPropertyChanged("Configuration");
        }

        private static readonly string[] Groups = { "Allgemein und Anzeige", "Ziele und Verschreibung", "Prüfungen", "Maschine und Kollision", "Anbindung" };

        private static string GroupOf(string key)
        {
            if (new[] { "default-rules", "prescription-syntax", "constraints", "aliases", "refdb" }.Contains(key)) return Groups[1];
            if (new[] { "plancheck-selection", "ct-compatibility", "local-plan-rules", "field-naming" }.Contains(key)) return Groups[2];
            return key == "aria-upload" ? Groups[4] : key == "isodose-display" ? Groups[0] : Groups[3];
        }

        private static string ExampleFile(string key)
        {
            switch (key)
            {
                case "default-rules": return "DefaultReviewRules.json"; case "isodose-display": return "IsodoseDisplay.json"; case "ct-compatibility": return "CtCompatibility.json";
                case "local-plan-rules": return "LocalPlanRules.json"; case "prescription-syntax": return "PrescriptionSyntax.json"; case "field-naming": return "FieldNamingRules.json";
                case "aria-upload": return "AriaUpload.WebService.example.json"; case "mlc-profiles": return @"MachineGeometry\MlcGeometryProfiles.example.json";
                case "collision-profiles": return @"MachineGeometry\CollisionProfiles.example.json"; case "collision-source-models": return @"MachineGeometry\SourceCollisionModels.example.json";
                case "dose-rate-profiles": return @"MachineGeometry\DoseRateProfiles.example.json"; default: return null;
            }
        }

        /// <summary>Points one area to its saved version; a version below the ClearPlan folder is stored as relative path, so that the folder can be copied.</summary>
        internal static void SetPath(ClearPlanSettings settings, string key, string path)
        {
            string folder = settings.BaseDirectory.TrimEnd('\\') + "\\";
            if (path.StartsWith(folder, StringComparison.OrdinalIgnoreCase)) path = path.Substring(folder.Length);
            if (key == "default-rules") settings.Paths.DefaultReviewRulesJsonPath = path;
            else if (key == "isodose-display") settings.Paths.IsodoseDisplayJsonPath = path;
            else if (key == "plancheck-selection") settings.Paths.PlanCheckSelectionJsonPath = path;
            else if (key == "ct-compatibility") settings.Paths.CtCompatibilityJsonPath = path;
            else if (key == "local-plan-rules") settings.Paths.LocalPlanRulesJsonPath = path;
            else if (key == "prescription-syntax") settings.Paths.PrescriptionSyntaxJsonPath = path;
            else if (key == "constraints") settings.ConstraintSource.ExcelWorkbookPath = path;
            else if (key == "aliases") settings.ConstraintSource.StructureAliasesJsonPath = path;
            else if (key == "field-naming") settings.Paths.FieldNamingRulesJsonPath = path;
            else if (key == "mlc-profiles") settings.Paths.MlcGeometryProfilesJsonPath = path;
            else if (key == "collision-profiles") settings.Paths.CollisionProfilesJsonPath = path;
            else if (key == "collision-source-models") settings.Paths.SourceCollisionModelsJsonPath = path;
            else if (key == "dose-rate-profiles") settings.Paths.DoseRateProfilesJsonPath = path;
            else if (key == "aria-upload") settings.Paths.AriaUploadConfigJsonPath = path;
            else if (key == "refdb") settings.ConstraintSource.RefDbJsonPath = path;
        }

        private static ConfigurationEntryViewModel Entry(string key, string title, string description,
            string extension, Func<string> sourcePath)
        {
            return new ConfigurationEntryViewModel { Key = key, Title = title, Description = description,
                Extension = extension, SourcePath = sourcePath };
        }
    }

    public sealed class PlanCheckSelectionRowViewModel : ViewModelBase
    {
        private bool _enabled;
        public string Code { get; set; }
        public string Description { get; set; }
        public int FindingCount { get; set; }
        public Action Changed { get; set; }
        public bool Enabled
        {
            get { return _enabled; }
            set { if (_enabled == value) return; _enabled = value; NotifyPropertyChanged("Enabled"); if (Changed != null) Changed(); }
        }
    }

    public sealed class StructureAliasRowViewModel
    {
        public string StructureId { get; set; }
        public string CanonicalName { get; set; }
        public string Aliases { get; set; }
        public string Laterality { get; set; }
        public string SideAliasesLeft { get; set; }
        public string SideAliasesRight { get; set; }

        public static StructureAliasRowViewModel From(StructureDefinition row)
        {
            return new StructureAliasRowViewModel
            {
                StructureId = row.StructureId, CanonicalName = row.CanonicalName, Laterality = row.Laterality,
                Aliases = Join(row.Aliases), SideAliasesLeft = Join(row.SideAliasesLeft), SideAliasesRight = Join(row.SideAliasesRight)
            };
        }

        public StructureDefinition ToDefinition()
        {
            return new StructureDefinition
            {
                StructureId = StructureId, CanonicalName = (CanonicalName ?? string.Empty).Trim(), Active = true,
                Laterality = (Laterality ?? string.Empty).Trim(), Aliases = Split(Aliases),
                SideAliasesLeft = Split(SideAliasesLeft), SideAliasesRight = Split(SideAliasesRight)
            };
        }

        private static string Join(IEnumerable<string> values) { return string.Join(" | ", values ?? Enumerable.Empty<string>()); }
        private static IList<string> Split(string value)
        {
            return (value ?? string.Empty).Split(new[] { '|', ';', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(item => item.Trim()).Where(item => item.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        }
    }
}
