using System;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using ClearPlan.Core.Configuration;
using ClearPlan.Core.Constraints;
using ClearPlan.Core.Review;
using System.Collections.Generic;
using ClearPlan.Core.Settings;
using ClearPlan.Helpers;
using Microsoft.Win32;
using Newtonsoft.Json;

namespace ClearPlan.Views
{
    public partial class SettingsView : UserControl
    {
        private SettingsViewModel _viewModel;
        private List<ReviewCheckRow> _checkSelectionRows = new List<ReviewCheckRow>();

        public SettingsView()
        {
            InitializeComponent();
            Overview.FormFor = FormFor; Overview.OpenElsewhere = OpenElsewhere;
            ReloadView();
            RefreshDisplayPreferencesSummary();
            var rows = new System.Windows.Data.CollectionViewSource { Source = colors.Rows }; rows.GroupDescriptions.Add(new System.Windows.Data.PropertyGroupDescription("Group"));
            ColorsTab.DataContext = colors; ColorRows.ItemsSource = rows.View;
            // The example field is only calculated when the page is opened.
            SettingsTabs.SelectionChanged += (sender, e) => { if (ReferenceEquals(e.OriginalSource, SettingsTabs) && ColorsTab.IsSelected && colors.Preview == null) { var ignored = colors.ShowPreviewAsync(); } };
        }

        private readonly ClearPlan.Presentation.ViewModels.ImageColorsViewModel colors = new ClearPlan.Presentation.ViewModels.ImageColorsViewModel();

        private void ChooseColorClicked(object sender, RoutedEventArgs e)
        {
            var row = ((FrameworkElement)sender).DataContext as ClearPlan.Presentation.ViewModels.ImageColorRow; if (row == null) return;
            using (var dialog = new System.Windows.Forms.ColorDialog { FullOpen = true, Color = System.Drawing.ColorTranslator.FromHtml(ImageColors.Hex(row.Key)) })
                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK) row.Hex = System.Drawing.ColorTranslator.ToHtml(System.Drawing.Color.FromArgb(dialog.Color.ToArgb()));
        }

        private void ChangeBevLayers(object sender, RoutedEventArgs e)
        {
            DisplayPreferences.Update(p => p.BevMode = DisplayPreferences.Layers(
                ShowDrrPreference.IsChecked == true, ShowPtvPreference.IsChecked == true));
            RefreshDisplayPreferencesSummary();
        }

        private void ChangeDvhSelection(object sender, RoutedEventArgs e)
        {
            DisplayPreferences.Update(p =>
            {
                p.DvhAllOrgans = DvhAllOrgansBox.IsChecked == true; p.DvhAllPtv = DvhAllPtvBox.IsChecked == true; p.DvhAllCtv = DvhAllCtvBox.IsChecked == true;
                p.DvhAllGtv = DvhAllGtvBox.IsChecked == true; p.DvhEclipseSelection = DvhEclipseBox.IsChecked == true;
            });
            RefreshDisplayPreferencesSummary();
        }

        private void ChangeImageFrames(object sender, RoutedEventArgs e)
        {
            double isodose = Number(ZoomIsodoseBox.Text), margin = Number(ZoomMarginBox.Text), aperture = Number(ApertureMarginBox.Text);
            // An unreadable entry keeps the previous value; the display preferences limit the range.
            DisplayPreferences.Update(p =>
            {
                if (!double.IsNaN(isodose)) p.ZoomIsodosePercent = isodose;
                if (!double.IsNaN(margin)) p.ZoomMarginMillimeters = margin * 10;
                if (!double.IsNaN(aperture)) p.ApertureMarginMillimeters = aperture * 10;
            });
            RefreshDisplayPreferencesSummary();
        }

        private static double Number(string text)
        {
            double value;
            return double.TryParse((text ?? "").Trim().Replace(',', '.'), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out value) ? value : double.NaN;
        }

        private void RefreshDisplayPreferencesSummary()
        {
            if (ColorsTab.DataContext != null) colors.Reload();
            var store = ClearPlan.Core.Settings.DisplayPreferences.Store;
            var current = ClearPlan.Core.Settings.DisplayPreferences.Current;
            ShowDrrPreference.IsChecked = current.BevMode == "drr" || current.BevMode == "drr+ptv";
            ShowPtvPreference.IsChecked = current.BevMode == "ptv" || current.BevMode == "drr+ptv";
            DvhAllOrgansBox.IsChecked = current.DvhAllOrgans; DvhAllPtvBox.IsChecked = current.DvhAllPtv; DvhAllCtvBox.IsChecked = current.DvhAllCtv;
            DvhAllGtvBox.IsChecked = current.DvhAllGtv; DvhEclipseBox.IsChecked = current.DvhEclipseSelection;
            ZoomIsodoseBox.Text = current.ZoomIsodosePercent.ToString("0.#", System.Globalization.CultureInfo.InvariantCulture);
            ZoomMarginBox.Text = (current.ZoomMarginMillimeters / 10).ToString("0.#", System.Globalization.CultureInfo.InvariantCulture);
            ApertureMarginBox.Text = (current.ApertureMarginMillimeters / 10).ToString("0.#", System.Globalization.CultureInfo.InvariantCulture);
            string mode = current.BevMode == "drr+ptv" ? "DRR + PTV + MLC" : current.BevMode == "ptv" ? "PTV + MLC" : current.BevMode == "mlc" ? ClearPlan.Core.Localization.ReviewLanguage.Label("Nur MLC", "MLC only") : "DRR + MLC";
            string values = string.Format(System.Globalization.CultureInfo.InvariantCulture,
                ClearPlan.Core.Localization.ReviewLanguage.Label("Aktuell: Zoom auf {0:0.#} %-Isodose + {1:0} mm · Feldbilder: MLC-Öffnung + {4:0} mm · BEV {2} · Kollision: MLC {3}.",
                    "Now: zoom to the {0:0.#}% isodose + {1:0} mm · field pictures: MLC opening + {4:0} mm · BEV {2} · collision: MLC {3}."), current.ZoomIsodosePercent, current.ZoomMarginMillimeters, mode,
                current.CollisionFollowMlc ? ClearPlan.Core.Localization.ReviewLanguage.Label("mitführen", "moving") : ClearPlan.Core.Localization.ReviewLanguage.Label("fest", "fixed"), current.ApertureMarginMillimeters);
            if (store == null)
            {
                DisplayPreferencesSummary.Text = values + ClearPlan.Core.Localization.ReviewLanguage.Label(" Kein Speicherort konfiguriert.", " No storage place configured.");
                ResetUserDisplayButton.IsEnabled = false;
                return;
            }
            DisplayPreferencesSummary.Text = values + (store.HasUserPreferences
                ? ClearPlan.Core.Localization.ReviewLanguage.Label(" Quelle: persönliche Einstellung (", " Source: personal setting (") + store.UserPath + ")."
                : ClearPlan.Core.Localization.ReviewLanguage.Label(" Quelle: globaler Standard (", " Source: global default (") + store.GlobalPath + ").");
            ResetUserDisplayButton.IsEnabled = store.HasUserPreferences;
        }

        private void ResetUserDisplayClicked(object sender, RoutedEventArgs e)
        {
            var store = ClearPlan.Core.Settings.DisplayPreferences.Store;
            if (store == null) return;
            try
            {
                store.ResetUser();
                ClearPlan.Core.Settings.DisplayPreferences.Current = store.Load();
            }
            catch (Exception) { MessageBox.Show(ClearPlan.Core.Localization.ReviewLanguage.Display("Persönliche Anzeige-Einstellungen konnten nicht gelöscht werden."), "ClearPlan", MessageBoxButton.OK, MessageBoxImage.Warning); }
            RefreshDisplayPreferencesSummary();
        }

        private void SaveUserDisplayClicked(object sender, RoutedEventArgs e)
        {
            ClearPlan.Presentation.ViewModels.DisplayPreferenceActions.SaveForUser();
            RefreshDisplayPreferencesSummary();
        }

        private void SaveGlobalDisplayClicked(object sender, RoutedEventArgs e)
        {
            var store = ClearPlan.Core.Settings.DisplayPreferences.Store;
            if (store == null) return;
            if (MessageBox.Show(ClearPlan.Core.Localization.ReviewLanguage.Display("Die aktuelle Anzeige wird globaler Standard für alle Benutzer ohne eigene Einstellung. Fortfahren?"), "ClearPlan",
                MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK) return;
            try
            {
                string before = JsonConvert.SerializeObject(store.LoadGlobalOrDefault(), Formatting.Indented);
                store.SaveGlobal(DisplayPreferences.Current);
                RecordHistory(SettingsSnapshot.DisplayKey, before, JsonConvert.SerializeObject(store.LoadGlobalOrDefault(), Formatting.Indented));
            }
            catch (Exception) { MessageBox.Show(ClearPlan.Core.Localization.ReviewLanguage.Display("Globaler Standard konnte nicht gespeichert werden. Schreibrecht im ClearPlan-Ordner prüfen."), "ClearPlan", MessageBoxButton.OK, MessageBoxImage.Warning); }
            RefreshDisplayPreferencesSummary();
        }

        public event EventHandler SettingsChanged;

        public void InitializeCheckSelection(IEnumerable<ReviewCheckRow> rows)
        {
            _checkSelectionRows = (rows ?? Enumerable.Empty<ReviewCheckRow>()).ToList();
            if (_viewModel != null && !_viewModel.PlanCheckSelectionDirty)
                _viewModel.InitializeCheckSelection(_checkSelectionRows);
        }

        private void LoadCheckSelectionClicked(object sender, RoutedEventArgs e)
        {
            _viewModel.InitializeCheckSelection(_checkSelectionRows);
        }

        // The three areas with a form of their own; the form is shown in the edit window and returns here afterwards.
        private ConfigurationForm FormFor(string key)
        {
            if (key == "aliases")
            {
                AliasStatusText.Text = string.Empty;
                return Form(AliasForm, () => ValidateAliasRows() ? StructureAliasConfiguration.Serialize(_viewModel.GetAliases()) : null, () => _viewModel.SetAliases(ActiveAliases()));
            }
            if (key == "prescription-syntax")
                return Form(SyntaxForm, () => _viewModel.PrescriptionSyntaxEditor.ToJson(), () => _viewModel.LoadPrescriptionSyntax(ClearPlanSettings.Load()));
            if (key == "plancheck-selection")
                return Form(SelectionForm, () =>
                {
                    CheckSelectionGrid.CommitEdit(DataGridEditingUnit.Cell, true); CheckSelectionGrid.CommitEdit(DataGridEditingUnit.Row, true);
                    return _viewModel.CheckSelectionJson();
                }, () => _viewModel.InitializeCheckSelection(_checkSelectionRows));
            return null;
        }

        private ConfigurationForm Form(Grid form, Func<string> toJson, Action reset)
        {
            Forms.Children.Remove(form); form.DataContext = _viewModel;
            return new ConfigurationForm { Content = form, ToJson = toJson, Closed = () => { Forms.Children.Add(form); form.ClearValue(DataContextProperty); reset(); } };
        }

        private static IEnumerable<StructureDefinition> ActiveAliases()
        { var catalog = ClearPlanSettings.Load().LoadConstraintCatalog().Catalog; return catalog == null ? null : catalog.Structures; }

        private bool OpenElsewhere(string key)
        {
            if (key != SettingsSnapshot.Key && key != SettingsSnapshot.DisplayKey) return false;
            SettingsTabs.SelectedIndex = key == SettingsSnapshot.Key ? 1 : 2; return true;
        }

        /// <summary>Writes one saved area to the settings in use. Other entries on this page that are not saved yet stay untouched.</summary>
        private void Activate(string key, string path)
        {
            if (key == SettingsSnapshot.DisplayKey)
            {
                DisplayPreferences.Store.SaveGlobal(JsonConvert.DeserializeObject<DisplayPreferences>(File.ReadAllText(path)));
                DisplayPreferences.Current = DisplayPreferences.Store.Load(); RefreshDisplayPreferencesSummary(); return;
            }
            ClearPlanSettings draft;
            if (key == SettingsSnapshot.Key) draft = SettingsSnapshot.Read(File.ReadAllText(path), ClearPlanSettings.Load());
            else { draft = Copy(ClearPlanSettings.Load()); SettingsViewModel.SetPath(draft, key, path); }
            draft.Save();
            Dispatcher.BeginInvoke(new Action(() => { if (key == SettingsSnapshot.Key) ReloadView(); if (SettingsChanged != null) SettingsChanged(this, EventArgs.Empty); }));
        }

        private void RecordHistory(string key, string before, string after)
        {
            try { if (_viewModel.Configuration != null) _viewModel.Configuration.Record(key, before, after, null); }
            catch (Exception exception) { ActionStatusText.Text += ClearPlan.Core.Localization.ReviewLanguage.Display(" Verlauf nicht geschrieben: " + exception.Message); }
            Overview.Reload(null);
        }

        private void DefaultPrescriptionSyntaxClicked(object sender, RoutedEventArgs e)
        {
            _viewModel.ShowPrescriptionSyntaxDefaults();
            PrescriptionSyntaxStatusText.Text = string.Empty;
        }

        private void ImportAliasesClicked(object sender, RoutedEventArgs e)
        {
            string path = BrowseFile("Strukturzuordnungen importieren", "Alias-/RefDB-JSON oder Constraint-Excel (*.json);*.xlsx)|*.json;*.xlsx");
            if (path == null) return;
            try
            {
                _viewModel.SetAliases(StructureAliasConfiguration.Import(path));
                AliasStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Importiert, noch nicht gespeichert. Zuordnungen prüfen, dann speichern.");
            }
            catch (Exception exception) { AliasStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Import nicht möglich: " + exception.Message); }
        }

        private void LoadSourceAliasesClicked(object sender, RoutedEventArgs e)
        {
            ClearPlanSettings source = CreateDraft();
            source.ConstraintSource.StructureAliasesJsonPath = string.Empty;
            ConstraintCatalogLoadResult catalog = source.LoadConstraintCatalog();
            if (!catalog.IsUsable)
            {
                AliasStatusText.Text = string.Join(Environment.NewLine, catalog.Errors);
                return;
            }
            _viewModel.SetAliases(catalog.Catalog.Structures);
            AliasStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Strukturzuordnungen aus der gewählten Quelle übernommen. Änderungen sind noch nicht gespeichert.");
        }

        private void AddAliasClicked(object sender, RoutedEventArgs e)
        {
            var row = new StructureAliasRowViewModel();
            _viewModel.StructureAliases.Add(row);
            AliasesGrid.SelectedItem = row;
            AliasesGrid.ScrollIntoView(row);
        }

        private void RemoveAliasClicked(object sender, RoutedEventArgs e)
        {
            foreach (StructureAliasRowViewModel row in AliasesGrid.SelectedItems.Cast<StructureAliasRowViewModel>().ToList())
                _viewModel.StructureAliases.Remove(row);
            AliasStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Auswahl aus dem Entwurf entfernt. Nicht aufgeführte Strukturen behalten die Zuordnung der Quelle.");
        }

        private void AliasRowEditEnding(object sender, DataGridRowEditEndingEventArgs e)
        {
            if (e.EditAction == DataGridEditAction.Commit)
            {
                AliasStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Aliasänderungen noch nicht gespeichert.");
            }
        }

        private void ValidateAliasesClicked(object sender, RoutedEventArgs e) { ValidateAliasRows(); }

        private bool ValidateAliasRows()
        {
            AliasesGrid.CommitEdit(DataGridEditingUnit.Cell, true);
            AliasesGrid.CommitEdit(DataGridEditingUnit.Row, true);
            var errors = StructureAliasConfiguration.Validate(_viewModel.GetAliases());
            if (errors.Count > 0)
            {
                AliasStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Nicht gültig:" + Environment.NewLine + string.Join(Environment.NewLine, errors));
                return false;
            }
            try
            {
                ClearPlanSettings source = CreateDraft();
                source.ConstraintSource.StructureAliasesJsonPath = string.Empty;
                ConstraintCatalogLoadResult catalog = source.LoadConstraintCatalog();
                if (!catalog.IsUsable)
                {
                    AliasStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Abgleich mit der Constraint-Quelle nicht möglich: " + string.Join(" ", catalog.Errors));
                    return false;
                }
                StructureAliasConfiguration.Merge(catalog.Catalog.Structures, _viewModel.GetAliases());
                AliasStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Keine mehrdeutigen Zuordnungen. TG-263-Schreibweise und anatomische Gleichwertigkeit müssen fachlich geprüft werden.");
                return true;
            }
            catch (Exception exception) { AliasStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Nicht gültig: " + exception.Message); return false; }
        }

        private void BrowseRefDbClicked(object sender, RoutedEventArgs e)
        {
            string path = BrowseFile(
                "RefDB JSON auswählen",
                "JSON-Datei (*.json)|*.json|Alle Dateien (*.*)|*.*");
            if (!string.IsNullOrWhiteSpace(path))
            {
                _viewModel.RefDbJsonPath = path;
                RefreshBindings();
            }
        }

        private void BrowseExcelClicked(object sender, RoutedEventArgs e)
        {
            string path = BrowseFile(
                "Constraint-Arbeitsmappe auswählen",
                "Excel-Arbeitsmappe (*.xlsx)|*.xlsx|Alle Dateien (*.*)|*.*");
            if (!string.IsNullOrWhiteSpace(path))
            {
                _viewModel.ExcelWorkbookPath = path;
                RefreshBindings();
            }
        }

        private void ValidateClicked(object sender, RoutedEventArgs e)
        {
            ClearPlanSettings draft = CreateDraft();
            SettingsValidationResult settingsResult =
                SettingsValidator.Validate(draft, draft.BaseDirectory);
            if (!settingsResult.IsValid)
            {
                ActionStatusText.Text = string.Join(
                    Environment.NewLine,
                    settingsResult.Errors);
                return;
            }

            ConstraintCatalogLoadResult catalogResult =
                draft.LoadConstraintCatalog();
            _viewModel.SourceStatus = ConstraintSourceStatusViewModel.From(
                catalogResult,
                !string.IsNullOrWhiteSpace(
                    draft.ConstraintSource.RefDbJsonPath));
            RefreshBindings();
            ActionStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display(catalogResult.IsUsable
                ? "Quelle erfolgreich geprüft."
                : string.Join(Environment.NewLine, catalogResult.Errors));
        }

        private void SaveClicked(object sender, RoutedEventArgs e)
        {
            ClearPlanSettings draft = CreateDraft();
            SettingsValidationResult validation =
                SettingsValidator.Validate(draft, draft.BaseDirectory);
            if (!validation.IsValid)
            {
                ActionStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Nicht gespeichert:" +
                                        Environment.NewLine +
                                        string.Join(
                                            Environment.NewLine,
                                            validation.Errors));
                return;
            }

            ConstraintCatalogLoadResult catalogResult =
                draft.LoadConstraintCatalog();
            if (!catalogResult.IsUsable)
            {
                ActionStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Nicht gespeichert:" +
                                        Environment.NewLine +
                                        string.Join(
                                            Environment.NewLine,
                                            catalogResult.Errors));
                return;
            }

            string before = SettingsSnapshot.Write(ClearPlanSettings.Load());
            try
            {
                new ConfigurationHistoryStore(draft.ResolvePath(string.IsNullOrWhiteSpace(draft.Paths.ConfigurationDirectory)
                    ? "Configuration" : draft.Paths.ConfigurationDirectory));
                draft.Save();
            }
            catch (Exception exception)
            {
                ActionStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Einstellungen nicht gespeichert: " + exception.Message);
                return;
            }
            ReloadView();
            ActionStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Einstellungen gespeichert und Quelle neu geladen.");
            RecordHistory(SettingsSnapshot.Key, before, SettingsSnapshot.Write(ClearPlanSettings.Load()));
            EventHandler handler = SettingsChanged;
            if (handler != null)
            {
                handler(this, EventArgs.Empty);
            }
        }

        private void ReloadClicked(object sender, RoutedEventArgs e)
        {
            ClearPlanSettings.Reload();
            ReloadView();
            ActionStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Einstellungen von Datenträger neu geladen.");
        }

        private void ReloadView()
        {
            ClearPlanSettings settings = ClearPlanSettings.Reload();
            _viewModel = SettingsViewModel.From(
                settings,
                settings.LoadConstraintCatalog());
            try { _viewModel.InitializeConfiguration(settings, Activate); }
            catch (Exception exception)
            {
                ActionStatusText.Text = ClearPlan.Core.Localization.ReviewLanguage.Display("Versionsablage nicht zugänglich: " + exception.Message + " Ordner unter Allgemein korrigieren.");
                SettingsTabs.SelectedIndex = 1;
            }
            var catalog = settings.LoadConstraintCatalog().Catalog;
            _viewModel.SetAliases(catalog == null ? null : catalog.Structures);
            _viewModel.InitializeCheckSelection(_checkSelectionRows);
            _viewModel.LoadPrescriptionSyntax(settings);
            DataContext = _viewModel;
        }

        private ClearPlanSettings CreateDraft()
        {
            ClearPlanSettings draft = Copy(ClearPlanSettings.Load());
            _viewModel.ApplyTo(draft);
            return draft;
        }

        private static ClearPlanSettings Copy(ClearPlanSettings settings)
        { return JsonConvert.DeserializeObject<ClearPlanSettings>(JsonConvert.SerializeObject(settings)) ?? new ClearPlanSettings(); }

        private void RefreshBindings()
        {
            DataContext = null;
            DataContext = _viewModel;
        }

        private void OpenReviewLogClicked(object sender, RoutedEventArgs e)
        {
            string path = string.Empty;
            try
            {
                path = ClearPlanSettings.Load().ResolvePath(_viewModel.ReviewLogDirectory);
                if (Directory.Exists(path))
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
                    return;
                }
                ReviewLogLocationText.Text = ClearPlan.Core.Localization.ReviewLanguage.Text("Ordner noch nicht vorhanden); er entsteht beim ersten Eintrag: ") + path;
            }
            catch (Exception exception) { ReviewLogLocationText.Text = ClearPlan.Core.Localization.ReviewLanguage.Text("Ordner nicht zugänglich: ") + path + " (" + exception.GetType().Name + ")"; }
        }

        private void SettingsTabChanged(object sender, SelectionChangedEventArgs e)
        {
            if (e.OriginalSource != SettingsTabs || SaveBar == null) return;
            // Each area of the overview saves itself; only the general page needs the bar below.
            SaveBar.Visibility = SettingsTabs.SelectedIndex == 1 ? Visibility.Visible : Visibility.Collapsed;
        }

        private static string BrowseFile(string title, string filter)
        {
            var dialog = new OpenFileDialog
            {
                Title = title,
                Filter = filter,
                CheckFileExists = true,
                Multiselect = false
            };
            return dialog.ShowDialog() == true ? dialog.FileName : null;
        }
    }
}
