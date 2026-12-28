using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using ClearPlan.Core.Configuration;
using ClearPlan.Core.Localization;

namespace ClearPlan.Views
{
    /// <summary>Versions of one area with their content; an earlier state can be brought back as a new version.</summary>
    public partial class ConfigurationHistoryWindow : Window
    {
        private readonly ConfigurationWorkspaceViewModel model;

        public ConfigurationHistoryWindow(ConfigurationWorkspaceViewModel model)
        {
            InitializeComponent();
            this.model = model; Title = "ClearPlan · " + ReviewLanguage.Label("Verlauf", "History");
            TitleText.Text = ReviewLanguage.Label("Verlauf: ", "History: ") + ReviewLanguage.Text(model.SelectedEntry.Title);
            VersionGrid.ItemsSource = model.Versions.Select(revision => new { revision.RevisionNumber, Time = revision.CreatedUtc.ToLocalTime().ToString("dd.MM.yyyy HH:mm"), revision.Actor,
                Note = ReviewLanguage.Text(revision.ChangeReason) + (revision.SourceRevision.HasValue ? ReviewLanguage.Label(" (aus Version ", " (from version ") + revision.SourceRevision + ")" : string.Empty), Revision = revision }).ToList();
            VersionGrid.SelectedIndex = 0;
        }

        private void VersionChanged(object sender, SelectionChangedEventArgs e)
        {
            dynamic row = VersionGrid.SelectedItem; if (row == null) return;
            model.SelectedVersion = (ConfigurationRevision)row.Revision;
            RestoreButton.IsEnabled = VersionGrid.SelectedIndex > 0;
            try { ContentBox.Text = model.IsJson ? model.SelectedVersionText() : ReviewLanguage.Label("Excel-Datei, keine Vorschau.", "Excel file, no preview."); }
            catch (Exception exception) { ContentBox.Text = exception.Message; RestoreButton.IsEnabled = false; }
        }

        private void RestoreClicked(object sender, RoutedEventArgs e)
        { if (model.RestoreSelected()) DialogResult = true; else StatusText.Text = ReviewLanguage.Display(model.StatusMessage); }
    }
}
