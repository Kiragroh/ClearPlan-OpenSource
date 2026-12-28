using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using ClearPlan.Core.Localization;
using Microsoft.Win32;

namespace ClearPlan.Views
{
    /// <summary>All areas of the settings as cards. File locations stay in the background; every save adds a version.</summary>
    public partial class ConfigurationOverviewView : UserControl
    {
        private ConfigurationWorkspaceViewModel Model { get { return DataContext as ConfigurationWorkspaceViewModel; } }

        /// <summary>Own form for an area; null uses the general form built from the file.</summary>
        public Func<string, ConfigurationForm> FormFor { get; set; }
        /// <summary>Areas that are edited on another tab; returns true when handled.</summary>
        public Func<string, bool> OpenElsewhere { get; set; }

        public ConfigurationOverviewView() { InitializeComponent(); DataContextChanged += (sender, args) => Reload(null); }

        public void Reload(string message)
        {
            StatusText.Text = ReviewLanguage.Display(message ?? string.Empty);
            if (Model == null) { CardList.ItemsSource = null; return; }
            var view = new ListCollectionView(new System.Collections.Generic.List<ConfigurationCardViewModel>(Model.Cards));
            view.GroupDescriptions.Add(new PropertyGroupDescription("Group")); CardList.ItemsSource = view;
        }

        private bool Select(object sender)
        {
            var card = ((FrameworkElement)sender).DataContext as ConfigurationCardViewModel;
            if (card == null || Model == null) return false;
            Model.Select(card.Entry); return true;
        }

        private void EditClicked(object sender, RoutedEventArgs e)
        {
            if (!Select(sender) || OpenElsewhere != null && OpenElsewhere(Model.SelectedEntry.Key)) return;
            if (Model.IsExcel) { EditExcel(); return; }
            ConfigurationEditWindow window;
            try { window = new ConfigurationEditWindow(Model, FormFor == null ? null : FormFor(Model.SelectedEntry.Key)) { Owner = Window.GetWindow(this) }; }
            catch (Exception exception) { Reload("Bereich nicht lesbar: " + exception.Message); return; }
            Reload(window.ShowDialog() == true ? Model.StatusMessage : null);
        }

        private void EditExcel()
        {
            string path = Model.PrepareExcelDraft();
            if (path == null) { Reload(Model.StatusMessage); return; }
            try { Process.Start(new ProcessStartInfo { FileName = path, UseShellExecute = true }); }
            catch (Win32Exception) { Reload("Excel konnte nicht geöffnet werden."); Model.CancelEdit(); return; }
            bool take = MessageBox.Show(Window.GetWindow(this), ReviewLanguage.Label("Eine Kopie ist in Excel geöffnet. Dort ändern, speichern und schließen. Danach hier mit OK übernehmen.",
                "A copy is open in Excel. Edit, save and close it there. Then confirm here with OK."), "ClearPlan", MessageBoxButton.OKCancel) == MessageBoxResult.OK;
            if (take) Model.AcceptExcelDraft(); else Model.CancelEdit();
            Reload(take ? Model.StatusMessage : null);
        }

        private string Filter { get { return Model.IsExcel ? "Excel (*.xlsx)|*.xlsx" : "JSON (*.json)|*.json"; } }

        private void ImportClicked(object sender, RoutedEventArgs e)
        {
            if (!Select(sender)) return;
            var dialog = new OpenFileDialog { Title = ReviewLanguage.Text(Model.SelectedEntry.Title), Filter = Filter, CheckFileExists = true };
            if (dialog.ShowDialog() != true) return;
            Model.ImportFile(dialog.FileName); Reload(Model.StatusMessage);
        }

        private void TemplateClicked(object sender, RoutedEventArgs e)
        {
            if (!Select(sender)) return;
            var dialog = new SaveFileDialog { Title = ReviewLanguage.Text(Model.SelectedEntry.Title), Filter = Filter, FileName = System.IO.Path.GetFileName(Model.SelectedEntry.TemplateFile()) };
            if (dialog.ShowDialog() != true) return;
            Model.SaveTemplate(dialog.FileName); Reload(Model.StatusMessage);
        }

        private void ExportClicked(object sender, RoutedEventArgs e)
        {
            if (!Select(sender)) return;
            var dialog = new SaveFileDialog { Title = ReviewLanguage.Text(Model.SelectedEntry.Title), Filter = Filter, FileName = "ClearPlan_" + Model.SelectedEntry.Key + Model.SelectedEntry.Extension };
            if (dialog.ShowDialog() != true) return;
            Model.Export(dialog.FileName); Reload(Model.StatusMessage);
        }

        private void HistoryClicked(object sender, RoutedEventArgs e)
        {
            if (!Select(sender)) return;
            Reload(new ConfigurationHistoryWindow(Model) { Owner = Window.GetWindow(this) }.ShowDialog() == true ? Model.StatusMessage : null);
        }
    }

    /// <summary>A form of its own inside the edit window.</summary>
    public sealed class ConfigurationForm
    {
        public FrameworkElement Content { get; set; }
        /// <summary>Returns the JSON to save; throws FormatException for invalid entries.</summary>
        public Func<string> ToJson { get; set; }
        public Action Closed { get; set; }
    }
}
