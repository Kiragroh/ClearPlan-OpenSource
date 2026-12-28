using System;
using System.Linq;
using System.Windows;
using ClearPlan.Core.Configuration;
using ClearPlan.Core.Localization;
using Newtonsoft.Json;

namespace ClearPlan.Views
{
    /// <summary>Edits one area. Saving validates, adds a version and activates it; closing without saving changes nothing.</summary>
    public partial class ConfigurationEditWindow : Window
    {
        private readonly ConfigurationWorkspaceViewModel model;
        private readonly ConfigurationForm custom;
        private readonly string template;
        private JsonForm form;

        public ConfigurationEditWindow(ConfigurationWorkspaceViewModel model, ConfigurationForm custom)
        {
            InitializeComponent();
            this.model = model; this.custom = custom; template = model.SelectedEntry.Template;
            Title = "ClearPlan · " + ReviewLanguage.Text(model.SelectedEntry.Title);
            TitleText.Text = ReviewLanguage.Text(model.SelectedEntry.Title); DescriptionText.Text = ReviewLanguage.Text(model.SelectedEntry.Description);
            if (custom != null)
            {
                RawToggle.Visibility = FormHost.Visibility = Visibility.Collapsed; CustomHost.Visibility = Visibility.Visible; CustomHost.Content = custom.Content;
                Closed += (sender, args) => { CustomHost.Content = null; if (custom.Closed != null) custom.Closed(); };
                return;
            }
            string text = model.StartText();
            try { Show(JsonForm.Parse(text, template)); }
            // A file that is not valid JSON can still be repaired as text.
            catch (JsonException exception) { ShowRaw(text); RawToggle.IsChecked = true; StatusText.Text = exception.Message; }
        }

        private bool IsRaw { get { return RawBox.Visibility == Visibility.Visible; } }
        private void Show(JsonForm next) { form = next; FormItems.ItemsSource = new[] { form.Root }; RawBox.Visibility = Visibility.Collapsed; FormHost.Visibility = Visibility.Visible; }
        private void ShowRaw(string text) { RawBox.Text = text; FormHost.Visibility = Visibility.Collapsed; RawBox.Visibility = Visibility.Visible; }

        private void RawToggled(object sender, RoutedEventArgs e)
        {
            StatusText.Text = string.Empty;
            try { if (IsRaw) Show(JsonForm.Parse(RawBox.Text, template)); else ShowRaw(form.ToJson(true)); }
            catch (Exception exception) when (exception is JsonException || exception is FormatException) { StatusText.Text = exception.Message; }
            RawToggle.IsChecked = IsRaw;
        }

        private void AddClicked(object sender, RoutedEventArgs e) { ((JsonFormNode)((FrameworkElement)sender).DataContext).Add(); }
        private void RemoveClicked(object sender, RoutedEventArgs e) { ((JsonFormNode)((FrameworkElement)sender).DataContext).Remove(); }

        private void SaveClicked(object sender, RoutedEventArgs e)
        {
            string json;
            try { json = custom != null ? custom.ToJson() : IsRaw ? RawBox.Text : form.ToJson(true); }
            catch (Exception exception) when (exception is FormatException || exception is InvalidOperationException) { StatusText.Text = ReviewLanguage.Display(exception.Message); return; }
            if (json == null) return;
            if (model.SaveText(json, NoteBox.Text)) DialogResult = true; else StatusText.Text = ReviewLanguage.Display(model.StatusMessage);
        }
    }
}
