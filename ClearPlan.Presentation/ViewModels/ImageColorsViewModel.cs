using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Settings;
using ClearPlan.Core.Simulation;
using ClearPlan.Rendering;

namespace ClearPlan.Presentation.ViewModels
{
    /// <summary>One color of the settings page. A readable value takes effect at once, saving is a separate step.</summary>
    public sealed class ImageColorRow : INotifyPropertyChanged
    {
        private string text; private readonly Action changed; private readonly ImageColorElement element;
        internal ImageColorRow(ImageColorElement element, Action changed)
        { this.element = element; this.changed = changed; text = ImageColors.Hex(element.Key); ResetCommand = new RelayCommand(parameter => Hex = element.Standard); }

        public event PropertyChangedEventHandler PropertyChanged;
        public string Key { get { return element.Key; } }
        public string Name { get { return element.Name; } }
        public string Group { get { return element.Group; } }
        public ICommand ResetCommand { get; private set; }
        public bool HasError { get { return ImageColors.Clean(text) == null; } }
        public bool IsChanged { get { return ImageColors.Hex(Key) != element.Standard; } }
        public Brush Swatch { get { return (Brush)new BrushConverter().ConvertFromInvariantString(ImageColors.Hex(Key)); } }

        public string Hex
        {
            get { return text; }
            set
            {
                string color = ImageColors.Clean(value); text = color ?? value;
                if (color != null && color != ImageColors.Hex(Key)) { DisplayPreferences.Update(preferences => preferences.ImageColors[Key] = color); changed(); }
                Raise();
            }
        }

        internal void Reload() { text = ImageColors.Hex(Key); Raise(); }
        private void Raise() { var handler = PropertyChanged; if (handler != null) foreach (string name in new[] { "Hex", "Swatch", "HasError", "IsChanged" }) handler(this, new PropertyChangedEventArgs(name)); }
    }

    /// <summary>Settings page for the colors of all markings in the pictures, with a generated example field.</summary>
    public sealed class ImageColorsViewModel : INotifyPropertyChanged
    {
        private int request;
        public ImageColorsViewModel()
        {
            Rows = ImageColors.Elements.Select(item => new ImageColorRow(item, Refresh)).ToList();
            ResetAllCommand = new RelayCommand(parameter =>
            {
                DisplayPreferences.Update(preferences => { preferences.ImageColors.Clear(); preferences.DrrBrightnessPercent = new DisplayPreferences().DrrBrightnessPercent; }); Reload();
            });
        }

        public event PropertyChangedEventHandler PropertyChanged;
        public IList<ImageColorRow> Rows { get; private set; }
        public ICommand ResetAllCommand { get; private set; }
        public ImageSource Preview { get; private set; }
        public string PreviewText { get { return Preview == null ? ReviewLanguage.Label("Vorschau wird erstellt …", "Creating preview …") : ReviewLanguage.Label("Vorschau mit erzeugtem Beispiel", "Preview with generated example"); } }

        public double DrrBrightnessPercent
        {
            get { return DisplayPreferences.Current.DrrBrightnessPercent; }
            set { if (Math.Abs(value - DrrBrightnessPercent) < 0.5) return; DisplayPreferences.Update(preferences => preferences.DrrBrightnessPercent = Math.Round(value)); Raise("DrrBrightnessPercent"); Refresh(); }
        }

        /// <summary>Shows the values in effect, for example after another file was loaded.</summary>
        public void Reload() { foreach (var row in Rows) row.Reload(); Raise("DrrBrightnessPercent"); Refresh(); }

        private void Refresh() { if (Preview != null) { var ignored = ShowPreviewAsync(); } }

        /// <summary>The example takes a moment the first time; later calls only draw again. An older drawing never replaces a newer one.</summary>
        public async Task ShowPreviewAsync()
        {
            int number = ++request;
            var picture = await Task.Run(() =>
            {
                var field = SyntheticImagePreview.Field(); var point = field.ControlPoints[0];
                using (var stream = new MemoryStream(BeamEyeViewRenderer.RenderGui(field, point, point.BevImage, true, true, DisplayPreferences.BevModeBoth)))
                {
                    var full = new BitmapImage(); full.BeginInit(); full.CacheOption = BitmapCacheOption.OnLoad; full.StreamSource = stream; full.EndInit(); full.Freeze();
                    var part = new CroppedBitmap(full, new System.Windows.Int32Rect(48, 52, 904, 904)); part.Freeze(); return part;
                }
            }).ConfigureAwait(true);
            if (number != request) return;
            Preview = picture; Raise("Preview"); Raise("PreviewText");
        }

        private void Raise(string name) { var handler = PropertyChanged; if (handler != null) handler(this, new PropertyChangedEventArgs(name)); }
    }
}
