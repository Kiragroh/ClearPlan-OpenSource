using System.Windows;
using ClearPlan.Presentation.ViewModels;

namespace ClearPlan.Presentation.Views
{
    /// <summary>Asks for structure and goal of prescription lines that could not be assessed. Returns entries only; it never writes to Eclipse or ARIA.</summary>
    public partial class PrescriptionSupplementWindow : Window
    {
        public PrescriptionSupplementWindow(PrescriptionSupplementViewModel model) { InitializeComponent(); DataContext = model; }
        private void ApplyClicked(object sender, RoutedEventArgs args) { DialogResult = true; }
    }
}
