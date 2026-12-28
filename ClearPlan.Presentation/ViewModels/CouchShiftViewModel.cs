using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using ClearPlan.Rendering;

namespace ClearPlan.Presentation.ViewModels
{
    /// <summary>Couch movement from the user origin to each isocenter, with the same words and drawings as the report.</summary>
    public sealed class CouchShiftViewModel : INotifyPropertyChanged
    {
        private readonly ReviewTreatmentSetup setup;
        public CouchShiftViewModel(ReviewTreatmentSetup setup) { this.setup = setup; }

        public bool Available { get { return setup != null && setup.Status == ReviewStatusCodes.Available && setup.Shifts.Count > 0; } }
        public System.Windows.Visibility CardVisibility { get { return setup != null && setup.ShiftHidden ? System.Windows.Visibility.Collapsed : System.Windows.Visibility.Visible; } }
        public string Message { get { return Available ? CouchShiftText.Hint(setup) : CouchShiftText.Unavailable(setup); } }
        public string Orientation { get { return setup == null ? string.Empty : CouchShiftText.Orientation(setup.TreatmentOrientation); } }

        public IList<CouchShiftIsocenter> Isocenters
        {
            get
            {
                return !Available ? new List<CouchShiftIsocenter>() : setup.Shifts.Where(shift => shift.Available).Select(shift => new CouchShiftIsocenter
                {
                    Title = shift.Label + " · " + string.Join(", ", shift.FieldIds),
                    Moves = new List<CouchShiftMove>
                    {
                        Move(CouchShiftAxis.Lateral, shift.LateralCm.Value, CouchShiftText.LateralPhrase(shift.LateralCm.Value), ReviewLanguage.Label("Lateral", "Lateral")),
                        Move(CouchShiftAxis.Vertical, shift.VerticalCm.Value, CouchShiftText.VerticalPhrase(shift.VerticalCm.Value), ReviewLanguage.Label("Vertikal", "Vertical")),
                        Move(CouchShiftAxis.Longitudinal, shift.LongitudinalCm.Value, CouchShiftText.LongitudinalPhrase(shift.LongitudinalCm.Value), ReviewLanguage.Label("Longitudinal", "Longitudinal"))
                    }
                }).ToList();
            }
        }

        public void Refresh() { var handler = PropertyChanged; if (handler != null) handler(this, new PropertyChangedEventArgs(string.Empty)); }
        public event PropertyChangedEventHandler PropertyChanged;

        private static CouchShiftMove Move(CouchShiftAxis axis, double value, string text, string name)
        {
            var image = new BitmapImage();
            using (var stream = new MemoryStream(CouchShiftPictogram.Render(axis, CouchShiftText.Sign(value))))
            { image.BeginInit(); image.CacheOption = BitmapCacheOption.OnLoad; image.StreamSource = stream; image.EndInit(); }
            image.Freeze();
            return new CouchShiftMove { Image = image, Text = text, Name = name };
        }
    }

    public sealed class CouchShiftIsocenter { public string Title { get; set; } public IList<CouchShiftMove> Moves { get; set; } }
    public sealed class CouchShiftMove { public ImageSource Image { get; set; } public string Text { get; set; } public string Name { get; set; } }
}
