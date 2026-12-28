using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;

namespace ClearPlan.Presentation.ViewModels
{
    /// <summary>Prescription lines ClearPlan could not assess, with structure and goal to be entered by hand. The prescription itself is never changed.</summary>
    public sealed class PrescriptionSupplementViewModel
    {
        public PrescriptionSupplementViewModel(IEnumerable<ReviewPqmRow> rows, PrescriptionSyntax syntax)
        {
            Lines = (rows ?? Enumerable.Empty<ReviewPqmRow>()).Where(row => row != null && row.StableId != null && row.StableId.StartsWith(PrescriptionGoalRows.StableIdPrefix, StringComparison.Ordinal) &&
                (row.SupplementedWording != null || PrescriptionGoalRows.IsWordingOnly(row) || string.IsNullOrWhiteSpace(row.ResolvedStructureId)))
                .Select(row => new PrescriptionSupplementLine(row, syntax ?? PrescriptionSyntax.Default())).ToList();
        }

        public IList<PrescriptionSupplementLine> Lines { get; private set; }
        public bool HasLines { get { return Lines.Count > 0; } }

        /// <summary>Complete entries only, by the stable ID of the prescription line.</summary>
        public Dictionary<string, PrescriptionGoalSupplement> Entries()
        { return Lines.Where(line => line.IsReady).ToDictionary(line => line.StableId, line => new PrescriptionGoalSupplement { Structure = line.Structure, Text = line.Text }); }
    }

    public sealed class PrescriptionSupplementLine : INotifyPropertyChanged
    {
        private readonly PrescriptionSyntax syntax;
        private readonly bool needsText;
        private string structure, text;

        internal PrescriptionSupplementLine(ReviewPqmRow row, PrescriptionSyntax syntax)
        {
            this.syntax = syntax; StableId = row.StableId; Name = row.TemplateStructure; Structures = row.StructureOptions.ToList();
            bool supplemented = row.SupplementedWording != null; bool wordingOnly = PrescriptionGoalRows.IsWordingOnly(row);
            needsText = wordingOnly || supplemented;
            string goal = wordingOnly || !row.Goal.HasValue ? null : row.Objective + " " + row.Comparator + " " + row.Goal.Value.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture) + " " + row.Unit;
            Wording = supplemented ? row.SupplementedWording : wordingOnly ? row.Objective : goal;
            text = supplemented ? goal : null; structure = string.IsNullOrWhiteSpace(row.ResolvedStructureId) ? null : row.ResolvedStructureId;
        }

        public string StableId { get; private set; }
        /// <summary>Name of the structure in the prescription.</summary>
        public string Name { get; private set; }
        public string Wording { get; private set; }
        public IList<string> Structures { get; private set; }
        public string Structure { get { return structure; } set { structure = value; Raise(); } }
        /// <summary>Goal as text, e.g. "D0.1cc &lt; 45 Gy"; empty keeps a goal that was already read.</summary>
        public string Text { get { return text; } set { text = value; Raise(); } }

        public string Reading
        {
            get
            {
                if (string.IsNullOrWhiteSpace(text)) return needsText ? ReviewLanguage.Label("Ziel fehlt, z. B. D0.1cc < 45 Gy", "Goal missing, e.g. D0.1cc < 45 Gy") : Wording;
                string reading = PrescriptionGoalReader.Explain(text, null, syntax);
                return string.IsNullOrWhiteSpace(structure) ? reading + ReviewLanguage.Label(" · Struktur wählen", " · choose a structure") : reading;
            }
        }

        public bool IsReady
        {
            get { return !string.IsNullOrWhiteSpace(structure) && Structures.Contains(structure) && (string.IsNullOrWhiteSpace(text) ? !needsText : PrescriptionGoalReader.CanRead(text, syntax)); }
        }

        private void Raise() { var handler = PropertyChanged; if (handler == null) return; foreach (string name in new[] { "Structure", "Text", "Reading", "IsReady" }) handler(this, new PropertyChangedEventArgs(name)); }
        public event PropertyChangedEventHandler PropertyChanged;
    }
}
