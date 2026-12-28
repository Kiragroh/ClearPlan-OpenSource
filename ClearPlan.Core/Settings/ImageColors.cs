using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Localization;

namespace ClearPlan.Core.Settings
{
    /// <summary>One line or marking in the pictures whose color can be changed.</summary>
    public sealed class ImageColorElement
    {
        internal ImageColorElement(string key, string standard, string groupDe, string groupEn, string nameDe, string nameEn)
        { Key = key; Standard = standard; this.groupDe = groupDe; this.groupEn = groupEn; this.nameDe = nameDe; this.nameEn = nameEn; }
        private readonly string groupDe, groupEn, nameDe, nameEn;
        public string Key { get; private set; }
        public string Standard { get; private set; }
        public string Group { get { return ReviewLanguage.Label(groupDe, groupEn); } }
        public string Name { get { return ReviewLanguage.Label(nameDe, nameEn); } }
    }

    /// <summary>
    /// Colors of the markings in field pictures, CT planes, collision view and couch-shift pictures. Isodoses have their own settings,
    /// structure contours keep the color of the planning system, and pass/warning colors of the collision view are fixed.
    /// </summary>
    public static class ImageColors
    {
        private const string FieldDe = "Feldbilder (BEV und Setup-Felder)", FieldEn = "Field pictures (BEV and setup fields)";
        public static readonly IList<ImageColorElement> Elements = new List<ImageColorElement>
        {
            new ImageColorElement("jaws", "#FF9500", FieldDe, FieldEn, "Blenden", "Jaws"),
            new ImageColorElement("opening", "#6ECDFF", FieldDe, FieldEn, "MLC-Öffnung", "MLC opening"),
            new ImageColorElement("mlc-1", "#6ECDFF", FieldDe, FieldEn, "Lamellen, erste Lage", "Leaves, first layer"),
            new ImageColorElement("mlc-2", "#4E82FF", FieldDe, FieldEn, "Lamellen, zweite Lage", "Leaves, second layer"),
            new ImageColorElement("field-boundary", "#E0E6EB", FieldDe, FieldEn, "Feste Feldgrenze ohne Blenden", "Fixed field boundary without jaws"),
            new ImageColorElement("axes", "#EBE6B9", FieldDe, FieldEn, "Achsen und Isozentrum", "Axes and isocenter"),
            new ImageColorElement("origin", "#40F0FF", FieldDe, FieldEn, "Bezugspunkt der Tischverschiebung", "Reference point of the couch shift"),
            new ImageColorElement("target-1", "#FF4040", FieldDe, FieldEn, "PTV 1", "PTV 1"),
            new ImageColorElement("target-2", "#E649FF", FieldDe, FieldEn, "PTV 2", "PTV 2"),
            new ImageColorElement("target-3", "#FEDC3F", FieldDe, FieldEn, "PTV 3", "PTV 3"),
            new ImageColorElement("target-4", "#18E1AB", FieldDe, FieldEn, "PTV 4", "PTV 4"),
            new ImageColorElement("target-5", "#FFFFFF", FieldDe, FieldEn, "PTV 5", "PTV 5"),
            new ImageColorElement("target-6", "#A078FF", FieldDe, FieldEn, "PTV 6", "PTV 6"),
            new ImageColorElement("section-marks", "#6ECDFF", "Schnittbilder", "CT planes", "Isozentrum und Seitenangaben", "Isocenter and orientation letters"),
            new ImageColorElement("body", "#73C6BE", "Kollision", "Collision", "Körper", "Body"),
            new ImageColorElement("couch", "#9DB1C7", "Kollision", "Collision", "Tisch", "Couch"),
            new ImageColorElement("gantry-head", "#DAE6EE", "Kollision", "Collision", "Gantry-Kopf", "Gantry head"),
            new ImageColorElement("shift-arrow", "#B36B00", "Tischverschiebung", "Couch shift", "Pfeil", "Arrow")
        }.AsReadOnly();

        public static string Standard(string key) { return Elements.Single(item => item.Key == key).Standard; }

        /// <summary>Color in effect: the saved choice, else the standard.</summary>
        public static string Hex(string key)
        {
            string value; return DisplayPreferences.Current.ImageColors.TryGetValue(key, out value) ? value : Standard(key);
        }

        /// <summary>"#RRGGBB" in upper case or null when the text is no color.</summary>
        public static string Clean(string value)
        {
            string text = (value ?? "").Trim().TrimStart('#');
            return text.Length == 6 && text.All(Uri.IsHexDigit) ? "#" + text.ToUpperInvariant() : null;
        }

        /// <summary>Keeps readable colors of known elements that differ from the standard.</summary>
        internal static Dictionary<string, string> Deviations(IDictionary<string, string> source)
        {
            var result = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var item in Elements)
            {
                string value; if (source == null || !source.TryGetValue(item.Key, out value)) continue;
                value = Clean(value); if (value != null && value != item.Standard) result[item.Key] = value;
            }
            return result;
        }
    }
}
