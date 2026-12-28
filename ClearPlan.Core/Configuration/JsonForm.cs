using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using ClearPlan.Core.Localization;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace ClearPlan.Core.Configuration
{
    /// <summary>
    /// Any JSON configuration as a plain form: switches, text and number fields, groups and lists. Fields that are not
    /// touched keep their exact value; technical fields (schemaVersion, _comment) are kept but not shown.
    /// </summary>
    public sealed class JsonForm
    {
        private JsonForm(JsonFormNode root) { Root = root; }
        public JsonFormNode Root { get; private set; }
        public IList<JsonFormNode> Nodes { get { return Root.Children.Where(node => !IsTechnical(node.Name)).ToList(); } }

        /// <param name="template">Same structure with one entry per list; needed only to fill lists that are still empty.</param>
        public static JsonForm Parse(string json, string template = null)
        {
            using (var reader = new JsonTextReader(new System.IO.StringReader(json)) { DateParseHandling = DateParseHandling.None, FloatParseHandling = FloatParseHandling.Decimal })
                return new JsonForm(new JsonFormNode(null, JObject.Load(reader), string.IsNullOrWhiteSpace(template) ? null : JObject.Parse(template), null));
        }

        /// <exception cref="FormatException">A number field holds text that is not a number.</exception>
        public string ToJson(bool indented = false) { return Root.ToToken().ToString(indented ? Formatting.Indented : Formatting.None); }

        internal static bool IsTechnical(string name)
        { return name != null && (name.StartsWith("_", StringComparison.Ordinal) || name.Equals("schemaVersion", StringComparison.OrdinalIgnoreCase)); }
    }

    public sealed class JsonFormNode : INotifyPropertyChanged
    {
        public const string TextKind = "text", FlagKind = "flag", GroupKind = "group", ListKind = "list";
        private readonly JToken original;
        private readonly JToken template;
        private readonly JsonFormNode parent;
        private readonly string originalText;
        private string text;
        private bool flag;

        internal JsonFormNode(string name, JToken token, JToken template, JsonFormNode parent)
        {
            Name = name; original = token; this.parent = parent; Children = new ObservableCollection<JsonFormNode>();
            var list = token as JArray; var sample = template as JArray;
            if (token.Type == JTokenType.Object)
            {
                Kind = GroupKind;
                foreach (var property in ((JObject)token).Properties()) Children.Add(new JsonFormNode(property.Name, property.Value, template is JObject ? template[property.Name] : null, this));
            }
            else if (list != null && (list.Count > 0 ? list : sample ?? list).Any() && (list.Count > 0 ? list : sample).All(item => item.Type == JTokenType.Object))
            {
                Kind = ListKind; this.template = sample != null && sample.Count > 0 ? sample[0] : list[list.Count - 1];
                foreach (var item in list) Children.Add(new JsonFormNode(null, item, this.template, this));
            }
            else if (token.Type == JTokenType.Boolean) { Kind = FlagKind; flag = (bool)token; }
            else { Kind = TextKind; text = originalText = Write(token); }
        }

        /// <summary>Name in the JSON file; null for an entry of a list.</summary>
        public string Name { get; private set; }
        public string Kind { get; private set; }
        public string Label { get { return JsonFormLabels.For(Name); } }
        public ObservableCollection<JsonFormNode> Children { get; private set; }
        public IList<JsonFormNode> Fields { get { return Visible(node => node.Kind == TextKind || node.Kind == FlagKind); } }
        public IList<JsonFormNode> Groups { get { return Visible(node => node.Kind == GroupKind || node.Kind == ListKind); } }
        public string Text { get { return text; } set { text = value; Raise("Text"); Raise("Swatch"); } }
        public bool Flag { get { return flag; } set { flag = value; Raise("Flag"); } }
        public bool CanAdd { get { return Kind == ListKind; } }
        /// <summary>An entry of a list, which can be removed.</summary>
        public bool IsEntry { get { return parent != null && parent.Kind == ListKind; } }
        public bool IsColor { get { return Name != null && Name.EndsWith("ColorHex", StringComparison.OrdinalIgnoreCase); } }
        /// <summary>The colour of a colour field when it is written correctly.</summary>
        public string Swatch { get { return IsColor && text != null && System.Text.RegularExpressions.Regex.IsMatch(text, "^#[0-9A-Fa-f]{6}$") ? text : null; } }

        public void Add() { if (!CanAdd) return; Children.Add(new JsonFormNode(null, template.DeepClone(), template, this)); }
        public void Remove() { if (parent != null && parent.Kind == ListKind) parent.Children.Remove(this); }

        internal JToken ToToken()
        {
            if (Kind == GroupKind) return new JObject(Children.Select(child => new JProperty(child.Name, child.ToToken())));
            if (Kind == ListKind) return new JArray(Children.Select(child => child.ToToken()));
            if (Kind == FlagKind) return new JValue(flag);
            if (text == originalText) return original.DeepClone();
            if (original.Type == JTokenType.Array)
            {
                var items = (text ?? string.Empty).Split(new[] { IsNumeric(original) ? ';' : ',' }, StringSplitOptions.RemoveEmptyEntries).Select(item => item.Trim()).Where(item => item.Length > 0);
                if (original.Any(item => item is JContainer)) { try { return JToken.Parse(text); } catch (JsonException) { throw Invalid("Liste in JSON-Schreibweise erwartet", "list in JSON notation expected"); } }
                return new JArray(items.Select(item => IsNumeric(original) ? Number(item) : new JValue(item)));
            }
            if (original.Type == JTokenType.Integer || original.Type == JTokenType.Float) return Number(text);
            return original.Type == JTokenType.Null && string.IsNullOrWhiteSpace(text) ? JValue.CreateNull() : new JValue(text ?? string.Empty);
        }

        private static bool IsNumeric(JToken array) { return array.Any() && array.All(item => item.Type == JTokenType.Integer || item.Type == JTokenType.Float); }

        private static string Write(JToken token)
        {
            if (token.Type == JTokenType.Null) return string.Empty;
            if (token.Type == JTokenType.Array) return token.Any(item => item is JContainer) ? token.ToString(Formatting.None) : string.Join(IsNumeric(token) ? "; " : ", ", token.Select(Write));
            return Convert.ToString(((JValue)token).Value, CultureInfo.InvariantCulture);
        }

        private JToken Number(string value)
        {
            decimal number; string clean = (value ?? string.Empty).Trim().Replace(',', '.');
            if (!decimal.TryParse(clean, NumberStyles.Float, CultureInfo.InvariantCulture, out number)) throw Invalid("Zahl erwartet", "number expected");
            return clean.Contains(".") || clean.IndexOf("e", StringComparison.OrdinalIgnoreCase) >= 0 || number != Math.Truncate(number) || Math.Abs(number) > long.MaxValue ? new JValue(number) : new JValue((long)number);
        }

        private FormatException Invalid(string german, string english) { return new FormatException(Label + ": " + ReviewLanguage.Label(german, english) + "."); }
        private IList<JsonFormNode> Visible(Func<JsonFormNode, bool> filter) { return Children.Where(node => !JsonForm.IsTechnical(node.Name)).Where(filter).ToList(); }
        public event PropertyChangedEventHandler PropertyChanged;
        private void Raise(string name) { var handler = PropertyChanged; if (handler != null) handler(this, new PropertyChangedEventArgs(name)); }
    }

    /// <summary>Readable field names; names not listed are derived from the JSON name.</summary>
    public static class JsonFormLabels
    {
        private static readonly Dictionary<string, string> German = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "enabled", "Aktiv" }, { "id", "Kennung" }, { "rules", "Regeln" }, { "targetTypes", "Zieltypen" }, { "metric", "Messgröße" }, { "comparator", "Vergleich" }, { "reference", "Bezug" },
            { "prescriptionPercent", "Anteil der Verschreibung [%]" }, { "levels", "Isodosen" }, { "percent", "Dosis [%]" }, { "colorHex", "Farbe" }, { "combinations", "Freigegebene Kombinationen" },
            { "manufacturer", "Hersteller" }, { "model", "Modell" }, { "serialNumber", "Seriennummer" }, { "calibration", "HU-Kalibrierung" }, { "appointment", "Termin auf anderem Gerät" },
            { "csvPath", "Terminliste (CSV)" }, { "separator", "Trennzeichen" }, { "patientIdColumn", "Spalte Patienten-ID" }, { "dateTimeColumn", "Spalte Zeitpunkt" }, { "dateTimeFormat", "Zeitformat" },
            { "machineColumn", "Spalte Gerät" }, { "maximumFileAgeHours", "Höchstes Alter der Liste [h]" }, { "machineNames", "Gerätenamen" }, { "gating", "Gating" }, { "nameContains", "Name enthält" },
            { "implant", "Herzimplantat" }, { "structureNameContains", "Strukturname enthält" }, { "maximumPhotonEnergyMv", "Höchste Photonenenergie [MV]" }, { "reportFlatteningFilterFree", "FFF melden" },
            { "couch", "Tischstruktur" }, { "arcOrder", "Reihenfolge Bogen" }, { "staticOrder", "Reihenfolge Stehfeld" }, { "partSeparator", "Trennzeichen Teile" }, { "angleSeparator", "Trennzeichen Winkel" },
            { "tablePrefix", "Kürzel Tisch" }, { "clockwiseToken", "Kürzel im Uhrzeigersinn" }, { "counterClockwiseToken", "Kürzel gegen Uhrzeigersinn" }, { "staticDuplicateToken", "Kürzel doppeltes Stehfeld" },
            { "profiles", "Profile" }, { "machineIds", "Geräte-IDs" }, { "maxGantrySpeedDegreesPerSecond", "Höchste Gantry-Geschwindigkeit [°/s]" }, { "assumption", "Annahme" }, { "documentTypeDisplay", "Dokumenttyp" },
            { "timeoutSeconds", "Zeitlimit [s]" }, { "route", "Weg" }, { "gatewayUrl", "Gateway-Adresse" }, { "credentialEnvFilePath", "Datei mit Zugangsdaten" }, { "credentialEnvironmentVariable", "Name der Zugangsvariable" }
        };

        // Only where the split property name would lose a unit or read badly.
        private static readonly Dictionary<string, string> English = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "id", "ID" }, { "prescriptionPercent", "Share of the prescription [%]" }, { "levels", "Isodoses" }, { "percent", "Dose [%]" }, { "colorHex", "Color" }, { "combinations", "Released combinations" },
            { "calibration", "HU calibration" }, { "appointment", "Appointment on another machine" }, { "csvPath", "Appointment list (CSV)" }, { "patientIdColumn", "Column patient ID" }, { "dateTimeColumn", "Column date and time" },
            { "dateTimeFormat", "Time format" }, { "machineColumn", "Column machine" }, { "maximumFileAgeHours", "Highest age of the list [h]" }, { "implant", "Cardiac implant" }, { "maximumPhotonEnergyMv", "Highest photon energy [MV]" },
            { "reportFlatteningFilterFree", "Report FFF" }, { "couch", "Couch structure" }, { "machineIds", "Machine IDs" }, { "maxGantrySpeedDegreesPerSecond", "Highest gantry speed [°/s]" }, { "documentTypeDisplay", "Document type" },
            { "timeoutSeconds", "Time limit [s]" }, { "gatewayUrl", "Gateway address" }, { "credentialEnvFilePath", "File with credentials" }, { "credentialEnvironmentVariable", "Name of the credential variable" }
        };
        public static string For(string name)
        {
            if (string.IsNullOrEmpty(name)) return string.Empty;
            string words = System.Text.RegularExpressions.Regex.Replace(name.Replace('_', ' '), "(?<=[a-z0-9])(?=[A-Z])", " "), german, english;
            if (!English.TryGetValue(name, out english)) english = words.Length == 0 ? name : char.ToUpperInvariant(words[0]) + words.Substring(1).ToLowerInvariant();
            return ReviewLanguage.Label(German.TryGetValue(name, out german) ? german : english, english);
        }
    }
}
