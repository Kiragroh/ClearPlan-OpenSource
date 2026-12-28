using System;
using System.IO;
using System.Linq;
using ClearPlan.Core.Settings;
using ClearPlan.Helpers;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace ClearPlan
{
    /// <summary>General settings (folders, sources, switches) as one JSON for history, export and import. Areas with a file of their own have their own history and are left out.</summary>
    internal static class SettingsSnapshot
    {
        public const string Key = "settings", DisplayKey = "display-default";
        private static readonly string[] Computed = { "BaseDirectory", "SettingsFilePath", "PathSettingsFilePath" };

        public static string Write(ClearPlanSettings settings)
        {
            var json = JObject.FromObject(settings);
            foreach (string name in Computed) json.Remove(name);
            foreach (var property in json.Descendants().OfType<JProperty>().Where(IsFileOfAnArea).ToList()) property.Remove();
            return json.ToString(Formatting.Indented);
        }

        /// <summary>The current settings with the values of the snapshot; files of other areas stay as they are.</summary>
        public static ClearPlanSettings Read(string json, ClearPlanSettings current)
        {
            JObject snapshot;
            try { snapshot = JObject.Parse(json); } catch (JsonException exception) { throw new FormatException("Kein gültiges JSON: " + exception.Message); }
            if (!(snapshot["Paths"] is JObject)) throw new FormatException("Das ist keine ClearPlan-Einstellungsdatei.");
            foreach (var property in snapshot.Descendants().OfType<JProperty>().Where(IsFileOfAnArea).ToList()) property.Remove();
            var merged = JObject.FromObject(current);
            merged.Merge(snapshot, new JsonMergeSettings { MergeArrayHandling = MergeArrayHandling.Replace });
            var result = merged.ToObject<ClearPlanSettings>(); var check = SettingsValidator.Validate(result, current.BaseDirectory);
            if (!check.IsValid) throw new FormatException(string.Join(Environment.NewLine, check.Errors));
            return result;
        }

        private static bool IsFileOfAnArea(JProperty property)
        { return property.Name.EndsWith("JsonPath", StringComparison.Ordinal) || property.Name == "ExcelWorkbookPath"; }
    }
}
