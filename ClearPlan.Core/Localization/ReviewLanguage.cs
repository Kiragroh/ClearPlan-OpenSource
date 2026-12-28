using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Newtonsoft.Json;

namespace ClearPlan.Core.Localization
{
    /// <summary>Presentation only. Never apply to stored clinical identifiers or values.</summary>
    public static class ReviewLanguage
    {
        private static string code = "de";
        [ThreadStatic] private static string renderCode;
        private static readonly Lazy<Dictionary<string,string>> translations = new Lazy<Dictionary<string,string>>(LoadCatalog);
        public static event EventHandler Changed;
        public static string Code
        {
            get { return renderCode ?? code; }
            set {
                string next = Normalize(value);
                if (code == next) return;
                code = next;
                var handler = Changed; if (handler != null) handler(null,EventArgs.Empty);
            }
        }
        public static string Normalize(string value)
        {
            if (string.Equals(value,"en",StringComparison.OrdinalIgnoreCase) || string.Equals(value,"en-US",StringComparison.OrdinalIgnoreCase)) return "en";
            if (string.Equals(value,"de",StringComparison.OrdinalIgnoreCase) || string.Equals(value,"de-DE",StringComparison.OrdinalIgnoreCase)) return "de";
            throw new ArgumentException("Supported review languages: de, en.","value");
        }
        public static string Label(string german, string english)
        { return Code == "en" ? english : german; }

        public static string Text(string source)
        {
            if (source == null) return source;
            string translated;
            // German view: stored English system messages (calculators, ESAPI reasons) are shown in German.
            // Display only; the stored value is never changed and rules keep comparing it.
            if (Code != "en") return germanMessages.Value.TryGetValue(source,out translated) ? translated : GermanTemplate(source);
            return translations.Value.TryGetValue(source,out translated) ? translated : source;
        }
        /// <summary>Whole messages with plan or structure names ("{t0}", "{t1}", ...); the names are kept as they are.</summary>
        private static string GermanTemplate(string source)
        {
            if (source.Length < 20) return source;
            foreach (var template in germanTemplates.Value)
            {
                if (!source.StartsWith(template.Item1, StringComparison.Ordinal)) continue;
                var match = template.Item2.Match(source);
                if (match.Success) return Regex.Replace(template.Item3, @"\{(t[0-9])\}", hole => match.Groups[hole.Groups[1].Value].Value);
            }
            return source;
        }
        private static readonly Lazy<List<Tuple<string,Regex,string>>> germanTemplates = new Lazy<List<Tuple<string,Regex,string>>>(() =>
            germanMessages.Value.Where(entry => entry.Key.Contains("{t0}")).OrderByDescending(entry => entry.Key.Length).Select(entry => Tuple.Create(
                entry.Key.Substring(0, entry.Key.IndexOf("{t0}", StringComparison.Ordinal)),
                new Regex("^" + Regex.Replace(Regex.Escape(entry.Key), @"\\\{(t[0-9])\}", "(?<$1>.+?)") + "$", RegexOptions.CultureInvariant), entry.Value)).ToList());
        /// <summary>German view of stored English system messages made of several sentences, numbers kept.</summary>
        public static string GermanMessage(string source)
        {
            if (string.IsNullOrEmpty(source) || Code == "en") return source;
            string exact = Text(source); if (exact != source) return exact;
            string result = source;
            foreach (var pattern in germanPatterns.Value) result = pattern.Key.Replace(result, pattern.Value);
            return result;
        }
        private static readonly Lazy<Dictionary<string,string>> germanMessages = new Lazy<Dictionary<string,string>>(() => LoadCatalog("ClearPlan.ReviewLanguage.de.json"));
        private static readonly Lazy<List<KeyValuePair<Regex,string>>> germanPatterns = new Lazy<List<KeyValuePair<Regex,string>>>(() =>
            germanMessages.Value.Where(entry => !entry.Key.Contains("{t0}")).OrderByDescending(entry => entry.Key.Length).Select(entry => new KeyValuePair<Regex,string>(
                new Regex(Regex.Escape(entry.Key).Replace("\\{0}", "(?<a>-?[0-9]+)").Replace("\\{1}", "(?<b>-?[0-9]+)"), RegexOptions.CultureInvariant),
                entry.Value.Replace("$", "$$").Replace("{0}", "${a}").Replace("{1}", "${b}"))).ToList());
        // For explicitly designated generated display messages, never identity cells.
        public static string Display(string source)
        {
            if (string.IsNullOrEmpty(source) || Code != "en") return source;
            string exact = Text(source); if (exact != source) return exact;
            // Generated values are combined from catalog phrases. Only whole literal
            // fragments are translated; numbers, units and placeholders remain intact.
            return displayPattern.Value.Replace(source, m => translations.Value[m.Value]);
        }
        private static readonly Lazy<Regex> displayPattern = new Lazy<Regex>(() => new Regex(
            string.Join("|", translations.Value.Keys.Where(k => k.Length >= 5 && !k.Contains("{") && !k.Contains("\\"))
              .OrderByDescending(k=>k.Length).Select(k => (char.IsLetterOrDigit(k[0]) ? "(?<![\\p{L}\\p{N}_])" : "") + Regex.Escape(k) + (char.IsLetterOrDigit(k[k.Length-1]) ? "(?![\\p{L}\\p{N}_])" : ""))), RegexOptions.CultureInvariant));
        public static string Format(string template, params object[] values)
        { return string.Format(CultureInfo.InvariantCulture,Text(template),values); }
        public static IDisposable Scope(string language) { return new RenderScope(Normalize(language)); }
        private sealed class RenderScope : IDisposable
        {
            private readonly string previous;
            public RenderScope(string language) { previous=renderCode;renderCode=language; }
            public void Dispose() { renderCode=previous; }
        }
        private static Dictionary<string,string> LoadCatalog() { return LoadCatalog("ClearPlan.ReviewLanguage.en.json"); }
        private static Dictionary<string,string> LoadCatalog(string resource)
        {
            using(var stream=typeof(ReviewLanguage).Assembly.GetManifestResourceStream(resource))
            using(var reader=new StreamReader(stream,Encoding.UTF8))
                return JsonConvert.DeserializeObject<Dictionary<string,string>>(reader.ReadToEnd());
        }
        public static string PreferencePath { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"ClearPlan","review-language.txt"); } }
        public static void LoadPreference()
        {
            string value=Environment.GetEnvironmentVariable("CLEARPLAN_LANGUAGE");
            try { if (string.IsNullOrWhiteSpace(value) && File.Exists(PreferencePath)) value=File.ReadAllText(PreferencePath).Trim(); }
            catch(IOException) { } catch(UnauthorizedAccessException) { }
            if (string.IsNullOrWhiteSpace(value)) return;
            try { Code=Normalize(value); } catch(ArgumentException) { }
        }
        public static bool SavePreference()
        {
            try { Directory.CreateDirectory(Path.GetDirectoryName(PreferencePath)); File.WriteAllText(PreferencePath,code,Encoding.UTF8); return true; }
            catch(IOException) { return false; } catch(UnauthorizedAccessException) { return false; }
        }
    }
}
