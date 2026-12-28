using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text;
using ClearPlan.Core.Configuration;

namespace ClearPlan
{
    public sealed class ConfigurationEntryViewModel
    {
        public string Key { get; set; }
        public string Title { get; set; }
        public string Description { get; set; }
        public string Extension { get; set; }
        public Func<string> SourcePath { get; set; }
        public Action<byte[]> Validate { get; set; }
        /// <summary>Heading under which the area is listed.</summary>
        public string Group { get; set; }
        /// <summary>Shipped example used when nothing is configured yet.</summary>
        public Func<string> Example { get; set; }
        /// <summary>Example with one entry per list, so that an empty list can be filled in the form.</summary>
        public string Template { get; set; }
        /// <summary>Shipped workbook that a clinic can save and fill in; null if there is none.</summary>
        public Func<string> TemplateFile { get; set; }
        /// <summary>Settings without a configuration file of their own, e.g. folders and display values, as JSON.</summary>
        public Func<string> CurrentText { get; set; }
    }

    /// <summary>One area of the settings overview.</summary>
    public sealed class ConfigurationCardViewModel
    {
        public ConfigurationEntryViewModel Entry { get; internal set; }
        public string Title { get { return Entry.Title; } }
        public string Description { get { return Entry.Description; } }
        public string Group { get { return Entry.Group; } }
        public string State { get; internal set; }
        public bool HasHistory { get; internal set; }
        public bool HasTemplateFile { get { return Entry.TemplateFile != null; } }
    }

    /// <summary>Detached configuration editing. Reading the page never imports or writes a file.</summary>
    public sealed class ConfigurationWorkspaceViewModel : INotifyPropertyChanged
    {
        private readonly ConfigurationHistoryStore _store;
        private readonly Action<string, string> _activateCandidate;
        private ConfigurationEntryViewModel _selectedEntry;
        private ConfigurationRevision _current;
        private ConfigurationRevision _selectedVersion;
        private string _changeReason = string.Empty;
        private string _statusMessage = string.Empty;
        private string _configuredPath = string.Empty;
        private string _managedPath = string.Empty;
        private string _excelDraftPath;
        private int _excelDraftBaseRevision;

        public ConfigurationWorkspaceViewModel(string rootDirectory,
            IEnumerable<ConfigurationEntryViewModel> entries, Action<string, string> activateCandidate)
        {
            RootDirectory = Path.GetFullPath(rootDirectory);
            _store = new ConfigurationHistoryStore(RootDirectory);
            _activateCandidate = activateCandidate ?? ((key, path) => { });
            Entries = new ObservableCollection<ConfigurationEntryViewModel>(entries);
            Versions = new ObservableCollection<ConfigurationRevision>();
            Actor = Environment.UserDomainName + "\\" + Environment.UserName;
            Select(Entries.FirstOrDefault());
        }

        public event PropertyChangedEventHandler PropertyChanged;
        public string RootDirectory { get; private set; }
        public string Actor { get; private set; }
        public ObservableCollection<ConfigurationEntryViewModel> Entries { get; private set; }
        public ObservableCollection<ConfigurationRevision> Versions { get; private set; }
        public ConfigurationEntryViewModel SelectedEntry { get { return _selectedEntry; } }
        public ConfigurationRevision SelectedVersion
        {
            get { return _selectedVersion; }
            set { _selectedVersion = value; Notify("SelectedVersion"); }
        }
        public int CurrentRevisionNumber { get { return _current == null ? 0 : _current.RevisionNumber; } }
        public string ConfiguredPath { get { return _configuredPath; } }
        public string ManagedPath { get { return _managedPath; } }
        public string EditingPath { get { return _excelDraftPath ?? string.Empty; } }
        public bool IsManaged { get { return _current != null; } }
        public bool IsJson { get { return _selectedEntry != null && _selectedEntry.Extension == ".json"; } }
        public bool IsExcel { get { return _selectedEntry != null && _selectedEntry.Extension == ".xlsx"; } }
        public bool CanEditExcel { get { return IsExcel; } }
        public bool CanAcceptExcel { get { return CanEditExcel && !string.IsNullOrWhiteSpace(_excelDraftPath); } }
        public bool HasUnsavedChanges { get { return _excelDraftPath != null; } }
        public string StateLabel
        {
            get
            {
                if (IsManaged) return "Verwaltet · Version " + CurrentRevisionNumber;
                return string.IsNullOrWhiteSpace(ConfiguredPath) ? "Nicht konfiguriert" :
                    File.Exists(ConfiguredPath) ? "Externe Quelle · noch nicht versioniert" : "Quelldatei fehlt oder ist nicht zugänglich";
            }
        }
        /// <summary>All areas with their present state, for the overview.</summary>
        public IList<ConfigurationCardViewModel> Cards { get { return Entries.Select(Describe).ToList(); } }

        private ConfigurationCardViewModel Describe(ConfigurationEntryViewModel entry)
        {
            var card = new ConfigurationCardViewModel { Entry = entry, State = "Standard, noch nichts geändert" };
            try
            {
                string path = PathOf(entry); var latest = Known(entry.Key) ? _store.ListVersions(entry.Key).FirstOrDefault() : null;
                card.HasHistory = latest != null;
                bool own = entry.CurrentText != null || IsBelowRoot(path);
                if (latest != null && own) card.State = "Version " + latest.RevisionNumber + " · " + latest.CreatedUtc.ToLocalTime().ToString("dd.MM.yyyy HH:mm") + " · " + latest.Actor;
                else if (entry.CurrentText == null && !string.IsNullOrWhiteSpace(path)) card.State = File.Exists(path) ? "Datei " + Path.GetFileName(path) : "Datei nicht erreichbar: " + Path.GetFileName(path);
            }
            catch (Exception exception) { card.State = "Verlauf nicht lesbar: " + exception.Message; }
            return card;
        }

        private bool Known(string key) { return Directory.Exists(Path.Combine(RootDirectory, key)); }
        private static string PathOf(ConfigurationEntryViewModel entry) { return entry == null || entry.SourcePath == null ? string.Empty : entry.SourcePath() ?? string.Empty; }
        private bool IsBelowRoot(string path) { return !string.IsNullOrWhiteSpace(path) && Path.GetFullPath(path).StartsWith(RootDirectory.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase); }

        /// <summary>The state in use now: the active file, else the latest version, else the shipped example.</summary>
        public string StartText()
        {
            byte[] bytes = ActiveBytes();
            if (bytes != null) return Decode(bytes);
            return _selectedEntry != null && _selectedEntry.Example != null ? _selectedEntry.Example() ?? "{}" : "{}";
        }

        public string SelectedVersionText()
        { return !IsJson || SelectedVersion == null ? string.Empty : Decode(_store.ReadVersion(_selectedEntry.Key, SelectedVersion.RevisionNumber)); }

        /// <summary>Checks and saves the text as new version; the state used so far stays available in the history.</summary>
        public bool SaveText(string json, string note)
        {
            ChangeReason = note;
            return Execute(() =>
            {
                byte[] active = ActiveBytes();
                if (active != null && IsManaged && Decode(active) == json) { StatusMessage = "Keine Änderung, nichts gespeichert."; return; }
                Append(new UTF8Encoding(false, true).GetBytes(json));
                Complete("Gespeichert. Der bisherige Stand liegt im Verlauf.");
            });
        }

        public bool Export(string targetPath)
        {
            return Execute(() =>
            {
                byte[] bytes = ActiveBytes() ?? (IsJson ? new UTF8Encoding(false).GetBytes(StartText()) : null);
                if (bytes == null) throw new InvalidOperationException("Es gibt noch nichts zu exportieren.");
                File.WriteAllBytes(targetPath, bytes);
                StatusMessage = "Exportiert: " + targetPath;
            });
        }

        /// <summary>Saves the shipped workbook as a starting point; the workbook in use stays as it is.</summary>
        public bool SaveTemplate(string targetPath)
        {
            return Execute(() =>
            {
                string source = _selectedEntry == null || _selectedEntry.TemplateFile == null ? null : _selectedEntry.TemplateFile();
                if (string.IsNullOrWhiteSpace(source) || !File.Exists(source)) throw new InvalidOperationException("Die Vorlage fehlt im ClearPlan-Ordner.");
                if (string.Equals(Path.GetFullPath(source), Path.GetFullPath(targetPath), StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Bitte unter einem anderen Namen speichern; die mitgelieferte Vorlage bleibt unverändert.");
                File.Copy(source, targetPath, true);
                StatusMessage = "Vorlage gespeichert: " + targetPath;
            });
        }

        /// <summary>Adds a state that was saved elsewhere, e.g. in settings.ini; nothing is activated.</summary>
        public void Record(string key, string previous, string next, string note)
        {
            var entry = Entries.Single(item => item.Key == key); var encoding = new UTF8Encoding(false);
            foreach (string json in new[] { previous, next })
            {
                if (json == null || IsKept(key, encoding.GetBytes(json), json == next)) continue;
                Commit(entry, encoding.GetBytes(json), json == next ? Note(note) : "Bisheriger Stand", null);
            }
            if (_selectedEntry == entry) Refresh();
        }

        private byte[] ActiveBytes()
        {
            if (_selectedEntry == null) return null;
            if (_selectedEntry.CurrentText != null) return new UTF8Encoding(false).GetBytes(_selectedEntry.CurrentText());
            string path = PathOf(_selectedEntry);
            if (!string.IsNullOrWhiteSpace(path) && File.Exists(path)) return ReadBounded(path);
            return _current == null ? null : _store.ReadVersion(_selectedEntry.Key, _current.RevisionNumber);
        }

        // An external file in use so far becomes a version of its own before it is replaced.
        private void Append(byte[] content)
        {
            byte[] active = ActiveBytes(); int expected = CurrentRevisionNumber;
            if (active != null && !IsKept(_selectedEntry.Key, active, false) && !active.SequenceEqual(content))
            {
                try { expected = Commit(_selectedEntry, active, "Bisheriger Stand", expected).RevisionNumber; }
                catch (FormatException) { /* An invalid former file could not be restored anyway; it stays where it is. */ }
            }
            Commit(_selectedEntry, content, RequireReason(), expected);
        }

        private bool IsKept(string key, byte[] content, bool latestOnly)
        {
            if (!Known(key)) return false;
            string hash; using (var sha = System.Security.Cryptography.SHA256.Create()) hash = BitConverter.ToString(sha.ComputeHash(content)).Replace("-", string.Empty);
            var versions = _store.ListVersions(key);
            return (latestOnly ? versions.Take(1) : versions).Any(version => string.Equals(version.Sha256, hash, StringComparison.OrdinalIgnoreCase));
        }

        private ConfigurationRevision Commit(ConfigurationEntryViewModel entry, byte[] content, string note, int? expected)
        {
            var latest = Known(entry.Key) ? _store.GetCurrent(entry.Key) : null; int revision = expected ?? (latest == null ? 0 : latest.RevisionNumber);
            return latest == null ? _store.Import(entry.Key, entry.Title, entry.Extension, content, Actor, note, revision, entry.Validate)
                : _store.Save(entry.Key, content, Actor, note, revision, entry.Validate);
        }

        private static string Note(string note) { return string.IsNullOrWhiteSpace(note) ? "Ohne Bemerkung" : note.Trim(); }
        public string StatusMessage { get { return _statusMessage; } private set { _statusMessage = value; Notify("StatusMessage"); } }
        public string ChangeReason { get { return _changeReason; } set { _changeReason = value; Notify("ChangeReason"); } }
        public void Select(ConfigurationEntryViewModel entry)
        {
            _selectedEntry = entry;
            ChangeReason = string.Empty;
            _excelDraftPath = null;
            Refresh();
        }

        public void Refresh()
        {
            try
            {
                Versions.Clear();
                _current = null;
                _managedPath = string.Empty;
                _configuredPath = _selectedEntry == null || _selectedEntry.SourcePath == null
                    ? string.Empty : _selectedEntry.SourcePath() ?? string.Empty;
                if (_selectedEntry != null && Directory.Exists(Path.Combine(RootDirectory, _selectedEntry.Key)))
                {
                    foreach (var revision in _store.ListVersions(_selectedEntry.Key)) Versions.Add(revision);
                    _current = _store.GetCurrent(_selectedEntry.Key);
                    _managedPath = _store.GetManagedPath(_selectedEntry.Key) ?? string.Empty;
                }
                SelectedVersion = Versions.FirstOrDefault();
                StatusMessage = IsManaged
                    ? "Versionen sind Dateistände, keine klinische Freigabe. Änderungen werden vor der Übernahme geprüft."
                    : "Zuerst eine bestehende Datei ausdrücklich als Arbeitskopie importieren. Die externe Quelle bleibt unverändert und aktiv, bis Sie die Einstellungen speichern.";
            }
            catch (Exception exception)
            {
                _current = null; _managedPath = string.Empty;
                StatusMessage = "Konfiguration nicht geladen: " + exception.Message + " Pfad und Zugriffsrechte prüfen; es wurde nichts geändert.";
            }
            NotifyAll();
        }

        public bool ImportFile(string sourcePath)
        {
            return Execute(() =>
            {
                if (_selectedEntry == null) throw new InvalidOperationException("Konfiguration auswählen.");
                if (!string.Equals(Path.GetExtension(sourcePath), _selectedEntry.Extension, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Dateiformat stimmt nicht mit der gewählten Konfiguration überein.");
                Append(ReadBounded(sourcePath));
                Complete("Datei geprüft und übernommen. Der bisherige Stand liegt im Verlauf.");
            });
        }

        public string PrepareExcelDraft()
        {
            string result = null;
            Execute(() =>
            {
                byte[] active = ActiveBytes();
                if (!IsExcel || active == null) throw new InvalidOperationException("Zuerst eine Excel-Datei importieren.");
                if (_excelDraftPath == null)
                {
                    _excelDraftPath = _store.CreateTemporaryFile(".editing", ".xlsx", active);
                    _excelDraftBaseRevision = CurrentRevisionNumber;
                }
                result = _excelDraftPath;
                StatusMessage = "Separater Excel-Entwurf. In Excel speichern und schließen, dann „Änderung übernehmen“. Der aktive Dateistand bleibt bis dahin unverändert.";
                NotifyAll();
            });
            return result;
        }

        public bool AcceptExcelDraft()
        {
            return Execute(() =>
            {
                if (!CanAcceptExcel) throw new InvalidOperationException("Zuerst einen Excel-Entwurf öffnen.");
                if (CurrentRevisionNumber != _excelDraftBaseRevision) throw new InvalidOperationException("Inzwischen wurde eine neuere Version gespeichert.");
                Append(ReadBounded(_excelDraftPath));
                Complete("Excel-Entwurf geprüft und als neue Version übernommen.");
            });
        }

        public bool RestoreSelected()
        {
            return Execute(() =>
            {
                if (_selectedEntry == null || SelectedVersion == null) throw new InvalidOperationException("Version zum Wiederherstellen auswählen.");
                _store.Restore(_selectedEntry.Key, SelectedVersion.RevisionNumber, Actor,
                    RequireReason(), CurrentRevisionNumber, _selectedEntry.Validate);
                Complete("Gewählter Dateistand wurde als neue Version wiederhergestellt. Die bisherige Historie bleibt erhalten.");
            });
        }

        public void CancelEdit()
        {
            _excelDraftPath = null;
            ChangeReason = string.Empty;
            Refresh();
        }

        private string RequireReason()
        {
            return Note(ChangeReason);
        }

        private void Complete(string message)
        {
            string path = _store.GetManagedPath(_selectedEntry.Key);
            _activateCandidate(_selectedEntry.Key, path);
            _excelDraftPath = null; ChangeReason = string.Empty;
            Refresh();
            StatusMessage = message;
        }

        private bool Execute(Action action)
        {
            try { action(); return true; }
            catch (Exception exception)
            {
                StatusMessage = "Nicht übernommen: " + exception.Message + " Entwurf prüfen; bei Versionskonflikt aktuelle Version neu laden.";
                NotifyAll();
                return false;
            }
        }

        private static byte[] ReadBounded(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (stream.Length == 0 || stream.Length > 32 * 1024 * 1024)
                    throw new InvalidOperationException("Die Datei ist leer oder größer als 32 MiB.");
                var bytes = new byte[(int)stream.Length];
                int read = 0;
                while (read < bytes.Length)
                {
                    int count = stream.Read(bytes, read, bytes.Length - read);
                    if (count == 0) throw new IOException("Die Datei wurde während des Lesens verändert.");
                    read += count;
                }
                return bytes;
            }
        }

        internal static string Decode(byte[] bytes)
        {
            string text = new UTF8Encoding(false, true).GetString(bytes);
            return text.Length > 0 && text[0] == '\uFEFF' ? text.Substring(1) : text;
        }

        private void NotifyAll() { Notify(string.Empty); }
        private void Notify(string name)
        {
            var handler = PropertyChanged;
            if (handler != null) handler(this, new PropertyChangedEventArgs(name));
        }
    }
}
