using System.Text.Json;

namespace MEAI.FileClassificationWatcher
{
    // Counts how many times an already-classified file has been closed/edited since the
    // person was last asked to confirm it. Local to this machine, keyed by the same
    // path-based document GUID used everywhere else.
    public sealed class ConfirmCounterStore
    {
        private static readonly string FilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "MEAI", "FileClassificationWatcher", "confirm-counters.json");

        private readonly object _lock = new();
        private Dictionary<string, int>? _counts;

        // Call once per cycle. Counts this close and returns true when the prompt is due.
        // Any failure returns true: if we can't count, ask rather than silently skip.
        public bool ShouldPrompt(string documentGuid, int every)
        {
            if (every <= 1) return true;
            try
            {
                lock (_lock)
                {
                    var counts = Load();
                    var next = counts.TryGetValue(documentGuid, out var c) ? c + 1 : 1;
                    counts[documentGuid] = next;
                    Save(counts);
                    return next >= every;
                }
            }
            catch (Exception ex)
            {
                Logger.LogError($"ConfirmCounterStore.ShouldPrompt failed for '{documentGuid}'", ex);
                return true;
            }
        }

        public void Reset(string documentGuid)
        {
            try
            {
                lock (_lock)
                {
                    var counts = Load();
                    if (counts.Remove(documentGuid)) Save(counts);
                }
            }
            catch (Exception ex) { Logger.LogError($"ConfirmCounterStore.Reset failed for '{documentGuid}'", ex); }
        }

        // Keeps the count when a file is renamed (its GUID changes with its path).
        public void Move(string oldGuid, string newGuid)
        {
            try
            {
                lock (_lock)
                {
                    var counts = Load();
                    if (counts.Remove(oldGuid, out var c)) { counts[newGuid] = c; Save(counts); }
                }
            }
            catch (Exception ex) { Logger.LogError($"ConfirmCounterStore.Move failed", ex); }
        }

        private Dictionary<string, int> Load()
        {
            if (_counts != null) return _counts;
            try
            {
                _counts = File.Exists(FilePath)
                    ? JsonSerializer.Deserialize<Dictionary<string, int>>(File.ReadAllText(FilePath)) ?? new()
                    : new();
            }
            catch { _counts = new(); }
            return _counts;
        }

        private static void Save(Dictionary<string, int> counts)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(counts));
        }
    }
}