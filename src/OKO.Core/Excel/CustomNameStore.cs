using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace OKO.Core.Excel
{
    public sealed class CustomDefinedNameEntry
    {
        public string Name { get; set; }
        public string Category { get; set; } = "Imported";
        public string Description { get; set; }
        public string Formula { get; set; }
        public string[] Dependencies { get; set; } = new string[0];
        public string SourceWorkbook { get; set; }
        public string ImportedUtc { get; set; }
    }

    public sealed class CustomNameLibraryDocument
    {
        public int SchemaVersion { get; set; } = 1;
        public List<CustomDefinedNameEntry> Names { get; set; } = new List<CustomDefinedNameEntry>();
    }

    /// <summary>
    /// Atomic, mutex-locked per-user JSON library for standalone Defined Names / LAMBDAs
    /// imported from external workbooks (<c>custom-names.json</c> under <see cref="SettingsStore.GetDefaultDataDirectory"/>).
    /// </summary>
    public sealed class CustomNameStore
    {
        private const int MaxLibraryFileBytes = 2 * 1024 * 1024;

        private readonly string _dataDirectory;
        private readonly string _filePath;
        private readonly string _mutexName;

        public CustomNameStore(string dataDirectory = null)
        {
            _dataDirectory = string.IsNullOrWhiteSpace(dataDirectory)
                ? SettingsStore.GetDefaultDataDirectory()
                : dataDirectory;
            _filePath = Path.Combine(_dataDirectory, "custom-names.json");
            _mutexName = TablePresetStore.BuildStoreMutexName("OKO_CustomNames_", _dataDirectory);
        }

        public string DataDirectory => _dataDirectory;
        public string LibraryFilePath => _filePath;

        public List<CustomDefinedNameEntry> LoadAll()
        {
            for (int attempt = 0; attempt < 5; attempt++)
            {
                try
                {
                    if (!File.Exists(_filePath)) return new List<CustomDefinedNameEntry>();
                    var info = new FileInfo(_filePath);
                    if (info.Length == 0 || info.Length > MaxLibraryFileBytes) return new List<CustomDefinedNameEntry>();

                    string json = File.ReadAllText(_filePath, Encoding.UTF8);
                    var ser = new JavaScriptSerializer { MaxJsonLength = MaxLibraryFileBytes };
                    var doc = ser.Deserialize<CustomNameLibraryDocument>(json);
                    if (doc?.Names == null) return new List<CustomDefinedNameEntry>();

                    return doc.Names
                        .Where(n => n != null && !string.IsNullOrWhiteSpace(n.Name) && !string.IsNullOrWhiteSpace(n.Formula))
                        .ToList();
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    if (attempt < 4) { Thread.Sleep(35); continue; }
                    return new List<CustomDefinedNameEntry>();
                }
                catch
                {
                    return new List<CustomDefinedNameEntry>();
                }
            }
            return new List<CustomDefinedNameEntry>();
        }

        public List<DefinedNameSpec> LoadAsDefinedNameSpecs()
        {
            return LoadAll().Select(e =>
            {
                var sigs = DefinedNameCatalog.ExtractLambdaParameterSignatures(e.Formula);
                return new DefinedNameSpec
                {
                    Name = e.Name,
                    Category = string.IsNullOrWhiteSpace(e.Category) ? "Imported" : e.Category,
                    Description = string.IsNullOrWhiteSpace(e.Description)
                        ? (string.IsNullOrWhiteSpace(e.SourceWorkbook) ? "Imported custom name." : $"Imported from {e.SourceWorkbook}.")
                        : e.Description,
                    Formula = e.Formula,
                    Parameters = sigs.Select(p => p.Name).ToArray(),
                    Dependencies = e.Dependencies ?? new string[0],
                    IsImportedCustom = true,
                    SourceWorkbook = e.SourceWorkbook
                };
            }).ToList();
        }

        public int UpsertNames(IEnumerable<CustomDefinedNameEntry> entries)
        {
            if (entries == null) return 0;
            var incoming = entries
                .Where(e => e != null && !string.IsNullOrWhiteSpace(e.Name) && !string.IsNullOrWhiteSpace(e.Formula))
                .ToList();
            if (incoming.Count == 0) return 0;

            int savedCount = 0;
            WithStoreLock(() =>
            {
                List<CustomDefinedNameEntry> current = LoadAll();
                string stamp = DateTimeOffset.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ");

                foreach (var item in incoming)
                {
                    string cleanName = item.Name.Trim();
                    if (DefinedNameCatalog.FindByName(cleanName) != null) continue; // Never shadow built-in core names

                    var copy = new CustomDefinedNameEntry
                    {
                        Name = cleanName,
                        Category = string.IsNullOrWhiteSpace(item.Category) ? "Imported" : item.Category.Trim(),
                        Description = (item.Description ?? string.Empty).Trim(),
                        Formula = item.Formula.Trim(),
                        Dependencies = (item.Dependencies ?? new string[0])
                            .Where(d => !string.IsNullOrWhiteSpace(d))
                            .Distinct(StringComparer.OrdinalIgnoreCase)
                            .ToArray(),
                        SourceWorkbook = (item.SourceWorkbook ?? string.Empty).Trim(),
                        ImportedUtc = string.IsNullOrWhiteSpace(item.ImportedUtc) ? stamp : item.ImportedUtc
                    };

                    int idx = current.FindIndex(x => string.Equals(x.Name, cleanName, StringComparison.OrdinalIgnoreCase));
                    if (idx >= 0) current[idx] = copy;
                    else current.Add(copy);
                    savedCount++;
                }

                SaveUnlocked(current);
            });
            return savedCount;
        }

        public int RemoveNames(IEnumerable<string> names)
        {
            if (names == null) return 0;
            var toRemove = new HashSet<string>(names.Where(n => !string.IsNullOrWhiteSpace(n)), StringComparer.OrdinalIgnoreCase);
            if (toRemove.Count == 0) return 0;

            int removed = 0;
            WithStoreLock(() =>
            {
                List<CustomDefinedNameEntry> current = LoadAll();
                int before = current.Count;
                current = current.Where(x => !toRemove.Contains(x.Name)).ToList();
                removed = before - current.Count;
                if (removed > 0)
                {
                    SaveUnlocked(current);
                }
            });
            return removed;
        }

        private void SaveUnlocked(List<CustomDefinedNameEntry> entries)
        {
            if (!Directory.Exists(_dataDirectory))
            {
                Directory.CreateDirectory(_dataDirectory);
            }
            var doc = new CustomNameLibraryDocument
            {
                SchemaVersion = 1,
                Names = entries.OrderBy(e => e.Name, StringComparer.OrdinalIgnoreCase).ToList()
            };
            var ser = new JavaScriptSerializer { MaxJsonLength = MaxLibraryFileBytes };
            string json = ser.Serialize(doc);
            string tmp = _filePath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            File.WriteAllText(tmp, json, new UTF8Encoding(false));
            try
            {
                if (File.Exists(_filePath))
                {
                    File.Replace(tmp, _filePath, null);
                }
                else
                {
                    File.Move(tmp, _filePath);
                }
            }
            finally
            {
                if (File.Exists(tmp)) { try { File.Delete(tmp); } catch { } }
            }
        }

        private void WithStoreLock(Action action)
        {
            using (var mutex = new Mutex(false, _mutexName))
            {
                bool acquired = false;
                try
                {
                    try { acquired = mutex.WaitOne(TimeSpan.FromSeconds(5)); }
                    catch (AbandonedMutexException) { acquired = true; }
                    if (!acquired) throw new TimeoutException("Timed out waiting for OKO custom-names library lock.");
                    action();
                }
                finally
                {
                    if (acquired) { try { mutex.ReleaseMutex(); } catch { } }
                }
            }
        }
    }
}
