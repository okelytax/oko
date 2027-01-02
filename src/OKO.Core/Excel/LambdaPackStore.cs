using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;
using OKO.Shared;

namespace OKO.Core.Excel
{
    public sealed class LambdaPackManifestFileEntry
    {
        public string FileName { get; set; }
        public long SizeBytes { get; set; }
        public string Sha256 { get; set; }
    }

    public sealed class LambdaPackFunctionMetadata
    {
        public string Name { get; set; }
        public string Category { get; set; }
        public string Description { get; set; }
        public bool? StandaloneCapable { get; set; }
        public string ExampleFormula { get; set; }
    }

    public sealed class LambdaPackModuleMetadata
    {
        public string Id { get; set; }
        public string Title { get; set; }
        public string Category { get; set; }
        public string TemplateFile { get; set; }
        public string Description { get; set; }
        public string CompanionSheet { get; set; }
        public bool? SupportsStandaloneMode { get; set; }
        public List<LambdaPackFunctionMetadata> Functions { get; set; } = new List<LambdaPackFunctionMetadata>();
    }

    public sealed class LambdaPackManifestDocument
    {
        public string ProductName { get; set; }
        public string Version { get; set; }
        public string BuildDate { get; set; }
        public string Model { get; set; }
        public string Description { get; set; }
        public List<LambdaPackManifestFileEntry> Files { get; set; } = new List<LambdaPackManifestFileEntry>();
        public List<LambdaPackModuleMetadata> Modules { get; set; } = new List<LambdaPackModuleMetadata>();
    }

    public sealed class InstalledLambdaPackRecord
    {
        public string PackId { get; set; }
        public string DisplayName { get; set; }
        public string Version { get; set; }
        public string Description { get; set; }
        public string RootDirectory { get; set; }
        public bool IsLinkedExternalFolder { get; set; }
        public string SourceOrigin { get; set; }
        public string InstalledUtc { get; set; }
        public bool HashVerified { get; set; }
    }

    public sealed class LambdaPackRegistryDocument
    {
        public int SchemaVersion { get; set; } = 1;
        public List<InstalledLambdaPackRecord> Packs { get; set; } = new List<InstalledLambdaPackRecord>();
    }

    public sealed class LoadedLambdaPackTemplate
    {
        public string PackId { get; set; }
        public string PackDisplayName { get; set; }
        public string FileName { get; set; }
        public string FullPath { get; set; }
        public string Title { get; set; }
        public string Category { get; set; }
        public string Description { get; set; }
        public WorkbookNameScanResult Scan { get; set; }
        public List<DefinedNameSpec> Specs { get; set; } = new List<DefinedNameSpec>();
        public List<string> CompanionSheets { get; set; } = new List<string>();
        public bool HasStandaloneNames => Specs.Any(s => s.SupportsStandaloneMode);
        public bool HasSheetBackedNames => CompanionSheets.Count > 0 || Specs.Any(s => !s.SupportsStandaloneMode || s.HasOptionalCompanionSheet);
    }

    public sealed class LoadedLambdaPack
    {
        public InstalledLambdaPackRecord Record { get; set; }
        public bool IsAvailableOnDisk { get; set; }
        public string LoadError { get; set; }
        public List<LoadedLambdaPackTemplate> Templates { get; set; } = new List<LoadedLambdaPackTemplate>();
        public int TotalNameCount => Templates.Sum(t => t.Specs.Count);
        public string DisplayLabel => string.IsNullOrWhiteSpace(Record?.Version)
            ? (Record?.DisplayName ?? Record?.PackId ?? "Pack")
            : $"{Record.DisplayName} ({Record.Version})";
    }

    public sealed class LambdaPackInstallResult
    {
        public bool Success { get; set; }
        public string Message { get; set; }
        public LoadedLambdaPack Pack { get; set; }
    }

    /// <summary>
    /// 100% offline, local-only Extension Pack manager for Excel LAMBDA &amp; template packs
    /// such as Okely Tax Review (ZIP releases or local template folders).
    /// All paths are validated through <see cref="LocalPathGuard"/> and ZIP extractions enforce
    /// zip-slip protection, extension whitelisting, size/count caps, and manifest SHA-256 verification.
    /// </summary>
    public sealed class LambdaPackStore
    {
        private const long MaxZipBytes = 64L * 1024L * 1024L;
        private const long MaxExtractedTotalBytes = 64L * 1024L * 1024L;
        private const int MaxZipEntries = 200;
        private const int MaxManifestBytes = 2 * 1024 * 1024;
        private const int MaxTemplatesPerPack = 64;

        private static readonly HashSet<string> AllowedPackFileExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".xlsx", ".xlsm", ".json", ".md", ".txt"
        };

        private static readonly Regex SafeSlugRx = new Regex(@"[^a-zA-Z0-9._-]+", RegexOptions.Compiled);

        private readonly string _dataDirectory;
        private readonly string _packsDirectory;
        private readonly string _registryFilePath;
        private readonly string _mutexName;

        public LambdaPackStore(string dataDirectory = null)
        {
            _dataDirectory = string.IsNullOrWhiteSpace(dataDirectory)
                ? SettingsStore.GetDefaultDataDirectory()
                : dataDirectory;
            _packsDirectory = Path.Combine(_dataDirectory, "packs");
            _registryFilePath = Path.Combine(_dataDirectory, "lambda-packs.json");
            _mutexName = TablePresetStore.BuildStoreMutexName("OKO_LambdaPacks_", _dataDirectory);
        }

        public string DataDirectory => _dataDirectory;
        public string PacksDirectory => _packsDirectory;
        public string RegistryFilePath => _registryFilePath;

        public List<InstalledLambdaPackRecord> LoadRegistry()
        {
            for (int attempt = 0; attempt < 4; attempt++)
            {
                try
                {
                    if (!LocalPathGuard.TryValidateLocalPath(_registryFilePath, out string fullPath, out _, requireExistingFile: true))
                    {
                        return new List<InstalledLambdaPackRecord>();
                    }
                    string json = LocalPathGuard.ReadAllTextBounded(fullPath, LocalPathGuard.MaxSmallConfigBytes);
                    var ser = new JavaScriptSerializer { MaxJsonLength = LocalPathGuard.MaxSmallConfigBytes };
                    var doc = ser.Deserialize<LambdaPackRegistryDocument>(json);
                    if (doc?.Packs == null) return new List<InstalledLambdaPackRecord>();
                    return doc.Packs
                        .Where(p => p != null && !string.IsNullOrWhiteSpace(p.PackId) && !string.IsNullOrWhiteSpace(p.RootDirectory))
                        .ToList();
                }
                catch (Exception ex) when ((ex is IOException || ex is UnauthorizedAccessException) && attempt < 3)
                {
                    Thread.Sleep(30);
                }
                catch
                {
                    return new List<InstalledLambdaPackRecord>();
                }
            }
            return new List<InstalledLambdaPackRecord>();
        }

        public LambdaPackInstallResult InstallPackFromZip(string zipFilePath)
        {
            if (!LocalPathGuard.TryValidateLocalPath(zipFilePath, out string safeZipPath, out string pathErr, requireExistingFile: true))
            {
                return new LambdaPackInstallResult { Success = false, Message = "Invalid pack ZIP path: " + pathErr };
            }

            if (!string.Equals(Path.GetExtension(safeZipPath), ".zip", StringComparison.OrdinalIgnoreCase))
            {
                return new LambdaPackInstallResult { Success = false, Message = "Expected a .zip extension pack archive." };
            }

            var zipInfo = new FileInfo(safeZipPath);
            if (zipInfo.Length <= 0 || zipInfo.Length > MaxZipBytes)
            {
                return new LambdaPackInstallResult
                {
                    Success = false,
                    Message = $"Pack archive size ({zipInfo.Length:N0} bytes) exceeds the {MaxZipBytes / (1024 * 1024)} MB safety limit."
                };
            }

            if (!LocalPathGuard.TryValidateLocalPath(_packsDirectory, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safePacksRoot, out string rootErr))
            {
                return new LambdaPackInstallResult { Success = false, Message = "Invalid OKO packs folder: " + rootErr };
            }

            string stageDir = Path.Combine(safePacksRoot, ".stage_" + Guid.NewGuid().ToString("N"));
            try
            {
                Directory.CreateDirectory(safePacksRoot);
                Directory.CreateDirectory(stageDir);

                int extractedFileCount = 0;
                long totalExtractedBytes = 0;
                int workbookCount = 0;

                using (var fs = new FileStream(safeZipPath, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var archive = new ZipArchive(fs, ZipArchiveMode.Read, leaveOpen: false))
                {
                    if (archive.Entries.Count == 0 || archive.Entries.Count > MaxZipEntries)
                    {
                        return new LambdaPackInstallResult
                        {
                            Success = false,
                            Message = $"Pack archive must contain between 1 and {MaxZipEntries} entries."
                        };
                    }

                    string stageFullPrefix = Path.GetFullPath(stageDir).TrimEnd('\\', '/') + Path.DirectorySeparatorChar;
                    foreach (ZipArchiveEntry entry in archive.Entries)
                    {
                        if (string.IsNullOrEmpty(entry.Name)) continue; // directory entry
                        string normalizedRel = entry.FullName.Replace('/', '\\').TrimStart('\\');
                        if (normalizedRel.Contains("..") || normalizedRel.Contains(":") || Path.IsPathRooted(normalizedRel))
                        {
                            return new LambdaPackInstallResult
                            {
                                Success = false,
                                Message = $"Blocked unsafe archive path entry: '{entry.FullName}'."
                            };
                        }

                        string ext = Path.GetExtension(entry.Name);
                        if (!AllowedPackFileExtensions.Contains(ext))
                        {
                            continue; // Skip non-template/non-metadata files safely
                        }

                        string destFile = Path.GetFullPath(Path.Combine(stageDir, normalizedRel));
                        if (!destFile.StartsWith(stageFullPrefix, StringComparison.OrdinalIgnoreCase))
                        {
                            return new LambdaPackInstallResult
                            {
                                Success = false,
                                Message = $"Blocked archive path traversal entry: '{entry.FullName}'."
                            };
                        }

                        string destParent = Path.GetDirectoryName(destFile);
                        if (!string.IsNullOrEmpty(destParent)) Directory.CreateDirectory(destParent);

                        using (Stream src = entry.Open())
                        using (var dst = new FileStream(destFile, FileMode.Create, FileAccess.Write, FileShare.None))
                        {
                            byte[] buf = new byte[16384];
                            int read;
                            while ((read = src.Read(buf, 0, buf.Length)) > 0)
                            {
                                totalExtractedBytes += read;
                                if (totalExtractedBytes > MaxExtractedTotalBytes)
                                {
                                    return new LambdaPackInstallResult
                                    {
                                        Success = false,
                                        Message = $"Extracted pack exceeds {MaxExtractedTotalBytes / (1024 * 1024)} MB safety limit."
                                    };
                                }
                                dst.Write(buf, 0, read);
                            }
                        }

                        extractedFileCount++;
                        if (string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase))
                        {
                            workbookCount++;
                        }
                    }
                }

                if (extractedFileCount == 0 || workbookCount == 0)
                {
                    return new LambdaPackInstallResult
                    {
                        Success = false,
                        Message = "No Excel template workbooks (.xlsx / .xlsm) were found inside the selected ZIP archive."
                    };
                }

                // If archive wrapped everything inside a single top-level subfolder, unwrap cleanly
                string contentRoot = ResolveUnwrappedContentRoot(stageDir);
                LambdaPackManifestDocument manifest = TryLoadManifestFromFolder(contentRoot);

                // Verify SHA-256 hashes declared in manifest.json when present
                bool hashVerified = false;
                if (manifest?.Files != null && manifest.Files.Count > 0)
                {
                    if (!VerifyManifestHashes(contentRoot, manifest, out string hashErr))
                    {
                        return new LambdaPackInstallResult
                        {
                            Success = false,
                            Message = "Pack integrity verification failed: " + hashErr
                        };
                    }
                    hashVerified = true;
                }

                string displayName = !string.IsNullOrWhiteSpace(manifest?.ProductName)
                    ? manifest.ProductName.Trim()
                    : DeriveFriendlyPackName(Path.GetFileNameWithoutExtension(safeZipPath));
                string packId = BuildPackSlug(displayName);
                string version = (manifest?.Version ?? string.Empty).Trim();
                string description = !string.IsNullOrWhiteSpace(manifest?.Description)
                    ? manifest.Description.Trim()
                    : (manifest?.Model ?? string.Empty).Trim();

                string finalDir = Path.Combine(safePacksRoot, packId);
                if (!LocalPathGuard.TryValidateLocalPath(finalDir, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safeFinalDir, out string finalErr))
                {
                    return new LambdaPackInstallResult { Success = false, Message = "Invalid pack install target: " + finalErr };
                }

                InstalledLambdaPackRecord record = null;
                WithStoreLock(() =>
                {
                    if (Directory.Exists(safeFinalDir))
                    {
                        Directory.Delete(safeFinalDir, recursive: true);
                    }
                    CopyDirectoryFiles(contentRoot, safeFinalDir);

                    record = new InstalledLambdaPackRecord
                    {
                        PackId = packId,
                        DisplayName = displayName,
                        Version = version,
                        Description = description,
                        RootDirectory = safeFinalDir,
                        IsLinkedExternalFolder = false,
                        SourceOrigin = Path.GetFileName(safeZipPath),
                        InstalledUtc = DateTimeOffset.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ"),
                        HashVerified = hashVerified
                    };
                    UpsertRegistryUnlocked(record);
                });

                LoadedLambdaPack loaded = LoadSinglePack(record);
                if (loaded.TotalNameCount == 0)
                {
                    return new LambdaPackInstallResult
                    {
                        Success = false,
                        Message = $"Installed '{displayName}', but no importable workbook-scoped LAMBDAs or Defined Names were found in its workbooks."
                    };
                }

                string verifyNote = hashVerified ? " (manifest SHA-256 verified)" : string.Empty;
                return new LambdaPackInstallResult
                {
                    Success = true,
                    Pack = loaded,
                    Message = $"Installed pack '{loaded.DisplayLabel}'{verifyNote}: {loaded.Templates.Count} template(s), {loaded.TotalNameCount} name(s)."
                };
            }
            catch (Exception ex)
            {
                return new LambdaPackInstallResult { Success = false, Message = "Could not install pack ZIP: " + ex.Message };
            }
            finally
            {
                try { if (Directory.Exists(stageDir)) Directory.Delete(stageDir, recursive: true); } catch { }
            }
        }

        public LambdaPackInstallResult LinkPackFolder(string folderPath, string customDisplayName = null)
        {
            if (!LocalPathGuard.TryValidateLocalPath(folderPath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safeDir, out string pathErr))
            {
                return new LambdaPackInstallResult { Success = false, Message = "Invalid pack folder path: " + pathErr };
            }
            if (!Directory.Exists(safeDir))
            {
                return new LambdaPackInstallResult { Success = false, Message = "Pack folder does not exist: " + safeDir };
            }

            List<string> workbooks = DiscoverPackWorkbooks(safeDir);
            if (workbooks.Count == 0)
            {
                return new LambdaPackInstallResult
                {
                    Success = false,
                    Message = "No .xlsx or .xlsm template workbooks were found in the selected folder (or its templates/ or dist/ subfolder)."
                };
            }

            LambdaPackManifestDocument manifest = TryLoadManifestFromFolder(safeDir);
            bool hashVerified = false;
            if (manifest?.Files != null && manifest.Files.Count > 0)
            {
                string manifestBase = ResolveManifestDirectory(safeDir);
                if (VerifyManifestHashes(manifestBase, manifest, out string hashErr))
                {
                    hashVerified = true;
                }
                else
                {
                    return new LambdaPackInstallResult
                    {
                        Success = false,
                        Message = "Pack folder manifest verification failed: " + hashErr
                    };
                }
            }

            string folderLeaf = Path.GetFileName(safeDir.TrimEnd('\\', '/'));
            string displayName = !string.IsNullOrWhiteSpace(customDisplayName)
                ? customDisplayName.Trim()
                : (!string.IsNullOrWhiteSpace(manifest?.ProductName)
                    ? manifest.ProductName.Trim()
                    : DeriveFriendlyPackName(folderLeaf));
            string packId = BuildPackSlug(displayName);
            string version = (manifest?.Version ?? string.Empty).Trim();
            string description = !string.IsNullOrWhiteSpace(manifest?.Description)
                ? manifest.Description.Trim()
                : (manifest?.Model ?? string.Empty).Trim();

            var record = new InstalledLambdaPackRecord
            {
                PackId = packId,
                DisplayName = displayName,
                Version = version,
                Description = description,
                RootDirectory = safeDir,
                IsLinkedExternalFolder = true,
                SourceOrigin = safeDir,
                InstalledUtc = DateTimeOffset.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ"),
                HashVerified = hashVerified
            };

            WithStoreLock(() => UpsertRegistryUnlocked(record));
            LoadedLambdaPack loaded = LoadSinglePack(record);

            if (loaded.TotalNameCount == 0)
            {
                return new LambdaPackInstallResult
                {
                    Success = false,
                    Message = $"Linked '{displayName}', but no importable workbook-scoped LAMBDAs or Defined Names were found in its workbooks."
                };
            }

            string verifyNote = hashVerified ? " (manifest SHA-256 verified)" : string.Empty;
            return new LambdaPackInstallResult
            {
                Success = true,
                Pack = loaded,
                Message = $"Linked local pack '{loaded.DisplayLabel}'{verifyNote}: {loaded.Templates.Count} template(s), {loaded.TotalNameCount} name(s)."
            };
        }

        public bool RemovePack(string packId)
        {
            if (string.IsNullOrWhiteSpace(packId)) return false;
            bool removed = false;
            string ownedFolderToDelete = null;

            WithStoreLock(() =>
            {
                List<InstalledLambdaPackRecord> list = LoadRegistry();
                InstalledLambdaPackRecord existing = list.FirstOrDefault(p => string.Equals(p.PackId, packId, StringComparison.OrdinalIgnoreCase));
                if (existing == null) return;

                list.RemoveAll(p => string.Equals(p.PackId, packId, StringComparison.OrdinalIgnoreCase));
                SaveRegistryUnlocked(list);
                removed = true;

                if (!existing.IsLinkedExternalFolder &&
                    !string.IsNullOrWhiteSpace(existing.RootDirectory) &&
                    existing.RootDirectory.StartsWith(Path.GetFullPath(_packsDirectory), StringComparison.OrdinalIgnoreCase))
                {
                    ownedFolderToDelete = existing.RootDirectory;
                }
            });

            if (!string.IsNullOrEmpty(ownedFolderToDelete) && Directory.Exists(ownedFolderToDelete))
            {
                try { Directory.Delete(ownedFolderToDelete, recursive: true); } catch { }
            }
            return removed;
        }

        public List<LoadedLambdaPack> LoadAllPacks()
        {
            var records = LoadRegistry();
            var loaded = new List<LoadedLambdaPack>();
            foreach (var rec in records)
            {
                loaded.Add(LoadSinglePack(rec));
            }
            return loaded;
        }

        public List<DefinedNameSpec> LoadAllPackDefinedNameSpecs()
        {
            var specs = new List<DefinedNameSpec>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (LoadedLambdaPack pack in LoadAllPacks())
            {
                if (!pack.IsAvailableOnDisk) continue;
                foreach (LoadedLambdaPackTemplate tpl in pack.Templates)
                {
                    foreach (DefinedNameSpec spec in tpl.Specs)
                    {
                        if (seen.Add(spec.Name))
                        {
                            specs.Add(spec);
                        }
                    }
                }
            }
            return specs;
        }

        public LoadedLambdaPackTemplate FindTemplate(string packId, string templateFileName)
        {
            if (string.IsNullOrWhiteSpace(packId) || string.IsNullOrWhiteSpace(templateFileName)) return null;
            foreach (LoadedLambdaPack pack in LoadAllPacks())
            {
                if (!string.Equals(pack.Record?.PackId, packId, StringComparison.OrdinalIgnoreCase)) continue;
                return pack.Templates.FirstOrDefault(t =>
                    string.Equals(t.FileName, templateFileName, StringComparison.OrdinalIgnoreCase));
            }
            return null;
        }

        private LoadedLambdaPack LoadSinglePack(InstalledLambdaPackRecord record)
        {
            var pack = new LoadedLambdaPack { Record = record };
            if (record == null || string.IsNullOrWhiteSpace(record.RootDirectory))
            {
                pack.LoadError = "Missing pack folder path.";
                return pack;
            }

            if (!LocalPathGuard.TryValidateLocalPath(record.RootDirectory, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safeDir, out string pathErr))
            {
                pack.LoadError = "Blocked unsafe pack folder: " + pathErr;
                return pack;
            }
            if (!Directory.Exists(safeDir))
            {
                pack.LoadError = "Pack folder not found on disk.";
                return pack;
            }

            pack.IsAvailableOnDisk = true;
            LambdaPackManifestDocument manifest = TryLoadManifestFromFolder(safeDir);
            if (manifest != null)
            {
                if (!string.IsNullOrWhiteSpace(manifest.Version)) record.Version = manifest.Version.Trim();
                if (!string.IsNullOrWhiteSpace(manifest.ProductName) && string.IsNullOrWhiteSpace(record.DisplayName))
                {
                    record.DisplayName = manifest.ProductName.Trim();
                }
            }

            var moduleByFile = new Dictionary<string, LambdaPackModuleMetadata>(StringComparer.OrdinalIgnoreCase);
            if (manifest?.Modules != null)
            {
                foreach (var mod in manifest.Modules)
                {
                    if (!string.IsNullOrWhiteSpace(mod?.TemplateFile))
                    {
                        moduleByFile[Path.GetFileName(mod.TemplateFile)] = mod;
                    }
                }
            }

            List<string> workbooks = DiscoverPackWorkbooks(safeDir);
            foreach (string wbPath in workbooks.Take(MaxTemplatesPerPack))
            {
                try
                {
                    WorkbookNameScanResult scan = WorkbookNameImporter.ScanOpenXmlFile(wbPath);
                    if (scan.Names.Count == 0) continue;

                    string fileName = Path.GetFileName(wbPath);
                    moduleByFile.TryGetValue(fileName, out LambdaPackModuleMetadata modMeta);

                    var fnMetaByName = new Dictionary<string, LambdaPackFunctionMetadata>(StringComparer.OrdinalIgnoreCase);
                    if (modMeta?.Functions != null)
                    {
                        foreach (var fn in modMeta.Functions)
                        {
                            if (!string.IsNullOrWhiteSpace(fn?.Name)) fnMetaByName[fn.Name] = fn;
                        }
                    }

                    string tplTitle = !string.IsNullOrWhiteSpace(modMeta?.Title)
                        ? modMeta.Title.Trim()
                        : DeriveFriendlyPackName(Path.GetFileNameWithoutExtension(fileName));
                    string tplCategory = !string.IsNullOrWhiteSpace(modMeta?.Category)
                        ? $"{record.DisplayName}: {modMeta.Category.Trim()}"
                        : $"{record.DisplayName}: {tplTitle}";

                    var companionSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    if (!string.IsNullOrWhiteSpace(modMeta?.CompanionSheet))
                    {
                        companionSheets.Add(modMeta.CompanionSheet.Trim());
                    }
                    foreach (string s in WorkbookNameImporter.ResolveRequiredSheets(scan.Names))
                    {
                        companionSheets.Add(s);
                    }
                    if (companionSheets.Count == 0 && scan.SheetNames.Count == 1)
                    {
                        companionSheets.Add(scan.SheetNames[0]);
                    }

                    var tpl = new LoadedLambdaPackTemplate
                    {
                        PackId = record.PackId,
                        PackDisplayName = record.DisplayName,
                        FileName = fileName,
                        FullPath = wbPath,
                        Title = tplTitle,
                        Category = tplCategory,
                        Description = (modMeta?.Description ?? string.Empty).Trim(),
                        Scan = scan,
                        CompanionSheets = companionSheets.OrderBy(s => s, StringComparer.OrdinalIgnoreCase).ToList()
                    };

                    foreach (ImportedDefinedNameSpec imp in scan.Names)
                    {
                        fnMetaByName.TryGetValue(imp.Name, out LambdaPackFunctionMetadata fnMeta);
                        var sigs = DefinedNameCatalog.ExtractLambdaParameterSignatures(imp.Formula);

                        bool refsSheet = imp.RequiresCompanionSheet;
                        bool supportsStandalone;
                        if (fnMeta?.StandaloneCapable.HasValue == true)
                        {
                            supportsStandalone = fnMeta.StandaloneCapable.Value;
                        }
                        else if (modMeta?.SupportsStandaloneMode.HasValue == true && !refsSheet)
                        {
                            supportsStandalone = modMeta.SupportsStandaloneMode.Value;
                        }
                        else
                        {
                            supportsStandalone = !refsSheet;
                        }

                        string[] reqSheets = imp.RequiresCompanionSheet
                            ? imp.ReferencedSheets
                            : (modMeta != null && !string.IsNullOrWhiteSpace(modMeta.CompanionSheet) && supportsStandalone
                                ? new[] { modMeta.CompanionSheet.Trim() }
                                : new string[0]);

                        string desc = !string.IsNullOrWhiteSpace(fnMeta?.Description)
                            ? fnMeta.Description.Trim()
                            : (!string.IsNullOrWhiteSpace(imp.Comment)
                                ? imp.Comment.Trim()
                                : $"From {record.DisplayName} ({fileName}).");

                        string cat = !string.IsNullOrWhiteSpace(fnMeta?.Category)
                            ? $"{record.DisplayName}: {fnMeta.Category.Trim()}"
                            : tplCategory;

                        tpl.Specs.Add(new DefinedNameSpec
                        {
                            Name = imp.Name,
                            Category = cat,
                            Description = desc,
                            Formula = imp.Formula,
                            Parameters = sigs.Select(p => p.Name).ToArray(),
                            Dependencies = imp.Dependencies ?? new string[0],
                            IsImportedCustom = true,
                            SourceWorkbook = fileName,
                            PackId = record.PackId,
                            PackDisplayName = record.DisplayName,
                            TemplatePath = wbPath,
                            TemplateFileName = fileName,
                            RequiredCompanionSheets = reqSheets,
                            SupportsStandaloneMode = supportsStandalone,
                            ExampleFormula = (fnMeta?.ExampleFormula ?? string.Empty).Trim()
                        });
                    }

                    pack.Templates.Add(tpl);
                }
                catch (Exception ex)
                {
                    OkoDiagnostics.LogException("LambdaPackStore.LoadTemplate:" + Path.GetFileName(wbPath), ex);
                }
            }

            return pack;
        }

        private static List<string> DiscoverPackWorkbooks(string rootDir)
        {
            var found = new List<string>();
            var seenNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // Check root first, then common pack subfolders (dist, templates) without unbounded recursion
            string[] candidateDirs =
            {
                rootDir,
                Path.Combine(rootDir, "templates"),
                Path.Combine(rootDir, "dist")
            };

            foreach (string dir in candidateDirs)
            {
                if (!Directory.Exists(dir)) continue;
                if (LocalPathGuard.HasReparsePointInChain(dir, out _)) continue;
                foreach (string file in Directory.GetFiles(dir, "*.*", SearchOption.TopDirectoryOnly)
                    .OrderBy(f => Path.GetFileName(f), StringComparer.OrdinalIgnoreCase))
                {
                    string name = Path.GetFileName(file);
                    if (name.StartsWith("~$", StringComparison.Ordinal)) continue;
                    string ext = Path.GetExtension(file);
                    if (!string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                    if (seenNames.Add(name))
                    {
                        found.Add(file);
                    }
                }
            }
            return found;
        }

        private static string ResolveManifestDirectory(string rootDir)
        {
            foreach (string candidate in new[] { rootDir, Path.Combine(rootDir, "dist") })
            {
                if (File.Exists(Path.Combine(candidate, "lambda-pack.json")) ||
                    File.Exists(Path.Combine(candidate, "manifest.json")))
                {
                    return candidate;
                }
            }
            return rootDir;
        }

        private static LambdaPackManifestDocument TryLoadManifestFromFolder(string rootDir)
        {
            string[] candidates =
            {
                Path.Combine(rootDir, "lambda-pack.json"),
                Path.Combine(rootDir, "manifest.json"),
                Path.Combine(rootDir, "dist", "lambda-pack.json"),
                Path.Combine(rootDir, "dist", "manifest.json")
            };

            foreach (string path in candidates)
            {
                try
                {
                    if (!LocalPathGuard.TryValidateLocalPath(path, out string safePath, out _, requireExistingFile: true))
                    {
                        continue;
                    }
                    string json = LocalPathGuard.ReadAllTextBounded(safePath, MaxManifestBytes);
                    var ser = new JavaScriptSerializer { MaxJsonLength = MaxManifestBytes };
                    var doc = ser.Deserialize<LambdaPackManifestDocument>(json);
                    if (doc != null) return doc;
                }
                catch { }
            }
            return null;
        }

        private static bool VerifyManifestHashes(string baseDir, LambdaPackManifestDocument manifest, out string error)
        {
            error = string.Empty;
            if (manifest?.Files == null || manifest.Files.Count == 0) return true;

            using (var sha = SHA256.Create())
            {
                foreach (LambdaPackManifestFileEntry entry in manifest.Files)
                {
                    if (entry == null || string.IsNullOrWhiteSpace(entry.FileName)) continue;
                    string safeName = Path.GetFileName(entry.FileName);
                    string candidate = Path.Combine(baseDir, safeName);
                    if (!File.Exists(candidate))
                    {
                        // Also check templates/ and rules/ when linking directly to a repo root
                        string inTemplates = Path.Combine(baseDir, "templates", safeName);
                        string inRules = Path.Combine(baseDir, "rules", safeName);
                        if (File.Exists(inTemplates)) candidate = inTemplates;
                        else if (File.Exists(inRules)) candidate = inRules;
                        else
                        {
                            error = $"Manifest file '{safeName}' is missing.";
                            return false;
                        }
                    }

                    if (!LocalPathGuard.TryValidateLocalPath(candidate, out string safeFile, out string pathErr, requireExistingFile: true))
                    {
                        error = pathErr;
                        return false;
                    }

                    if (!string.IsNullOrWhiteSpace(entry.Sha256))
                    {
                        using (var fs = new FileStream(safeFile, FileMode.Open, FileAccess.Read, FileShare.Read))
                        {
                            byte[] hash = sha.ComputeHash(fs);
                            string actualHex = BitConverter.ToString(hash).Replace("-", string.Empty).ToLowerInvariant();
                            if (!string.Equals(actualHex, entry.Sha256.Trim(), StringComparison.OrdinalIgnoreCase))
                            {
                                error = $"SHA-256 mismatch for '{safeName}'.";
                                return false;
                            }
                        }
                    }
                }
            }
            return true;
        }

        private static string ResolveUnwrappedContentRoot(string stageDir)
        {
            string[] topFiles = Directory.GetFiles(stageDir, "*.*", SearchOption.TopDirectoryOnly);
            string[] topDirs = Directory.GetDirectories(stageDir, "*", SearchOption.TopDirectoryOnly);
            if (topFiles.Length == 0 && topDirs.Length == 1)
            {
                return topDirs[0];
            }
            return stageDir;
        }

        private static void CopyDirectoryFiles(string sourceDir, string destDir)
        {
            Directory.CreateDirectory(destDir);
            foreach (string file in Directory.GetFiles(sourceDir, "*.*", SearchOption.TopDirectoryOnly))
            {
                File.Copy(file, Path.Combine(destDir, Path.GetFileName(file)), overwrite: true);
            }
            foreach (string sub in Directory.GetDirectories(sourceDir, "*", SearchOption.TopDirectoryOnly))
            {
                CopyDirectoryFiles(sub, Path.Combine(destDir, Path.GetFileName(sub)));
            }
        }

        private static string DeriveFriendlyPackName(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return "Custom LAMBDA Pack";
            string cleaned = raw.Replace('_', ' ').Replace('-', ' ').Trim();
            cleaned = Regex.Replace(cleaned, @"\s+", " ");
            return cleaned;
        }

        private static string BuildPackSlug(string displayName)
        {
            string slug = SafeSlugRx.Replace((displayName ?? "pack").Trim().ToLowerInvariant(), "-").Trim('-');
            if (string.IsNullOrEmpty(slug)) slug = "pack";
            if (slug.Length > 48) slug = slug.Substring(0, 48).TrimEnd('-');
            return slug;
        }

        private void UpsertRegistryUnlocked(InstalledLambdaPackRecord record)
        {
            List<InstalledLambdaPackRecord> current = LoadRegistry();
            int idx = current.FindIndex(p => string.Equals(p.PackId, record.PackId, StringComparison.OrdinalIgnoreCase));
            if (idx >= 0) current[idx] = record;
            else current.Add(record);
            SaveRegistryUnlocked(current);
        }

        private void SaveRegistryUnlocked(List<InstalledLambdaPackRecord> records)
        {
            if (!LocalPathGuard.TryValidateLocalPath(_registryFilePath, out string fullPath, out string pathErr))
            {
                throw new InvalidOperationException(pathErr);
            }
            string dir = Path.GetDirectoryName(fullPath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);

            var doc = new LambdaPackRegistryDocument
            {
                SchemaVersion = 1,
                Packs = records.OrderBy(r => r.DisplayName, StringComparer.OrdinalIgnoreCase).ToList()
            };
            var ser = new JavaScriptSerializer { MaxJsonLength = LocalPathGuard.MaxSmallConfigBytes };
            LocalPathGuard.WriteAllTextAtomic(fullPath, ser.Serialize(doc));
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
                    if (!acquired) throw new TimeoutException("Timed out waiting for OKO lambda-packs lock.");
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
