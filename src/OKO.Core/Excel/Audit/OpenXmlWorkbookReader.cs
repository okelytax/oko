using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace OKO.Core.Excel.Audit
{
    /// <summary>
    /// Pure, zero-COM, security-hardened Open XML (.xlsx / .xlsm) workbook reader built on
    /// .NET Framework 4.8 <see cref="ZipArchive"/> and forward-only streaming <see cref="XmlReader"/>.
    /// Protects against XXE/DTDs, spoofed-length ZIP bombs (via actual streaming byte budgets),
    /// duplicate critical ZIP parts, OPC path traversal, and DOM memory explosions. Supports both
    /// Transitional and Strict Open XML, two-pass shared formulas, Data Tables, CSE arrays,
    /// phonetic-safe string reading, worksheet comments/tables/pivots, DDE/OLE links, and
    /// <c>vbaProject.bin</c> SHA-256 hashing without opening Excel or enabling macros.
    /// </summary>
    public static class OpenXmlWorkbookReader
    {
        private const long MaxArchiveFileBytes = 100L * 1024L * 1024L;
        private const long MaxPartUncompressedBytes = 64L * 1024L * 1024L;
        private const long MaxSmallXmlPartBytes = 4L * 1024L * 1024L;
        private const long MaxTotalWorkbookUncompressedBytes = 128L * 1024L * 1024L;
        private const long MaxXmlCharacters = 64L * 1024L * 1024L;
        private const int MaxZipEntries = 4096;
        private const int MaxSheets = 256;
        private const int MaxSharedStrings = 500000;
        private const int MaxCellStringChars = 32767;
        private const int DefaultMaxCellsPerSheet = 250000;
        private const int MaxTotalWorkbookCells = 1000000;
        private const int MaxFormulaChars = 16384;
        private const long MaxExpandedFormulaChars = 32L * 1024L * 1024L;

        private static readonly HashSet<string> ReservedDosDeviceNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "CON", "PRN", "AUX", "NUL",
            "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
            "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
        };

        private static readonly byte[] Ole2Magic = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };
        private static readonly Regex XstringEscapeRegex = new Regex(@"_x([0-9A-Fa-f]{4})_", RegexOptions.Compiled);

        private sealed class ByteBudget
        {
            public long Remaining;
            public ByteBudget(long total) { Remaining = total; }
        }

        /// <summary>
        /// Enforces per-part and workbook-wide uncompressed byte caps directly on stream reads so
        /// spoofed ZIP Central Directory <c>entry.Length</c> headers cannot trigger decompression bombs.
        /// </summary>
        private sealed class BoundedReadStream : Stream
        {
            private readonly Stream _inner;
            private readonly ByteBudget _workbookBudget;
            private long _partRemaining;

            public BoundedReadStream(Stream inner, long partMaxBytes, ByteBudget workbookBudget)
            {
                _inner = inner;
                _partRemaining = partMaxBytes;
                _workbookBudget = workbookBudget;
            }

            public override bool CanRead => true;
            public override bool CanSeek => false;
            public override bool CanWrite => false;
            public override long Length => throw new NotSupportedException();
            public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
            public override void Flush() { }
            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
            public override void SetLength(long value) => throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

            public override int Read(byte[] buffer, int offset, int count)
            {
                int read = _inner.Read(buffer, offset, count);
                if (read > 0)
                {
                    _partRemaining -= read;
                    _workbookBudget.Remaining -= read;
                    if (_partRemaining < 0 || _workbookBudget.Remaining < 0)
                    {
                        throw new InvalidDataException("Open XML part exceeded uncompressed size safety limit.");
                    }
                }
                return read;
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing) _inner.Dispose();
                base.Dispose(disposing);
            }
        }

        private sealed class SharedMasterInfo
        {
            public string Formula;
            public string FormulaR1C1;
            public int MasterRow;
            public int MasterCol;
            public bool HasRefAttribute;
        }

        private sealed class SheetManifestEntry
        {
            public string Name;
            public string RelId;
            public SheetVisibilityKind Visibility;
            public bool IsWorksheet;
        }

        /// <summary>
        /// Validates and normalizes a local workbook path before any filesystem probe or open.
        /// Strips optional Windows Explorer "Copy as path" quotes, rejects Windows device/pipe paths
        /// (including forward-slash variants like <c>//?/</c>), UNC/WebDAV network paths (preventing
        /// outbound Net-NTLMv2 credential leaks), DOS reserved device names, directories, and reparse points.
        /// </summary>
        public static string ValidateLocalWorkbookPath(string filePath, bool requireWorkbookExtension = false)
        {
            if (string.IsNullOrWhiteSpace(filePath))
            {
                throw new ArgumentException("File path is required.", nameof(filePath));
            }
            string s = filePath.Trim();
            if (s.Length >= 2 && s[0] == '"' && s[s.Length - 1] == '"')
            {
                s = s.Substring(1, s.Length - 2).Trim();
            }
            if (string.IsNullOrWhiteSpace(s))
            {
                throw new ArgumentException("File path is required.", nameof(filePath));
            }
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] < 0x20) throw new ArgumentException("File path contains invalid control characters.", nameof(filePath));
            }

            string norm = s.Replace('/', '\\');
            if (norm.StartsWith(@"\\.\", StringComparison.Ordinal) ||
                norm.StartsWith(@"\\?\", StringComparison.Ordinal) ||
                norm.StartsWith(@"\??\", StringComparison.Ordinal))
            {
                throw new ArgumentException("Windows device and pipe paths are not supported.", nameof(filePath));
            }
            if (norm.StartsWith(@"\\", StringComparison.Ordinal))
            {
                throw new ArgumentException("Network UNC and WebDAV paths are blocked to prevent outbound credential leaks. Copy the workbook locally first.", nameof(filePath));
            }
            if (norm.IndexOf("::", StringComparison.Ordinal) >= 0)
            {
                throw new ArgumentException("Invalid file path syntax.", nameof(filePath));
            }

            // Reject DOS reserved device names (CON, NUL, AUX, PRN, COM1-9, LPT1-9) in any path segment
            foreach (string rawSeg in norm.Split(new[] { '\\' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string seg = rawSeg.TrimEnd(' ', '.');
                int dot = seg.IndexOf('.');
                string baseName = dot >= 0 ? seg.Substring(0, dot) : seg;
                if (ReservedDosDeviceNames.Contains(baseName))
                {
                    throw new ArgumentException($"Reserved Windows device name '{baseName}' is not allowed.", nameof(filePath));
                }
            }

            string fullPath = Path.GetFullPath(norm);
            if (fullPath.StartsWith(@"\\", StringComparison.Ordinal))
            {
                throw new ArgumentException("Network UNC paths are not supported. Copy the workbook locally first.", nameof(filePath));
            }

            if (requireWorkbookExtension &&
                !fullPath.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) &&
                !fullPath.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException("Only local .xlsx and .xlsm workbook files are supported.", nameof(filePath));
            }

            return fullPath;
        }

        public static bool TryValidateLocalWorkbookPath(string filePath, bool requireWorkbookExtension, out string normalizedPath)
        {
            normalizedPath = string.Empty;
            try
            {
                normalizedPath = ValidateLocalWorkbookPath(filePath, requireWorkbookExtension);
                return true;
            }
            catch
            {
                return false;
            }
        }

        public static WorkbookSnapshot ReadFromFile(string filePath, int maxCellsPerSheet = DefaultMaxCellsPerSheet, bool compareOnly = false)
        {
            string fullPath = ValidateLocalWorkbookPath(filePath, requireWorkbookExtension: false);
            if (Directory.Exists(fullPath))
            {
                throw new ArgumentException("Selected path is a directory, not an Excel workbook file.", nameof(filePath));
            }
            if (!File.Exists(fullPath)) throw new FileNotFoundException("Workbook file not found.", fullPath);

            FileAttributes attrs = File.GetAttributes(fullPath);
            if ((attrs & FileAttributes.ReparsePoint) != 0)
            {
                throw new InvalidDataException("Symbolic links and reparse-point workbook files are blocked for security. Copy the workbook directly to a local folder.");
            }

            using (var fs = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                if (fs.Length > MaxArchiveFileBytes)
                {
                    throw new InvalidDataException($"Workbook file exceeds the {MaxArchiveFileBytes / (1024 * 1024)} MB offline compare safety limit.");
                }
                var snap = ReadFromStream(fs, Path.GetFileName(fullPath), maxCellsPerSheet, compareOnly);
                snap.FullPath = fullPath;
                return snap;
            }
        }

        public static WorkbookSnapshot ReadFromStream(Stream stream, string workbookName = "Workbook.xlsx", int maxCellsPerSheet = DefaultMaxCellsPerSheet, bool compareOnly = false)
        {
            if (stream == null) throw new ArgumentNullException(nameof(stream));
            if (maxCellsPerSheet <= 0) maxCellsPerSheet = DefaultMaxCellsPerSheet;

            // Sniff OLE2 magic bytes to produce clear, actionable error messages for encrypted .xlsx or legacy .xls files
            if (stream.CanSeek)
            {
                long startPos = stream.Position;
                byte[] header = new byte[8];
                int read = stream.Read(header, 0, 8);
                stream.Position = startPos;
                if (read == 8 && MatchesMagic(header, Ole2Magic))
                {
                    bool isXls = (workbookName ?? string.Empty).EndsWith(".xls", StringComparison.OrdinalIgnoreCase);
                    throw new InvalidDataException(isXls
                        ? "Legacy binary .xls files are not supported by Open XML Compare. Save a copy as .xlsx or .xlsm first."
                        : "This workbook is encrypted or password-protected (OLE2 container, such as password or sensitivity-label encryption). Save an unencrypted copy or remove the password to compare offline.");
                }
            }

            var snapshot = new WorkbookSnapshot
            {
                WorkbookName = string.IsNullOrWhiteSpace(workbookName) ? "Workbook.xlsx" : workbookName,
                CapturedUtc = DateTime.UtcNow
            };
            var budget = new ByteBudget(MaxTotalWorkbookUncompressedBytes);

            ZipArchive zip;
            try
            {
                zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
            }
            catch (InvalidDataException ex)
            {
                throw new InvalidDataException("File is not a valid Open XML (.xlsx/.xlsm) ZIP archive: " + ex.Message, ex);
            }

            using (zip)
            {
                if (zip.Entries.Count > MaxZipEntries)
                {
                    throw new InvalidDataException($"Archive contains {zip.Entries.Count:N0} ZIP entries, exceeding safety limit ({MaxZipEntries:N0}).");
                }

                // Pre-index all ZIP entries once with canonical OPC normalization & strict package-wide uniqueness (ECMA-376 Part 2 §9.1.1)!
                var entryMap = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
                foreach (var entry in zip.Entries)
                {
                    if (string.IsNullOrWhiteSpace(entry.FullName) ||
                        entry.FullName.EndsWith("/", StringComparison.Ordinal) ||
                        entry.FullName.EndsWith("\\", StringComparison.Ordinal))
                    {
                        continue;
                    }
                    string norm = ResolveOpcPartPath(string.Empty, entry.FullName);
                    if (string.IsNullOrEmpty(norm))
                    {
                        throw new InvalidDataException($"Archive contains an unsafe OPC entry path '{entry.FullName}'.");
                    }
                    if (entryMap.ContainsKey(norm))
                    {
                        throw new InvalidDataException($"Archive contains duplicate Open XML part '{norm}'.");
                    }
                    entryMap[norm] = entry;
                }

                if (entryMap.ContainsKey("xl/workbook.bin") && !entryMap.ContainsKey("xl/workbook.xml"))
                {
                    throw new InvalidDataException("Binary .xlsb files are not supported by Open XML Compare. Save a copy as .xlsx or .xlsm first.");
                }

                // 1. Discover workbook part via _rels/.rels (fallback to xl/workbook.xml)
                string workbookPath = DiscoverWorkbookPath(entryMap, budget);
                string workbookDir = GetZipDirectory(workbookPath);
                string workbookRelsPath = CombineZipRelsPath(workbookPath);

                // 2. Parse workbook relationships (skipping TargetMode="External" for internal parts)
                var relMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                var worksheetRelIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var externalLinkByRelId = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                var vbaRelTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                string sharedStringsPath = null;
                string metadataPath = null;

                if (entryMap.TryGetValue(workbookRelsPath, out ZipArchiveEntry wbRelsEntry))
                {
                    XDocument relDoc = LoadSmallEntryXml(wbRelsEntry, budget);
                    foreach (var rel in relDoc.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
                    {
                        string id = (string)rel.Attribute("Id");
                        string target = (string)rel.Attribute("Target");
                        string type = (string)rel.Attribute("Type") ?? string.Empty;
                        string mode = (string)rel.Attribute("TargetMode") ?? string.Empty;
                        if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(target)) continue;
                        if (string.Equals(mode, "External", StringComparison.OrdinalIgnoreCase)) continue;

                        string resolved = ResolveOpcPartPath(workbookDir, target);
                        if (string.IsNullOrEmpty(resolved)) continue;
                        relMap[id] = resolved;

                        if (IsRelationshipType(type, "/worksheet"))
                        {
                            worksheetRelIds.Add(id);
                        }
                        else if (IsRelationshipType(type, "/externalLink"))
                        {
                            externalLinkByRelId[id] = resolved;
                        }
                        else if (IsRelationshipType(type, "/sharedStrings"))
                        {
                            sharedStringsPath = resolved;
                        }
                        else if (IsRelationshipType(type, "/vbaProject"))
                        {
                            vbaRelTargets.Add(resolved);
                        }
                        else if (IsRelationshipType(type, "/sheetMetadata"))
                        {
                            metadataPath = resolved;
                        }
                    }
                }

                // 3. Check VBA project presence & streaming SHA-256 hash (resilient against decoy /vbaProject rels!)
                var existingVbaParts = new HashSet<string>(vbaRelTargets.Where(p => entryMap.ContainsKey(p)), StringComparer.OrdinalIgnoreCase);
                if (entryMap.ContainsKey("xl/vbaProject.bin"))
                {
                    existingVbaParts.Add("xl/vbaProject.bin");
                }
                if (existingVbaParts.Count > 1)
                {
                    throw new InvalidDataException("Archive contains multiple distinct VBA project parts.");
                }
                string vbaPath = existingVbaParts.Count == 1 ? existingVbaParts.First() : "xl/vbaProject.bin";
                if (entryMap.TryGetValue(vbaPath, out ZipArchiveEntry vbaEntry))
                {
                    snapshot.HasVbaProject = true;
                    snapshot.VbaProjectSha256 = ComputeEntrySha256Bounded(vbaEntry, budget);
                }

                // 4. Parse workbook.xml (supports both Transitional & Strict namespaces!)
                if (!entryMap.TryGetValue(workbookPath, out ZipArchiveEntry wbEntry))
                {
                    throw new InvalidDataException($"Invalid .xlsx/.xlsm file: {workbookPath} is missing.");
                }
                XDocument wbDoc = LoadSmallEntryXml(wbEntry, budget);
                XElement wbRoot = wbDoc.Root;

                var wbPr = wbRoot.Elements().FirstOrDefault(e => e.Name.LocalName == "workbookPr");
                if (wbPr != null && IsTruthyXmlBool((string)wbPr.Attribute("date1904")))
                {
                    snapshot.IsDate1904 = true;
                }

                // 5. External links in exact <externalReferences> [1]..[N] document order (plus any remaining rels)
                var orderedExtPaths = new List<string>();
                var seenExtPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var extRefsEl = wbRoot.Elements().FirstOrDefault(e => e.Name.LocalName == "externalReferences");
                if (extRefsEl != null)
                {
                    foreach (var erEl in extRefsEl.Elements().Where(e => e.Name.LocalName == "externalReference"))
                    {
                        string erId = erEl.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value ?? string.Empty;
                        if (!string.IsNullOrEmpty(erId) &&
                            externalLinkByRelId.TryGetValue(erId, out string extPath) &&
                            seenExtPaths.Add(extPath))
                        {
                            orderedExtPaths.Add(extPath);
                        }
                    }
                }
                foreach (string extPath in externalLinkByRelId.Values)
                {
                    if (seenExtPaths.Add(extPath)) orderedExtPaths.Add(extPath);
                }
                foreach (string extPartPath in orderedExtPaths)
                {
                    CollectExternalLinks(entryMap, extPartPath, budget, snapshot.ExternalLinkSources);
                }

                int activeTabIdx = 0;
                var wbView = wbRoot.Elements().FirstOrDefault(e => e.Name.LocalName == "bookViews")
                    ?.Elements().FirstOrDefault(e => e.Name.LocalName == "workbookView");
                if (wbView != null && int.TryParse((string)wbView.Attribute("activeTab"), NumberStyles.None, CultureInfo.InvariantCulture, out int at))
                {
                    activeTabIdx = at;
                }

                // Keep ALL <sheet> entries in sheetOrder for accurate localSheetId & activeTab indexing,
                // while marking true /worksheet parts (skipping Chart/Dialog/Macro sheets to match Excel COM Worksheets!).
                var sheetOrder = new List<SheetManifestEntry>();
                var seenSheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var sheetsEl = wbRoot.Elements().FirstOrDefault(e => e.Name.LocalName == "sheets");
                if (sheetsEl != null)
                {
                    foreach (var shEl in sheetsEl.Elements().Where(e => e.Name.LocalName == "sheet"))
                    {
                        if (sheetOrder.Count >= MaxSheets)
                        {
                            snapshot.Warnings.Add($"Workbook exceeded {MaxSheets} sheets; remaining sheets were skipped.");
                            break;
                        }
                        string name = (string)shEl.Attribute("name") ?? ("Sheet" + (sheetOrder.Count + 1));
                        if (!seenSheetNames.Add(name))
                        {
                            snapshot.Warnings.Add($"Duplicate worksheet name '{name}' skipped.");
                            continue;
                        }
                        string state = (string)shEl.Attribute("state") ?? "visible";
                        SheetVisibilityKind vis = string.Equals(state, "veryHidden", StringComparison.OrdinalIgnoreCase)
                            ? SheetVisibilityKind.VeryHidden
                            : string.Equals(state, "hidden", StringComparison.OrdinalIgnoreCase)
                                ? SheetVisibilityKind.Hidden
                                : SheetVisibilityKind.Visible;

                        // Match r:id across both Transitional and Strict relationship namespaces
                        string rId = shEl.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value ?? string.Empty;
                        bool isWorksheet = worksheetRelIds.Count == 0
                            ? (!relMap.TryGetValue(rId, out string p) || p.IndexOf("chartsheet", StringComparison.OrdinalIgnoreCase) < 0)
                            : worksheetRelIds.Contains(rId);
                        sheetOrder.Add(new SheetManifestEntry { Name = name, RelId = rId, Visibility = vis, IsWorksheet = isWorksheet });
                    }
                }

                // Defined names (direct child <definedNames>/<definedName>)
                var defNamesEl = wbRoot.Elements().FirstOrDefault(e => e.Name.LocalName == "definedNames");
                if (defNamesEl != null)
                {
                    foreach (var dnEl in defNamesEl.Elements().Where(e => e.Name.LocalName == "definedName"))
                    {
                        string name = (string)dnEl.Attribute("name") ?? string.Empty;
                        if (string.IsNullOrWhiteSpace(name)) continue;
                        string scopeSheet = string.Empty;
                        string localIdStr = (string)dnEl.Attribute("localSheetId");
                        if (!string.IsNullOrEmpty(localIdStr))
                        {
                            if (int.TryParse(localIdStr, NumberStyles.None, CultureInfo.InvariantCulture, out int lIdx) &&
                                lIdx >= 0 && lIdx < sheetOrder.Count)
                            {
                                scopeSheet = sheetOrder[lIdx].Name;
                            }
                            else
                            {
                                // Orphaned localSheetId -> preserve scope marker so it never impersonates a workbook name
                                scopeSheet = "#OrphanSheet" + localIdStr;
                            }
                        }
                        bool hidden = IsTruthyXmlBool((string)dnEl.Attribute("hidden"));
                        string refersTo = (dnEl.Value ?? string.Empty).Trim();
                        if (!string.IsNullOrEmpty(refersTo) && !refersTo.StartsWith("=", StringComparison.Ordinal))
                        {
                            refersTo = "=" + refersTo;
                        }
                        refersTo = ExcelFormulaReferenceParser.StripXlfnOutsideStrings(
                            ExcelFormulaReferenceParser.NormalizeM365OperatorsOutsideStrings(refersTo), stripXlpm: true);
                        snapshot.DefinedNames.Add(new DefinedNameSnapshot
                        {
                            Name = name,
                            ScopeSheet = scopeSheet,
                            RefersTo = refersTo,
                            Visible = !hidden
                        });
                    }
                }

                // 6. Read xl/metadata.xml (if present) to identify Excel 365 dynamic-array (XLDAPR) cell metadata indices
                if (string.IsNullOrEmpty(metadataPath)) metadataPath = "xl/metadata.xml";
                HashSet<int> dynamicArrayCmIndices = ReadDynamicArrayMetadataIndices(entryMap, metadataPath, budget);

                // 7. Stream shared strings forward-only (strictly ignoring <rPh> phonetic runs & capping string length!)
                if (string.IsNullOrEmpty(sharedStringsPath)) sharedStringsPath = "xl/sharedStrings.xml";
                List<string> sharedStrings = ReadSharedStringsStreaming(entryMap, sharedStringsPath, budget, snapshot.Warnings);

                // 8. Stream each worksheet forward-only (deduplicating reused sheet parts & skipping non-worksheet chart sheets!)
                var parsedTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                int totalWorkbookCells = 0;
                long expandedFormulaChars = 0;
                int wsIndex = 0;

                for (int i = 0; i < sheetOrder.Count; i++)
                {
                    var entryMeta = sheetOrder[i];
                    if (!entryMeta.IsWorksheet) continue;

                    wsIndex++;
                    var sheetSnap = new SheetSnapshot
                    {
                        Name = entryMeta.Name,
                        Index = wsIndex,
                        Visibility = entryMeta.Visibility
                    };

                    if (relMap.TryGetValue(entryMeta.RelId, out string targetPath) && entryMap.TryGetValue(targetPath, out ZipArchiveEntry wsEntry))
                    {
                        if (!parsedTargets.Add(targetPath))
                        {
                            snapshot.Warnings.Add($"Worksheet '{entryMeta.Name}' reuses part '{targetPath}' and was skipped.");
                        }
                        else
                        {
                            int remainingBudget = Math.Max(0, MaxTotalWorkbookCells - totalWorkbookCells);
                            int cellCap = Math.Min(maxCellsPerSheet, remainingBudget);
                            StreamWorksheetXml(
                                wsEntry, sheetSnap, sharedStrings, dynamicArrayCmIndices, snapshot.IsDate1904,
                                budget, cellCap, compareOnly, ref expandedFormulaChars, snapshot.Warnings);
                            totalWorkbookCells += sheetSnap.Cells.Count;

                            // Read worksheet .rels for legacy/threaded comments, tables, and pivot tables (skip in compareOnly mode)
                            if (!compareOnly)
                            {
                                ReadWorksheetRelations(entryMap, targetPath, sheetSnap, budget);
                            }
                        }
                    }
                    else
                    {
                        snapshot.Warnings.Add($"Worksheet '{entryMeta.Name}' part could not be resolved (rId='{entryMeta.RelId}').");
                    }

                    snapshot.Sheets.Add(sheetSnap);
                }

                if (snapshot.Sheets.Count > 0)
                {
                    string activeName = (activeTabIdx >= 0 && activeTabIdx < sheetOrder.Count && sheetOrder[activeTabIdx].IsWorksheet)
                        ? sheetOrder[activeTabIdx].Name
                        : snapshot.Sheets[0].Name;
                    snapshot.ActiveSheetName = activeName;
                }
            }

            return snapshot;
        }

        /// <summary>
        /// Streams <c>xl/metadata.xml</c> to collect 1-based <c>cm</c> indices referencing Excel 365
        /// <c>XLDAPR</c> dynamic array properties so spilled array cells are NOT misclassified as legacy CSE formulas.
        /// </summary>
        private static HashSet<int> ReadDynamicArrayMetadataIndices(Dictionary<string, ZipArchiveEntry> entryMap, string metadataPath, ByteBudget budget)
        {
            var result = new HashSet<int>();
            if (string.IsNullOrEmpty(metadataPath) || !entryMap.TryGetValue(metadataPath, out ZipArchiveEntry metaEntry))
            {
                return result;
            }
            try
            {
                int xldaprTypeIndex = -1;
                int currentTypeIndex = 0;
                int currentBkIndex = 0;
                bool inCellMetadata = false;
                int cellMetaDepth = -1;

                using (var bounded = new BoundedReadStream(metaEntry.Open(), MaxSmallXmlPartBytes, budget))
                using (var xr = CreateHardenedXmlReader(bounded))
                {
                    while (xr.Read())
                    {
                        if (xr.NodeType == XmlNodeType.EndElement && inCellMetadata && xr.Depth == cellMetaDepth)
                        {
                            inCellMetadata = false;
                            continue;
                        }
                        if (xr.NodeType != XmlNodeType.Element) continue;
                        if (xr.LocalName == "metadataType")
                        {
                            currentTypeIndex++;
                            if (string.Equals(xr.GetAttribute("name"), "XLDAPR", StringComparison.OrdinalIgnoreCase))
                            {
                                xldaprTypeIndex = currentTypeIndex;
                            }
                        }
                        else if (xr.LocalName == "cellMetadata")
                        {
                            inCellMetadata = !xr.IsEmptyElement;
                            cellMetaDepth = xr.Depth;
                            currentBkIndex = 0;
                        }
                        else if (inCellMetadata && xr.LocalName == "bk")
                        {
                            currentBkIndex++;
                        }
                        else if (inCellMetadata && xr.LocalName == "rc" && xldaprTypeIndex > 0)
                        {
                            if (int.TryParse(xr.GetAttribute("t"), NumberStyles.None, CultureInfo.InvariantCulture, out int tVal) &&
                                tVal == xldaprTypeIndex && currentBkIndex > 0)
                            {
                                result.Add(currentBkIndex);
                            }
                        }
                    }
                }
            }
            catch { }
            return result;
        }

        private static string DiscoverWorkbookPath(Dictionary<string, ZipArchiveEntry> entryMap, ByteBudget budget)
        {
            if (entryMap.TryGetValue("_rels/.rels", out ZipArchiveEntry rootRels))
            {
                try
                {
                    XDocument doc = LoadSmallEntryXml(rootRels, budget);
                    foreach (var rel in doc.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
                    {
                        string type = (string)rel.Attribute("Type") ?? string.Empty;
                        string target = (string)rel.Attribute("Target") ?? string.Empty;
                        // Match exact "/officeDocument" suffix so Transitional/Strict extended-properties
                        // (".../officeDocument/2006/relationships/extended-properties" -> docProps/app.xml) is never selected!
                        if (IsRelationshipType(type, "/officeDocument") && !string.IsNullOrEmpty(target))
                        {
                            string resolved = ResolveOpcPartPath(string.Empty, target);
                            if (!string.IsNullOrEmpty(resolved) && entryMap.ContainsKey(resolved)) return resolved;
                        }
                    }
                }
                catch { }
            }
            return "xl/workbook.xml";
        }

        private static List<string> ReadSharedStringsStreaming(
            Dictionary<string, ZipArchiveEntry> entryMap,
            string sharedStringsPath,
            ByteBudget budget,
            List<string> warnings)
        {
            var list = new List<string>();
            if (!entryMap.TryGetValue(sharedStringsPath, out ZipArchiveEntry ssEntry)) return list;

            using (var bounded = new BoundedReadStream(ssEntry.Open(), MaxPartUncompressedBytes, budget))
            using (var xr = CreateHardenedXmlReader(bounded))
            {
                while (xr.Read())
                {
                    if (xr.NodeType != XmlNodeType.Element) continue;
                    if (xr.LocalName == "sst" && list.Capacity < 16)
                    {
                        if (int.TryParse(xr.GetAttribute("uniqueCount"), NumberStyles.None, CultureInfo.InvariantCulture, out int uc) && uc > 0)
                        {
                            list.Capacity = Math.Min(uc, 65536);
                        }
                        continue;
                    }
                    if (xr.LocalName != "si") continue;
                    if (list.Count >= MaxSharedStrings)
                    {
                        warnings.Add($"Shared strings table exceeded {MaxSharedStrings:N0} entries and was capped.");
                        break;
                    }
                    list.Add(ReadRichStringElementStreaming(xr, "si"));
                }
            }
            return list;
        }

        /// <summary>
        /// Reads the text of an <c>&lt;si&gt;</c> or <c>&lt;is&gt;</c> element from the current
        /// <see cref="XmlReader"/> position, collecting only direct <c>&lt;t&gt;</c> and
        /// <c>&lt;r&gt;/&lt;t&gt;</c> children while strictly ignoring <c>&lt;rPh&gt;</c> phonetic runs,
        /// avoiding <see cref="StringBuilder"/> allocations on single-run strings, and capping at Excel's 32,767-char limit.
        /// </summary>
        private static string ReadRichStringElementStreaming(XmlReader xr, string containerLocalName)
        {
            if (xr.IsEmptyElement) return string.Empty;
            int containerDepth = xr.Depth;
            string firstChunk = null;
            StringBuilder sb = null;
            bool inPhonetic = false;
            int phoneticDepth = -1;
            bool alreadyAdvanced = false;

            while ((alreadyAdvanced && !xr.EOF) || xr.Read())
            {
                alreadyAdvanced = false;
                if (xr.NodeType == XmlNodeType.EndElement && xr.Depth == containerDepth && xr.LocalName == containerLocalName)
                {
                    break;
                }
                if (inPhonetic)
                {
                    if (xr.NodeType == XmlNodeType.EndElement && xr.Depth == phoneticDepth)
                    {
                        inPhonetic = false;
                    }
                    continue;
                }
                if (xr.NodeType == XmlNodeType.Element)
                {
                    if (xr.LocalName == "rPh" || xr.LocalName == "phoneticPr")
                    {
                        if (!xr.IsEmptyElement)
                        {
                            inPhonetic = true;
                            phoneticDepth = xr.Depth;
                        }
                        continue;
                    }
                    if (xr.LocalName == "t" && (xr.Depth == containerDepth + 1 || xr.Depth == containerDepth + 2))
                    {
                        if (!xr.IsEmptyElement)
                        {
                            string chunk = xr.ReadElementContentAsString();
                            alreadyAdvanced = true;
                            if (sb == null)
                            {
                                if (firstChunk == null)
                                {
                                    firstChunk = chunk.Length > MaxCellStringChars ? chunk.Substring(0, MaxCellStringChars) : chunk;
                                }
                                else
                                {
                                    sb = new StringBuilder(Math.Min(MaxCellStringChars, firstChunk.Length + chunk.Length));
                                    sb.Append(firstChunk);
                                    AppendCapped(sb, chunk, MaxCellStringChars);
                                }
                            }
                            else
                            {
                                AppendCapped(sb, chunk, MaxCellStringChars);
                            }
                        }
                    }
                }
            }

            string raw = sb != null ? sb.ToString() : (firstChunk ?? string.Empty);
            string decoded = DecodeXstringEscapes(raw);
            return decoded.Length > MaxCellStringChars ? decoded.Substring(0, MaxCellStringChars) : decoded;
        }

        private static void AppendCapped(StringBuilder sb, string chunk, int maxLen)
        {
            if (string.IsNullOrEmpty(chunk) || sb.Length >= maxLen) return;
            int rem = maxLen - sb.Length;
            if (chunk.Length <= rem) sb.Append(chunk);
            else sb.Append(chunk, 0, rem);
        }

        private static void StreamWorksheetXml(
            ZipArchiveEntry wsEntry,
            SheetSnapshot sheet,
            List<string> sharedStrings,
            HashSet<int> dynamicArrayCmIndices,
            bool isDate1904,
            ByteBudget budget,
            int maxCells,
            bool compareOnly,
            ref long expandedFormulaChars,
            List<string> warnings)
        {
            var hiddenColRanges = new List<Tuple<int, int>>();
            var sharedMasters = new Dictionary<int, SharedMasterInfo>();
            var pendingSlaves = new List<Tuple<CellSnapshot, int>>();
            var dataTablesToPropagate = new List<Tuple<string, int, int, int, int>>();
            var arrayFormulasToPropagate = new List<Tuple<string, int, int, int, int>>();

            int dimMaxRow = 0;
            int dimMaxCol = 0;
            int cfRuleCount = 0;

            using (var bounded = new BoundedReadStream(wsEntry.Open(), MaxPartUncompressedBytes, budget))
            using (var xr = CreateHardenedXmlReader(bounded))
            {
                int currentRow = 0;
                int autoCol = 0;

                while (xr.Read())
                {
                    if (xr.NodeType != XmlNodeType.Element) continue;
                    string local = xr.LocalName;

                    if (local == "dimension")
                    {
                        string dimRef = xr.GetAttribute("ref");
                        if (!string.IsNullOrEmpty(dimRef) &&
                            ExcelFormulaReferenceParser.TryParseSimpleRange(dimRef, out _, out _, out int er, out int ec))
                        {
                            dimMaxRow = er;
                            dimMaxCol = ec;
                        }
                    }
                    else if (local == "sheetProtection")
                    {
                        // ECMA-376: sheet="1" indicates worksheet contents protection (defaults to "0" when omitted)
                        if (IsTruthyXmlBool(xr.GetAttribute("sheet")))
                        {
                            sheet.IsProtected = true;
                        }
                    }
                    else if (local == "autoFilter")
                    {
                        sheet.HasAutoFilter = true;
                    }
                    else if (local == "col")
                    {
                        if (IsTruthyXmlBool(xr.GetAttribute("hidden")) &&
                            int.TryParse(xr.GetAttribute("min"), NumberStyles.None, CultureInfo.InvariantCulture, out int cMin) &&
                            int.TryParse(xr.GetAttribute("max"), NumberStyles.None, CultureInfo.InvariantCulture, out int cMax) &&
                            cMin >= 1 && cMax >= cMin)
                        {
                            hiddenColRanges.Add(Tuple.Create(cMin, Math.Min(cMax, ExcelFormulaReferenceParser.MaxExcelCols)));
                        }
                    }
                    else if (local == "row")
                    {
                        string rAttr = xr.GetAttribute("r");
                        if (!string.IsNullOrEmpty(rAttr) && int.TryParse(rAttr, NumberStyles.None, CultureInfo.InvariantCulture, out int rNum))
                        {
                            currentRow = rNum;
                        }
                        else
                        {
                            currentRow++;
                        }
                        autoCol = 0;
                        if (IsTruthyXmlBool(xr.GetAttribute("hidden"))) sheet.HiddenRowCount++;
                    }
                    else if (local == "c")
                    {
                        autoCol++;
                        string cellRef = xr.GetAttribute("r");
                        string cellType = xr.GetAttribute("t") ?? string.Empty;
                        string cellMetaStr = xr.GetAttribute("cm") ?? string.Empty;
                        bool isDynamicArrayCell = !string.IsNullOrEmpty(cellMetaStr) &&
                            dynamicArrayCmIndices != null &&
                            dynamicArrayCmIndices.Count > 0 &&
                            int.TryParse(cellMetaStr, NumberStyles.None, CultureInfo.InvariantCulture, out int cmIdx) &&
                            dynamicArrayCmIndices.Contains(cmIdx);

                        int r = currentRow;
                        int c = autoCol;
                        if (!string.IsNullOrEmpty(cellRef) &&
                            ExcelFormulaReferenceParser.TryParseCellAddress(cellRef, out int pr, out int pc, out _, out _))
                        {
                            r = pr;
                            c = pc;
                            autoCol = pc;
                        }

                        if (r < 1 || r > ExcelFormulaReferenceParser.MaxExcelRows ||
                            c < 1 || c > ExcelFormulaReferenceParser.MaxExcelCols)
                        {
                            continue;
                        }

                        string rawF = null;
                        string fType = string.Empty;
                        string fRef = string.Empty;
                        string fSiStr = string.Empty;
                        string dt2d = string.Empty;
                        string dtr = string.Empty;
                        string dtR1 = string.Empty;
                        string dtR2 = string.Empty;
                        string rawV = null;
                        string inlineText = null;
                        bool hasFormulaElement = false;

                        if (!xr.IsEmptyElement)
                        {
                            int cDepth = xr.Depth;
                            bool innerAdvanced = false;
                            while ((innerAdvanced && !xr.EOF) || xr.Read())
                            {
                                innerAdvanced = false;
                                if (xr.NodeType == XmlNodeType.EndElement && xr.Depth == cDepth && xr.LocalName == "c")
                                {
                                    break;
                                }
                                if (xr.NodeType != XmlNodeType.Element || xr.Depth != cDepth + 1) continue;

                                if (xr.LocalName == "f")
                                {
                                    hasFormulaElement = true;
                                    fType = xr.GetAttribute("t") ?? string.Empty;
                                    fRef = xr.GetAttribute("ref") ?? string.Empty;
                                    fSiStr = xr.GetAttribute("si") ?? string.Empty;
                                    if (string.Equals(fType, "dataTable", StringComparison.OrdinalIgnoreCase))
                                    {
                                        dt2d = xr.GetAttribute("dt2D") ?? string.Empty;
                                        dtr = xr.GetAttribute("dtr") ?? string.Empty;
                                        dtR1 = xr.GetAttribute("r1") ?? string.Empty;
                                        dtR2 = xr.GetAttribute("r2") ?? string.Empty;
                                    }
                                    if (xr.IsEmptyElement)
                                    {
                                        rawF = string.Empty;
                                    }
                                    else
                                    {
                                        rawF = xr.ReadElementContentAsString();
                                        innerAdvanced = true;
                                    }
                                }
                                else if (xr.LocalName == "v")
                                {
                                    if (xr.IsEmptyElement)
                                    {
                                        rawV = string.Empty;
                                    }
                                    else
                                    {
                                        rawV = xr.ReadElementContentAsString();
                                        innerAdvanced = true;
                                    }
                                }
                                else if (xr.LocalName == "is")
                                {
                                    inlineText = ReadRichStringElementStreaming(xr, "is");
                                }
                            }
                        }

                        if (sheet.Cells.Count >= maxCells)
                        {
                            sheet.WasTruncated = true;
                            continue;
                        }

                        var snapCell = new CellSnapshot { Row = r, Col = c };

                        // 1. Formula handling (normal, two-pass shared, dataTable, legacy CSE array vs Excel 365 dynamic array)
                        bool queuedAsSharedSlave = false;
                        if (hasFormulaElement)
                        {
                            if (string.Equals(fType, "shared", StringComparison.OrdinalIgnoreCase) &&
                                int.TryParse(fSiStr, NumberStyles.None, CultureInfo.InvariantCulture, out int si))
                            {
                                if (!string.IsNullOrWhiteSpace(rawF))
                                {
                                    string masterF = NormalizeOpenXmlFormula(rawF);
                                    snapCell.Formula = masterF;
                                    bool hasRefAttr = !string.IsNullOrWhiteSpace(fRef);
                                    if (!sharedMasters.TryGetValue(si, out var existing) || (hasRefAttr && !existing.HasRefAttribute))
                                    {
                                        sharedMasters[si] = new SharedMasterInfo
                                        {
                                            Formula = masterF,
                                            FormulaR1C1 = compareOnly ? string.Empty : ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1(masterF, r, c),
                                            MasterRow = r,
                                            MasterCol = c,
                                            HasRefAttribute = hasRefAttr
                                        };
                                    }
                                }
                                else
                                {
                                    // Buffer slave for pass 2 so out-of-order slaves BEFORE their master still resolve!
                                    pendingSlaves.Add(Tuple.Create(snapCell, si));
                                    queuedAsSharedSlave = true;
                                }
                            }
                            else if (string.Equals(fType, "dataTable", StringComparison.OrdinalIgnoreCase))
                            {
                                string tblFormula = BuildDataTableFormula(dt2d, dtr, dtR1, dtR2);
                                snapCell.Formula = tblFormula;
                                if (!string.IsNullOrEmpty(fRef) &&
                                    ExcelFormulaReferenceParser.TryParseSimpleRange(fRef, out int tr1, out int tc1, out int tr2, out int tc2))
                                {
                                    dataTablesToPropagate.Add(Tuple.Create(tblFormula, tr1, tc1, tr2, tc2));
                                }
                            }
                            else if (!string.IsNullOrWhiteSpace(rawF))
                            {
                                snapCell.Formula = NormalizeOpenXmlFormula(rawF);
                                // Propagate legacy CSE multi-cell array formulas ONLY (skip Excel 365 XLDAPR dynamic array spills to match COM Formula2!)
                                if (!isDynamicArrayCell &&
                                    string.Equals(fType, "array", StringComparison.OrdinalIgnoreCase) &&
                                    !string.IsNullOrEmpty(fRef) &&
                                    ExcelFormulaReferenceParser.TryParseSimpleRange(fRef, out int ar1, out int ac1, out int ar2, out int ac2) &&
                                    (ar2 > ar1 || ac2 > ac1))
                                {
                                    arrayFormulasToPropagate.Add(Tuple.Create(snapCell.Formula, ar1, ac1, ar2, ac2));
                                }
                            }
                        }

                        // 2. Cached / constant value handling
                        PopulateCellValue(snapCell, cellType, rawV, inlineText, sharedStrings, isDate1904);

                        if (!compareOnly && snapCell.HasFormula)
                        {
                            snapCell.FormulaR1C1 = ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1(snapCell.Formula, r, c);
                        }

                        // Insert non-empty cells now; blank shared slaves are inserted in Pass 2 only once their master resolves!
                        if (!snapCell.IsEmpty)
                        {
                            sheet.SetCell(snapCell);
                        }
                        else if (queuedAsSharedSlave && sheet.Cells.Count >= maxCells)
                        {
                            sheet.WasTruncated = true;
                        }
                    }
                    else if (local == "mergeCell")
                    {
                        string mRef = xr.GetAttribute("ref");
                        if (!string.IsNullOrEmpty(mRef) &&
                            ExcelFormulaReferenceParser.TryParseSimpleRange(mRef, out _, out _, out _, out _))
                        {
                            sheet.MergedAreaCount++;
                            if (sheet.MergedAreas.Count < 40) sheet.MergedAreas.Add(mRef);
                        }
                    }
                    else if (local == "cfRule")
                    {
                        cfRuleCount++;
                    }
                    else if (local == "tableParts")
                    {
                        if (int.TryParse(xr.GetAttribute("count"), NumberStyles.None, CultureInfo.InvariantCulture, out int tc) && tc > 0)
                        {
                            sheet.TableCount = Math.Max(sheet.TableCount, tc);
                        }
                    }
                }
            }

            // Pass 2: Resolve all buffered shared-formula slaves (reuses master FormulaR1C1 & enforces expansion char budget!)
            bool formulaExpansionCapped = false;
            foreach (var slave in pendingSlaves)
            {
                var cell = slave.Item1;
                int si = slave.Item2;
                if (!sharedMasters.TryGetValue(si, out SharedMasterInfo master)) continue;
                if (expandedFormulaChars + master.Formula.Length > MaxExpandedFormulaChars)
                {
                    formulaExpansionCapped = true;
                    break;
                }
                string shifted = ExcelFormulaReferenceParser.ShiftA1Formula(
                    master.Formula, cell.Row - master.MasterRow, cell.Col - master.MasterCol);
                expandedFormulaChars += shifted.Length;
                cell.Formula = shifted;
                if (!compareOnly)
                {
                    cell.FormulaR1C1 = !string.IsNullOrEmpty(master.FormulaR1C1)
                        ? master.FormulaR1C1
                        : ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1(shifted, cell.Row, cell.Col);
                }
                if (!sheet.TryGetCell(cell.Row, cell.Col, out _) && sheet.Cells.Count < maxCells)
                {
                    sheet.SetCell(cell);
                }
            }
            if (formulaExpansionCapped)
            {
                sheet.WasTruncated = true;
                warnings.Add($"Sheet '{sheet.Name}' reached the shared-formula expansion safety budget.");
            }

            // Propagate Data Table & legacy multi-cell CSE Array formulas to existing populated non-anchor cells
            PropagateRegionFormula(sheet, dataTablesToPropagate, compareOnly, ref expandedFormulaChars);
            PropagateRegionFormula(sheet, arrayFormulasToPropagate, compareOnly, ref expandedFormulaChars);

            sheet.ConditionalFormatCount = cfRuleCount;
            sheet.UsedRangeRowCount = Math.Max(dimMaxRow, sheet.MaxRow);
            sheet.UsedRangeColCount = Math.Max(dimMaxCol, sheet.MaxCol);
            sheet.ScannedMaxRow = sheet.UsedRangeRowCount;
            sheet.ScannedMaxCol = sheet.UsedRangeColCount;

            // Count hidden columns strictly within the sheet's populated span (matches COM snapshotter!)
            int colBound = sheet.MaxCol > 0 ? sheet.MaxCol : Math.Min(sheet.UsedRangeColCount, 150);
            if (colBound > 0 && hiddenColRanges.Count > 0)
            {
                var hiddenCols = new HashSet<int>();
                foreach (var rg in hiddenColRanges)
                {
                    int lo = rg.Item1;
                    int hi = Math.Min(rg.Item2, colBound);
                    for (int c = lo; c <= hi; c++) hiddenCols.Add(c);
                }
                sheet.HiddenColCount = hiddenCols.Count;
            }

            if (sheet.WasTruncated)
            {
                warnings.Add($"Sheet '{sheet.Name}' exceeded {maxCells:N0} populated cells and was capped for responsiveness.");
            }
        }

        private static void PropagateRegionFormula(
            SheetSnapshot sheet,
            List<Tuple<string, int, int, int, int>> regions,
            bool compareOnly,
            ref long expandedFormulaChars)
        {
            foreach (var rg in regions)
            {
                long area = (long)(rg.Item4 - rg.Item2 + 1) * (rg.Item5 - rg.Item3 + 1);
                if (area > 5000) continue; // cap propagation on giant accidental regions
                for (int r = rg.Item2; r <= rg.Item4; r++)
                {
                    for (int c = rg.Item3; c <= rg.Item5; c++)
                    {
                        if (sheet.TryGetCell(r, c, out CellSnapshot existing) && !existing.HasFormula)
                        {
                            if (expandedFormulaChars + rg.Item1.Length > MaxExpandedFormulaChars) return;
                            expandedFormulaChars += rg.Item1.Length;
                            existing.Formula = rg.Item1;
                            if (!compareOnly)
                            {
                                existing.FormulaR1C1 = ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1(rg.Item1, r, c);
                            }
                        }
                    }
                }
            }
        }

        private static string BuildDataTableFormula(string dt2d, string dtr, string r1, string r2)
        {
            if (IsTruthyXmlBool(dt2d)) return $"=TABLE({r1},{r2})";
            if (IsTruthyXmlBool(dtr)) return $"=TABLE({r1},)";
            return $"=TABLE(,{r1})";
        }

        private static string NormalizeOpenXmlFormula(string rawF)
        {
            string trimmed = (rawF ?? string.Empty).Trim();
            if (trimmed.Length > MaxFormulaChars) trimmed = trimmed.Substring(0, MaxFormulaChars);
            if (!trimmed.StartsWith("=", StringComparison.Ordinal)) trimmed = "=" + trimmed;
            return ExcelFormulaReferenceParser.StripXlfnOutsideStrings(
                ExcelFormulaReferenceParser.NormalizeM365OperatorsOutsideStrings(trimmed), stripXlpm: true);
        }

        private static void PopulateCellValue(
            CellSnapshot snapCell,
            string cellType,
            string rawV,
            string inlineText,
            List<string> sharedStrings,
            bool isDate1904)
        {
            if (cellType == "inlineStr")
            {
                string txt = inlineText ?? string.Empty;
                if (!string.IsNullOrEmpty(txt))
                {
                    snapCell.ValueKind = CellValueKind.Text;
                    snapCell.DisplayValue = txt;
                }
                return;
            }
            if (cellType == "s")
            {
                if (!string.IsNullOrEmpty(rawV) &&
                    int.TryParse(rawV, NumberStyles.None, CultureInfo.InvariantCulture, out int ssIdx) &&
                    ssIdx >= 0 && ssIdx < sharedStrings.Count)
                {
                    string txt = sharedStrings[ssIdx] ?? string.Empty;
                    // Match inlineStr/str & live Excel COM: drop empty non-formula string constants!
                    if (!string.IsNullOrEmpty(txt))
                    {
                        snapCell.ValueKind = CellValueKind.Text;
                        snapCell.DisplayValue = txt;
                    }
                }
                return;
            }
            if (cellType == "str")
            {
                string txt = DecodeXstringEscapes(rawV ?? string.Empty);
                // Keep empty formula string result consistent with uncached formula Empty to avoid spurious diffs
                if (!string.IsNullOrEmpty(txt) || !snapCell.HasFormula)
                {
                    snapCell.ValueKind = string.IsNullOrEmpty(txt) ? CellValueKind.Empty : CellValueKind.Text;
                    snapCell.DisplayValue = txt;
                }
                return;
            }
            if (cellType == "b")
            {
                snapCell.ValueKind = CellValueKind.Boolean;
                snapCell.DisplayValue = IsTruthyXmlBool(rawV) ? "TRUE" : "FALSE";
                return;
            }
            if (cellType == "e")
            {
                snapCell.ValueKind = CellValueKind.Error;
                snapCell.ErrorText = string.IsNullOrWhiteSpace(rawV) ? "#ERROR!" : rawV.Trim();
                snapCell.DisplayValue = snapCell.ErrorText;
                return;
            }
            if (cellType == "d")
            {
                if (!string.IsNullOrWhiteSpace(rawV))
                {
                    if (DateTime.TryParse(rawV, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTime dt))
                    {
                        double serial = dt.ToOADate();
                        if (isDate1904) serial -= 1462.0;
                        else if (dt.Year == 1900 && dt.Month <= 2) serial -= 1.0; // Excel 1900 Lotus leap-year adjustment
                        snapCell.ValueKind = CellValueKind.Number;
                        snapCell.NumericValue = serial;
                        snapCell.DisplayValue = rawV.Trim();
                    }
                    else
                    {
                        snapCell.ValueKind = CellValueKind.Text;
                        snapCell.DisplayValue = rawV.Trim();
                    }
                }
                return;
            }
            if (!string.IsNullOrEmpty(rawV))
            {
                if (double.TryParse(rawV, NumberStyles.Float, CultureInfo.InvariantCulture, out double dVal) &&
                    !double.IsNaN(dVal) && !double.IsInfinity(dVal))
                {
                    snapCell.ValueKind = CellValueKind.Number;
                    snapCell.NumericValue = dVal;
                    snapCell.DisplayValue = dVal.ToString("G15", CultureInfo.InvariantCulture);
                }
                else
                {
                    snapCell.ValueKind = CellValueKind.Text;
                    snapCell.DisplayValue = rawV;
                }
            }
        }

        private static void ReadWorksheetRelations(
            Dictionary<string, ZipArchiveEntry> entryMap,
            string wsPartPath,
            SheetSnapshot sheet,
            ByteBudget budget)
        {
            string wsRelsPath = CombineZipRelsPath(wsPartPath);
            if (!entryMap.TryGetValue(wsRelsPath, out ZipArchiveEntry relsEntry)) return;

            try
            {
                string wsDir = GetZipDirectory(wsPartPath);
                XDocument relDoc = LoadSmallEntryXml(relsEntry, budget);
                int tables = 0;
                int pivots = 0;
                int comments = 0;

                foreach (var rel in relDoc.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
                {
                    string type = (string)rel.Attribute("Type") ?? string.Empty;
                    string target = (string)rel.Attribute("Target") ?? string.Empty;
                    string mode = (string)rel.Attribute("TargetMode") ?? string.Empty;
                    if (string.IsNullOrEmpty(target) || string.Equals(mode, "External", StringComparison.OrdinalIgnoreCase)) continue;

                    string resolved = ResolveOpcPartPath(wsDir, target);
                    if (string.IsNullOrEmpty(resolved)) continue;

                    if (IsRelationshipType(type, "/table"))
                    {
                        tables++;
                    }
                    else if (IsRelationshipType(type, "/pivotTable"))
                    {
                        pivots++;
                    }
                    else if (IsRelationshipType(type, "/threadedComment"))
                    {
                        comments += CountXmlElementsStreaming(entryMap, resolved, "threadedComment", budget);
                    }
                    else if (IsRelationshipType(type, "/comments"))
                    {
                        comments += CountXmlElementsStreaming(entryMap, resolved, "comment", budget);
                    }
                }

                if (tables > 0) sheet.TableCount = Math.Max(sheet.TableCount, tables);
                sheet.PivotTableCount = pivots;
                sheet.CommentCount = comments;
            }
            catch { }
        }

        private static int CountXmlElementsStreaming(Dictionary<string, ZipArchiveEntry> entryMap, string partPath, string localName, ByteBudget budget)
        {
            if (!entryMap.TryGetValue(partPath, out ZipArchiveEntry entry)) return 0;
            int count = 0;
            try
            {
                using (var bounded = new BoundedReadStream(entry.Open(), MaxPartUncompressedBytes, budget))
                using (var xr = CreateHardenedXmlReader(bounded))
                {
                    while (xr.Read())
                    {
                        if (xr.NodeType == XmlNodeType.Element && xr.LocalName == localName) count++;
                    }
                }
            }
            catch { }
            return count;
        }

        private static void CollectExternalLinks(
            Dictionary<string, ZipArchiveEntry> entryMap,
            string extPartPath,
            ByteBudget budget,
            List<string> externalLinks)
        {
            bool foundAny = false;
            string relsPath = CombineZipRelsPath(extPartPath);
            if (entryMap.TryGetValue(relsPath, out ZipArchiveEntry relEntry))
            {
                try
                {
                    XDocument doc = LoadSmallEntryXml(relEntry, budget);
                    foreach (var rel in doc.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
                    {
                        string target = (string)rel.Attribute("Target");
                        if (!string.IsNullOrWhiteSpace(target))
                        {
                            string decoded = SafeUriUnescape(target);
                            if (!externalLinks.Contains(decoded, StringComparer.OrdinalIgnoreCase))
                            {
                                externalLinks.Add(decoded);
                            }
                            foundAny = true;
                        }
                    }
                }
                catch { }
            }

            // Stream externalLink*.xml forward-only for DDE and OLE links (avoids DOM loading huge cached <sheetData>!)
            if (entryMap.TryGetValue(extPartPath, out ZipArchiveEntry extXmlEntry))
            {
                try
                {
                    using (var bounded = new BoundedReadStream(extXmlEntry.Open(), MaxPartUncompressedBytes, budget))
                    using (var xr = CreateHardenedXmlReader(bounded))
                    {
                        while (xr.Read())
                        {
                            if (xr.NodeType != XmlNodeType.Element) continue;
                            if (xr.LocalName == "ddeLink")
                            {
                                string svc = xr.GetAttribute("ddeService") ?? "DDE";
                                string topic = xr.GetAttribute("ddeTopic") ?? string.Empty;
                                string label = $"[DDE] {svc}|{topic}";
                                if (!externalLinks.Contains(label, StringComparer.OrdinalIgnoreCase)) externalLinks.Add(label);
                                foundAny = true;
                            }
                            else if (xr.LocalName == "oleLink")
                            {
                                string progId = xr.GetAttribute("progId") ?? "OLE";
                                string label = $"[OLE] {progId}";
                                if (!externalLinks.Contains(label, StringComparer.OrdinalIgnoreCase)) externalLinks.Add(label);
                                foundAny = true;
                            }
                        }
                    }
                }
                catch { }
            }

            if (!foundAny)
            {
                string fallback = Path.GetFileName(extPartPath);
                if (!externalLinks.Contains(fallback, StringComparer.OrdinalIgnoreCase)) externalLinks.Add(fallback);
            }
        }

        private static XDocument LoadSmallEntryXml(ZipArchiveEntry entry, ByteBudget budget)
        {
            using (var bounded = new BoundedReadStream(entry.Open(), MaxSmallXmlPartBytes, budget))
            using (var xr = CreateHardenedXmlReader(bounded))
            {
                return XDocument.Load(xr, LoadOptions.None);
            }
        }

        private static XmlReader CreateHardenedXmlReader(Stream stream)
        {
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersFromEntities = 1024,
                MaxCharactersInDocument = MaxXmlCharacters,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true
            };
            return XmlReader.Create(stream, settings);
        }

        private static string ComputeEntrySha256Bounded(ZipArchiveEntry entry, ByteBudget budget)
        {
            try
            {
                using (var bounded = new BoundedReadStream(entry.Open(), MaxPartUncompressedBytes, budget))
                using (var sha = SHA256.Create())
                {
                    byte[] hash = sha.ComputeHash(bounded);
                    var sb = new StringBuilder(hash.Length * 2);
                    foreach (byte b in hash) sb.Append(b.ToString("x2", CultureInfo.InvariantCulture));
                    return sb.ToString();
                }
            }
            catch (InvalidDataException)
            {
                return "OVERSIZED";
            }
        }

        private static string GetZipDirectory(string partPath)
        {
            if (string.IsNullOrEmpty(partPath)) return string.Empty;
            int idx = partPath.LastIndexOf('/');
            return idx >= 0 ? partPath.Substring(0, idx) : string.Empty;
        }

        private static string CombineZipRelsPath(string partPath)
        {
            int idx = partPath.LastIndexOf('/');
            if (idx < 0) return "_rels/" + partPath + ".rels";
            string dir = partPath.Substring(0, idx);
            string file = partPath.Substring(idx + 1);
            return dir + "/_rels/" + file + ".rels";
        }

        /// <summary>
        /// Proper OPC relative part path resolution: handles <c>./</c>, <c>../</c>, leading <c>/</c>,
        /// and URI-unescaping while strictly rejecting paths that escape above the ZIP archive root.
        /// </summary>
        internal static string ResolveOpcPartPath(string baseDir, string target)
        {
            if (string.IsNullOrWhiteSpace(target)) return string.Empty;
            string clean = SafeUriUnescape(target.Trim()).Replace('\\', '/');
            string combined = clean.StartsWith("/", StringComparison.Ordinal)
                ? clean.TrimStart('/')
                : (string.IsNullOrEmpty(baseDir) ? clean : baseDir.Trim('/') + "/" + clean);

            var segments = new List<string>();
            foreach (string rawSeg in combined.Split('/'))
            {
                if (string.IsNullOrEmpty(rawSeg) || rawSeg == ".") continue;
                if (rawSeg == "..")
                {
                    if (segments.Count == 0) return string.Empty; // Attempted escape above ZIP root!
                    segments.RemoveAt(segments.Count - 1);
                    continue;
                }
                segments.Add(rawSeg);
            }
            return string.Join("/", segments);
        }

        private static string SafeUriUnescape(string value)
        {
            try { return Uri.UnescapeDataString(value); }
            catch { return value; }
        }

        private static string DecodeXstringEscapes(string text)
        {
            if (string.IsNullOrEmpty(text) || text.IndexOf("_x", StringComparison.Ordinal) < 0) return text;
            return XstringEscapeRegex.Replace(text, m =>
            {
                if (int.TryParse(m.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int code) &&
                    (code == 0x000D || code == 0x000A || code == 0x0009 || (code >= 0x0020 && code <= 0xFFFD)))
                {
                    return ((char)code).ToString();
                }
                return m.Value;
            });
        }

        private static bool IsRelationshipType(string typeUri, string requiredSuffix)
        {
            return !string.IsNullOrEmpty(typeUri) &&
                   typeUri.Trim().EndsWith(requiredSuffix, StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsTruthyXmlBool(string attr)
        {
            if (string.IsNullOrWhiteSpace(attr)) return false;
            string t = attr.Trim();
            return t == "1" || string.Equals(t, "true", StringComparison.OrdinalIgnoreCase);
        }

        private static bool MatchesMagic(byte[] data, byte[] magic)
        {
            if (data == null || magic == null || data.Length < magic.Length) return false;
            for (int i = 0; i < magic.Length; i++)
            {
                if (data[i] != magic[i]) return false;
            }
            return true;
        }
    }
}
