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
        private const long MaxTotalWorkbookUncompressedBytes = 128L * 1024L * 1024L;
        private const long MaxXmlCharacters = 64L * 1024L * 1024L;
        private const int MaxZipEntries = 4096;
        private const int MaxSheets = 256;
        private const int MaxSharedStrings = 500000;
        private const int DefaultMaxCellsPerSheet = 250000;
        private const int MaxTotalWorkbookCells = 1000000;
        private const int MaxFormulaChars = 16384;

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
            public int MasterRow;
            public int MasterCol;
            public bool HasRefAttribute;
        }

        public static WorkbookSnapshot ReadFromFile(string filePath, int maxCellsPerSheet = DefaultMaxCellsPerSheet)
        {
            if (string.IsNullOrWhiteSpace(filePath)) throw new ArgumentException("File path is required.", nameof(filePath));
            if (filePath.StartsWith(@"\\.\", StringComparison.Ordinal) || filePath.StartsWith(@"\\?\", StringComparison.Ordinal))
            {
                throw new ArgumentException("Windows device paths are not supported.", nameof(filePath));
            }
            if (!File.Exists(filePath)) throw new FileNotFoundException("Workbook file not found.", filePath);

            var fi = new FileInfo(filePath);
            if (fi.Length > MaxArchiveFileBytes)
            {
                throw new InvalidDataException($"Workbook file exceeds the {MaxArchiveFileBytes / (1024 * 1024)} MB offline compare safety limit.");
            }

            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                var snap = ReadFromStream(fs, Path.GetFileName(filePath), maxCellsPerSheet);
                snap.FullPath = filePath;
                return snap;
            }
        }

        public static WorkbookSnapshot ReadFromStream(Stream stream, string workbookName = "Workbook.xlsx", int maxCellsPerSheet = DefaultMaxCellsPerSheet)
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

                // Pre-index all ZIP entries once (O(1) lookups + duplicate critical-part rejection!)
                var entryMap = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
                foreach (var entry in zip.Entries)
                {
                    string norm = NormalizeZipEntryKey(entry.FullName);
                    if (string.IsNullOrEmpty(norm)) continue;
                    if (entryMap.ContainsKey(norm))
                    {
                        if (IsCriticalOpenXmlPart(norm))
                        {
                            throw new InvalidDataException($"Archive contains duplicate critical Open XML part '{norm}'.");
                        }
                        continue;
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
                var externalLinkRelPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                string sharedStringsPath = null;
                string vbaPath = null;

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

                        if (IsRelationshipType(type, "/externalLink"))
                        {
                            externalLinkRelPaths.Add(resolved);
                        }
                        else if (IsRelationshipType(type, "/sharedStrings"))
                        {
                            sharedStringsPath = resolved;
                        }
                        else if (IsRelationshipType(type, "/vbaProject"))
                        {
                            vbaPath = resolved;
                        }
                    }
                }

                // 3. Check VBA project presence & streaming SHA-256 hash (zero VBA trust required)
                if (string.IsNullOrEmpty(vbaPath)) vbaPath = "xl/vbaProject.bin";
                if (entryMap.TryGetValue(vbaPath, out ZipArchiveEntry vbaEntry))
                {
                    snapshot.HasVbaProject = true;
                    snapshot.VbaProjectSha256 = ComputeEntrySha256Bounded(vbaEntry, budget);
                }

                // 4. External links (.rels targets AND DDE/OLE links inside externalLink*.xml)
                foreach (string extPartPath in externalLinkRelPaths)
                {
                    CollectExternalLinks(entryMap, extPartPath, budget, snapshot.ExternalLinkSources);
                }

                // 5. Parse workbook.xml (supports both Transitional & Strict namespaces!)
                if (!entryMap.TryGetValue(workbookPath, out ZipArchiveEntry wbEntry))
                {
                    throw new InvalidDataException($"Invalid .xlsx/.xlsm file: {workbookPath} is missing.");
                }
                XDocument wbDoc = LoadSmallEntryXml(wbEntry, budget);
                XElement wbRoot = wbDoc.Root;

                int activeTabIdx = 0;
                var wbView = wbRoot.Elements().FirstOrDefault(e => e.Name.LocalName == "bookViews")
                    ?.Elements().FirstOrDefault(e => e.Name.LocalName == "workbookView");
                if (wbView != null && int.TryParse((string)wbView.Attribute("activeTab"), NumberStyles.None, CultureInfo.InvariantCulture, out int at))
                {
                    activeTabIdx = at;
                }

                var sheetOrder = new List<Tuple<string, string, SheetVisibilityKind>>();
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
                        sheetOrder.Add(Tuple.Create(name, rId, vis));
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
                                scopeSheet = sheetOrder[lIdx].Item1;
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
                        refersTo = ExcelFormulaReferenceParser.StripXlfnOutsideStrings(refersTo, stripXlpm: true);
                        snapshot.DefinedNames.Add(new DefinedNameSnapshot
                        {
                            Name = name,
                            ScopeSheet = scopeSheet,
                            RefersTo = refersTo,
                            Visible = !hidden
                        });
                    }
                }

                // 6. Stream shared strings forward-only (strictly ignoring <rPh> phonetic runs!)
                if (string.IsNullOrEmpty(sharedStringsPath)) sharedStringsPath = "xl/sharedStrings.xml";
                List<string> sharedStrings = ReadSharedStringsStreaming(entryMap, sharedStringsPath, budget, snapshot.Warnings);

                // 7. Stream each worksheet forward-only (deduplicating reused sheet parts!)
                var parsedTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                int totalWorkbookCells = 0;

                for (int i = 0; i < sheetOrder.Count; i++)
                {
                    string shName = sheetOrder[i].Item1;
                    string rId = sheetOrder[i].Item2;
                    SheetVisibilityKind vis = sheetOrder[i].Item3;

                    var sheetSnap = new SheetSnapshot
                    {
                        Name = shName,
                        Index = i + 1,
                        Visibility = vis
                    };

                    if (relMap.TryGetValue(rId, out string targetPath) && entryMap.TryGetValue(targetPath, out ZipArchiveEntry wsEntry))
                    {
                        if (!parsedTargets.Add(targetPath))
                        {
                            snapshot.Warnings.Add($"Worksheet '{shName}' reuses part '{targetPath}' and was skipped.");
                        }
                        else
                        {
                            int remainingBudget = Math.Max(0, MaxTotalWorkbookCells - totalWorkbookCells);
                            int cellCap = Math.Min(maxCellsPerSheet, remainingBudget);
                            StreamWorksheetXml(wsEntry, sheetSnap, sharedStrings, budget, cellCap, snapshot.Warnings);
                            totalWorkbookCells += sheetSnap.Cells.Count;

                            // Read worksheet .rels for legacy/threaded comments, tables, and pivot tables
                            ReadWorksheetRelations(entryMap, targetPath, sheetSnap, budget);
                        }
                    }
                    else
                    {
                        snapshot.Warnings.Add($"Worksheet '{shName}' part could not be resolved (rId='{rId}').");
                    }

                    snapshot.Sheets.Add(sheetSnap);
                }

                if (snapshot.Sheets.Count > 0)
                {
                    int clampedActive = activeTabIdx >= 0 && activeTabIdx < snapshot.Sheets.Count ? activeTabIdx : 0;
                    snapshot.ActiveSheetName = snapshot.Sheets[clampedActive].Name;
                }
            }

            return snapshot;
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
                    if (xr.NodeType != XmlNodeType.Element || xr.LocalName != "si") continue;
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
        /// <c>&lt;r&gt;/&lt;t&gt;</c> children while strictly ignoring <c>&lt;rPh&gt;</c> phonetic runs!
        /// </summary>
        private static string ReadRichStringElementStreaming(XmlReader xr, string containerLocalName)
        {
            if (xr.IsEmptyElement) return string.Empty;
            int containerDepth = xr.Depth;
            var sb = new StringBuilder();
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
                            sb.Append(xr.ReadElementContentAsString());
                            alreadyAdvanced = true;
                        }
                    }
                }
            }

            return DecodeXstringEscapes(sb.ToString());
        }

        private static void StreamWorksheetXml(
            ZipArchiveEntry wsEntry,
            SheetSnapshot sheet,
            List<string> sharedStrings,
            ByteBudget budget,
            int maxCells,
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

                        // 1. Formula handling (normal, two-pass shared, dataTable, array)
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
                                if (string.Equals(fType, "array", StringComparison.OrdinalIgnoreCase) &&
                                    !string.IsNullOrEmpty(fRef) &&
                                    ExcelFormulaReferenceParser.TryParseSimpleRange(fRef, out int ar1, out int ac1, out int ar2, out int ac2) &&
                                    (ar2 > ar1 || ac2 > ac1))
                                {
                                    arrayFormulasToPropagate.Add(Tuple.Create(snapCell.Formula, ar1, ac1, ar2, ac2));
                                }
                            }
                        }

                        // 2. Cached / constant value handling
                        PopulateCellValue(snapCell, cellType, rawV, inlineText, sharedStrings);

                        if (snapCell.HasFormula)
                        {
                            snapCell.FormulaR1C1 = ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1(snapCell.Formula, r, c);
                        }

                        if (!snapCell.IsEmpty || pendingSlaves.Count > 0 && ReferenceEquals(pendingSlaves[pendingSlaves.Count - 1].Item1, snapCell))
                        {
                            sheet.SetCell(snapCell);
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

            // Pass 2: Resolve all buffered shared-formula slaves (handles slaves appearing BEFORE their master!)
            foreach (var slave in pendingSlaves)
            {
                var cell = slave.Item1;
                int si = slave.Item2;
                if (sharedMasters.TryGetValue(si, out SharedMasterInfo master))
                {
                    cell.Formula = ExcelFormulaReferenceParser.ShiftA1Formula(
                        master.Formula, cell.Row - master.MasterRow, cell.Col - master.MasterCol);
                    cell.FormulaR1C1 = ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1(cell.Formula, cell.Row, cell.Col);
                }
            }

            // Propagate Data Table & multi-cell CSE Array formulas to existing populated non-anchor cells
            PropagateRegionFormula(sheet, dataTablesToPropagate);
            PropagateRegionFormula(sheet, arrayFormulasToPropagate);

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

        private static void PropagateRegionFormula(SheetSnapshot sheet, List<Tuple<string, int, int, int, int>> regions)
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
                            existing.Formula = rg.Item1;
                            existing.FormulaR1C1 = ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1(rg.Item1, r, c);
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
            return ExcelFormulaReferenceParser.StripXlfnOutsideStrings(trimmed, stripXlpm: true);
        }

        private static void PopulateCellValue(CellSnapshot snapCell, string cellType, string rawV, string inlineText, List<string> sharedStrings)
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
                    snapCell.ValueKind = CellValueKind.Text;
                    snapCell.DisplayValue = sharedStrings[ssIdx];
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
                        snapCell.ValueKind = CellValueKind.Number;
                        snapCell.NumericValue = dt.ToOADate();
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

            // Also inspect externalLink*.xml directly for DDE and OLE links (which have no .rels Target!)
            if (entryMap.TryGetValue(extPartPath, out ZipArchiveEntry extXmlEntry))
            {
                try
                {
                    XDocument extDoc = LoadSmallEntryXml(extXmlEntry, budget);
                    foreach (var dde in extDoc.Descendants().Where(e => e.Name.LocalName == "ddeLink"))
                    {
                        string svc = (string)dde.Attribute("ddeService") ?? "DDE";
                        string topic = (string)dde.Attribute("ddeTopic") ?? string.Empty;
                        string label = $"[DDE] {svc}|{topic}";
                        if (!externalLinks.Contains(label, StringComparer.OrdinalIgnoreCase)) externalLinks.Add(label);
                        foundAny = true;
                    }
                    foreach (var ole in extDoc.Descendants().Where(e => e.Name.LocalName == "oleLink"))
                    {
                        string progId = (string)ole.Attribute("progId") ?? "OLE";
                        string label = $"[OLE] {progId}";
                        if (!externalLinks.Contains(label, StringComparer.OrdinalIgnoreCase)) externalLinks.Add(label);
                        foundAny = true;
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
            using (var bounded = new BoundedReadStream(entry.Open(), MaxPartUncompressedBytes, budget))
            using (var xr = CreateHardenedXmlReader(bounded))
            {
                return XDocument.Load(xr, LoadOptions.PreserveWhitespace);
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

        private static string NormalizeZipEntryKey(string fullName)
        {
            if (string.IsNullOrWhiteSpace(fullName)) return string.Empty;
            return fullName.Replace('\\', '/').TrimStart('/');
        }

        private static bool IsCriticalOpenXmlPart(string normPath)
        {
            return string.Equals(normPath, "xl/workbook.xml", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(normPath, "xl/_rels/workbook.xml.rels", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(normPath, "xl/vbaProject.bin", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(normPath, "xl/sharedStrings.xml", StringComparison.OrdinalIgnoreCase) ||
                   normPath.StartsWith("xl/worksheets/", StringComparison.OrdinalIgnoreCase);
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
