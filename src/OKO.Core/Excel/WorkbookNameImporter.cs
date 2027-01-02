using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using OKO.Shared;

namespace OKO.Core.Excel
{
    public sealed class ImportedDefinedNameSpec
    {
        public string Name { get; set; }
        public string Formula { get; set; }
        public string Comment { get; set; }
        public bool IsLambda { get; set; }
        public string[] Dependencies { get; set; } = new string[0];
        public string[] ReferencedTables { get; set; } = new string[0];
        public string[] ReferencedSheets { get; set; } = new string[0];
        public bool RequiresCompanionSheet => ReferencedSheets != null && ReferencedSheets.Length > 0;
    }

    public sealed class WorkbookNameScanResult
    {
        public string SourcePath { get; set; }
        public string SourceDisplayName { get; set; }
        public List<string> SheetNames { get; set; } = new List<string>();
        public Dictionary<string, string> TableToSheetMap { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public List<ImportedDefinedNameSpec> Names { get; set; } = new List<ImportedDefinedNameSpec>();
        public int SkippedCount { get; set; }
    }

    /// <summary>
    /// Security-hardened, zero-COM Open XML (.xlsx / .xlsm) scanner that discovers workbook-scoped
    /// Defined Names and LAMBDAs, strips OOXML _xlfn./_xlpm. prefixes, resolves inter-name dependencies,
    /// and detects companion worksheets/ListObject tables referenced by each formula.
    /// </summary>
    public static class WorkbookNameImporter
    {
        private const long MaxArchiveBytes = 64L * 1024L * 1024L;
        private const long MaxXmlPartBytes = 4L * 1024L * 1024L;

        private static readonly Regex ExternalWorkbookRefRx = new Regex(@"\[[^\]]+\]", RegexOptions.Compiled);

        public static WorkbookNameScanResult ScanOpenXmlFile(string filePath)
        {
            if (!LocalPathGuard.TryValidateLocalPath(filePath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string fullPath, out string pathErr))
            {
                throw new ArgumentException("Invalid workbook path: " + pathErr, nameof(filePath));
            }

            string ext = Path.GetExtension(fullPath);
            if (!string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException("Only .xlsx and .xlsm workbooks are supported for name import.", nameof(filePath));
            }

            if (!File.Exists(fullPath))
            {
                throw new FileNotFoundException("Workbook file not found.", fullPath);
            }

            var fileInfo = new FileInfo(fullPath);
            if (fileInfo.Length <= 0 || fileInfo.Length > MaxArchiveBytes)
            {
                throw new InvalidOperationException($"Workbook size ({fileInfo.Length:N0} bytes) exceeds the {MaxArchiveBytes / (1024 * 1024)} MB safety limit.");
            }

            using (var fs = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var archive = new ZipArchive(fs, ZipArchiveMode.Read, leaveOpen: false))
            {
                return ScanArchive(archive, fullPath, Path.GetFileName(fullPath));
            }
        }

        public static WorkbookNameScanResult ScanArchive(ZipArchive archive, string sourcePath, string displayName)
        {
            if (archive == null) throw new ArgumentNullException(nameof(archive));

            var result = new WorkbookNameScanResult
            {
                SourcePath = sourcePath ?? string.Empty,
                SourceDisplayName = string.IsNullOrWhiteSpace(displayName) ? Path.GetFileName(sourcePath ?? "Workbook") : displayName
            };

            ZipArchiveEntry wbEntry = FindEntry(archive, "xl/workbook.xml");
            if (wbEntry == null)
            {
                throw new InvalidDataException("Workbook does not contain xl/workbook.xml.");
            }

            XDocument wbDoc = LoadXmlBounded(wbEntry);
            Dictionary<string, string> wbRels = LoadRelationships(archive, "xl/_rels/workbook.xml.rels", "xl/");

            // 1. Map worksheet names & paths
            var sheetPathToName = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (XElement sheetEl in wbDoc.Descendants().Where(x => x.Name.LocalName == "sheet"))
            {
                string sheetName = (string)sheetEl.Attribute("name");
                if (string.IsNullOrWhiteSpace(sheetName)) continue;
                result.SheetNames.Add(sheetName);

                XAttribute relAttr = sheetEl.Attributes().FirstOrDefault(a => a.Name.LocalName == "id");
                if (relAttr != null && wbRels.TryGetValue(relAttr.Value, out string targetPath))
                {
                    sheetPathToName[targetPath] = sheetName;
                }
            }

            // 2. Map every Excel ListObject table name -> owning worksheet name
            foreach (var kv in sheetPathToName)
            {
                string sheetPath = kv.Key;
                string sheetName = kv.Value;
                string sheetDir = GetZipDirectory(sheetPath);
                string sheetFile = GetZipFileName(sheetPath);
                string relsPath = sheetDir + "_rels/" + sheetFile + ".rels";
                Dictionary<string, string> sheetRels = LoadRelationships(archive, relsPath, sheetDir);

                foreach (string target in sheetRels.Values)
                {
                    if (!target.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;
                    if (target.IndexOf("/tables/", StringComparison.OrdinalIgnoreCase) < 0 &&
                        !target.StartsWith("xl/tables/", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                    ZipArchiveEntry tblEntry = FindEntry(archive, target);
                    if (tblEntry == null) continue;
                    try
                    {
                        XDocument tblDoc = LoadXmlBounded(tblEntry);
                        string tableName = (string)tblDoc.Root?.Attribute("name");
                        if (!string.IsNullOrWhiteSpace(tableName))
                        {
                            result.TableToSheetMap[tableName] = sheetName;
                        }
                    }
                    catch { }
                }
            }

            // 3. Extract workbook-scoped Defined Names
            var rawSpecs = new List<ImportedDefinedNameSpec>();
            foreach (XElement dn in wbDoc.Descendants().Where(x => x.Name.LocalName == "definedName"))
            {
                string name = ((string)dn.Attribute("name") ?? string.Empty).Trim();
                bool isSheetLocal = dn.Attribute("localSheetId") != null;
                bool isHidden = string.Equals((string)dn.Attribute("hidden"), "1", StringComparison.OrdinalIgnoreCase) ||
                                string.Equals((string)dn.Attribute("hidden"), "true", StringComparison.OrdinalIgnoreCase);

                if (isSheetLocal || isHidden || IsSystemOrInternalName(name))
                {
                    result.SkippedCount++;
                    continue;
                }

                string rawFormula = (dn.Value ?? string.Empty).Trim();
                if (string.IsNullOrWhiteSpace(rawFormula))
                {
                    result.SkippedCount++;
                    continue;
                }
                if (!rawFormula.StartsWith("=", StringComparison.Ordinal))
                {
                    rawFormula = "=" + rawFormula;
                }

                string cleanFormula = NormalizeImportedFormula(rawFormula, result.TableToSheetMap.Keys);
                if (cleanFormula.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    cleanFormula.IndexOf("#NAME?", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    HasExternalWorkbookLink(cleanFormula))
                {
                    result.SkippedCount++;
                    continue;
                }

                string comment = ((string)dn.Attribute("comment") ?? string.Empty).Trim();
                bool isLambda = cleanFormula.TrimStart('=').TrimStart().StartsWith("LAMBDA(", StringComparison.OrdinalIgnoreCase);

                rawSpecs.Add(new ImportedDefinedNameSpec
                {
                    Name = name,
                    Formula = cleanFormula,
                    Comment = comment,
                    IsLambda = isLambda
                });
            }

            // 4. Analyze inter-name dependencies and referenced tables/sheets
            AnalyzeReferences(rawSpecs, result.SheetNames, result.TableToSheetMap);
            result.Names = rawSpecs;
            return result;
        }

        public static void AnalyzeReferences(
            IList<ImportedDefinedNameSpec> specs,
            IList<string> sheetNames,
            IDictionary<string, string> tableToSheetMap)
        {
            if (specs == null) return;
            var allNameSet = new HashSet<string>(specs.Select(s => s.Name), StringComparer.OrdinalIgnoreCase);

            foreach (var spec in specs)
            {
                var deps = new List<string>();
                foreach (string candidate in allNameSet)
                {
                    if (string.Equals(candidate, spec.Name, StringComparison.OrdinalIgnoreCase)) continue;
                    if (FormulaTransformer.FormulaReferencesIdentifier(spec.Formula, candidate))
                    {
                        deps.Add(candidate);
                    }
                }
                spec.Dependencies = deps.OrderBy(d => d, StringComparer.OrdinalIgnoreCase).ToArray();

                var refTables = new List<string>();
                var refSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                if (tableToSheetMap != null)
                {
                    foreach (var kv in tableToSheetMap)
                    {
                        if (FormulaTransformer.FormulaReferencesIdentifier(spec.Formula, kv.Key))
                        {
                            refTables.Add(kv.Key);
                            if (!string.IsNullOrWhiteSpace(kv.Value))
                            {
                                refSheets.Add(kv.Value);
                            }
                        }
                    }
                }

                if (sheetNames != null)
                {
                    foreach (string sheet in sheetNames)
                    {
                        if (FormulaReferencesSheet(spec.Formula, sheet))
                        {
                            refSheets.Add(sheet);
                        }
                    }
                }

                spec.ReferencedTables = refTables.OrderBy(t => t, StringComparer.OrdinalIgnoreCase).ToArray();
                spec.ReferencedSheets = refSheets.OrderBy(s => s, StringComparer.OrdinalIgnoreCase).ToArray();
            }
        }

        public static List<ImportedDefinedNameSpec> ResolveImportOrder(
            IEnumerable<string> selectedNames,
            IList<ImportedDefinedNameSpec> sourceSpecs)
        {
            var result = new List<ImportedDefinedNameSpec>();
            if (selectedNames == null || sourceSpecs == null) return result;

            var byName = sourceSpecs.ToDictionary(s => s.Name, StringComparer.OrdinalIgnoreCase);
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            void Visit(string name)
            {
                if (string.IsNullOrWhiteSpace(name) || visited.Contains(name)) return;
                if (!byName.TryGetValue(name, out var spec)) return;
                visited.Add(spec.Name);
                foreach (string dep in spec.Dependencies)
                {
                    Visit(dep);
                }
                result.Add(spec);
            }

            foreach (string name in selectedNames) Visit(name);
            return result;
        }

        public static List<string> FindSelectedDependents(
            string candidateName,
            IEnumerable<string> currentlySelected,
            IList<ImportedDefinedNameSpec> sourceSpecs)
        {
            var dependents = new List<string>();
            if (string.IsNullOrWhiteSpace(candidateName) || currentlySelected == null || sourceSpecs == null) return dependents;

            foreach (string sel in currentlySelected.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (string.Equals(sel, candidateName, StringComparison.OrdinalIgnoreCase)) continue;
                var closure = ResolveImportOrder(new[] { sel }, sourceSpecs);
                if (closure.Any(s => string.Equals(s.Name, candidateName, StringComparison.OrdinalIgnoreCase)))
                {
                    dependents.Add(sel);
                }
            }
            return dependents;
        }

        public static List<string> ResolveRequiredSheets(IEnumerable<ImportedDefinedNameSpec> orderedSpecs)
        {
            var sheets = new List<string>();
            if (orderedSpecs == null) return sheets;
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var spec in orderedSpecs)
            {
                if (spec?.ReferencedSheets == null) continue;
                foreach (string s in spec.ReferencedSheets)
                {
                    if (!string.IsNullOrWhiteSpace(s) && seen.Add(s))
                    {
                        sheets.Add(s);
                    }
                }
            }
            return sheets;
        }

        public static string NormalizeImportedFormula(string rawFormula, IEnumerable<string> knownTableNames = null)
        {
            if (string.IsNullOrWhiteSpace(rawFormula)) return string.Empty;
            // 1. Convert OOXML optional LAMBDA parameters (_xlop.param -> [param]) outside string literals
            string withOptionalParams = ReplaceOutsideStrings(rawFormula, new Regex(@"\b_xlop\.([A-Za-z_][A-Za-z0-9_.]*)", RegexOptions.IgnoreCase), "[$1]");
            // 2. Strip _xlfn._xlws., _xlfn., _xlpm. prefixes for clean Excel COM Names.Add syntax
            string clean = FormulaTransformer.StripXlfnPrefixesForDisplay(withOptionalParams);
            // 3. Expand shorthand TableName[Col] -> TableName[[#Data],[Col]] for known tables so Excel COM Names.Add accepts it
            if (knownTableNames != null)
            {
                foreach (string tbl in knownTableNames.Where(t => !string.IsNullOrWhiteSpace(t)).OrderByDescending(t => t.Length))
                {
                    string pattern = @"(?<![A-Za-z0-9_\.])" + Regex.Escape(tbl) + @"\[([^\[\]#@][^\[\]]*)\]";
                    clean = ReplaceOutsideStrings(clean, new Regex(pattern, RegexOptions.IgnoreCase), tbl + "[[#Data],[$1]]");
                }
            }
            return clean;
        }

        private static string ReplaceOutsideStrings(string formula, Regex regex, string replacement)
        {
            if (string.IsNullOrEmpty(formula)) return formula;
            var sb = new System.Text.StringBuilder(formula.Length);
            int segmentStart = 0;
            bool inQuotes = false;
            for (int i = 0; i < formula.Length; i++)
            {
                if (formula[i] == '"')
                {
                    if (!inQuotes)
                    {
                        if (i > segmentStart)
                        {
                            sb.Append(regex.Replace(formula.Substring(segmentStart, i - segmentStart), replacement));
                        }
                        segmentStart = i;
                        inQuotes = true;
                    }
                    else
                    {
                        if (i + 1 < formula.Length && formula[i + 1] == '"') { i++; continue; }
                        sb.Append(formula.Substring(segmentStart, i - segmentStart + 1));
                        segmentStart = i + 1;
                        inQuotes = false;
                    }
                }
            }
            if (segmentStart < formula.Length)
            {
                string tail = formula.Substring(segmentStart);
                sb.Append(inQuotes ? tail : regex.Replace(tail, replacement));
            }
            return sb.ToString();
        }

        public static bool IsSystemOrInternalName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return true;
            return name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) ||
                   name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) ||
                   name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) ||
                   name.StartsWith("_xlws.", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(name, "Print_Area", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(name, "Print_Titles", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(name, "_FilterDatabase", StringComparison.OrdinalIgnoreCase);
        }

        private static bool HasExternalWorkbookLink(string formula)
        {
            if (string.IsNullOrEmpty(formula)) return false;
            // Strip double-quoted string literals before checking for [Workbook.xlsx] or [1] external links
            string outsideStrings = StripStringLiterals(formula);
            foreach (Match m in ExternalWorkbookRefRx.Matches(outsideStrings))
            {
                string inner = m.Value;
                // Structured table refs like [#Data], [Compiled_Pattern], [@[Col]] are internal;
                // external links are numeric [1] or contain .xls/.xlsx/.xlsm/.xlsb!
                if (Regex.IsMatch(inner, @"^\[\d+\]$") ||
                    inner.IndexOf(".xls", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }
            }
            return false;
        }

        private static bool FormulaReferencesSheet(string formula, string sheetName)
        {
            if (string.IsNullOrWhiteSpace(formula) || string.IsNullOrWhiteSpace(sheetName)) return false;
            string outsideStrings = StripStringLiterals(formula);
            string escapedQuoted = "'" + sheetName.Replace("'", "''") + "'!";
            if (outsideStrings.IndexOf(escapedQuoted, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            string unquoted = sheetName + "!";
            int idx = outsideStrings.IndexOf(unquoted, StringComparison.OrdinalIgnoreCase);
            while (idx >= 0)
            {
                bool validStart = idx == 0 || (!char.IsLetterOrDigit(outsideStrings[idx - 1]) && outsideStrings[idx - 1] != '_');
                if (validStart) return true;
                idx = outsideStrings.IndexOf(unquoted, idx + 1, StringComparison.OrdinalIgnoreCase);
            }
            return false;
        }

        private static string StripStringLiterals(string formula)
        {
            var sb = new System.Text.StringBuilder(formula.Length);
            bool inQuotes = false;
            for (int i = 0; i < formula.Length; i++)
            {
                char ch = formula[i];
                if (ch == '"')
                {
                    inQuotes = !inQuotes;
                    continue;
                }
                if (!inQuotes) sb.Append(ch);
            }
            return sb.ToString();
        }

        private static ZipArchiveEntry FindEntry(ZipArchive archive, string normalizedPath)
        {
            string target = normalizedPath.TrimStart('/').Replace('\\', '/');
            return archive.Entries.FirstOrDefault(e =>
                string.Equals(e.FullName.TrimStart('/').Replace('\\', '/'), target, StringComparison.OrdinalIgnoreCase));
        }

        private static XDocument LoadXmlBounded(ZipArchiveEntry entry)
        {
            using (Stream raw = entry.Open())
            using (var ms = new MemoryStream())
            {
                byte[] buffer = new byte[16384];
                long total = 0;
                int read;
                while ((read = raw.Read(buffer, 0, buffer.Length)) > 0)
                {
                    total += read;
                    if (total > MaxXmlPartBytes)
                    {
                        throw new InvalidDataException($"XML part '{entry.FullName}' exceeds {MaxXmlPartBytes / (1024 * 1024)} MB safety cap.");
                    }
                    ms.Write(buffer, 0, read);
                }
                ms.Position = 0;
                var settings = new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null,
                    MaxCharactersInDocument = MaxXmlPartBytes
                };
                using (XmlReader xr = XmlReader.Create(ms, settings))
                {
                    return XDocument.Load(xr);
                }
            }
        }

        private static Dictionary<string, string> LoadRelationships(ZipArchive archive, string relsPath, string baseDir)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            ZipArchiveEntry entry = FindEntry(archive, relsPath);
            if (entry == null) return map;
            try
            {
                XDocument doc = LoadXmlBounded(entry);
                foreach (XElement rel in doc.Descendants().Where(x => x.Name.LocalName == "Relationship"))
                {
                    string id = (string)rel.Attribute("Id");
                    string target = (string)rel.Attribute("Target");
                    string targetMode = (string)rel.Attribute("TargetMode");
                    if (string.IsNullOrWhiteSpace(id) || string.IsNullOrWhiteSpace(target)) continue;
                    if (string.Equals(targetMode, "External", StringComparison.OrdinalIgnoreCase)) continue;
                    map[id] = ResolveZipRelativePath(baseDir, target);
                }
            }
            catch { }
            return map;
        }

        private static string ResolveZipRelativePath(string baseDir, string target)
        {
            string cleanTarget = target.Replace('\\', '/');
            if (cleanTarget.StartsWith("/", StringComparison.Ordinal))
            {
                return cleanTarget.TrimStart('/');
            }
            var parts = new List<string>();
            foreach (string seg in (baseDir + cleanTarget).Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (seg == ".") continue;
                if (seg == "..")
                {
                    if (parts.Count > 0) parts.RemoveAt(parts.Count - 1);
                }
                else
                {
                    parts.Add(seg);
                }
            }
            return string.Join("/", parts);
        }

        private static string GetZipDirectory(string zipPath)
        {
            int idx = zipPath.LastIndexOf('/');
            return idx >= 0 ? zipPath.Substring(0, idx + 1) : string.Empty;
        }

        private static string GetZipFileName(string zipPath)
        {
            int idx = zipPath.LastIndexOf('/');
            return idx >= 0 ? zipPath.Substring(idx + 1) : zipPath;
        }
    }
}
