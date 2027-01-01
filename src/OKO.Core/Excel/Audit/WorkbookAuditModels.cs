using System;
using System.Collections.Generic;
using System.Globalization;

namespace OKO.Core.Excel.Audit
{
    public enum AuditScanScope
    {
        WholeWorkbook = 0,
        ActiveSheet = 1
    }

    public enum SheetVisibilityKind
    {
        Visible = 0,
        Hidden = 1,
        VeryHidden = 2
    }

    public enum CellValueKind
    {
        Empty = 0,
        Number = 1,
        Text = 2,
        Boolean = 3,
        Error = 4
    }

    public enum AuditSeverity
    {
        HighRisk = 0,
        Weakness = 1,
        Observation = 2
    }

    public enum AuditCategory
    {
        FormulaErrors = 0,
        CircularReference = 1,
        InconsistentFormula = 2,
        IncompleteRange = 3,
        HardcodedConstant = 4,
        VolatileFunction = 5,
        LookupRisk = 6,
        ComplexFormula = 7,
        ErrorMasking = 8,
        ExternalLink = 9,
        BrokenName = 10,
        StructureHygiene = 11
    }

    public enum FormulaMapCellKind
    {
        Empty = 0,
        UniqueFormula = 1,       // F
        CopiedAcross = 2,        // >
        CopiedDown = 3,          // v
        CopiedBoth = 4,          // +
        NumericConstant = 5,     // C
        TextConstant = 6,        // T
        CrossSheetLink = 7,      // L
        FormulaError = 8,        // E
        InconsistentAnomaly = 9  // !
    }

    public enum SheetDependencyRole
    {
        Isolated = 0,
        Input = 1,
        Calculation = 2,
        Output = 3,
        External = 4
    }

    public enum HygieneItemStatus
    {
        ActionNeeded = 0,
        Review = 1,
        Clean = 2
    }

    public sealed class WorkbookAuditOptions
    {
        public const string DefaultAllowedConstantsCsv = "0,1,-1,2,10,12,100,365,365.25,366";

        public AuditScanScope Scope { get; set; } = AuditScanScope.WholeWorkbook;
        public string ActiveSheetName { get; set; } = string.Empty;
        public HashSet<double> AllowedFormulaConstants { get; set; } = ParseAllowedConstants(DefaultAllowedConstantsCsv);
        public int MaxNestedIfDepth { get; set; } = 3;
        public int MaxFormulaLength { get; set; } = 250;
        public double CompareNumericTolerance { get; set; } = 1e-9;
        public int MaxCellsPerSheet { get; set; } = 250000;

        public static WorkbookAuditOptions FromSettings(OkoSettings settings, AuditScanScope scope = AuditScanScope.WholeWorkbook, string activeSheetName = null)
        {
            OkoSettings s = settings ?? new OkoSettings();
            return new WorkbookAuditOptions
            {
                Scope = scope,
                ActiveSheetName = activeSheetName ?? string.Empty,
                AllowedFormulaConstants = ParseAllowedConstants(s.ExcelAuditAllowedConstants),
                MaxNestedIfDepth = Math.Max(1, Math.Min(20, s.ExcelAuditMaxNestedIfDepth > 0 ? s.ExcelAuditMaxNestedIfDepth : 3)),
                MaxFormulaLength = Math.Max(50, Math.Min(8192, s.ExcelAuditMaxFormulaLength > 0 ? s.ExcelAuditMaxFormulaLength : 250)),
                CompareNumericTolerance = (!double.IsNaN(s.ExcelCompareNumericTolerance) &&
                                           !double.IsInfinity(s.ExcelCompareNumericTolerance) &&
                                           s.ExcelCompareNumericTolerance >= 0.0)
                    ? s.ExcelCompareNumericTolerance
                    : 1e-9
            };
        }

        public static HashSet<double> ParseAllowedConstants(string csv)
        {
            var set = new HashSet<double>();
            string raw = string.IsNullOrWhiteSpace(csv) ? DefaultAllowedConstantsCsv : csv;
            foreach (string part in raw.Split(new[] { ',', ';', ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (double.TryParse(part.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double val))
                {
                    set.Add(val);
                }
            }
            return set;
        }
    }

    public sealed class DefinedNameSnapshot
    {
        public string Name { get; set; } = string.Empty;
        public string ScopeSheet { get; set; } = string.Empty; // empty = Workbook scope
        public string RefersTo { get; set; } = string.Empty;
        public bool Visible { get; set; } = true;
    }

    public sealed class CellSnapshot
    {
        public int Row { get; set; }
        public int Col { get; set; }
        public string Formula { get; set; } = string.Empty;
        public string FormulaR1C1 { get; set; } = string.Empty;
        public string DisplayValue { get; set; } = string.Empty;
        public double? NumericValue { get; set; }
        public CellValueKind ValueKind { get; set; } = CellValueKind.Empty;
        public string ErrorText { get; set; } = string.Empty;
        public bool HasFormula => !string.IsNullOrEmpty(Formula) && Formula.StartsWith("=", StringComparison.Ordinal);
        public bool IsEmpty => !HasFormula && ValueKind == CellValueKind.Empty;
    }

    public sealed class SheetSnapshot
    {
        private readonly Dictionary<long, CellSnapshot> _cells = new Dictionary<long, CellSnapshot>();

        public string Name { get; set; } = string.Empty;
        public int Index { get; set; }
        public SheetVisibilityKind Visibility { get; set; } = SheetVisibilityKind.Visible;
        public int MinRow { get; set; }
        public int MaxRow { get; set; }
        public int MinCol { get; set; }
        public int MaxCol { get; set; }
        public int UsedRangeRowCount { get; set; }
        public int UsedRangeColCount { get; set; }
        public int ScannedMaxRow { get; set; }
        public int ScannedMaxCol { get; set; }
        public int HiddenRowCount { get; set; }
        public int HiddenColCount { get; set; }
        public int CommentCount { get; set; }
        public int TableCount { get; set; }
        public int PivotTableCount { get; set; }
        public int ConditionalFormatCount { get; set; }
        public int MergedAreaCount { get; set; }
        public List<string> MergedAreas { get; set; } = new List<string>();
        public bool HasAutoFilter { get; set; }
        public bool IsProtected { get; set; }
        public bool WasTruncated { get; set; }

        public IReadOnlyDictionary<long, CellSnapshot> Cells => _cells;

        public static long CellKey(int row, int col)
        {
            return ((long)row << 20) | (uint)col;
        }

        public void SetCell(CellSnapshot cell)
        {
            if (cell == null || cell.Row < 1 || cell.Col < 1) return;
            _cells[CellKey(cell.Row, cell.Col)] = cell;
            if (MinRow == 0 || cell.Row < MinRow) MinRow = cell.Row;
            if (cell.Row > MaxRow) MaxRow = cell.Row;
            if (MinCol == 0 || cell.Col < MinCol) MinCol = cell.Col;
            if (cell.Col > MaxCol) MaxCol = cell.Col;
        }

        public bool TryGetCell(int row, int col, out CellSnapshot cell)
        {
            if (row < 1 || col < 1)
            {
                cell = null;
                return false;
            }
            return _cells.TryGetValue(CellKey(row, col), out cell);
        }
    }

    public sealed class WorkbookSnapshot
    {
        private Dictionary<string, DefinedNameSnapshot> _workbookNameIndex;
        private Dictionary<string, Dictionary<string, DefinedNameSnapshot>> _sheetNameIndex;
        private int _indexedDefinedNameCount = -1;

        public string WorkbookName { get; set; } = string.Empty;
        public string FullPath { get; set; } = string.Empty;
        public string ActiveSheetName { get; set; } = string.Empty;
        public bool IsLiveSession { get; set; }
        public bool IsDate1904 { get; set; }
        public bool HasVbaProject { get; set; }
        public string VbaProjectSha256 { get; set; } = string.Empty;
        public List<SheetSnapshot> Sheets { get; set; } = new List<SheetSnapshot>();
        public List<DefinedNameSnapshot> DefinedNames { get; set; } = new List<DefinedNameSnapshot>();
        public List<string> ExternalLinkSources { get; set; } = new List<string>();
        public List<string> Warnings { get; set; } = new List<string>();
        public DateTime CapturedUtc { get; set; } = DateTime.UtcNow;

        public SheetSnapshot FindSheet(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return null;
            for (int i = 0; i < Sheets.Count; i++)
            {
                if (string.Equals(Sheets[i].Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    return Sheets[i];
                }
            }
            return null;
        }

        /// <summary>
        /// O(1) scope-aware Defined Name resolution (sheet-scoped before workbook-scoped),
        /// lazily indexed and refreshed automatically if <see cref="DefinedNames"/> count changes.
        /// </summary>
        internal DefinedNameSnapshot ResolveDefinedNameFast(string currentSheet, string name)
        {
            if (string.IsNullOrWhiteSpace(name) || DefinedNames == null || DefinedNames.Count == 0)
            {
                return null;
            }
            if (_workbookNameIndex == null || _indexedDefinedNameCount != DefinedNames.Count)
            {
                RebuildDefinedNameIndex();
            }
            if (!string.IsNullOrEmpty(currentSheet) &&
                _sheetNameIndex.TryGetValue(currentSheet, out var sheetNames) &&
                sheetNames.TryGetValue(name, out var scoped))
            {
                return scoped;
            }
            return _workbookNameIndex.TryGetValue(name, out var global) ? global : null;
        }

        private void RebuildDefinedNameIndex()
        {
            var wbIdx = new Dictionary<string, DefinedNameSnapshot>(StringComparer.OrdinalIgnoreCase);
            var shIdx = new Dictionary<string, Dictionary<string, DefinedNameSnapshot>>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < DefinedNames.Count; i++)
            {
                var dn = DefinedNames[i];
                if (dn == null || string.IsNullOrWhiteSpace(dn.Name)) continue;
                if (string.IsNullOrEmpty(dn.ScopeSheet))
                {
                    if (!wbIdx.ContainsKey(dn.Name)) wbIdx[dn.Name] = dn;
                }
                else
                {
                    if (!shIdx.TryGetValue(dn.ScopeSheet, out var map))
                    {
                        map = new Dictionary<string, DefinedNameSnapshot>(StringComparer.OrdinalIgnoreCase);
                        shIdx[dn.ScopeSheet] = map;
                    }
                    if (!map.ContainsKey(dn.Name)) map[dn.Name] = dn;
                }
            }
            _workbookNameIndex = wbIdx;
            _sheetNameIndex = shIdx;
            _indexedDefinedNameCount = DefinedNames.Count;
        }
    }

    public sealed class BundledAuditFinding
    {
        public string RuleId { get; set; } = string.Empty;
        public string Title { get; set; } = string.Empty;
        public AuditSeverity Severity { get; set; }
        public AuditCategory Category { get; set; }
        public string SheetName { get; set; } = string.Empty;
        public string RangeAddress { get; set; } = string.Empty;
        public int StartRow { get; set; }
        public int StartCol { get; set; }
        public int EndRow { get; set; }
        public int EndCol { get; set; }
        public int CellCount { get; set; } = 1;
        public string SampleFormula { get; set; } = string.Empty;
        public string Explanation { get; set; } = string.Empty;
        public string Remediation { get; set; } = string.Empty;
        public string CyclePath { get; set; } = string.Empty;
    }

    public sealed class SheetQualitySummary
    {
        public string SheetName { get; set; } = string.Empty;
        public SheetVisibilityKind Visibility { get; set; }
        public int NonEmptyCells { get; set; }
        public int FormulaCells { get; set; }
        public int HighRiskCount { get; set; }
        public int WeaknessCount { get; set; }
        public int ObservationCount { get; set; }
        public int TotalIssues => HighRiskCount + WeaknessCount + ObservationCount;
    }

    public sealed class WorkbookAuditReport
    {
        public string WorkbookName { get; set; } = string.Empty;
        public DateTime GeneratedUtc { get; set; } = DateTime.UtcNow;
        public List<BundledAuditFinding> Findings { get; set; } = new List<BundledAuditFinding>();
        public List<SheetQualitySummary> SheetSummaries { get; set; } = new List<SheetQualitySummary>();
        public List<string> CircularPaths { get; set; } = new List<string>();
        public HashSet<string> InconsistentCellKeys { get; set; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, HashSet<long>> InconsistentCellKeysBySheet { get; set; } = new Dictionary<string, HashSet<long>>(StringComparer.OrdinalIgnoreCase);

        public int HighRiskCount { get; set; }
        public int WeaknessCount { get; set; }
        public int ObservationCount { get; set; }
    }

    public sealed class FormulaMapSheet
    {
        public string SheetName { get; set; } = string.Empty;
        public int MinRow { get; set; }
        public int MaxRow { get; set; }
        public int MinCol { get; set; }
        public int MaxCol { get; set; }
        public Dictionary<long, FormulaMapCellKind> CellKinds { get; set; } = new Dictionary<long, FormulaMapCellKind>();
        public int NonEmptyCount { get; set; }
        public int FormulaCount { get; set; }
        public int UniqueFormulaCount { get; set; }
        public int CopiedFormulaCount { get; set; }
        public int ConstantCount { get; set; }
        public int CrossSheetLinkCount { get; set; }
        public int ErrorCount { get; set; }
        public int AnomalyCount { get; set; }

        public double ConsistencyPercent => FormulaCount > 0
            ? Math.Round(100.0 * CopiedFormulaCount / FormulaCount, 1)
            : 100.0;

        public static string GetCode(FormulaMapCellKind kind)
        {
            switch (kind)
            {
                case FormulaMapCellKind.UniqueFormula: return "F";
                case FormulaMapCellKind.CopiedAcross: return ">";
                case FormulaMapCellKind.CopiedDown: return "v";
                case FormulaMapCellKind.CopiedBoth: return "+";
                case FormulaMapCellKind.NumericConstant: return "C";
                case FormulaMapCellKind.TextConstant: return "T";
                case FormulaMapCellKind.CrossSheetLink: return "L";
                case FormulaMapCellKind.FormulaError: return "E";
                case FormulaMapCellKind.InconsistentAnomaly: return "!";
                default: return string.Empty;
            }
        }
    }

    public sealed class DependencyLinkSample
    {
        public string TargetSheet { get; set; } = string.Empty;
        public string TargetAddress { get; set; } = string.Empty;
        public string SourceSheet { get; set; } = string.Empty;
        public string SourceReference { get; set; } = string.Empty;
        public string Formula { get; set; } = string.Empty;
    }

    public sealed class DependencyGraphNode
    {
        public string Id { get; set; } = string.Empty;
        public string Label { get; set; } = string.Empty;
        public SheetDependencyRole Role { get; set; }
        public SheetVisibilityKind Visibility { get; set; } = SheetVisibilityKind.Visible;
        public int FormulaCount { get; set; }
        public int NonEmptyCount { get; set; }
        public int HighRiskCount { get; set; }
        public int IncomingEdges { get; set; }
        public int OutgoingEdges { get; set; }
        public int Layer { get; set; }
        public int OrderInLayer { get; set; }
        public float LayoutX { get; set; }
        public float LayoutY { get; set; }
    }

    public sealed class DependencyGraphEdge
    {
        public string SourceId { get; set; } = string.Empty;
        public string TargetId { get; set; } = string.Empty;
        public int ReferenceCount { get; set; }
        public bool IsPartOfSheetCycle { get; set; }
        public List<DependencyLinkSample> Samples { get; set; } = new List<DependencyLinkSample>();
    }

    public sealed class WorkbookDependencyGraph
    {
        public string WorkbookName { get; set; } = string.Empty;
        public List<DependencyGraphNode> Nodes { get; set; } = new List<DependencyGraphNode>();
        public List<DependencyGraphEdge> Edges { get; set; } = new List<DependencyGraphEdge>();
        public List<string> SheetCycles { get; set; } = new List<string>();
    }

    public sealed class TraceTreeNode
    {
        public string SheetName { get; set; } = string.Empty;
        public string Address { get; set; } = string.Empty;
        public string DisplayLabel { get; set; } = string.Empty;
        public string Formula { get; set; } = string.Empty;
        public string ValueDisplay { get; set; } = string.Empty;
        public bool IsCircular { get; set; }
        public bool IsExternal { get; set; }
        public bool IsDefinedName { get; set; }
        public bool IsRangeSummary { get; set; }
        public int Depth { get; set; }
        public List<TraceTreeNode> Children { get; set; } = new List<TraceTreeNode>();
    }

    public sealed class HygieneFinding
    {
        public string Category { get; set; } = string.Empty;
        public HygieneItemStatus Status { get; set; }
        public string Summary { get; set; } = string.Empty;
        public string Detail { get; set; } = string.Empty;
        public string SheetName { get; set; } = string.Empty;
        public string RangeAddress { get; set; } = string.Empty;
    }

    public sealed class WorkbookHygieneReport
    {
        public string WorkbookName { get; set; } = string.Empty;
        public List<HygieneFinding> Items { get; set; } = new List<HygieneFinding>();
        public int ActionNeededCount { get; set; }
        public int ReviewCount { get; set; }
        public int CleanCount { get; set; }
    }

    public enum CellDiffKind
    {
        FormulaChanged = 0,
        ValueChanged = 1,
        Added = 2,
        Removed = 3,
        FormulaShiftedOnly = 4
    }

    public sealed class SheetDiffSummary
    {
        public string SheetName { get; set; } = string.Empty;
        public string Status { get; set; } = string.Empty; // Matched, Added, Removed, VisibilityChanged
        public SheetVisibilityKind BaselineVisibility { get; set; } = SheetVisibilityKind.Visible;
        public SheetVisibilityKind RevisedVisibility { get; set; } = SheetVisibilityKind.Visible;
        public int InsertedRows { get; set; }
        public int DeletedRows { get; set; }
        public int InsertedCols { get; set; }
        public int DeletedCols { get; set; }
        public int FormulaChanges { get; set; }
        public int ValueChanges { get; set; }
        public int AddedCells { get; set; }
        public int RemovedCells { get; set; }
        public List<string> ShiftNotes { get; set; } = new List<string>();
    }

    public sealed class CellDiffItem
    {
        public string SheetName { get; set; } = string.Empty;
        public string BaselineAddress { get; set; } = string.Empty;
        public string RevisedAddress { get; set; } = string.Empty;
        public CellDiffKind Kind { get; set; }
        public string BaselineFormula { get; set; } = string.Empty;
        public string RevisedFormula { get; set; } = string.Empty;
        public string BaselineValue { get; set; } = string.Empty;
        public string RevisedValue { get; set; } = string.Empty;
    }

    public sealed class WorkbookDiffReport
    {
        public string BaselinePath { get; set; } = string.Empty;
        public string RevisedPath { get; set; } = string.Empty;
        public string BaselineWorkbookName { get; set; } = string.Empty;
        public string RevisedWorkbookName { get; set; } = string.Empty;
        public bool BaselineIsLiveSession { get; set; }
        public bool RevisedIsLiveSession { get; set; }
        public bool HasHiddenSheets { get; set; }
        public string VbaStatus { get; set; } = "None"; // None, Unchanged, Added, Removed, Modified, Present (Live — not hashed), Unverified (Oversized)
        public bool HasSheetOrderChanged { get; set; }
        public bool CellDiffsTruncated { get; set; }
        public int UncappedCellDiffCount { get; set; }
        public List<SheetDiffSummary> SheetSummaries { get; set; } = new List<SheetDiffSummary>();
        public List<CellDiffItem> CellDiffs { get; set; } = new List<CellDiffItem>();
        public List<string> StructuralDiffs { get; set; } = new List<string>();
        public List<string> DefinedNameDiffs { get; set; } = new List<string>();
        public List<string> ExternalLinkDiffs { get; set; } = new List<string>();
        public List<string> Warnings { get; set; } = new List<string>();
        public int TotalDifferences =>
            Math.Max(UncappedCellDiffCount, CellDiffs.Count) +
            StructuralDiffs.Count +
            DefinedNameDiffs.Count +
            ExternalLinkDiffs.Count;
    }

    public sealed class OkoXlAnalysisBundle
    {
        public WorkbookSnapshot Snapshot { get; set; }
        public WorkbookAuditOptions Options { get; set; }
        public WorkbookAuditReport RiskReport { get; set; }
        public Dictionary<string, FormulaMapSheet> FormulaMaps { get; set; } = new Dictionary<string, FormulaMapSheet>(StringComparer.OrdinalIgnoreCase);
        public WorkbookDependencyGraph DependencyGraph { get; set; }
        public WorkbookHygieneReport HygieneReport { get; set; }
        public PrecedentDependentTracer.ReverseDependencyIndex ReverseDependencyIndex { get; set; }
    }
}
