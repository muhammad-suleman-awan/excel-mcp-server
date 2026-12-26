using System.Globalization;
using ClosedXML.Excel;
using ModelContextProtocol;

namespace ExcelMcpServer;

/// <summary>Answers questions about a workbook. It never changes or recalculates it.</summary>
public sealed class WorkbookInspector(WorkbookStore store)
{
    private const int MaxCells = 500, MaxErrorCells = 20, MaxTraceNodes = 200, MaxFormulasPerRange = 20;

    public IReadOnlyList<string> ListWorkbooks() => store.List();

    public WorkbookSummary Describe(string path) => store.Read(path, workbook => new WorkbookSummary(
        path,
        Path.GetExtension(path).Equals(".xlsm", StringComparison.OrdinalIgnoreCase),
        workbook.Worksheets.Select(DescribeSheet).ToList(),
        AllNames(workbook).Select(n => new NameSummary(n.Name, n.RefersTo)).ToList()));

    public CellList ReadRange(string path, string sheet, string range) => store.Read(path, workbook =>
    {
        var worksheet = GetSheet(workbook, sheet);
        return ToList(UsedCells(worksheet, ParseArea(range, worksheet.Name)), MaxCells);
    });

    public CellList FindFormulas(string path, string? sheet, string? contains, int limit) => store.Read(path, workbook =>
    {
        IEnumerable<IXLWorksheet> sheets = string.IsNullOrWhiteSpace(sheet) ? workbook.Worksheets : [GetSheet(workbook, sheet)];
        return ToList(sheets.SelectMany(FormulaCells)
            .Where(c => string.IsNullOrEmpty(contains) || c.FormulaA1.Contains(contains, StringComparison.OrdinalIgnoreCase)),
            Math.Clamp(limit, 1, MaxCells));
    });

    public CellList FindDependents(string path, string sheet, string cell) => store.Read(path, workbook =>
    {
        var target = GetCell(workbook, sheet, cell);
        return ToList(workbook.Worksheets.SelectMany(FormulaCells).Where(c =>
            Resolve(workbook, c.Worksheet, c.FormulaA1).Any(r => r.Area?.Contains(
                target.Worksheet.Name, target.Address.RowNumber, target.Address.ColumnNumber) == true)), MaxCells);
    });

    public TraceNode TracePrecedents(string path, string sheet, string cell, int depth) => store.Read(path, workbook =>
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        return TraceCell(workbook, GetCell(workbook, sheet, cell), Math.Clamp(depth, 1, 10), seen, [], new Budget(MaxTraceNodes));
    });

    private TraceNode TraceCell(IXLWorkbook workbook, IXLCell cell, int depth, HashSet<string> seen, HashSet<string> path, Budget budget)
    {
        budget.Left--;
        var info = ToInfo(cell);
        var node = new TraceNode(info.Cell, info.Value, info.Formula);
        if (info.Formula is null) return node;
        if (path.Contains(info.Cell)) return node with { Note = "Circular reference" };
        if (seen.Contains(info.Cell)) return node with { Note = "Already shown above" };
        if (depth == 0) return node with { Note = "Depth limit reached" };

        seen.Add(info.Cell);
        path.Add(info.Cell);
        var children = new List<TraceNode>();
        foreach (var reference in Resolve(workbook, cell.Worksheet, cell.FormulaA1))
        {
            if (budget.Left <= 0)
            {
                children.Add(new TraceNode("...", Note: "Too many inputs to show"));
                break;
            }
            children.Add(TraceReference(workbook, reference, depth - 1, seen, path, budget));
        }
        path.Remove(info.Cell);
        return node with { DependsOn = children };
    }

    private TraceNode TraceReference(IXLWorkbook workbook, FormulaReference reference, int depth, HashSet<string> seen, HashSet<string> path, Budget budget)
    {
        if (reference.Area is not { } area)
        {
            budget.Left--;
            return new TraceNode(reference.Text, Note: reference.Kind == ReferenceKind.Name
                ? "Name not found in this workbook"
                : "Not followed: another workbook, a table or several sheets");
        }
        if (!workbook.TryGetWorksheet(area.Sheet, out var worksheet))
        {
            budget.Left--;
            return new TraceNode(reference.Text, Note: "Sheet not found");
        }
        if (area.IsSingleCell)
            return TraceCell(workbook, worksheet.Cell(area.FirstRow, area.FirstColumn), depth, seen, path, budget);

        budget.Left--;
        var used = UsedCells(worksheet, area).ToList();
        var formulas = used.Where(c => c.HasFormula).ToList();
        var children = new List<TraceNode>();
        foreach (var cell in formulas.Take(MaxFormulasPerRange))
        {
            if (budget.Left <= 0) break;
            children.Add(TraceCell(workbook, cell, depth, seen, path, budget));
        }
        var note = $"{used.Count} used cells, {formulas.Count} with formulas";
        if (children.Count < formulas.Count) note += $" (first {children.Count} shown)";
        return new TraceNode(reference.Text, Note: note, DependsOn: children.Count > 0 ? children : null);
    }

    /// <summary>Gets a formula's references, replacing defined names with the cells they stand for.</summary>
    private static IEnumerable<FormulaReference> Resolve(IXLWorkbook workbook, IXLWorksheet sheet, string formula)
    {
        foreach (var reference in FormulaParser.GetReferences(formula, sheet.Name))
        {
            if (reference.Kind != ReferenceKind.Name)
            {
                yield return reference;
                continue;
            }
            if (reference.Text.ToUpperInvariant() is "TRUE" or "FALSE") continue;

            var name = FindName(sheet.DefinedNames, reference.Text) ?? FindName(workbook.DefinedNames, reference.Text);
            if (name is null)
            {
                yield return reference;
                continue;
            }
            foreach (var target in FormulaParser.GetReferences(name.RefersTo, sheet.Name))
                yield return target with { Text = $"{reference.Text} ({target.Text})" };
        }
    }

    private static IXLDefinedName? FindName(IXLDefinedNames names, string name) =>
        names.FirstOrDefault(n => n.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    private static IEnumerable<IXLDefinedName> AllNames(IXLWorkbook workbook) =>
        workbook.DefinedNames.Concat(workbook.Worksheets.SelectMany(s => s.DefinedNames));

    private static SheetSummary DescribeSheet(IXLWorksheet sheet) => new(
        sheet.Name,
        sheet.Visibility != XLWorksheetVisibility.Visible,
        sheet.RangeUsed()?.RangeAddress.ToString(),
        FormulaCells(sheet).Count(),
        sheet.CellsUsed().Where(c => CachedValue(c).IsError).Take(MaxErrorCells).Select(c => $"{c.Address}").ToList());

    private static IEnumerable<IXLCell> FormulaCells(IXLWorksheet sheet) => sheet.CellsUsed().Where(c => c.HasFormula);

    private static IEnumerable<IXLCell> UsedCells(IXLWorksheet sheet, CellArea area) =>
        sheet.Range(area.FirstRow, area.FirstColumn, area.LastRow, area.LastColumn).CellsUsed();

    private static CellList ToList(IEnumerable<IXLCell> cells, int limit)
    {
        var found = cells.Take(limit + 1).Select(ToInfo).ToList();
        return new CellList(found.Take(limit).ToList(), found.Count > limit);
    }

    private static CellInfo ToInfo(IXLCell cell) => new(
        $"'{cell.Worksheet.Name.Replace("'", "''")}'!{cell.Address}",
        CachedValue(cell).ToString(CultureInfo.InvariantCulture),
        cell.HasFormula ? "=" + cell.FormulaA1 : null);

    // For formulas this is the result Excel last saved, so nothing is recalculated here.
    private static XLCellValue CachedValue(IXLCell cell) => cell.HasFormula ? cell.CachedValue : cell.Value;

    private static IXLWorksheet GetSheet(IXLWorkbook workbook, string name) =>
        workbook.TryGetWorksheet(name, out var sheet)
            ? sheet
            : throw new McpException($"Sheet '{name}' was not found. Available sheets: {string.Join(", ", workbook.Worksheets.Select(s => s.Name))}.");

    private static IXLCell GetCell(IXLWorkbook workbook, string sheet, string address)
    {
        var worksheet = GetSheet(workbook, sheet);
        var area = ParseArea(address, worksheet.Name);
        if (!area.IsSingleCell) throw new McpException("Give one cell, such as B7.");
        return worksheet.Cell(area.FirstRow, area.FirstColumn);
    }

    private static CellArea ParseArea(string address, string sheet) =>
        FormulaParser.TryParseArea(address, sheet, out var area)
            ? area
            : throw new McpException($"'{address}' is not a valid address. Use a form such as B7, A1:D20 or A:C.");

    private sealed class Budget(int left)
    {
        public int Left { get; set; } = left;
    }
}
