using System.ComponentModel;
using ModelContextProtocol.Server;

namespace ExcelMcpServer;

/// <summary>The tools Claude can call. The descriptions are what Claude reads to choose between them.</summary>
[McpServerToolType]
public sealed class ExcelTools(WorkbookInspector inspector)
{
    private const string PathHelp = "Workbook path, as returned by list_workbooks";

    [McpServerTool(Name = "list_workbooks", ReadOnly = true, OpenWorld = false)]
    [Description("Lists the Excel workbooks that can be read.")]
    public IReadOnlyList<string> ListWorkbooks() => inspector.ListWorkbooks();

    [McpServerTool(Name = "describe_workbook", ReadOnly = true, OpenWorld = false)]
    [Description("Summarises a workbook: its sheets, used ranges, formula counts, cells with errors and defined names.")]
    public WorkbookSummary DescribeWorkbook([Description(PathHelp)] string path) => inspector.Describe(path);

    [McpServerTool(Name = "read_range", ReadOnly = true, OpenWorld = false)]
    [Description("Reads the values and formulas in a range. Empty cells are left out. Returns at most 500 cells.")]
    public CellList ReadRange(
        [Description(PathHelp)] string path,
        [Description("Sheet name")] string sheet,
        [Description("Range such as A1:D20, or a single cell")] string range) => inspector.ReadRange(path, sheet, range);

    [McpServerTool(Name = "find_formulas", ReadOnly = true, OpenWorld = false)]
    [Description("Finds formulas, optionally only those containing some text, such as VLOOKUP or a sheet name.")]
    public CellList FindFormulas(
        [Description(PathHelp)] string path,
        [Description("Sheet name. Leave out to search every sheet")] string? sheet = null,
        [Description("Text the formula must contain")] string? contains = null,
        [Description("Most formulas to return, from 1 to 500")] int limit = 100) => inspector.FindFormulas(path, sheet, contains, limit);

    [McpServerTool(Name = "trace_precedents", ReadOnly = true, OpenWorld = false)]
    [Description("Explains how a cell is calculated: a tree of the cells, ranges and names it depends on, across sheets.")]
    public TraceNode TracePrecedents(
        [Description(PathHelp)] string path,
        [Description("Sheet name")] string sheet,
        [Description("Cell such as B7")] string cell,
        [Description("How many levels to follow, from 1 to 10")] int depth = 5) => inspector.TracePrecedents(path, sheet, cell, depth);

    [McpServerTool(Name = "find_dependents", ReadOnly = true, OpenWorld = false)]
    [Description("Finds the formulas that directly use a cell. Useful before changing it.")]
    public CellList FindDependents(
        [Description(PathHelp)] string path,
        [Description("Sheet name")] string sheet,
        [Description("Cell such as B7")] string cell) => inspector.FindDependents(path, sheet, cell);
}
