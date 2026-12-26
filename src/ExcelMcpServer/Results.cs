namespace ExcelMcpServer;

public sealed record WorkbookSummary(string File, bool HasMacros, IReadOnlyList<SheetSummary> Sheets, IReadOnlyList<NameSummary> Names);

public sealed record SheetSummary(string Name, bool Hidden, string? UsedRange, int Formulas, IReadOnlyList<string> ErrorCells);

public sealed record NameSummary(string Name, string RefersTo);

public sealed record CellInfo(string Cell, string Value, string? Formula);

/// <param name="Truncated">True when there was more to return than the limit allows.</param>
public sealed record CellList(IReadOnlyList<CellInfo> Cells, bool Truncated);

/// <summary>One step in a calculation: a cell or range, and what it depends on.</summary>
public sealed record TraceNode(string Reference, string? Value = null, string? Formula = null, string? Note = null, IReadOnlyList<TraceNode>? DependsOn = null);
