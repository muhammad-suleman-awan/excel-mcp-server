using ClosedXML.Excel;
using ModelContextProtocol;

namespace ExcelMcpServer.Tests;

public sealed class WorkbookInspectorTests : IDisposable
{
    private const string Quote = "shed-quote.xlsx";
    private readonly string _folder = Directory.CreateTempSubdirectory("excel-mcp-").FullName;
    private readonly WorkbookStore _store;
    private readonly WorkbookInspector _inspector;

    public WorkbookInspectorTests()
    {
        File.Copy(Path.Combine(AppContext.BaseDirectory, "samples", Quote), Path.Combine(_folder, Quote));
        _store = new WorkbookStore(_folder);
        _inspector = new WorkbookInspector(_store);
    }

    public void Dispose()
    {
        _store.Dispose();
        Directory.Delete(_folder, true);
    }

    private void Create(string file, Action<XLWorkbook> build)
    {
        using var book = new XLWorkbook();
        build(book);
        book.SaveAs(Path.Combine(_folder, file));
    }

    [Fact]
    public void Lists_only_workbooks()
    {
        File.WriteAllText(Path.Combine(_folder, "notes.txt"), "x");
        File.WriteAllText(Path.Combine(_folder, "~$shed-quote.xlsx"), "x");
        Assert.Equal([Quote], _inspector.ListWorkbooks());
    }

    [Fact]
    public void Describes_sheets_names_and_errors()
    {
        var summary = _inspector.Describe(Quote);
        Assert.Equal(["Inputs", "Price List", "Quote"], summary.Sheets.Select(s => s.Name));
        Assert.Equal([false, true, false], summary.Sheets.Select(s => s.Hidden));
        Assert.Equal(8, summary.Sheets[2].Formulas);
        Assert.Equal(["C9"], summary.Sheets[2].ErrorCells);
        Assert.Equal("TaxRate", Assert.Single(summary.Names).Name);
    }

    [Fact]
    public void Reads_values_and_formulas()
    {
        var cell = Assert.Single(_inspector.ReadRange(Quote, "Quote", "C7").Cells);
        Assert.Equal(new CellInfo("'Quote'!C7", "16488", "=C5+C6"), cell);
    }

    [Fact]
    public void Traces_a_total_back_to_its_inputs()
    {
        var total = _inspector.TracePrecedents(Quote, "Quote", "C7", 10);
        var all = Flatten(total).Select(n => n.Reference).ToList();
        Assert.Contains("'Inputs'!B1", all);
        Assert.Contains("'Inputs'!B3", all);
        Assert.Contains("'Inputs'!B4", all); // reached through the name TaxRate
        Assert.Contains("'Price List'!$A$2:$B$3", all);
    }

    [Fact]
    public void Trace_stops_at_the_depth_limit()
    {
        var total = _inspector.TracePrecedents(Quote, "Quote", "C7", 1);
        Assert.All(total.DependsOn!, n => Assert.Equal("Depth limit reached", n.Note));
    }

    [Fact]
    public void Trace_reports_circular_references()
    {
        Create("loop.xlsx", b => { var s = b.AddWorksheet("S"); s.Cell("A1").FormulaA1 = "B1"; s.Cell("B1").FormulaA1 = "A1"; });
        Assert.Contains(Flatten(_inspector.TracePrecedents("loop.xlsx", "S", "A1", 10)), n => n.Note == "Circular reference");
    }

    [Fact]
    public void Trace_of_a_large_model_is_limited()
    {
        Create("big.xlsx", b =>
        {
            var s = b.AddWorksheet("S");
            for (var r = 1; r <= 400; r++) s.Cell(r, 1).FormulaA1 = $"B{r}+C{r}";
            s.Cell("E1").FormulaA1 = string.Join("+", Enumerable.Range(1, 400).Select(r => $"A{r}"));
        });
        var nodes = Flatten(_inspector.TracePrecedents("big.xlsx", "S", "E1", 10)).ToList();
        Assert.InRange(nodes.Count, 100, 210);
        Assert.Contains(nodes, n => n.Note == "Too many inputs to show");
    }

    [Fact]
    public void Finds_dependents_directly_through_ranges_and_names()
    {
        Assert.Equal(["'Quote'!C5"], Cells(_inspector.FindDependents(Quote, "Quote", "C3")));
        Assert.Equal(["'Quote'!C6"], Cells(_inspector.FindDependents(Quote, "Inputs", "B4")));
        Assert.Equal(["'Quote'!C2", "'Quote'!C3"], Cells(_inspector.FindDependents(Quote, "Price List", "B3")));
    }

    [Fact]
    public void Finds_formulas_by_text_and_says_when_there_are_more()
    {
        Assert.Equal(2, _inspector.FindFormulas(Quote, null, "vlookup", 100).Cells.Count);
        var limited = _inspector.FindFormulas(Quote, "Quote", null, 3);
        Assert.Equal(3, limited.Cells.Count);
        Assert.True(limited.Truncated);
    }

    [Fact]
    public void Sees_changes_saved_after_the_first_read()
    {
        Create("live.xlsx", b => b.AddWorksheet("S").Cell("A1").Value = "old");
        Assert.Equal("old", _inspector.ReadRange("live.xlsx", "S", "A1").Cells[0].Value);
        Create("live.xlsx", b => b.AddWorksheet("S").Cell("A1").Value = "a newer value");
        Assert.Equal("a newer value", _inspector.ReadRange("live.xlsx", "S", "A1").Cells[0].Value);
    }

    [Fact]
    public void Reads_a_workbook_that_another_program_has_open()
    {
        using var open = new FileStream(Path.Combine(_folder, Quote), FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
        Assert.Equal(3, _inspector.Describe(Quote).Sheets.Count);
    }

    [Theory]
    [InlineData("../secret.xlsx")]
    [InlineData("sub/../../secret.xlsx")]
    [InlineData("C:/Windows/secret.xlsx")]
    public void Refuses_paths_outside_the_folder(string path)
    {
        if (path.StartsWith("C:") && !OperatingSystem.IsWindows()) return;
        Assert.Contains("outside", Assert.Throws<McpException>(() => _inspector.Describe(path)).Message);
    }

    [Fact]
    public void Refuses_a_sibling_folder_with_a_similar_name() =>
        Assert.Contains("outside", Assert.Throws<McpException>(() => _inspector.Describe(_folder + "-other/a.xlsx")).Message);

    [Fact]
    public void Explains_mistakes()
    {
        Assert.Contains("Available sheets: Inputs", Assert.Throws<McpException>(() => _inspector.ReadRange(Quote, "Nope", "A1")).Message);
        Assert.Contains("not a valid address", Assert.Throws<McpException>(() => _inspector.ReadRange(Quote, "Quote", "??")).Message);
        Assert.Contains("one cell", Assert.Throws<McpException>(() => _inspector.FindDependents(Quote, "Quote", "A1:B2")).Message);
        File.WriteAllText(Path.Combine(_folder, "broken.xlsx"), "not a workbook");
        Assert.Contains("Could not open", Assert.Throws<McpException>(() => _inspector.Describe("broken.xlsx")).Message);
    }

    private static IEnumerable<string> Cells(CellList list) => list.Cells.Select(c => c.Cell);

    private static IEnumerable<TraceNode> Flatten(TraceNode node) => [node, .. (node.DependsOn ?? []).SelectMany(Flatten)];
}
