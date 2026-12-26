using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace ExcelMcpServer.Tests;

/// <summary>Starts the real server and talks to it over MCP, as Claude does.</summary>
public class ServerTests
{
    private static Task<McpClient> Connect() => McpClient.CreateAsync(new StdioClientTransport(new StdioClientTransportOptions
    {
        Name = "excel",
        Command = "dotnet",
        Arguments = [typeof(ExcelTools).Assembly.Location, Path.Combine(AppContext.BaseDirectory, "samples")]
    }));

    private static string Text(CallToolResult result) => string.Concat(result.Content.OfType<TextContentBlock>().Select(b => b.Text));

    [Fact]
    public async Task Offers_six_read_only_tools()
    {
        await using var client = await Connect();
        var tools = await client.ListToolsAsync();
        Assert.Equal(["describe_workbook", "find_dependents", "find_formulas", "list_workbooks", "read_range", "trace_precedents"],
            tools.Select(t => t.Name).Order());
        Assert.All(tools, t => Assert.True(t.ProtocolTool.Annotations?.ReadOnlyHint));
        Assert.DoesNotContain("inspector", string.Concat(tools.Select(t => t.JsonSchema.ToString())));
    }

    [Fact]
    public async Task Traces_a_cell()
    {
        await using var client = await Connect();
        var result = await client.CallToolAsync("trace_precedents", new Dictionary<string, object?>
        {
            ["path"] = "shed-quote.xlsx", ["sheet"] = "Quote", ["cell"] = "C6"
        });
        Assert.NotEqual(true, result.IsError);
        Assert.Contains("TaxRate", Text(result));
        Assert.Contains("2748", Text(result));
    }

    [Fact]
    public async Task Sends_a_readable_error()
    {
        await using var client = await Connect();
        var result = await client.CallToolAsync("describe_workbook", new Dictionary<string, object?> { ["path"] = "missing.xlsx" });
        Assert.True(result.IsError);
        Assert.Contains("list_workbooks", Text(result));
    }
}
