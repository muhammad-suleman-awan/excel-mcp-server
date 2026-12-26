# Excel MCP Server

A read-only [MCP](https://modelcontextprotocol.io) server in C# that lets Claude explain how an Excel workbook calculates its results. It is useful when an old workbook has to be understood before it is changed or replaced.

Ask Claude, for example:

> In shed-quote.xlsx, how is the Total on the Quote sheet calculated, and why does C9 show an error?

Claude follows the formulas across sheets, ranges and defined names, then answers from what it found.

## Tools

| Tool | What it does |
|---|---|
| `list_workbooks` | Lists the workbooks in the allowed folder |
| `describe_workbook` | Shows sheets, used ranges, formula counts, error cells and defined names |
| `read_range` | Reads values and formulas |
| `find_formulas` | Finds formulas, for example all that contain `VLOOKUP` |
| `trace_precedents` | Shows what a cell is calculated from, as a tree |
| `find_dependents` | Shows which formulas directly use a cell |

## Run it

You need the [.NET 10 SDK](https://dotnet.microsoft.com/download). Excel is not required.

```
dotnet publish src/ExcelMcpServer -c Release -o publish
```

Add it to Claude Code, giving the folder that holds your workbooks. Use full paths:

```
claude mcp add excel -- C:\path\to\publish\ExcelMcpServer.exe C:\path\to\workbooks
```

Try it with the invented workbook in `samples`.

## Safety

- It cannot change a workbook: every tool only reads.
- It opens files only inside the folder you give it. Paths that lead outside it, and links, are refused.
- Results are limited in size, so a large workbook cannot flood the conversation.
- What the tools return is sent to Claude. Do not point the server at files you are not allowed to share.

## How it works

- `ExcelTools` declares the tools with the official MCP C# SDK.
- `WorkbookInspector` answers the questions.
- `FormulaParser` finds the cells and names a formula uses.
- `WorkbookStore` checks paths, opens files with ClosedXML and keeps the last workbook in memory.

## Limits

- It shows the results Excel last saved. It does not recalculate.
- It does not follow references to other workbooks, table columns such as `Sales[Amount]`, or several sheets at once such as `Jan:Dec!B2`. It names them in the trace instead.
- It cannot see cells chosen while Excel runs, for example by `INDIRECT` or `OFFSET`.
- It does not read VBA code, and it does not open `.xls` files.

## Tests

```
dotnet test
```

Some of the tests start the real server and call it over MCP.

Developed with Claude Code.
