using System.Text.RegularExpressions;

namespace ExcelMcpServer;

/// <summary>A rectangle of cells. A single cell is a rectangle of size one.</summary>
public sealed record CellArea(string Sheet, int FirstRow, int FirstColumn, int LastRow, int LastColumn)
{
    public bool IsSingleCell => FirstRow == LastRow && FirstColumn == LastColumn;

    public bool Contains(string sheet, int row, int column) =>
        sheet.Equals(Sheet, StringComparison.OrdinalIgnoreCase)
        && row >= FirstRow && row <= LastRow && column >= FirstColumn && column <= LastColumn;
}

public enum ReferenceKind { Cells, Name, Unsupported }

/// <param name="Text">The reference as written in the formula.</param>
/// <param name="Area">The cells it points to, when <paramref name="Kind"/> is Cells.</param>
public sealed record FormulaReference(ReferenceKind Kind, string Text, CellArea? Area = null);

/// <summary>Finds the cells and names that a formula uses.</summary>
public static partial class FormulaParser
{
    private const int MaxRow = 1_048_576, MaxColumn = 16_384;

    // Alternatives are tried in order, so text in quotes is consumed before it can look like a cell.
    [GeneratedRegex("""
        (?<text>"(?:[^"]|"")*")
        |(?<other>\[[^\]]+\][\w.]*![$\w:]+)                                   # [Book.xlsx]Sheet!A1
        |(?<other>(?<![\w.])[\w.]+:[\w.]+![$\w:]+)                            # Jan:Dec!A1
        |(?<other>(?<![\w.])[\p{L}_][\w.]*\[(?:[^\[\]]|\[[^\]]*\])*\])        # Table1[Column]
        |(?<![\w.$])(?:(?<sheet>'(?:[^']|'')+'|[\p{L}_][\w.]*)!)?
          (?<ref>\$?[A-Z]{1,3}\$?[0-9]+(?::\$?[A-Z]{1,3}\$?[0-9]+)?
                |\$?[A-Z]{1,3}:\$?[A-Z]{1,3}
                |\$?[0-9]+:\$?[0-9]+)(?![\w.(!])
        |(?<![\w.$])(?:(?:'(?:[^']|'')+'|[\p{L}_][\w.]*)!)?
          (?<name>[\p{L}_\\][\w.]*)(?![\w.(!])
        """, RegexOptions.IgnorePatternWhitespace | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex Tokens();

    public static IReadOnlyList<FormulaReference> GetReferences(string formula, string currentSheet)
    {
        var found = new List<FormulaReference>();
        foreach (Match match in Tokens().Matches(formula))
        {
            if (match.Groups["text"].Success) continue;

            if (match.Groups["ref"].Success)
            {
                var sheet = match.Groups["sheet"].Success ? Unquote(match.Groups["sheet"].Value) : currentSheet;
                if (sheet.IndexOfAny(['[', ':']) >= 0)
                    found.Add(new(ReferenceKind.Unsupported, match.Value));
                else if (TryParseArea(match.Groups["ref"].Value, sheet, out var area))
                    found.Add(new(ReferenceKind.Cells, match.Value, area));
                else
                    found.Add(new(ReferenceKind.Name, match.Value));
            }
            else if (match.Groups["name"].Success)
                found.Add(new(ReferenceKind.Name, match.Groups["name"].Value));
            else
                found.Add(new(ReferenceKind.Unsupported, match.Value));
        }
        return found.DistinctBy(r => (r.Kind, r.Area, Text: r.Area is null ? r.Text.ToUpperInvariant() : "")).ToList();
    }

    /// <summary>Parses A1, $A$1:B5, A:C or 2:4. Returns false when it is not a valid Excel address.</summary>
    public static bool TryParseArea(string address, string sheet, out CellArea area)
    {
        area = null!;
        var parts = address.Replace("$", "").Trim().ToUpperInvariant().Split(':');
        if (parts.Length > 2) return false;
        if (!TryParsePart(parts[0], out var a) || !TryParsePart(parts[^1], out var b)) return false;
        if ((a.Row is null) != (b.Row is null) || (a.Column is null) != (b.Column is null)) return false;
        if (parts.Length == 1 && (a.Row is null || a.Column is null)) return false;

        area = new CellArea(sheet,
            Math.Min(a.Row ?? 1, b.Row ?? 1), Math.Min(a.Column ?? 1, b.Column ?? 1),
            Math.Max(a.Row ?? MaxRow, b.Row ?? MaxRow), Math.Max(a.Column ?? MaxColumn, b.Column ?? MaxColumn));
        return true;
    }

    [GeneratedRegex("^([A-Z]{0,3})([0-9]{0,7})$")]
    private static partial Regex AddressPart();

    private static bool TryParsePart(string text, out (int? Row, int? Column) part)
    {
        part = default;
        var match = AddressPart().Match(text);
        if (!match.Success || text.Length == 0) return false;
        if (match.Groups[1].Length > 0) part.Column = match.Groups[1].Value.Aggregate(0, (number, letter) => number * 26 + letter - 'A' + 1);
        if (match.Groups[2].Length > 0) part.Row = int.Parse(match.Groups[2].Value);
        return part.Column is null or (>= 1 and <= MaxColumn) && part.Row is null or (>= 1 and <= MaxRow);
    }

    private static string Unquote(string sheet) =>
        sheet.StartsWith('\'') ? sheet[1..^1].Replace("''", "'") : sheet;
}
