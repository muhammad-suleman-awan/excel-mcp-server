namespace ExcelMcpServer.Tests;

public class FormulaParserTests
{
    [Theory]
    [InlineData("A1+B2", "Cells:A1|Cells:B2")]
    [InlineData("SUM($A$1:B$5)", "Cells:$A$1:B$5")]
    [InlineData("Inputs!B2*2", "Cells:Inputs!B2")]
    [InlineData("'Bob''s list'!A1", "Cells:'Bob''s list'!A1")]
    [InlineData("SUM(A:C)+SUM(2:4)", "Cells:A:C|Cells:2:4")]
    [InlineData("LOG10(A1)", "Cells:A1")]                         // a function that looks like a cell
    [InlineData("IF(A1=\"B2 \"\"C3\"\"\",D4,0)", "Cells:A1|Cells:D4")] // cells inside text do not count
    [InlineData("C5*TaxRate", "Cells:C5|Name:TaxRate")]
    [InlineData("A1+$A$1", "Cells:A1")]                           // the same cell twice
    [InlineData("ABC9999999", "Name:ABC9999999")]                 // beyond the last row, so it is a name
    [InlineData("XFE1", "Name:XFE1")]                             // beyond the last column
    [InlineData("[Other.xlsx]Data!A1", "Unsupported:[Other.xlsx]Data!A1")]
    [InlineData("'[Other.xlsx]My data'!A1", "Unsupported:'[Other.xlsx]My data'!A1")]
    [InlineData("SUM(Jan:Dec!B2)", "Unsupported:Jan:Dec!B2")]
    [InlineData("SUM(Q1:Q4!B2)", "Unsupported:Q1:Q4!B2")]
    [InlineData("SUM(Sales[Amount])", "Unsupported:Sales[Amount]")]
    [InlineData("1.5E3+2", "")]
    [InlineData("A1:INDEX(B1:B9,3)", "Cells:A1|Cells:B1:B9")]
    public void Finds_references(string formula, string expected)
    {
        var found = FormulaParser.GetReferences(formula, "Sheet1").Select(r => $"{r.Kind}:{r.Text}");
        Assert.Equal(expected, string.Join("|", found));
    }

    [Theory]
    [InlineData("")]
    [InlineData("B")]
    [InlineData("7")]
    [InlineData("A0")]
    [InlineData("A1:B")]
    [InlineData("A1:B2:C3")]
    [InlineData("hello")]
    public void Rejects_invalid_addresses(string address) =>
        Assert.False(FormulaParser.TryParseArea(address, "Sheet1", out _));

    [Fact]
    public void Reversed_range_is_normalised()
    {
        Assert.True(FormulaParser.TryParseArea("c5:a2", "S", out var area));
        Assert.Equal(new CellArea("S", 2, 1, 5, 3), area);
    }
}
