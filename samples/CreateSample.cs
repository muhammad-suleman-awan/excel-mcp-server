#:package ClosedXML@0.105.1
// Creates samples/shed-quote.xlsx, an invented price quote. Run from the repository root: dotnet run samples/CreateSample.cs
using ClosedXML.Excel;

using var book = new XLWorkbook();
var inputs = book.AddWorksheet("Inputs");
inputs.Cell("A1").Value = "Width (m)";      inputs.Cell("B1").Value = 12;
inputs.Cell("A2").Value = "Length (m)";     inputs.Cell("B2").Value = 30;
inputs.Cell("A3").Value = "Frame spacing";  inputs.Cell("B3").Value = 6;
inputs.Cell("A4").Value = "Tax rate";       inputs.Cell("B4").Value = 0.2;
book.DefinedNames.Add("TaxRate", inputs.Range("B4:B4"));

var prices = book.AddWorksheet("Price List");
prices.Cell("A1").Value = "Item";           prices.Cell("B1").Value = "Price";
prices.Cell("A2").Value = "Frame";          prices.Cell("B2").Value = 850;
prices.Cell("A3").Value = "Roof panel";     prices.Cell("B3").Value = 24;
prices.Visibility = XLWorksheetVisibility.Hidden;

var quote = book.AddWorksheet("Quote");
quote.Cell("A1").Value = "Item";            quote.Cell("B1").Value = "Quantity"; quote.Cell("C1").Value = "Cost";
quote.Cell("A2").Value = "Frame";           quote.Cell("B2").FormulaA1 = "Inputs!B2/Inputs!B3+1";
quote.Cell("C2").FormulaA1 = "B2*VLOOKUP(A2,'Price List'!$A$2:$B$3,2,FALSE)";
quote.Cell("A3").Value = "Roof panel";      quote.Cell("B3").FormulaA1 = "Inputs!B1*Inputs!B2";
quote.Cell("C3").FormulaA1 = "B3*VLOOKUP(A3,'Price List'!$A$2:$B$3,2,FALSE)";
quote.Cell("A5").Value = "Subtotal";        quote.Cell("C5").FormulaA1 = "SUM(C2:C3)";
quote.Cell("A6").Value = "Tax";             quote.Cell("C6").FormulaA1 = "C5*TaxRate";
quote.Cell("A7").Value = "Total";           quote.Cell("C7").FormulaA1 = "C5+C6";
quote.Cell("A9").Value = "Cost per frame";  quote.Cell("C9").FormulaA1 = "C2/(B2-6)";
book.SaveAs(Path.Combine("samples", "shed-quote.xlsx"), new SaveOptions { EvaluateFormulasBeforeSaving = true });
