using System.Text;
using OfficeEngine.Excel;
using OfficeEngine.Formulas;
using OfficeEngine.Tests.Support;

namespace OfficeEngine.Tests.Excel;

/// <summary>Excel error values written to a cell and read back as typed errors.</summary>
public sealed class ExcelCellErrorTests
{
    [Fact]
    public void Value_WithEachKnownError_WritesAnErrorCellAndRoundTrips()
    {
        foreach (FormulaError error in FormulaError.All)
        {
            byte[] bytes;
            using (ExcelWorkbook workbook = ExcelWorkbook.Create())
            {
                Cell cell = workbook.Worksheets[0]["B2"];
                cell.NumberFormat = "0.00";
                cell.Formula = "=1/0";
                cell.Value = error;

                Assert.Null(cell.Formula);
                Assert.Equal("0.00", cell.NumberFormat);

                bytes = SaveBytes.ToBytes(workbook);
            }

            Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
            string sheetXml = TestPackage.ReadEntryText(bytes, "xl/worksheets/sheet1.xml");
            Assert.Contains("t=\"e\"", sheetXml, StringComparison.Ordinal);
            Assert.Contains($"<x:v>{error.Code}</x:v>", sheetXml, StringComparison.Ordinal);

            using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
            Cell read = reopened.Worksheets[0]["B2"];
            Assert.Equal(error.Code, Assert.IsType<FormulaError>(read.Value).Code);
            Assert.Null(read.Formula);
            Assert.Equal("0.00", read.NumberFormat);
        }
    }

    [Fact]
    public void Value_WithAnUnknownErrorCode_ReadsTheText()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            workbook.Worksheets[0]["A1"].Value = FormulaError.DivideByZero;
            bytes = SaveBytes.ToBytes(workbook);
        }

        bytes = TestPackage.WithEntryText(
            bytes,
            "xl/worksheets/sheet1.xml",
            TestPackage.ReadEntryText(bytes, "xl/worksheets/sheet1.xml").Replace("#DIV/0!", "#SPILL!", StringComparison.Ordinal));

        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Assert.Equal("#SPILL!", Assert.IsType<string>(reopened.Worksheets[0]["A1"].Value));
    }

    [Fact]
    public void ExportCsv_WithAnError_WritesTheCode()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        workbook.Worksheets[0]["A1"].Value = FormulaError.NotAvailable;

        using MemoryStream stream = new();
        workbook.Worksheets[0].ExportCsv(stream);

        Assert.Equal("\uFEFF#N/A\r\n", Encoding.UTF8.GetString(stream.ToArray()));
    }

    [Fact]
    public void EvaluateFormula_ReadsAnErrorCellAsAnError()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        workbook.Worksheets[0]["A1"].Value = FormulaError.DivideByZero;

        object? result = workbook.EvaluateFormula("=A1");

        Assert.Equal("#DIV/0!", Assert.IsType<FormulaError>(result).Code);
    }

    [Fact]
    public void SetValues_WithAnError_WritesEveryCell()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.GetRange("A1:B1").SetValues(new object?[,]
        {
            { FormulaError.Reference, FormulaError.Number },
        });

        Assert.Equal("#REF!", Assert.IsType<FormulaError>(sheet["A1"].Value).Code);
        Assert.Equal("#NUM!", Assert.IsType<FormulaError>(sheet["B1"].Value).Code);
    }
}
