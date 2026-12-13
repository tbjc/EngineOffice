using OfficeEngine;
using OfficeEngine.Excel;
using OfficeEngine.Formulas;
using OfficeEngine.Tests.Support;

namespace OfficeEngine.Tests.Excel;

/// <summary>
/// Formula writing is separate from calculation: a formula is stored as a formula, any cached result
/// is removed when the formula changes, and the library never evaluates it.
/// </summary>
public sealed class ExcelFormulaTests
{
    [Fact]
    public void Formula_WriteWithoutCachedValue_RoundTrips()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Worksheet sheet = workbook.Worksheets[0];
            sheet["A1"].Value = 10;
            sheet["B1"].Value = 2;
            sheet["C1"].Formula = "=A1*B1";

            Assert.Equal("=A1*B1", sheet["C1"].Formula);
            Assert.Null(sheet["C1"].Value);

            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
        Assert.Equal("A1*B1", OoxmlValidation.ReadXlsxCellFormula(bytes, "Sheet1", "C1").Formula);
        Assert.Null(OoxmlValidation.ReadXlsxCellFormula(bytes, "Sheet1", "C1").CachedValue);
        Assert.True(OoxmlValidation.ReadXlsxFullCalculationOnLoad(bytes));

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Cell cell = reopened.Worksheets[0]["C1"];
        Assert.Equal("=A1*B1", cell.Formula);
        Assert.Null(cell.Value);
    }

    [Fact]
    public void Formula_WithoutLeadingEquals_IsNormalized()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Cell cell = workbook.Worksheets[0]["A1"];
            cell.Formula = "B1*2";

            Assert.Equal("=B1*2", cell.Formula);
            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Equal("B1*2", OoxmlValidation.ReadXlsxCellFormula(bytes, "Sheet1", "A1").Formula);
        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
    }

    [Fact]
    public void Formula_DoesNotEvaluate()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Cell cell = workbook.Worksheets[0]["A1"];
            cell.Formula = "=1+1";

            Assert.Null(cell.Value);
            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Null(OoxmlValidation.ReadXlsxCellFormula(bytes, "Sheet1", "A1").CachedValue);
        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
    }

    [Fact]
    public void Formula_Null_RemovesFormulaAndCachedValue()
    {
        byte[] fixture = OoxmlValidation.CreateXlsxWithFormula("B1*2", "10");

        byte[] produced;
        using (ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(fixture)))
        {
            Cell cell = workbook.Worksheets[0]["A1"];
            Assert.Equal("=B1*2", cell.Formula);
            Assert.Equal(10.0, cell.Value);

            cell.Formula = null;

            Assert.Null(cell.Formula);
            Assert.Null(cell.Value);
            produced = SaveBytes.ToBytes(workbook);
        }

        Assert.Null(OoxmlValidation.ReadXlsxCellFormula(produced, "Hoja1", "A1").Formula);
        Assert.Null(OoxmlValidation.ReadXlsxCellFormula(produced, "Hoja1", "A1").CachedValue);
        Assert.Empty(OoxmlValidation.ValidateXlsx(produced));
    }

    [Fact]
    public void Formula_Set_ClearsStaleCachedValue()
    {
        byte[] fixture = OoxmlValidation.CreateXlsxWithFormula("B1*2", "10");

        byte[] produced;
        using (ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(fixture)))
        {
            Cell cell = workbook.Worksheets[0]["A1"];
            cell.Formula = "=B1*3";

            Assert.Equal("=B1*3", cell.Formula);
            Assert.Null(cell.Value);
            produced = SaveBytes.ToBytes(workbook);
        }

        Assert.Equal("B1*3", OoxmlValidation.ReadXlsxCellFormula(produced, "Hoja1", "A1").Formula);
        Assert.Null(OoxmlValidation.ReadXlsxCellFormula(produced, "Hoja1", "A1").CachedValue);
        Assert.True(OoxmlValidation.ReadXlsxFullCalculationOnLoad(produced));
        Assert.Empty(OoxmlValidation.ValidateXlsx(produced));
    }

    [Fact]
    public void Value_SetOnFormulaCell_RemovesFormula()
    {
        byte[] fixture = OoxmlValidation.CreateXlsxWithFormula("B1*2", "10");

        byte[] produced;
        using (ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(fixture)))
        {
            Cell cell = workbook.Worksheets[0]["A1"];
            cell.Value = 42;

            Assert.Null(cell.Formula);
            Assert.Equal(42.0, cell.Value);
            produced = SaveBytes.ToBytes(workbook);
        }

        Assert.Null(OoxmlValidation.ReadXlsxCellFormula(produced, "Hoja1", "A1").Formula);
        Assert.Equal("42", OoxmlValidation.ReadXlsxCellFormula(produced, "Hoja1", "A1").CachedValue);
        Assert.Empty(OoxmlValidation.ValidateXlsx(produced));
    }

    [Fact]
    public void Value_NullOnFormulaCell_RemovesFormulaAndCachedValue()
    {
        byte[] fixture = OoxmlValidation.CreateXlsxWithFormula("B1*2", "10");

        byte[] produced;
        using (ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(fixture)))
        {
            Cell cell = workbook.Worksheets[0]["A1"];
            cell.Value = null;

            Assert.Null(cell.Formula);
            Assert.Null(cell.Value);
            produced = SaveBytes.ToBytes(workbook);
        }

        Assert.Null(OoxmlValidation.ReadXlsxCellFormula(produced, "Hoja1", "A1").Formula);
        Assert.Null(OoxmlValidation.ReadXlsxCellFormula(produced, "Hoja1", "A1").CachedValue);
        Assert.Empty(OoxmlValidation.ValidateXlsx(produced));
    }

    [Fact]
    public void Formula_RequestsRecalculationAfterExistingDefinedNames()
    {
        byte[] fixture = OoxmlValidation.CreateXlsxWithFormula(
            "B1*2",
            "10",
            includeDefinedName: true,
            includeTrailingElement: true);

        byte[] produced;
        using (ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(fixture)))
        {
            workbook.Worksheets[0]["A1"].Formula = "=B1*3";
            produced = SaveBytes.ToBytes(workbook);
        }

        Assert.True(OoxmlValidation.ReadXlsxFullCalculationOnLoad(produced));
        string workbookXml = TestPackage.ReadEntryText(produced, "xl/workbook.xml");
        int definedNames = workbookXml.IndexOf("definedNames", StringComparison.Ordinal);
        int calcPr = workbookXml.IndexOf("calcPr", StringComparison.Ordinal);
        int recovery = workbookXml.IndexOf("fileRecoveryPr", StringComparison.Ordinal);
        Assert.True(definedNames >= 0 && calcPr > definedNames && recovery > calcPr,
            "calcPr must come after definedNames and before fileRecoveryPr.");
        Assert.Empty(OoxmlValidation.ValidateXlsx(produced));
    }

    [Fact]
    public void Formula_Invalid_DoesNotCreateOrChangeTheCell()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Cell cell = workbook.Worksheets[0]["A1"];

        Assert.Throws<ArgumentException>(() => cell.Formula = string.Empty);
        Assert.Throws<ArgumentException>(() => cell.Formula = "=");
        Assert.Throws<ArgumentException>(() => cell.Formula = new string('A', 8193));
        Assert.Throws<ArgumentException>(() => cell.Formula = "=A1\u0001");
        cell.Formula = null;

        string sheetXml = TestPackage.ReadEntryText(SaveBytes.ToBytes(workbook), "xl/worksheets/sheet1.xml");
        Assert.DoesNotContain("A1", sheetXml, StringComparison.Ordinal);
    }

    [Fact]
    public void Formula_InvalidOnExistingCell_LeavesFormulaAndCacheUnchanged()
    {
        byte[] fixture = OoxmlValidation.CreateXlsxWithFormula("B1*2", "10");

        using ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(fixture));
        Cell cell = workbook.Worksheets[0]["A1"];

        Assert.Throws<ArgumentException>(() => cell.Formula = "=");

        Assert.Equal("=B1*2", cell.Formula);
        Assert.Equal(10.0, cell.Value);
    }

    [Fact]
    public void Formula_PreservesStyleAndNumberFormat()
    {
        RgbColor fill = RgbColor.FromRgb(0x12, 0x34, 0x56);
        CellStyle style = new() { Bold = true, FillColor = fill };

        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Cell cell = workbook.Worksheets[0]["A1"];
            cell.SetDateTime(new DateTime(2024, 1, 31), "yyyy-mm-dd");
            cell.Style = style;
            cell.Formula = "=B1+1";

            Assert.Equal("yyyy-mm-dd", cell.NumberFormat);
            Assert.Equal(style, cell.Style);
            Assert.Null(cell.Value);

            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Cell reopenedCell = reopened.Worksheets[0]["A1"];
        Assert.Equal("=B1+1", reopenedCell.Formula);
        Assert.Equal("yyyy-mm-dd", reopenedCell.NumberFormat);
        Assert.Equal(style, reopenedCell.Style);
    }

    [Fact]
    public void DisposedWorkbook_FormulaThrowsObjectDisposedException()
    {
        ExcelWorkbook workbook = ExcelWorkbook.Create();
        Cell cell = workbook.Worksheets[0]["A1"];
        workbook.Dispose();

        Assert.Throws<ObjectDisposedException>(() => _ = cell.Formula);
        Assert.Throws<ObjectDisposedException>(() => cell.Formula = "=A1");
    }

    [Fact]
    public void EvaluateFormula_SupportsCountBlankIsErrIsNaAndIfNa()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = null;
        sheet["A2"].Value = string.Empty;
        sheet["A3"].Value = 5d;
        sheet["A4"].Value = FormulaError.NotAvailable;
        sheet["A5"].Value = FormulaError.DivideByZero;

        Assert.Equal(2d, workbook.EvaluateFormula("=COUNTBLANK(A1:A3)"));
        Assert.Equal(true, workbook.EvaluateFormula("=ISERR(A5)"));
        Assert.Equal(false, workbook.EvaluateFormula("=ISERR(A4)"));
        Assert.Equal(true, workbook.EvaluateFormula("=ISNA(A4)"));
        Assert.Equal(false, workbook.EvaluateFormula("=ISNA(A5)"));
        Assert.Equal("fallback", workbook.EvaluateFormula("=IFNA(A4,\"fallback\")"));
        Assert.Equal(5d, workbook.EvaluateFormula("=IFNA(A3,\"fallback\")"));
        Assert.Equal(OfficeEngine.Formulas.FormulaError.DivideByZero, workbook.EvaluateFormula("=IFNA(A5,\"fallback\")"));
    }

    [Fact]
    public void EvaluateFormula_SupportsCountIfAndSumIf()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = 10d;
        sheet["A2"].Value = 20d;
        sheet["A3"].Value = 30d;
        sheet["A4"].Value = "manzana";
        sheet["A5"].Value = "pera";
        sheet["B1"].Value = 1d;
        sheet["B2"].Value = 2d;
        sheet["B3"].Value = 3d;

        Assert.Equal(2d, workbook.EvaluateFormula("=COUNTIF(A1:A3,\">15\")"));
        Assert.Equal(1d, workbook.EvaluateFormula("=COUNTIF(A4:A5,\"manzana\")"));
        Assert.Equal(2d, workbook.EvaluateFormula("=COUNTIF(A4:A5,\"*a\")"));
        Assert.Equal(50d, workbook.EvaluateFormula("=SUMIF(A1:A3,\">15\")"));
        Assert.Equal(5d, workbook.EvaluateFormula("=SUMIF(A1:A3,\">15\",B1:B3)"));
    }

    [Fact]
    public void EvaluateFormula_SupportsAverageIf()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = 10d;
        sheet["A2"].Value = 20d;
        sheet["A3"].Value = 30d;
        sheet["B1"].Value = 1d;
        sheet["B2"].Value = 2d;
        sheet["B3"].Value = 3d;

        Assert.Equal(25d, workbook.EvaluateFormula("=AVERAGEIF(A1:A3,\">15\")"));
        Assert.Equal(2.5d, workbook.EvaluateFormula("=AVERAGEIF(A1:A3,\">15\",B1:B3)"));
    }

    [Fact]
    public void EvaluateFormula_SupportsCountIfsSumIfsAndAverageIfs()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = "Este";
        sheet["A2"].Value = "Oeste";
        sheet["A3"].Value = "Este";
        sheet["B1"].Value = 10d;
        sheet["B2"].Value = 20d;
        sheet["B3"].Value = 30d;
        sheet["C1"].Value = 1d;
        sheet["C2"].Value = 2d;
        sheet["C3"].Value = 3d;

        Assert.Equal(1d, workbook.EvaluateFormula("=COUNTIFS(A1:A3,\"Este\",B1:B3,\">15\")"));
        Assert.Equal(30d, workbook.EvaluateFormula("=SUMIFS(B1:B3,A1:A3,\"Este\",B1:B3,\">15\")"));
        Assert.Equal(3d, workbook.EvaluateFormula("=AVERAGEIFS(C1:C3,A1:A3,\"Este\",B1:B3,\">15\")"));
    }

    [Fact]
    public void EvaluateFormula_SupportsMinIfsAndMaxIfs()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = "Este";
        sheet["A2"].Value = "Oeste";
        sheet["A3"].Value = "Este";
        sheet["B1"].Value = 10d;
        sheet["B2"].Value = 20d;
        sheet["B3"].Value = 30d;

        Assert.Equal(10d, workbook.EvaluateFormula("=MINIFS(B1:B3,A1:A3,\"Este\")"));
        Assert.Equal(30d, workbook.EvaluateFormula("=MAXIFS(B1:B3,A1:A3,\"Este\")"));
        Assert.Equal(0d, workbook.EvaluateFormula("=MINIFS(B1:B3,A1:A3,\"Norte\")"));
    }

    [Fact]
    public void EvaluateFormula_SupportsMatchAndIndex()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = 10d;
        sheet["A2"].Value = 20d;
        sheet["A3"].Value = 30d;
        sheet["B1"].Value = "rojo";
        sheet["B2"].Value = "verde";
        sheet["B3"].Value = "azul";

        Assert.Equal(2d, workbook.EvaluateFormula("=MATCH(20,A1:A3,0)"));
        Assert.Equal(2d, workbook.EvaluateFormula("=MATCH(25,A1:A3,1)"));
        Assert.Equal("verde", workbook.EvaluateFormula("=INDEX(B1:B3,2)"));
        Assert.Equal("azul", workbook.EvaluateFormula("=INDEX(A1:B3,3,2)"));
    }

    [Fact]
    public void EvaluateFormula_SupportsVLookupAndHLookup()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = 1d; sheet["B1"].Value = "uno";
        sheet["A2"].Value = 2d; sheet["B2"].Value = "dos";
        sheet["A3"].Value = 3d; sheet["B3"].Value = "tres";
        sheet["D1"].Value = 10d; sheet["E1"].Value = 20d; sheet["F1"].Value = 30d;
        sheet["D2"].Value = "diez"; sheet["E2"].Value = "veinte"; sheet["F2"].Value = "treinta";

        Assert.Equal("dos", workbook.EvaluateFormula("=VLOOKUP(2,A1:B3,2,FALSE)"));
        Assert.Equal("dos", workbook.EvaluateFormula("=VLOOKUP(2.5,A1:B3,2,TRUE)"));
        Assert.Equal("veinte", workbook.EvaluateFormula("=HLOOKUP(20,D1:F2,2,FALSE)"));
    }

    [Fact]
    public void EvaluateFormula_SupportsRowColumnRowsColumnsLargeSmall()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = 10d;
        sheet["A2"].Value = 30d;
        sheet["A3"].Value = 20d;
        sheet["B1"].Value = 5d;

        Assert.Equal(2d, workbook.EvaluateFormula("=ROW(A2)"));
        Assert.Equal(2d, workbook.EvaluateFormula("=COLUMN(B1)"));
        Assert.Equal(3d, workbook.EvaluateFormula("=ROWS(A1:A3)"));
        Assert.Equal(2d, workbook.EvaluateFormula("=COLUMNS(A1:B1)"));
        Assert.Equal(30d, workbook.EvaluateFormula("=LARGE(A1:A3,1)"));
        Assert.Equal(20d, workbook.EvaluateFormula("=LARGE(A1:A3,2)"));
        Assert.Equal(10d, workbook.EvaluateFormula("=SMALL(A1:A3,1)"));
    }

    [Fact]
    public void EvaluateFormula_SupportsSumProductAndMedian()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = 1d; sheet["B1"].Value = 10d;
        sheet["A2"].Value = 2d; sheet["B2"].Value = 20d;
        sheet["A3"].Value = 3d; sheet["B3"].Value = 30d;

        Assert.Equal(140d, workbook.EvaluateFormula("=SUMPRODUCT(A1:A3,B1:B3)")); // 1*10+2*20+3*30
        Assert.Equal(2d, workbook.EvaluateFormula("=MEDIAN(A1:A3)"));
        Assert.Equal(6d, workbook.EvaluateFormula("=MEDIAN(A1:B2)")); // 1,2,10,20 -> (2+10)/2
    }

    [Fact]
    public void EvaluateFormula_SupportsModeVarAndStdev()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = 1d;
        sheet["A2"].Value = 2d;
        sheet["A3"].Value = 2d;
        sheet["A4"].Value = 3d;

        Assert.Equal(2d, workbook.EvaluateFormula("=MODE.SNGL(A1:A4)"));
        Assert.Equal(0.5d, workbook.EvaluateFormula("=VAR.P(A1:A4)"));
        Assert.Equal(2d / 3d, (double)workbook.EvaluateFormula("=VAR.S(A1:A4)")!, 10);
        Assert.Equal(Math.Sqrt(0.5d), (double)workbook.EvaluateFormula("=STDEV.P(A1:A4)")!, 10);
        Assert.Equal(Math.Sqrt(2d / 3d), (double)workbook.EvaluateFormula("=STDEV.S(A1:A4)")!, 10);
    }

    [Fact]
    public void EvaluateFormula_SupportsReptExactAndSubstitute()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();

        Assert.Equal("ja-ja-ja-", workbook.EvaluateFormula("=REPT(\"ja-\",3)"));
        Assert.Equal(true, workbook.EvaluateFormula("=EXACT(\"Hola\",\"Hola\")"));
        Assert.Equal(false, workbook.EvaluateFormula("=EXACT(\"Hola\",\"hola\")"));
        Assert.Equal("hola mundo", workbook.EvaluateFormula("=SUBSTITUTE(\"hola hola\",\"hola\",\"mundo\",2)"));
        Assert.Equal("mundo mundo", workbook.EvaluateFormula("=SUBSTITUTE(\"hola hola\",\"hola\",\"mundo\")"));
    }

    [Fact]
    public void EvaluateFormula_SupportsFindSearchReplaceValueTAndN()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = "Hola mundo";

        Assert.Equal(6d, workbook.EvaluateFormula("=FIND(\"mundo\",A1)"));
        Assert.Equal(6d, workbook.EvaluateFormula("=SEARCH(\"MUNDO\",A1)"));
        Assert.Equal(1d, workbook.EvaluateFormula("=SEARCH(\"h*o\",A1)"));
        Assert.Equal("Hola Excel", workbook.EvaluateFormula("=REPLACE(A1,6,5,\"Excel\")"));
        Assert.Equal(42d, workbook.EvaluateFormula("=VALUE(\"42\")"));
        Assert.Equal("Hola mundo", workbook.EvaluateFormula("=T(A1)"));
        Assert.Equal(string.Empty, workbook.EvaluateFormula("=T(42)"));
        Assert.Equal(42d, workbook.EvaluateFormula("=N(42)"));
        Assert.Equal(0d, workbook.EvaluateFormula("=N(\"x\")"));
    }
}
