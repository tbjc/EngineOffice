using System.Text;
using OfficeEngine.Excel;
using OfficeEngine.Tests.Support;

namespace OfficeEngine.Tests.Excel;

public sealed class ExcelCsvTests
{
    [Fact]
    public void ExportCsv_WritesValuesTypesAndEmptyGaps()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["B2"].Value = "Hola, \"mundo\"";
        sheet["C2"].Value = 1.5;
        sheet["A3"].Value = true;
        sheet["C3"].SetDateTime(new DateTime(2024, 1, 31, 13, 45, 0), "yyyy-mm-dd hh:mm");

        string csv = Export(sheet);

        Assert.Equal(
            "\uFEFF,,\r\n,\"Hola, \"\"mundo\"\"\",1.5\r\nTRUE,,2024-01-31 13:45:00\r\n",
            csv);
    }

    [Fact]
    public void ExportCsv_EscapesLineBreaksAndSurroundingSpaces()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet["A1"].Value = "linea1\nlinea2";
        sheet["B1"].Value = " con espacios ";

        string csv = Export(sheet);

        Assert.Equal("\uFEFF\"linea1\nlinea2\",\" con espacios \"\r\n", csv);
    }

    [Fact]
    public void ExportCsv_OfAnEmptySheet_WritesNothing()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();

        using MemoryStream stream = new();
        workbook.Worksheets[0].ExportCsv(stream);

        Assert.Empty(stream.ToArray());
    }

    [Fact]
    public void ExportCsv_WithAFormula_WritesTheStoredValue()
    {
        byte[] fixture = OoxmlValidation.CreateXlsxWithFormula("B1*2", "10");

        using ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(fixture));

        Assert.Equal("\uFEFF10\r\n", Export(workbook.Worksheets[0]));
    }

    [Fact]
    public void ExportCsv_ToAFile_WritesUtf8WithByteOrderMark()
    {
        string path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.csv");
        try
        {
            using (ExcelWorkbook workbook = ExcelWorkbook.Create())
            {
                workbook.Worksheets[0]["A1"].Value = "acentuación";
                workbook.Worksheets[0].ExportCsv(path);
            }

            byte[] bytes = File.ReadAllBytes(path);
            Assert.Equal(new byte[] { 0xEF, 0xBB, 0xBF }, bytes.Take(3));
            Assert.Equal("acentuación\r\n", File.ReadAllText(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void ExportCsv_LeavesTheDestinationStreamOpen()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        workbook.Worksheets[0]["A1"].Value = 1;

        using MemoryStream stream = new();
        workbook.Worksheets[0].ExportCsv(stream);
        stream.WriteByte(0);

        Assert.True(stream.Length > 1);
    }

    [Fact]
    public void ExportCsv_RejectsInvalidArguments()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];

        Assert.Throws<ArgumentException>(() => sheet.ExportCsv(string.Empty));
        Assert.Throws<ArgumentNullException>(() => sheet.ExportCsv((Stream)null!));

        using MemoryStream readOnly = new([], writable: false);
        Assert.Throws<ArgumentException>(() => sheet.ExportCsv(readOnly));
    }

    [Fact]
    public void ExportCsv_OfAMalformedSheet_LeavesTheExistingFileUntouched()
    {
        byte[] fixture = OoxmlValidation.CreateXlsxWithRowWithoutIndex("x");

        string path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.csv");
        try
        {
            File.WriteAllText(path, "keep");

            using ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(fixture));
            Assert.Throws<InvalidOfficeFileException>(() => workbook.Worksheets[0].ExportCsv(path));

            Assert.Equal("keep", File.ReadAllText(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    private static string Export(Worksheet sheet)
    {
        using MemoryStream stream = new();
        sheet.ExportCsv(stream);
        return Encoding.UTF8.GetString(stream.ToArray());
    }
}
