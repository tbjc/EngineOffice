using OfficeEngine.Excel;
using OfficeEngine.Tests.Support;

namespace OfficeEngine.Tests.Excel;

public sealed class ExcelWorksheetCopyTests
{
    private static readonly string[] CopiedNames = ["Datos", "Copia"];

    [Fact]
    public void Copy_ClonesCellsFormulasLayoutAndHyperlinks()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Worksheet source = workbook.Worksheets[0];
            source.Name = "Datos";
            source["A1"].Value = "Texto";
            source["B1"].Value = 12.5;
            source["C1"].Value = true;
            source["D1"].SetDateTime(new DateTime(2024, 2, 29, 10, 15, 0), "yyyy-mm-dd hh:mm");
            source["E1"].Formula = "=B1*2";
            source.SetRowHeight(1, 30);
            source.SetColumnWidth(2, 14);
            source.FreezePanes = new ExcelFreezePanes(rows: 1, columns: 0);
            source.AddHyperlink("A2", "https://example.com/copia", display: "Ejemplo");
            source.AddInternalHyperlink("B2", "Datos!A1", display: "Ir");

            Worksheet copy = workbook.Worksheets.Copy("Datos", "Copia");

            Assert.Equal(CopiedNames, workbook.Worksheets.Select(sheet => sheet.Name));
            Assert.Equal("Texto", copy["A1"].Value);
            Assert.Equal(12.5, copy["B1"].Value);
            Assert.Equal(true, copy["C1"].Value);
            Assert.Equal(new DateTime(2024, 2, 29, 10, 15, 0), copy["D1"].Value);
            Assert.Equal("=B1*2", copy["E1"].Formula);
            Assert.Equal(30d, copy.RowHeight(1)!.Value);
            Assert.Equal(14d, copy.ColumnWidth(2)!.Value);
            Assert.Equal(1, copy.FreezePanes!.Rows);
            Assert.Equal(0, copy.FreezePanes.Columns);
            Assert.Equal(2, copy.Hyperlinks.Count);

            copy["A1"].Value = "Cambiado";
            Assert.Equal("Texto", source["A1"].Value);

            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));

        IReadOnlyList<(string Reference, string? Target, string? Location)> copyLinks =
            OoxmlValidation.ReadXlsxHyperlinks(bytes, "Copia");
        Assert.Contains(copyLinks, link => link.Target == "https://example.com/copia");
        Assert.Contains(copyLinks, link => link.Location == "Datos!A1");
        Assert.Contains(
            OoxmlValidation.ReadXlsxHyperlinks(bytes, "Datos"),
            link => link.Target == "https://example.com/copia");

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Worksheet reopenedSource = reopened.Worksheets["Datos"];
        Worksheet reopenedCopy = reopened.Worksheets["Copia"];
        Assert.Equal("Texto", reopenedSource["A1"].Value);
        Assert.Equal("Cambiado", reopenedCopy["A1"].Value);
        Assert.Equal("=B1*2", reopenedCopy["E1"].Formula);
        Assert.Single(reopenedCopy.Hyperlinks, link => link.Target == "https://example.com/copia");
    }

    [Fact]
    public void Copy_CopiesLocalNamesAndKeepsThemScopedToTheCopy()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Worksheet source = workbook.Worksheets[0];
            source.Name = "Datos";
            source["A1"].Value = 7;
            source.AddLocalNamedRange("Dato", "A1");

            workbook.Worksheets.Copy("Datos", "Copia");

            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
        IReadOnlyList<(string Name, string Text, uint? LocalSheetId)> names =
            OoxmlValidation.ReadXlsxDefinedNames(bytes);
        Assert.Contains(names, name => name.Name == "Dato" && name.LocalSheetId == 0U && name.Text == "$A$1");
        Assert.Contains(names, name => name.Name == "Dato" && name.LocalSheetId == 1U && name.Text == "$A$1");
    }

    [Fact]
    public void Copy_RewritesAQualifiedLocalNameThatPointsAtTheSource()
    {
        byte[] fixture = OoxmlValidation.CreateXlsxWithDefinedNames(("Dato", "'Hoja1'!$A$1", 0U));

        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(fixture)))
        {
            workbook.Worksheets.Copy("Hoja1", "Copia 1");
            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
        IReadOnlyList<(string Name, string Text, uint? LocalSheetId)> names =
            OoxmlValidation.ReadXlsxDefinedNames(bytes);
        Assert.Contains(names, name => name.LocalSheetId == 0U && name.Text == "'Hoja1'!$A$1");
        Assert.Contains(names, name => name.LocalSheetId == 1U && name.Text == "'Copia 1'!$A$1");
    }

    [Fact]
    public void Copy_RejectsASheetWithRelatedPartsAndLeavesTheWorkbookUnchanged()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet source = workbook.Worksheets[0];
        source["A1"].Value = "Cabecera";
        source["A2"].Value = "Valor";
        source.AddTable("Tabla1", "A1:A2");

        Assert.Throws<InvalidOperationException>(() => workbook.Worksheets.Copy("Sheet1", "Copia"));

        Assert.Single(workbook.Worksheets);
        Assert.Empty(OoxmlValidation.ValidateXlsx(SaveBytes.ToBytes(workbook)));
    }

    [Fact]
    public void Copy_ValidatesTheSourceAndTheNewName()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();

        Assert.Throws<ArgumentException>(() => workbook.Worksheets.Copy("NoExiste", "Copia"));
        Assert.Throws<ArgumentException>(() => workbook.Worksheets.Copy("Sheet1", string.Empty));
        Assert.Throws<ArgumentException>(() => workbook.Worksheets.Copy("Sheet1", "Sheet1"));
        Assert.Throws<ArgumentException>(() => workbook.Worksheets.Copy("Sheet1", "a/b"));
        Assert.Throws<ArgumentException>(() => workbook.Worksheets.Copy("Sheet1", new string('a', 32)));
        Assert.Single(workbook.Worksheets);
    }

    [Fact]
    public void Copy_OnADisposedWorkbook_ThrowsObjectDisposedException()
    {
        ExcelWorkbook workbook = ExcelWorkbook.Create();
        workbook.Dispose();

        Assert.Throws<ObjectDisposedException>(() => workbook.Worksheets.Copy("Sheet1", "Copia"));
    }
}
