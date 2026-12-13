using DocumentFormat.OpenXml.Packaging;
using OfficeEngine.Excel;
using OfficeEngine.Tests.Support;
using S = DocumentFormat.OpenXml.Spreadsheet;
using C = DocumentFormat.OpenXml.Drawing.Charts;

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
    public void Copy_CopiesTablesAndRewritesTheirStructuredReferences()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Worksheet source = workbook.Worksheets[0];
            source.Name = "Datos";
            source["A1"].Value = "Importe";
            source["B1"].Value = "Doble";
            source["A2"].Value = 10;
            source["B2"].Formula = "=Tabla1[Importe]*2";
            source["C1"].Formula = "=\"Tabla1[Importe]\"";
            source["D1"].Value = "Nombre";
            source["E1"].Value = "Total";
            source["D2"].Value = "Uno";
            source.AddTable("Tabla1", "A1:B2");
            source.AddTable("Tabla2", "D1:E2");

            Worksheet copy = workbook.Worksheets.Copy("Datos", "Copia");
            Worksheet secondCopy = workbook.Worksheets.Copy("Datos", "Copia 2");

            ExcelTable copiedTable = Assert.Single(copy.Tables, table => table.Name == "Tabla1_2");
            Assert.Equal("A1:B2", copiedTable.Range);
            Assert.Equal("=Tabla1_2[Importe]*2", copy["B2"].Formula);
            Assert.Equal("=\"Tabla1[Importe]\"", copy["C1"].Formula);
            Assert.Single(copy.Tables, table => table.Name == "Tabla2_2");
            Assert.Single(secondCopy.Tables, table => table.Name == "Tabla1_3");
            Assert.Equal(["Tabla1", "Tabla2"], source.Tables.Select(table => table.Name));
            Assert.Equal("=Tabla1[Importe]*2", source["B2"].Formula);

            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
        IReadOnlyList<(string Name, uint Id)> tables = OoxmlValidation.ReadXlsxTables(bytes);
        Assert.Equal(
            ["Tabla1", "Tabla1_2", "Tabla1_3", "Tabla2", "Tabla2_2", "Tabla2_3"],
            tables.Select(table => table.Name).OrderBy(name => name, StringComparer.Ordinal));
        Assert.Equal(6, tables.Select(table => table.Id).Distinct().Count());

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Assert.Single(reopened.Worksheets["Copia"].Tables, table => table.Name == "Tabla1_2");
        Assert.Equal("=Tabla1_2[Importe]*2", reopened.Worksheets["Copia"]["B2"].Formula);
    }

    [Fact]
    public void Copy_CopiesImagesAndTheirBytes()
    {
        byte[] png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Worksheet source = workbook.Worksheets[0];
            source.Name = "Datos";
            source.AddImage("B2", new MemoryStream(png), ExcelImageFormat.Png, 100d, 50d);

            Worksheet copy = workbook.Worksheets.Copy("Datos", "Copia");

            ExcelImage image = Assert.Single(copy.Images);
            Assert.Equal("B2", image.Reference);
            Assert.Equal("image/png", image.MediaType);
            Assert.Equal(100d, image.WidthPoints);
            Assert.Equal(50d, image.HeightPoints);

            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
        IReadOnlyList<string> entries = TestPackage.EntryNames(bytes);
        Assert.Equal(2, entries.Count(entry => entry.StartsWith("xl/media/", StringComparison.Ordinal)));
        foreach (string entry in entries.Where(entry => entry.StartsWith("xl/media/", StringComparison.Ordinal)))
        {
            Assert.Equal(png, TestPackage.ReadEntryBytes(bytes, entry));
        }

        Assert.Contains("<x:drawing", TestPackage.ReadEntryText(bytes, "xl/worksheets/sheet1.xml"), StringComparison.Ordinal);
        Assert.Contains("<x:drawing", TestPackage.ReadEntryText(bytes, "xl/worksheets/sheet2.xml"), StringComparison.Ordinal);

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Assert.Equal("B2", Assert.Single(reopened.Worksheets["Copia"].Images).Reference);
        Assert.Single(reopened.Worksheets["Datos"].Images);
    }

    [Fact]
    public void Copy_DuplicatesChartsAndRepointsTheirSeriesToTheCopy()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Worksheet source = workbook.Worksheets[0];
            source.Name = "Mis Datos";
            source["A1"].Value = "Ene";
            source["A2"].Value = "Feb";
            source["B1"].Value = 10;
            source["B2"].Value = 20;
            source.AddChart(
                "D2",
                ExcelChartType.Column,
                "A1:A2",
                "B1:B2",
                title: "Ventas",
                seriesName: "Total");

            Worksheet copy = workbook.Worksheets.Copy("Mis Datos", "Copia");

            ExcelChart chart = Assert.Single(copy.Charts);
            Assert.Equal(ExcelChartType.Column, chart.Type);
            Assert.Equal("Ventas", chart.Title);
            Assert.Equal("$A$1:$A$2", chart.CategoriesRange);
            Assert.Equal("$B$1:$B$2", chart.ValuesRange);

            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
        Assert.NotEqual(ChartPartUri(bytes, "Mis Datos"), ChartPartUri(bytes, "Copia"));

        IReadOnlyList<string> sourceFormulas = ChartFormulas(bytes, "Mis Datos");
        IReadOnlyList<string> copyFormulas = ChartFormulas(bytes, "Copia");
        Assert.Contains("'Mis Datos'!$A$1:$A$2", sourceFormulas);
        Assert.Contains("'Mis Datos'!$B$1:$B$2", sourceFormulas);
        Assert.Contains("Copia!$A$1:$A$2", copyFormulas);
        Assert.Contains("Copia!$B$1:$B$2", copyFormulas);

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Assert.Single(reopened.Worksheets["Mis Datos"].Charts);
        ExcelChart reopenedChart = Assert.Single(reopened.Worksheets["Copia"].Charts);
        Assert.Equal(ExcelChartType.Column, reopenedChart.Type);
        Assert.Equal("$B$1:$B$2", reopenedChart.ValuesRange);
    }

    [Fact]
    public void Copy_RejectsAChartWithRelatedPartsAndLeavesTheWorkbookUnchanged()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Worksheet source = workbook.Worksheets[0];
            source["A1"].Value = 1;
            source.AddChart("C1", ExcelChartType.Column, "A1:A1", "A1:A1");
            bytes = SaveBytes.ToBytes(workbook);
        }

        bytes = AddExternalRelationshipToChart(bytes);

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Assert.Throws<InvalidOperationException>(() => reopened.Worksheets.Copy("Sheet1", "Copia"));

        Assert.Single(reopened.Worksheets);
        Assert.Empty(OoxmlValidation.ValidateXlsx(SaveBytes.ToBytes(reopened)));
    }

    [Fact]
    public void Copy_DuplicatesCommentsWithTheirAuthorsAndLegacyDrawing()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            Worksheet source = workbook.Worksheets[0];
            source.Name = "Datos";
            source["A1"].Value = 1;
            source.AddComment("B2", "Revisar el total", "Ana");
            source.AddComment("C3", "Segunda nota", "Luis");

            Worksheet copy = workbook.Worksheets.Copy("Datos", "Copia");

            Assert.Equal(2, copy.Comments.Count);
            Assert.Contains(
                copy.Comments,
                comment => comment.Reference == "B2"
                    && comment.Text == "Revisar el total"
                    && comment.Author == "Ana");
            Assert.Contains(
                copy.Comments,
                comment => comment.Reference == "C3"
                    && comment.Text == "Segunda nota"
                    && comment.Author == "Luis");

            copy.AddComment("D4", "Solo en la copia", "Ana");
            Assert.Equal(2, source.Comments.Count);
            Assert.Equal(3, copy.Comments.Count);

            bytes = SaveBytes.ToBytes(workbook);
        }

        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));

        IReadOnlyList<(string Reference, string Text, string Author)> sourceComments =
            OoxmlValidation.ReadXlsxComments(bytes, "Datos");
        IReadOnlyList<(string Reference, string Text, string Author)> copyComments =
            OoxmlValidation.ReadXlsxComments(bytes, "Copia");
        Assert.Equal(2, sourceComments.Count);
        Assert.Equal(3, copyComments.Count);
        Assert.Contains(copyComments, comment => comment.Reference == "D4" && comment.Author == "Ana");

        (string? sourceId, string? sourceUri) = LegacyDrawing(bytes, "Datos");
        (string? copyId, string? copyUri) = LegacyDrawing(bytes, "Copia");
        Assert.NotNull(sourceId);
        Assert.NotNull(copyId);
        Assert.NotEqual(sourceUri, copyUri);

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Assert.Equal(2, reopened.Worksheets["Datos"].Comments.Count);
        Assert.Equal(3, reopened.Worksheets["Copia"].Comments.Count);
        Assert.Equal("Revisar el total", reopened.Worksheets["Copia"].Comments[0].Text);
    }

    [Fact]
    public void Copy_RejectsCommentsWhoseLegacyDrawingHasRelatedParts()
    {
        byte[] bytes;
        using (ExcelWorkbook workbook = ExcelWorkbook.Create())
        {
            workbook.Worksheets[0].AddComment("A1", "Revisar");
            bytes = SaveBytes.ToBytes(workbook);
        }

        bytes = AddImagePartToLegacyDrawing(bytes);

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Assert.Throws<InvalidOperationException>(() => reopened.Worksheets.Copy("Sheet1", "Copia"));

        Assert.Single(reopened.Worksheets);
        Assert.Empty(OoxmlValidation.ValidateXlsx(SaveBytes.ToBytes(reopened)));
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

    private static (string? Id, string? Uri) LegacyDrawing(byte[] bytes, string sheetName)
    {
        using MemoryStream stream = new(bytes, writable: false);
        using SpreadsheetDocument document = SpreadsheetDocument.Open(stream, isEditable: false);
        WorkbookPart workbookPart = document.WorkbookPart!;
        S.Sheet sheet = workbookPart.Workbook!.Sheets!.Elements<S.Sheet>()
            .First(candidate => string.Equals(candidate.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));
        WorksheetPart part = (WorksheetPart)workbookPart.GetPartById(sheet.Id!.Value!);
        S.LegacyDrawing? reference = part.Worksheet?.GetFirstChild<S.LegacyDrawing>();
        if (reference?.Id?.Value is not string id)
        {
            return (null, null);
        }

        return (id, part.GetPartById(id).Uri.ToString());
    }

    private static byte[] AddImagePartToLegacyDrawing(byte[] bytes)
    {
        using MemoryStream stream = new();
        stream.Write(bytes);
        stream.Position = 0;
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            WorkbookPart workbookPart = document.WorkbookPart!;
            S.Sheet sheet = workbookPart.Workbook!.Sheets!.Elements<S.Sheet>().First();
            WorksheetPart part = (WorksheetPart)workbookPart.GetPartById(sheet.Id!.Value!);
            VmlDrawingPart drawing = part.VmlDrawingParts.First();
            ImagePart image = drawing.AddNewPart<ImagePart>("image/png");
            using Stream output = image.GetStream(FileMode.Create, FileAccess.Write);
            output.WriteByte(1);
        }

        return stream.ToArray();
    }

    private static byte[] AddExternalRelationshipToChart(byte[] bytes)
    {
        using MemoryStream stream = new();
        stream.Write(bytes);
        stream.Position = 0;
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            WorkbookPart workbookPart = document.WorkbookPart!;
            S.Sheet sheet = workbookPart.Workbook!.Sheets!.Elements<S.Sheet>().First();
            WorksheetPart part = (WorksheetPart)workbookPart.GetPartById(sheet.Id!.Value!);
            ChartPart chart = part.DrawingsPart!.ChartParts.First();
            chart.AddExternalRelationship(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
                new Uri("https://example.com/libro.xlsx"),
                "rIdChart1");
        }

        return stream.ToArray();
    }

    private static List<string> ChartFormulas(byte[] bytes, string sheetName)
    {
        using MemoryStream stream = new(bytes, writable: false);
        using SpreadsheetDocument document = SpreadsheetDocument.Open(stream, isEditable: false);
        WorkbookPart workbookPart = document.WorkbookPart!;
        S.Sheet sheet = workbookPart.Workbook!.Sheets!.Elements<S.Sheet>()
            .First(candidate => string.Equals(candidate.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));
        WorksheetPart part = (WorksheetPart)workbookPart.GetPartById(sheet.Id!.Value!);
        return part.DrawingsPart!.ChartParts
            .SelectMany(chart => chart.ChartSpace!.Descendants<C.Formula>())
            .Select(formula => formula.Text ?? string.Empty)
            .ToList();
    }

    private static string ChartPartUri(byte[] bytes, string sheetName)
    {
        using MemoryStream stream = new(bytes, writable: false);
        using SpreadsheetDocument document = SpreadsheetDocument.Open(stream, isEditable: false);
        WorkbookPart workbookPart = document.WorkbookPart!;
        S.Sheet sheet = workbookPart.Workbook!.Sheets!.Elements<S.Sheet>()
            .First(candidate => string.Equals(candidate.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));
        WorksheetPart part = (WorksheetPart)workbookPart.GetPartById(sheet.Id!.Value!);
        return part.DrawingsPart!.ChartParts.Single().Uri.ToString();
    }
}
