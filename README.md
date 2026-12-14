# OfficeEngine

Librería .NET independiente para **crear, leer, editar y guardar** documentos Word (`.docx`) y
libros Excel (`.xlsx`), y para **convertirlos a PDF** con un motor externo detrás de una interfaz.

- NuGet: `OfficeEngine` (paquete único)
- Documentación: https://tbjc.github.io/EngineOffice/
- Repositorio: https://github.com/tbjc/EngineOffice

## Instalación

```bash
dotnet add package OfficeEngine
```

## Qué hace

- **Word (`.docx`)**: crear, abrir, editar y guardar documentos. Párrafos/runs con formato, tabulaciones y saltos, estilos (referencia/catálogo de solo lectura), listas, tablas (estructura, formato y combinación de celdas), secciones (tamaño/orientación/márgenes), encabezados y pies, imágenes inline, hipervínculos externos, propiedades del documento, búsqueda/reemplazo y campos (p. ej. numeración de páginas).
- **Excel (`.xlsx`)**: crear, abrir, editar y guardar libros. Hojas (crear/eliminar/renombrar/reordenar), celdas/rangos por A1 o índice, tipos (texto/número/bool/fecha), formatos numéricos y estilos reutilizables, fórmulas (escritura y evaluación con motor propio, 70 funciones), rangos con nombre, validación de datos, autofiltros, tablas, paneles congelados/alto-ancho/ocultar, impresión, hipervínculos, comentarios/notas, imágenes, gráficos, exportación CSV y protección de hoja/libro.
- **PDF**: convertir documentos a PDF mediante `IPdfConverter`; el adaptador incluido (`LibreOfficePdfConverter`) usa LibreOffice en modo headless. La conversión usa los bytes que se le dan (para exportar el estado actual, guardar a memoria y convertir ese flujo).
- **Formatos heredados**: conversión de `.doc`/`.xls` a formatos modernos con `LegacyConverter` (proyecto incluido en el paquete).
- **Seguridad/carga**: límites de recursos frente a entradas no confiables (tamaño, entradas ZIP, bomba ZIP, profundidad XML, DTD/entidades externas rechazadas), errores tipados y guardado atómico.

No se afirma paridad con Microsoft Office ni con otras librerías. El detalle de capacidades soportadas/no soportadas está en la [documentación](https://tbjc.github.io/EngineOffice/) y en la [matriz de compatibilidad](https://github.com/tbjc/EngineOffice/blob/main/docs/compatibility-matrix.md).

## Requisitos

- .NET 8 (SDK 8.0.400 o superior).
- Para convertir a PDF: **LibreOffice** instalado (el adaptador lo comprueba; si no está, falla con error tipado).

## Ejemplos

### Word: crear, dar formato y guardar

```csharp
using OfficeEngine.Word;

using (WordDocument document = WordDocument.Create())
{
    document.AddParagraph("Informe mensual");

    Paragraph summary = document.AddParagraph(string.Empty);
    Run amount = summary.AddRun("Cifras al alza");
    amount.Bold = true;
    amount.Underline = UnderlineStyle.SingleLine;
    amount.FontSizePoints = 11.0;
    amount.Color = new RgbColor(0x1F, 0x49, 0x7D);
    summary.AddRun(" frente al mes anterior.");

    summary.Alignment = ParagraphAlignment.Center;
    summary.LeftIndentPoints = 18.0;
    summary.SpacingAfterPoints = 6.0;

    // Tabulación y salto (no se escriben como texto).
    Paragraph prices = document.AddParagraph("Precio");
    prices.AddTabStop(new TabStop(72.0, TabStopAlignment.Decimal, TabStopLeader.Dot));
    prices.AddRun(string.Empty).AddTab().AddText("1.234,56");

    // Sección, encabezado y numeración de página en pie.
    document.Sections[0].PageSize = PageSize.A4;
    document.Sections[0].Margins = new PageMargins(72.0, 72.0, 72.0, 72.0);
    document.Sections[0].AddHeader(HeaderFooterType.Primary).Paragraphs[0].Text = "Informe mensual";
    HeaderFooter footer = document.Sections[0].AddFooter(HeaderFooterType.Primary);
    footer.Paragraphs[0].AddRun("Página ");
    footer.Paragraphs[0].AddField("PAGE", "1");

    // Lista y tabla.
    WordList items = document.AddList(WordListFormat.Bullet);
    document.AddParagraph("Primer punto").ApplyList(items);
    document.AddParagraph("Segundo punto").ApplyList(items);

    Table totals = document.AddTable(2, 2);
    totals.Rows[0].Cells[0].Text = "Concepto";
    totals.Rows[0].Cells[1].Text = "Importe";
    totals.Rows[1].Cells[0].Text = "Total";
    totals.Rows[1].Cells[1].Text = "1.234,56";

    document.Save("informe.docx");
}
```

### Word: abrir, buscar/reemplazar y leer

```csharp
using OfficeEngine.Word;

using (WordDocument loaded = WordDocument.Open("informe.docx"))
{
    loaded.Paragraphs[0].Text = "Informe final";
    loaded.ReplaceText("borrador", "final");

    Console.WriteLine(loaded.Sections[0].PageSize);
    Console.WriteLine(loaded.Sections[0].Header(HeaderFooterType.Primary)!.Text);

    Table totals = loaded.Tables[0];
    Console.WriteLine(totals.Rows[0].Cells[0].Text);

    loaded.Save("salida.docx");
}
```

### Excel: crear, dar formato y guardar

```csharp
using OfficeEngine;
using OfficeEngine.Excel;

using (ExcelWorkbook workbook = ExcelWorkbook.Create())
{
    Worksheet sheet = workbook.Worksheets.Add("Resumen");

    sheet.GetRange("A1:B2").SetValues(new object?[,]
    {
        { "Concepto", "Importe" },
        { "Total", 270.5 },
    });

    sheet[3, 1].Value = "IVA";
    sheet[3, 2].Value = 56.8;
    sheet[3, 2].NumberFormat = "0.00";
    sheet[4, 1].SetDateTime(new DateTime(2024, 1, 31), "yyyy-mm-dd");
    sheet["C1"].Formula = "=B1*1.16"; // se guarda como fórmula; no se calcula al guardar

    CellStyle headerStyle = new()
    {
        Bold = true,
        FontColor = RgbColor.FromRgb(0xFF, 0xFF, 0xFF),
        FillColor = RgbColor.FromRgb(0x1F, 0x49, 0x7D),
        HorizontalAlignment = CellHorizontalAlignment.Center,
    };
    sheet["A1"].Style = headerStyle;
    sheet["B1"].Style = headerStyle;

    workbook.Save("resumen.xlsx");
}
```

### PDF: convertir el estado actual

```csharp
using OfficeEngine.Pdf;
using OfficeEngine.Pdf.LibreOffice;
using OfficeEngine.Word;

using (WordDocument document = WordDocument.Create())
{
    document.AddParagraph("Informe mensual");

    using MemoryStream current = new();
    document.Save(current);
    current.Position = 0;

    using LibreOfficePdfConverter converter = new();
    PdfConversionResult result = converter.Convert(current, PdfSourceFormat.WordDocument);
    File.WriteAllBytes("informe.pdf", result.Pdf);
}
```

### Errores tipados

```csharp
using OfficeEngine;
using OfficeEngine.Word;

try
{
    using WordDocument document = WordDocument.Open("entrada.docx");
}
catch (InvalidOfficeFileException ex)
{
    Console.WriteLine(ex.Message); // archivo no legible (incluye cifrados)
}
catch (OfficeResourceLimitExceededException ex)
{
    Console.WriteLine(ex.Message); // supera límites configurados
}
```

## Dependencias

- [`DocumentFormat.OpenXml`](https://www.nuget.org/packages/DocumentFormat.OpenXml) 3.5.1 (MIT). Se usa para el contenedor OPC y los modelos de esquema; no compone páginas ni genera PDF.

## Licencia

MIT. Ver [LICENSE](https://github.com/tbjc/EngineOffice/blob/main/LICENSE).
