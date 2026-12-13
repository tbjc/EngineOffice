---
id: crear-y-guardar
title: Crear y guardar
sidebar_label: Crear y guardar
---

# Crear y guardar

Un libro se crea en memoria, se edita y se guarda. Las hojas se añaden, se renombran y se eliminan.

## API

| Miembro | Qué hace |
| --- | --- |
| `ExcelWorkbook.Create()` | Crea un libro con una hoja llamada `Sheet1`. |
| `ExcelWorkbook.Open(string path)` | Abre un libro de un archivo. |
| `ExcelWorkbook.Open(Stream stream, bool leaveOpen = false)` | Abre un libro de un flujo. |
| `Save(string path)` / `Save(Stream destination)` | Guarda, de forma atómica en el caso del archivo. |
| `Dispose()` | Libera el paquete. |
| `Workbook.Worksheets` | Las hojas del libro. |
| `Worksheets.Add(string name)` | Añade una hoja al final. |
| `Worksheets.Remove(string name)` | Elimina una hoja por su nombre. |
| `Worksheets.Move(int fromIndex, int toIndex)` | Cambia el orden de las hojas (índices basados en cero). |
| `Worksheets.Copy(string sourceName, string newName)` | Copia una hoja al final del libro. |
| `Worksheets["Resumen"]`, `Worksheets[0]` | Una hoja por nombre o por posición. |
| `Worksheet.ExportCsv(string path)` / `ExportCsv(Stream destination)` | Exporta la hoja a CSV. |
| `Workbook.Diagnostics` | Lo que se ha encontrado y no se modela. |

## Ejemplo

```csharp
using OfficeEngine;
using OfficeEngine.Excel;

using ExcelWorkbook workbook = ExcelWorkbook.Create();

Worksheet sheet = workbook.Worksheets.Add("Resumen");
sheet["A1"].Value = "Concepto";
sheet["B1"].Value = "Importe";

workbook.Save("resumen.xlsx");

using ExcelWorkbook reopened = ExcelWorkbook.Open("resumen.xlsx");
Console.WriteLine(reopened.Worksheets["Resumen"]["A1"].Value);
```

## Exportar una hoja a CSV

`ExportCsv` escribe los valores almacenados de la hoja, del rectángulo que va de `A1` a la última
celda con valor. La fila *n* del archivo es la fila *n* de la hoja, así que las filas y columnas
iniciales vacías aparecen como campos vacíos. Los valores son los mismos que devuelve `Cell.Value`.

```csharp
using ExcelWorkbook workbook = ExcelWorkbook.Create();
Worksheet sheet = workbook.Worksheets[0];
sheet["A1"].Value = "Concepto";
sheet["B1"].Value = "Importe";
sheet["A2"].Value = "Total, con IVA";
sheet["B2"].Value = 121.5;

sheet.ExportCsv("datos.csv");
```

El archivo es UTF-8 con BOM (Excel detecta la codificación), termina las líneas en CRLF y cita y
escapa los campos según RFC 4180. Una fecha se escribe como `yyyy-MM-dd HH:mm:ss`, un número con
punto decimal invariante, un booleano como `TRUE` o `FALSE` y un error con su código (`#DIV/0!`).
Una fórmula aporta su valor almacenado, no su texto.

## Notas

- Un libro no puede quedarse sin hojas: `Worksheets.Remove` lanza `InvalidOperationException` si
  queda una sola.
- El nombre de una hoja no puede repetirse, ni llevar `\ / ? * [ ] :`, ni pasar de 31 caracteres.
- Al reordenar con `Worksheets.Move`, los nombres definidos de una hoja y la pestaña activa siguen
  apuntando a la misma hoja.
- `Worksheets.Copy` copia celdas, fórmulas, estilos, diseño, paneles, protección, hipervínculos,
  nombres locales, tablas, imágenes, comentarios con su dibujo y gráficos con sus series remapeadas a
  la copia. Las tablas copiadas reciben un nombre nuevo y sus referencias estructuradas se
  reescriben. Si la hoja tiene controles, una imagen de fondo, imágenes vinculadas, comentarios cuyo
  dibujo tenga relaciones propias o un gráfico con libro embebido o datos externos, lanza
  `InvalidOperationException` y no modifica el libro.
- El CSV no conserva tipos: un texto que parece un número se convierte en número al abrirlo en
  Excel, y un texto que empieza por `=` puede interpretarse como fórmula. No se escapa por defecto
  porque eso alteraría el dato.