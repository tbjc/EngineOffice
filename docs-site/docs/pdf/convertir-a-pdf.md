---
id: convertir-a-pdf
title: Convertir a PDF
sidebar_label: Convertir a PDF
---

# Convertir a PDF

La conversión a PDF la hace un **motor externo**, no la biblioteca. El contrato vive en
`OfficeEngine.Pdf` y el motor, en un adaptador aparte.

## API

| Miembro | Qué hace |
| --- | --- |
| `IPdfConverter.Convert(Stream source, PdfSourceFormat format, PdfConversionOptions? options = null)` | Convierte un documento a PDF. |
| `PdfSourceFormat.WordDocument`, `ExcelWorkbook` | El tipo de documento de partida. |
| `PdfConversionOptions.MaximumInputBytes`, `MaximumOutputBytes` | Los límites de tamaño. |
| `PdfConversionOptions.Timeout` | Cuánto puede tardar. |
| `PdfConversionOptions.KeepTemporaryFiles` | Conserva los temporales, para diagnosticar. |
| `PdfConversionOptions.PageRange` | Las páginas a exportar, por ejemplo `1-3, 5`; `null` exporta todas. |
| `PdfConversionOptions.PdfPassword` | Contraseña para abrir el PDF generado; `null` deja el PDF sin cifrar. |
| `PdfConversionOptions.Version` | Variante del PDF (`Default`, `PdfA1b`, `PdfA2b`, `PdfA3b`). |
| `PdfConversionOptions.Watermark` | Texto de marca de agua que dibuja el motor; `null` no añade marca. |
| `PdfConversionResult.Pdf` | Los bytes del PDF. |
| `PdfConversionResult.Diagnostics` | Lo que dijo el motor. |
| `PdfConversionResult.Duration` | Cuánto tardó. |

## Ejemplo

```csharp
using OfficeEngine;
using OfficeEngine.Excel;
using OfficeEngine.Pdf;
using OfficeEngine.Pdf.LibreOffice;

using ExcelWorkbook workbook = ExcelWorkbook.Create();
workbook.Worksheets[0]["A1"].Value = "Informe para imprimir";
using MemoryStream current = new();
workbook.Save(current);
current.Position = 0;

using LibreOfficePdfConverter converter = new();
PdfConversionOptions options = new() { PageRange = "1-3" };
PdfConversionResult result = converter.Convert(current, PdfSourceFormat.ExcelWorkbook, options);
File.WriteAllBytes("informe.pdf", result.Pdf);
```

## Notas

- La conversión **parte de los bytes que se le dan**: para exportar el estado actual de un documento,
  guárdalo en memoria y entrega ese flujo. Nunca se reutiliza una copia antigua en disco.
- `PageRange` acepta páginas sueltas y rangos separados por coma o punto y coma (`1`, `2-3`,
  `1, 3-5`). Se valida antes de arrancar el motor; una página que no exista simplemente no aparece.
  Se pasa como dato de filtro, así que necesita un LibreOffice que lo acepte (probado con 26.8.1.1);
  una versión que lo ignore producirá el PDF completo.
- `PdfPassword` cifra el PDF generado. La contraseña se pasa al motor externo durante la conversión,
  así que puede ser visible para otros procesos de la misma máquina mientras dura la conversión.
- `Version` pide una variante PDF/A al motor. La prueba comprueba el marcador `pdfaid` del PDF
  producido; no certifica conformidad PDF/A completa.
- `Watermark` pasa el texto al motor. La prueba comprueba que el motor acepta la opción y produce
  un PDF válido; no verifica la presencia visual del texto en el PDF comprimido.
- El motor externo **no se distribuye** con la biblioteca: lo instala el usuario.
- El PDF depende de la versión del motor, de las fuentes instaladas y de la configuración del
  sistema: **no hay equivalencia** con lo que imprimiría Microsoft Office.