# ADR 0055 — Marca de agua en la conversión a PDF

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.11 (bloque M: PDF)

## Contexto

La matriz dejaba la marca de agua del PDF como no iniciada. LibreOffice acepta una opción
`Watermark` en el filtro de exportación, pero el texto no aparece como bytes legibles en el PDF
comprimido, así que no hay una prueba automática fiable de presencia visual.

## Decisión

- `PdfConversionOptions.Watermark` es un `string?`; `null` no añade marca de agua.
- Una cadena vacía se rechaza en `Validate()`.
- El adaptador pasa `Watermark` al filtro de exportación de LibreOffice.
- La prueba automática verifica solo que el motor acepta la opción y devuelve un PDF válido. La
  presencia visual no se afirma.

## Lo que no se modela

- No se verifica la presencia visual o textual de la marca de agua en el PDF.
- No se exponen color, ángulo, fuente ni posición de la marca de agua.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: opción de exportación del motor externo LibreOffice (filtro
  pdf:writer_pdf_Export, propiedad Watermark), usada por línea de comandos.
- Comportamiento observado en: LibreOffice 26.8.1.1 aceptó la opción y produjo un PDF válido; el
  texto de la marca no se encontró como bytes legibles ni tras descomprimir streams.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna; LibreOffice es MPL-2.0 y se ejecuta como proceso externo.
- Fixtures: propios; el DOCX se genera con OfficeEngine.
```

## Verificación

- `PdfContractTests.Options_WithAnEmptyWatermark_RejectIt` / `WithAWatermark_AcceptIt`.
- `LibreOfficePdfConverterTests.Convert_WithAWatermark_ProducesAValidPdf`: el motor acepta la
  opción y el resultado es un PDF válido (sin afirmar presencia visual).
