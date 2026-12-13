# ADR 0054 — Versión PDF/A en la conversión

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.9 (bloque M: PDF)

## Contexto

La matriz seguía dejando marcas de agua y metadatos del PDF como no iniciados. La marca de agua no
pudo verificarse de forma fiable en el PDF producido (el texto no aparece en claro ni tras
descomprimir streams). En cambio, la variante PDF/A deja un marcador `pdfaid` observable en el PDF.
Se añade esa opción como incremento pequeño y verificable.

## Decisión

- `PdfConversionOptions.Version` selecciona la variante: `Default`, `PdfA1b`, `PdfA2b`, `PdfA3b`.
- El valor se valida con `Enum.IsDefined`.
- El adaptador pasa `SelectPdfVersion` al filtro de LibreOffice cuando la versión no es `Default`.

## Lo que no se modela

- No se certifica conformidad PDF/A completa; solo se observa el marcador `pdfaid` en el PDF.
- No se exponen otras opciones PDF/A (por ejemplo `UseTaggedPDF`) ni metadatos.
- La marca de agua sigue pendiente porque no se encontró una verificación observable fiable.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: PDF/A usa metadatos XMP `pdfaid` (ISO 19005); la opción de exportación es
  del motor externo LibreOffice (SelectPdfVersion), usada por línea de comandos.
- Comportamiento observado en: LibreOffice 26.8.1.1 produjo un PDF cuyo stream XMP contiene
  pdfaid:part=1 y pdfaid:conformance=B al pedir PdfA1b.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna; LibreOffice es MPL-2.0 y se ejecuta como proceso externo.
- Fixtures: propios; el DOCX se genera con OfficeEngine y el PDF se inspecciona como bytes.
```

## Verificación

- `PdfContractTests.Options_WithAnInvalidPdfVersion_RejectIt`.
- `LibreOfficePdfConverterTests.Convert_WithPdfA1b_ProducesAPdfWithPdfAMarker`: el PDF contiene
  `pdfaid` y `<pdfaid:part>1</pdfaid:part>`.
