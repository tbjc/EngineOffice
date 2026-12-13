# ADR 0051 — Rango de páginas en la conversión a PDF

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.6 (bloque M: PDF y seguridad)

## Contexto

El contrato de PDF solo permitía exportar el documento completo. La matriz agrupaba las opciones
del PDF (páginas, marcas de agua, cifrado y metadatos) como no iniciadas. El motor externo ya sabe
exportar un subconjunto de páginas; faltaba exponerlo en `PdfConversionOptions` con validación y
pruebas. Se empieza por el rango de páginas porque es observable en el resultado sin depender de la
versión del motor.

## Decisión

### 1. API

- `PdfConversionOptions.PageRange` es un `string?`; `null` significa todas las páginas.
- Se aceptan páginas sueltas y rangos separados por coma o punto y coma: `1`, `2-3`, `1, 3-5`,
  `4;2`.
- Se normaliza el texto (espacios exteriores y alrededor de las comas) antes de pasarlo al motor.
- Un valor vacío, cero, negativo, invertido, con letras o con más de dos extremos se rechaza con
  `ArgumentOutOfRangeException` en `Validate()`, antes de lanzar el motor.

### 2. Adaptador

- El rango se pasa como dato del filtro de exportación de LibreOffice:
  `pdf:writer_pdf_Export:{"PageRange":{"type":"string","value":"2-3"}}`.
- Los argumentos se entregan con `ProcessStartInfo.ArgumentList`, así que las comillas del JSON
  llegan intactas al proceso.
- Si el motor no reconoce la opción, produce el PDF completo; el adaptador no inventa páginas.

### 3. Qué no cambia

- No se cuenta ni se recorta el PDF después de generarlo; el rango lo interpreta el motor.
- La numeración empieza en uno y una página inexistente simplemente no aparece.
- No se añaden marcas de agua, cifrado ni metadatos; quedan para incrementos posteriores.

## Lo que no se modela

- No hay validación de que el documento tenga las páginas pedidas; el motor decide.
- El rango probado es el de Writer; en Calc depende de las páginas de impresión del libro y no está
  cubierto por una prueba propia.
- Los errores del motor al aplicar la opción se reportan como `PdfConversionException` con sus
  diagnósticos, no como un error distinto.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: ninguno propio; es una opción de exportación del motor externo LibreOffice,
  usada a través de su interfaz de línea de comandos. El contrato sigue el ADR 0038.
- Comportamiento observado en: LibreOffice 26.8.1.1, conversión real de un DOCX de tres páginas con
  PageRange 2-3; el PDF resultante tiene dos páginas y sin la opción tiene tres.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna; LibreOffice es MPL-2.0 y se ejecuta como proceso externo.
- Fixtures: propios; el DOCX se genera con OfficeEngine y el número de páginas se cuenta en el PDF
  producido.
```

## Consecuencias

- Se puede exportar un rango de páginas sin salir de la API.
- El valor se valida antes de arrancar el motor, así que un error de formato no cuesta una conversión.
- La matriz deja de marcar todas las opciones del PDF como no iniciadas: el rango queda probado y
  las demás siguen pendientes.

## Verificación

- `PdfContractTests.Options_WithAValidPageRange_AcceptIt` y
  `Options_WithAnInvalidPageRange_RejectIt`: validación sin motor.
- `LibreOfficePdfConverterTests.Convert_WithAPageRange_ProducesOnlyThosePages`: DOCX de tres páginas
  con `2-3` produce dos páginas.
- `LibreOfficePdfConverterTests.Convert_WithoutAPageRange_ProducesEveryPage`: sin opción produce tres.
