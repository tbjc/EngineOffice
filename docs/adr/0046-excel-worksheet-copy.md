# ADR 0046 — Copiar hojas

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.2

> El incremento 8.3 ([ADR 0047](0047-excel-worksheet-copy-tables-and-images.md)) amplía esta
> decisión: las tablas y las imágenes ya se copian.

## Contexto

Copiar una hoja no es solo copiar celdas. Una parte de hoja puede tener relaciones con otras
partes: tablas, dibujos, imágenes, gráficos, comentarios, controles, tablas dinámicas o una imagen de
fondo. Cada una tiene su propio contenido y sus propios identificadores, y la copia tiene que
duplicarlos o la hoja copiada quedaría apuntando a partes de la original.

Por eso el incremento 8.1 separó copiar de reordenar. Este incremento cubre la copia de hojas cuyo
contenido está en la propia parte de hoja y rechaza, con una excepción clara, las que necesitan
duplicar partes relacionadas.

## Decisión

### 1. API

- `WorksheetCollection.Copy(string sourceName, string newName)`: copia la hoja indicada al final del
  libro y devuelve la copia.
- El nombre de la copia se valida con las mismas reglas que `Add` y no puede coincidir con el de
  otra hoja.
- La parte de hoja, el `sheetId` y la relación con el libro son nuevos.

### 2. Qué se copia

- El XML completo de la hoja: celdas (valores, fórmulas, estilos y formatos numéricos), alto de fila,
  ancho de columna, paneles congelados, combinaciones de celdas, filtros, validaciones y
  configuración de impresión.
- Los hipervínculos externos: se crean relaciones nuevas en la parte copiada y se reasignan los
  `r:id` del XML copiado. Los hipervínculos internos se copian tal cual, sin relación.
- Los nombres definidos con ámbito de la hoja: se clonan con el ámbito de la copia. Si la referencia
  empieza por el nombre de la hoja de origen (entre comillas o no), se reescribe al nombre nuevo.
- Las fórmulas se copian con su texto y su valor almacenado. Las referencias relativas siguen
  apuntando a celdas de la propia copia; las referencias explícitas a la hoja de origen se conservan,
  igual que al copiar una hoja en Excel.

### 3. Qué se rechaza

- Si la parte de hoja de origen tiene partes hijas (tablas, dibujos, imágenes, gráficos, comentarios,
  controles, tablas dinámicas o imagen de fondo), `Copy` lanza `InvalidOperationException` antes de
  crear nada.
- Si tiene relaciones externas que no son hipervínculos, también se rechaza.
- Un rechazo no deja partes huérfanas ni modifica el libro.

### 4. Estado de la copia

- La copia es visible aunque la hoja de origen esté oculta.
- No queda seleccionada: se quita `tabSelected` para no agruparla con el origen, y `activeTab` no
  cambia.
- Se añade al final del libro, no junto a la hoja de origen.

### 5. Lo que no se modela

- Copiar hojas con tablas, dibujos, imágenes, gráficos o comentarios queda para un incremento
  posterior; la matriz lo registra como limitación conocida.
- Los nombres definidos con ámbito de libro que apuntan a la hoja de origen siguen apuntando a ella.
- Solo se reescribe el prefijo inicial de un nombre local; referencias 3D o de varias áreas no se
  reinterpretan.
- No se copian propiedades de VBA (`codeName`); los libros con macros no forman parte del alcance.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: ECMA-376 parte 1 (`sheets`, `hyperlink`, `definedName`, `sheetView`) y OPC
  (ISO/IEC 29500-2) para las relaciones de parte.
- Comportamiento observado en: ninguno (estándar público; pendiente de contrastar con Excel).
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios; los libros se crean con OfficeEngine o con el SDK de Open XML.
```

## Consecuencias

- La API pública nueva es `WorksheetCollection.Copy`.
- Copiar una hoja con celdas, estilos, diseño, hipervínculos y nombres locales es seguro y verificable.
- Copiar una hoja con partes relacionadas falla de forma explícita en lugar de producir un paquete
  inválido o una copia incompleta en silencio.

## Verificación

- `ExcelWorksheetCopyTests.Copy_ClonesCellsFormulasLayoutAndHyperlinks`: valores, tipos, fórmula,
  alto, ancho, paneles, hipervínculos externos e internos, independencia de la copia, round-trip y
  validación con el SDK.
- `ExcelWorksheetCopyTests.Copy_CopiesLocalNamesAndKeepsThemScopedToTheCopy`: nombres locales
  relativos copiados con el ámbito nuevo.
- `ExcelWorksheetCopyTests.Copy_RewritesAQualifiedLocalNameThatPointsAtTheSource`: prefijo cualificado
  y entrecomillado reescrito al nombre de la copia.
- `ExcelWorksheetCopyTests.Copy_RejectsASheetWithRelatedPartsAndLeavesTheWorkbookUnchanged`: rechazo
  sin partes huérfanas.
- `ExcelWorksheetCopyTests.Copy_ValidatesTheSourceAndTheNewName` y
  `...Copy_OnADisposedWorkbook_ThrowsObjectDisposedException`: argumentos y ciclo de vida.
