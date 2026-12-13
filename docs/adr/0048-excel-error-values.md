# ADR 0048 — Valores de error en las celdas

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, cierre del bloque S de Excel

## Contexto

La matriz registraba el tipo de celda «error» como parcial: al abrir un libro, una celda con
`t="e"` se leía como el texto de su código (`#DIV/0!`), pero no había forma de escribir un error. El
motor de fórmulas ya tenía el tipo `FormulaError` con los siete errores clásicos de Excel, y el
contexto de fórmulas leía las celdas a través de `Cell.Value`; al devolver texto, un error abierto se
propagaba como cadena en lugar de como error.

## Decisión

### 1. Escritura

- `Cell.Value` acepta un `FormulaError` y escribe `t="e"` con el código como valor.
- La escritura reemplaza la fórmula y el valor almacenado, igual que el resto de valores, y conserva
  el formato numérico y el estilo.
- `CellRange.SetValues` también acepta errores.

### 2. Lectura

- Una celda con `t="e"` y un código conocido se devuelve como `FormulaError`.
- Un código que esta versión no conoce (por ejemplo `#SPILL!`) se devuelve como texto, sin inventar
  un error nuevo ni perder el dato.

### 3. Efectos

- El motor de fórmulas recibe un `FormulaError` al leer una celda de error, así que lo propaga como
  error y no como texto.
- `ExportCsv` escribe el código del error, que es lo que hace Excel al exportar una hoja.

### 4. Lo que no se modela

- No se añaden los códigos de error modernos de Excel 365 (`#SPILL!`, `#CALC!`, `#FIELD!`…); si
  aparecen en un archivo, se leen y se conservan como texto.
- No se valida que el código corresponda a un error que una fórmula pueda producir; el tipo público
  solo expone los siete clásicos.
- La evaluación de fórmulas sigue siendo la del motor de `OfficeEngine.Formulas`; este incremento no
  la cambia.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: ECMA-376 parte 1, elemento `c` (`t="e"`) y tipo `ST_CellType`; el valor del
  error sigue la gramática de errores de la hoja de cálculo.
- Comportamiento observado en: ninguno (estándar público; pendiente de contrastar con Excel).
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna; se reutiliza `FormulaError` de `OfficeEngine.Formulas`.
- Fixtures: propios; el código desconocido se produce parcheando el XML de un libro generado por
  OfficeEngine.
```

## Consecuencias

- El tipo de celda «error» queda cubierto de extremo a extremo: escritura, lectura tipada, rangos,
  CSV y motor de fórmulas.
- Un error leído de un archivo ya no se confunde con un texto.
- Los códigos de error que no conocemos no se pierden: se conservan como texto.

## Verificación

- `ExcelCellErrorTests.Value_WithEachKnownError_WritesAnErrorCellAndRoundTrips`: los siete errores,
  `t="e"` en el XML, round-trip, fórmula eliminada y formato conservado.
- `ExcelCellErrorTests.Value_WithAnUnknownErrorCode_ReadsTheText`: `#SPILL!` como texto.
- `ExcelCellErrorTests.ExportCsv_WithAnError_WritesTheCode`: el CSV lleva `#N/A`.
- `ExcelCellErrorTests.EvaluateFormula_ReadsAnErrorCellAsAnError`: el motor propaga el error.
- `ExcelCellErrorTests.SetValues_WithAnError_WritesEveryCell`: los rangos aceptan errores.
