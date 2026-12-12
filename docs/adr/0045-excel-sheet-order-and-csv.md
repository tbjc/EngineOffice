# ADR 0045 — Reordenar hojas y exportar CSV

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.1

## Contexto

La matriz marca como no iniciadas dos capacidades pequeñas y verificables: cambiar el orden de las
hojas y exportar una hoja a CSV. La primera importa porque el orden de `<sheets>` es el orden de las
pestañas y otros elementos del libro apuntan a una hoja por **posición**, no por nombre. La segunda
es la vía más simple de sacar datos a un formato que cualquier herramienta lee.

El incremento no incluye copiar hojas. Duplicar una hoja obliga a duplicar todas sus partes y
relaciones (tablas, dibujos, imágenes, gráficos, comentarios, hipervínculos) y a renumerar sus
identificadores; es un incremento propio, no un efecto colateral de reordenar.

## Decisión

### 1. Reordenar hojas

- `WorksheetCollection.Move(int fromIndex, int toIndex)`: mueve la hoja de una posición a otra, ambas
  basadas en cero. Los índices fuera de la colección lanzan `ArgumentOutOfRangeException`.
- Mover una hoja a su misma posición no hace nada.
- El elemento `<sheet>` se mueve dentro de `<sheets>`; la parte de la hoja y su relación con el libro
  no cambian.
- Los elementos que referencian una hoja por posición se reasignan para que sigan apuntando a la
  misma hoja: `localSheetId` de los nombres definidos, `activeTab` y `firstSheet` de la vista del
  libro.
- La cadena de cálculo (`calcChain`) de un libro ajeno también usa índices de hoja y no se reescribe:
  mover pide un recálculo completo al abrir (`calcPr/@fullCalcOnLoad`) para que el motor que lo abra
  la reconstruya.

### 2. Exportar CSV

- `Worksheet.ExportCsv(string path)` y `Worksheet.ExportCsv(Stream destination)`. La ruta se
  sobrescribe; el stream se deja abierto.
- El export cubre el rectángulo de `A1` a la última celda con valor: la fila *n* del archivo es la
  fila *n* de la hoja, de modo que las filas y columnas iniciales vacías se escriben como campos
  vacíos.
- Los valores son los que devuelve `Cell.Value`: texto, números en formato invariante, `TRUE`/`FALSE`,
  errores de Excel y fechas en `yyyy-MM-dd HH:mm:ss`. Una fórmula aporta su valor almacenado y, si no
  lo tiene, un campo vacío.
- Los campos se citan y escapan según RFC 4180. El archivo es UTF-8 con BOM (para que Excel detecte
  la codificación) y usa CRLF como fin de línea.
- Una hoja vacía produce un archivo vacío, sin BOM.

### 3. Lo que no se modela

- No se exporta el texto de la fórmula, solo su valor almacenado.
- No hay opciones de codificación, separador ni fin de línea: el formato es uno solo y está escrito
  en la documentación. Si alguna vez hace falta otro, se añade entonces.
- Las fechas se escriben siempre con el formato fijo anterior, no con el formato numérico de la
  celda.
- El CSV no conserva tipos ni fórmulas: un texto que parece un número se convierte en número al
  abrirlo en Excel, y un texto que empieza por `=` puede interpretarse como fórmula (vector de
  inyección de fórmulas). No se prefija ni se escapa por defecto porque eso alteraría el dato para
  otros consumidores.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: ECMA-376 parte 1 (§18.2.5 sheets, §18.2.28 definedName, §18.2.2 bookView);
  RFC 4180 (formato CSV); UTF-8 (RFC 3629) con BOM.
- Comportamiento observado en: ninguno (estándar público; pendiente de contrastar con Excel o
  LibreOffice).
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios; los libros se crean con OfficeEngine y se modifican con el SDK de Open XML.
```

## Consecuencias

- La API pública nueva es `WorksheetCollection.Move` y los dos `Worksheet.ExportCsv`.
- El orden de `Worksheets` coincide siempre con el orden de las pestañas del archivo guardado.
- El CSV es una exportación de datos, no una copia fiel de la hoja: no lleva estilos, fórmulas ni
  varios formatos por columna.

## Verificación

- `ExcelWorkbookTests.Worksheets_Move_*`: orden tras mover y round-trip, índices inválidos, nombres
  locales que siguen a su hoja, pestaña activa que sigue a su hoja.
- `ExcelCsvTests.ExportCsv_*`: valores y tipos, campos vacíos intermedios, comillas, comas, saltos de
  línea y espacios de borde, fórmula con valor almacenado, archivo con BOM, stream que queda abierto
  y argumentos inválidos.
- El paquete producido tras reordenar se valida con el SDK de Open XML
  (`OoxmlValidation.ValidateXlsx`).
