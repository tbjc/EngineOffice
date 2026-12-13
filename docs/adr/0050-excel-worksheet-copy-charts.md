# ADR 0050 — Copiar hojas con gráficos

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.5

## Contexto

Tras el 8.4, `Worksheets.Copy` duplicaba celdas, tablas, imágenes y comentarios, y seguía rechazando
cualquier hoja con un gráfico. Un gráfico vive en una parte `ChartPart` a la que apunta el ancla del
dibujo mediante `c:chart r:id`; las series guardan fórmulas que pueden apuntar a la propia hoja. El
gráfico también puede arrastrar partes caras (libro embebido, datos externos, estilo), y esas quedan
fuera del alcance.

## Decisión

### 1. Copia

- Cada `ChartPart` de la hoja se duplica en una parte nueva y se clona su XML completo.
- El `r:id` de cada ancla `c:chart` de la hoja copiada se reapunta a la parte nueva; un mismo gráfico
  referenciado por dos anclas se duplica una sola vez.
- Las fórmulas de las series (`c:f`) que empiezan por la hoja de origen se reescriben a la hoja
  copiada, aceptando el nombre sin comillas y el nombre entre comillas con `''` escapadas.
- Las fórmulas que apuntan a otras hojas se dejan intactas, igual que hace Excel al copiar una hoja.
- La copia se publica solo cuando el gráfico está duplicado; si algo falla antes, se borra la parte de
  hoja recién creada.

### 2. Qué se rechaza

- Un `ChartPart` sin XML de gráfico legible.
- Un `ChartPart` con partes relacionadas (libro embebido, datos externos, estilo de gráfico…) o con
  relaciones externas, mediante `InvalidOperationException`.
- El resto de partes del dibujo que no sean imágenes o gráficos sigue rechazándose.

### 3. Corrección encontrada al probar

`AddChart` escribía los extremos del rango de categorías y valores en el orden equivocado
(`$A$1:$B$1` en lugar de `$A$1:$A$2` para una serie vertical). Las cachés del gráfico ocultaban el
error al leerlo. Se corrigió el orden de los argumentos y se añadió una prueba que lee el rango
escrito del XML.

## Lo que no se modela

- No se duplican libros embebidos, datos externos ni estilos de gráfico; esos gráficos se rechazan.
- No se reescriben fórmulas que apunten a la hoja de origen desde otras hojas ni desde nombres
  definidos; solo las series del gráfico copiado.
- No se valida que el gráfico sea coherente con los datos copiados; se conservan las cachés tal cual.
- Copiar hojas con controles, objetos incrustados, tablas dinámicas o imagen de fondo sigue fuera de
  alcance.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: ECMA-376 parte 1 (`chart`, `chartSpace`, `numRef`, `strRef`, `f`) y OPC
  (ISO/IEC 29500-2) para las relaciones de parte.
- Comportamiento observado en: ninguno (estándar público; pendiente de contrastar con Excel).
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios; los libros se crean con OfficeEngine y el caso de rechazo añade una relación
  externa al gráfico con el SDK de Open XML.
```

## Consecuencias

- Copiar una hoja con gráficos deja de ser un rechazo y pasa a ser una operación verificable.
- La copia tiene su propia parte de gráfico y sus series apuntan a la copia, no al original.
- Los gráficos con libro embebido o datos externos fallan antes de modificar el libro.

## Verificación

- `ExcelWorksheetCopyTests.Copy_DuplicatesChartsAndRepointsTheirSeriesToTheCopy`: dos partes de
  gráfico distintas, series del original intactas, series de la copia apuntando a `Copia`, round-trip
  y validación con el SDK.
- `ExcelWorksheetCopyTests.Copy_RejectsAChartWithRelatedPartsAndLeavesTheWorkbookUnchanged`: relación
  externa en el gráfico, rechazo sin cambios.
- `ExcelChartTests.AddChart_WritesTheChartPartAndTheDrawing`: el rango absoluto escrito coincide con
  el pedido.
