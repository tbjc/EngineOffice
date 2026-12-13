# ADR 0047 — Copiar hojas con tablas e imágenes

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.3

## Contexto

El incremento 8.2 copió hojas cuyo contenido vive en la propia parte de hoja y rechazó las que tienen
partes relacionadas. Las hojas reales suelen llevar tablas estructuradas y, a menudo, imágenes. Este
incremento amplía la copia a esas dos partes y mantiene el rechazo explícito de las que siguen fuera
de alcance.

## Decisión

### 1. Tablas

- Cada tabla de la hoja se duplica en una parte nueva con un `id` nuevo.
- El nombre se regenera como `<nombre>_2`, `<nombre>_3`, … hasta que no choque con ninguna tabla del
  libro, comparando sin distinguir mayúsculas. Si el sufijo no cabe en 255 caracteres, se recorta la
  base.
- Las referencias estructuradas del texto copiado se reescriben solo cuando el nombre de la tabla va
  seguido de `[`, sin tocar el contenido de las cadenas entre comillas. Se cubren las fórmulas de
  celda, el formato condicional, la validación de datos y los nombres definidos locales.
- Una tabla con `connectionId` (datos externos) o con partes hijas se rechaza: duplicarla sin su
  conexión dejaría una tabla que promete datos que no existen.

### 2. Imágenes

- Si la hoja tiene una parte de dibujo, se clona su XML en una parte nueva y se duplican los bytes de
  cada imagen con un tipo de contenido idéntico.
- Los `r:embed` de los `a:blip` se reasignan a las relaciones nuevas; una imagen compartida por varios
  anclajes se duplica una sola vez.
- El `r:id` del elemento `drawing` de la hoja copiada apunta a la parte nueva.

### 3. Qué se sigue rechazando

- Dibujos con gráficos u otras partes que no sean imágenes, imágenes vinculadas (`r:link` o
  relaciones externas), comentarios, controles, objetos incrustados, tablas dinámicas y la imagen de
  fondo de la hoja.
- Un rechazo ocurre antes de publicar la hoja en el libro. Si un fallo aparece mientras se duplican
  las partes, se borra la parte de hoja recién creada, así que no quedan partes huérfanas.

## Lo que no se modela

- Copiar hojas con gráficos, comentarios, controles, objetos incrustados, tablas dinámicas, imagen de
  fondo o imágenes vinculadas queda para incrementos posteriores; la matriz lo registra.
- Las referencias estructuradas que aparezcan en contenedores de fórmula no enumerados (por ejemplo,
  nombres definidos de ámbito de libro que apunten a la tabla) no se reescriben.
- Los nombres de tabla copiados no siguen el criterio exacto de Excel; el esquema con sufijo es propio
  y determinista.
- No se copian propiedades de VBA (`codeName`); los libros con macros no forman parte del alcance.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: ECMA-376 parte 1 (`table`, `tableParts`, `drawing`, `a:blip`) y OPC
  (ISO/IEC 29500-2) para las relaciones de parte.
- Comportamiento observado en: ninguno (estándar público; pendiente de contrastar con Excel).
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios; las imágenes son un PNG de un píxel generado para las pruebas y los libros se
  crean con OfficeEngine.
```

## Consecuencias

- Copiar hojas con tablas e imágenes deja de ser un rechazo y pasa a ser una operación verificable.
- El contenido copiado es autocontenido: la copia no comparte partes con el original.
- Los casos no modelados fallan antes de modificar el libro, con un mensaje que nombra la causa.

## Verificación

- `ExcelWorksheetCopyTests.Copy_CopiesTablesAndRewritesTheirStructuredReferences`: dos copias de la
  misma hoja, nombres e `id` de tabla únicos, referencias estructuradas reescritas, cadenas intactas,
  original sin cambios y round-trip.
- `ExcelWorksheetCopyTests.Copy_CopiesImagesAndTheirBytes`: dos partes de dibujo, dos imágenes con los
  mismos bytes, ambas hojas legibles y paquete válido.
- `ExcelWorksheetCopyTests.Copy_RejectsASheetWithAChartAndLeavesTheWorkbookUnchanged` y
  `...Copy_RejectsASheetWithCommentsAndLeavesTheWorkbookUnchanged`: rechazo sin residuos.
