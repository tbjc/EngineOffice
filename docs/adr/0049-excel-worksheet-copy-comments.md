# ADR 0049 — Copiar hojas con comentarios

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.4

## Contexto

El incremento 8.3 amplió la copia de hojas a tablas e imágenes y siguió rechazando las hojas con
comentarios. Una nota de Excel vive en dos partes: la parte de comentarios (`comments*.xml`, con la
lista de autores y de notas) y un dibujo VML que Excel necesita para pintar los indicadores. Copiar
solo una de las dos deja una hoja inconsistente, así que este incremento duplica ambas.

## Decisión

### 1. Copia

- Se clona la parte de comentarios completa: autores, referencias y texto, con el mismo `authorId`.
- Se copia el dibujo VML byte a byte en una parte nueva, para no reconstruir formas que OfficeEngine
  no genera.
- El elemento `legacyDrawing` de la hoja copiada se reapunta al VML nuevo; el original conserva el
  suyo.
- La copia se publica solo cuando las dos partes están duplicadas: si algo falla antes, la parte de
  hoja recién creada se borra y no quedan partes huérfanas.

### 2. Qué se rechaza

- Una hoja con parte de comentarios pero sin dibujo VML (o al revés) se rechaza: no es la pareja que
  esta versión sabe duplicar.
- Una hoja con más de un dibujo VML se rechaza: no hay forma de saber cuál corresponde a las notas.
- Un VML o una parte de comentarios con relaciones propias (imágenes u otros objetos) se rechaza con
  `InvalidOperationException`.

### 3. Lo que cambia para el usuario

- `Worksheets.Copy` deja de rechazar una hoja por tener comentarios y los conserva en la copia.
- Cada hoja tiene su propio dibujo VML: borrar o editar una no afecta a la otra.

## Lo que no se modela

- No se reconstruyen las formas VML; se copian tal cual. Si un archivo real trae formas que no son
  notas dentro del mismo VML, se copian con él, pero el VML debe ser autocontenido (sin relaciones).
- No se copian los comentarios modernos enhebrados de Excel 365 (parte `threadedComment`); si un
  archivo los trae como parte relacionada, la copia se rechaza.
- Los comentarios de una hoja copiada siguen apuntando a las mismas celdas; no se reescriben
  referencias a otras hojas dentro del texto de la nota.
- Copiar hojas con gráficos, controles, objetos incrustados, tablas dinámicas o imagen de fondo sigue
  fuera de alcance.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: ECMA-376 parte 1 (`legacyDrawing`, `comments`, `authors`, `commentList`,
  `comment`) y OPC (ISO/IEC 29500-2) para las relaciones de parte; VML según la nota informativa de
  Microsoft para dibujos heredados.
- Comportamiento observado en: ninguno (estándar público; pendiente de contrastar con Excel).
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios; los libros se crean con OfficeEngine y el caso de rechazo añade una relación de
  imagen al VML con el SDK de Open XML.
```

## Consecuencias

- Copiar una hoja con notas deja de ser un rechazo y pasa a ser una operación verificable.
- La copia es autocontenida: la hoja nueva no comparte el VML ni la parte de comentarios con el
  original.
- Un archivo con comentarios modernos o con VML enlazado falla antes de modificar el libro, con un
  mensaje que nombra la causa.

## Verificación

- `ExcelWorksheetCopyTests.Copy_DuplicatesCommentsWithTheirAuthorsAndLegacyDrawing`: dos autores y dos
  notas, las tres notas de la copia tras añadir una, original con dos, `legacyDrawing` distinto por
  hoja, round-trip y validación con el SDK.
- `ExcelWorksheetCopyTests.Copy_RejectsCommentsWhoseLegacyDrawingHasRelatedParts`: VML con una imagen
  relacionada, rechazo sin cambios en el libro.
