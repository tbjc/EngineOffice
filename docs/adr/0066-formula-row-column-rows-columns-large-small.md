# ADR 0066 — Funciones ROW, COLUMN, ROWS, COLUMNS, LARGE y SMALL

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.22 (cálculo)

## Contexto

Faltaban funciones básicas de referencia (fila/columna/tamaño) y selección por posición (k-ésimo).

## Decisión

- Se añaden `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `LARGE`, `SMALL` (alias ES `FILA`, `COLUMNA`, `FILAS`,
  `COLUMNAS`, `K.ESIMO.MAYOR`, `K.ESIMO.MENOR`).
- `ROW`/`COLUMN` reciben una referencia (celda o rango) y devuelven la primera fila/columna.
- `ROWS`/`COLUMNS` devuelven el tamaño del rango.
- `LARGE`/`SMALL` devuelven el k-ésimo valor; `k` fuera de rango da `#NUM!`.

## Lo que no se modela

- `ROW()`/`COLUMN()` sin argumento (requiere contexto de celda actual, no disponible en el evaluador).
- `LARGE`/`SMALL` con criterios (eso es `MAXIFS/MINIFS`, ya implementado).

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para ROW/COLUMN/ROWS/COLUMNS/LARGE/SMALL.
- Comportamiento observado en: pruebas propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsRowColumnRowsColumnsLargeSmall`.
