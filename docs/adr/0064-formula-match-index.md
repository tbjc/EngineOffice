# ADR 0064 — Funciones MATCH e INDEX

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.20 (cálculo)

## Contexto

Faltaban funciones básicas de búsqueda por posición y acceso por índice.

## Decisión

- Se añaden `MATCH` y `INDEX` (alias `COINCIDIR`, `INDICE`).
- `MATCH` soporta `match_type` 1 (predeterminado), 0 y -1 sobre vectores.
- `INDEX` devuelve el valor en la fila/columna pedida; fuera de rango devuelve `#REF!`.

## Lo que no se modela

- `XLOOKUP`/`XMATCH`.
- Rangos no vectoriales en `MATCH`.
- Formas de referencia avanzadas de `INDEX`.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para MATCH/INDEX.
- Comportamiento observado en: pruebas propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsMatchAndIndex`.
