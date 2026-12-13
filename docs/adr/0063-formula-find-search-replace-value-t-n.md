# ADR 0063 — Funciones FIND, SEARCH, REPLACE, VALUE, T y N

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.19 (cálculo)

## Contexto

Faltaban funciones básicas de búsqueda/reemplazo por posición y conversión simple.

## Decisión

- Se añaden `FIND`, `SEARCH`, `REPLACE`, `VALUE`, `T`, `N` (alias ES `ENCONTRAR`, `HALLAR`,
  `REEMPLAZAR`, `VALOR`; `T` y `N` conservan nombre).
- `FIND` distingue mayúsculas; `SEARCH` no y admite comodines `*`/`?`.
- `REPLACE` trabaja por posición 1-based y longitud.
- `VALUE` usa formato invariante (`.` decimal).

## Lo que no se modela

- Formatos locales/moneda en `VALUE`.
- `SEARCH/FIND` con diferencias de localización complejas.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para FIND/SEARCH/REPLACE/VALUE/T/N.
- Comportamiento observado en: pruebas propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsFindSearchReplaceValueTAndN`.
