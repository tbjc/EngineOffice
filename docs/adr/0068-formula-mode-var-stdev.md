# ADR 0068 — Funciones MODE.SNGL, VAR.S, VAR.P, STDEV.S y STDEV.P

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.24 (cálculo)

## Contexto

Faltaban medidas básicas de tendencia/moda y dispersión.

## Decisión

- Se añaden `MODE.SNGL`, `VAR.S`, `VAR.P`, `STDEV.S`, `STDEV.P`.
- Alias ES: `MODA.UNO`/`MODA`, `VAR`/`VARP`, `DESVESTA`/`DESVEST.M`, `DESVEST`/`DESVEST.P`.
- `MODE.SNGL` devuelve el primer valor más frecuente; si no hay repeticiones devuelve `#N/A`.
- Varianza/desviación: muestral divide por `n-1`, población por `n`.

## Lo que no se modela

- `MODE.MULT`.
- Variantes con texto/lógicos (`VARA`, `STDEVA`, etc.).

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para MODE.SNGL/VAR/STDEV.
- Comportamiento observado en: pruebas propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsModeVarAndStdev`.
