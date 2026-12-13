# ADR 0067 — Funciones SUMPRODUCT y MEDIAN

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.23 (cálculo)

## Contexto

Faltaban producto escalar por rangos y mediana.

## Decisión

- Se añaden `SUMPRODUCT` y `MEDIAN` (alias `SUMAPRODUCTO`, `MEDIANA`).
- `SUMPRODUCT` multiplica valores numéricos por posición en rangos del mismo tamaño y suma; valores no numéricos cuentan como 0.
- `MEDIAN` devuelve la mediana de los números (promedio de los dos centrales si la cantidad es par).

## Lo que no se modela

- Condiciones dentro de `SUMPRODUCT` (patrón con arreglos booleanos).
- `MEDIAN` sobre criterios (`MEDIAN.IF` no estándar).

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para SUMPRODUCT/MEDIAN.
- Comportamiento observado en: pruebas propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsSumProductAndMedian`.
