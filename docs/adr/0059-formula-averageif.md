# ADR 0059 — Función AVERAGEIF

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.15 (cálculo)

## Contexto

`COUNTIF` y `SUMIF` ya existían; faltaba la media condicional.

## Decisión

- Se añade `AVERAGEIF` (alias `PROMEDIO.SI`) con la misma lógica de criterios que `COUNTIF/SUMIF`.
- Sin celdas numéricas que cumplan el criterio, devuelve `#DIV/0!`.

## Lo que no se modela

- `AVERAGEIFS`.
- Criterios fuera de los ya soportados por `COUNTIF/SUMIF`.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para AVERAGEIF.
- Comportamiento observado en: pruebas propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsAverageIf`.
