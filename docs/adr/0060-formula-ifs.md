# ADR 0060 — Funciones COUNTIFS, SUMIFS y AVERAGEIFS

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.16 (cálculo)

## Contexto

`COUNTIF/SUMIF/AVERAGEIF` solo admitían un criterio.

## Decisión

- Se añaden `COUNTIFS`, `SUMIFS`, `AVERAGEIFS` con alias en español.
- Los rangos de criterio deben tener el mismo tamaño.
- Se reutiliza la misma evaluación de criterios que 8.14.

## Lo que no se modela

- Criterios distintos de los soportados por 8.14.
- Formas no rectangulares o rangos de distinto tamaño.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para las funciones *IFS (conjunción de
  criterios sobre rangos del mismo tamaño).
- Comportamiento observado en: pruebas propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsCountIfsSumIfsAndAverageIfs`.
