# ADR 0061 — Funciones MINIFS y MAXIFS

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.17 (cálculo)

## Contexto

Faltaban los extremos condicionales multicriterio.

## Decisión

- Se añaden `MINIFS` y `MAXIFS` (alias `MIN.SI.CONJUNTO`, `MAX.SI.CONJUNTO`).
- Reutilizan la lógica de pares rango/criterio de 8.16.
- Sin coincidencias numéricas devuelven `0`.

## Lo que no se modela

- Criterios fuera de los soportados por 8.14.
- Distinción entre "0 real" y "sin coincidencias" más allá del valor devuelto.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para MINIFS/MAXIFS.
- Comportamiento observado en: pruebas propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsMinIfsAndMaxIfs`.
