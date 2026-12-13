# ADR 0058 — Funciones COUNTIF y SUMIF

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.14 (cálculo)

## Contexto

El motor ya tenía conteos y sumas simples, pero no versiones condicionales por criterio.

## Decisión

- Se añaden `COUNTIF` y `SUMIF` (alias `CONTAR.SI`, `SUMAR.SI`).
- Criterios soportados: número, igualdad de texto (sin mayúsculas/minúsculas), comparadores
  `>`, `>=`, `<`, `<=`, `<>`, `=` y comodines `*` / `?` en criterios de texto.
- `SUMIF` acepta rango de suma opcional; si falta, suma el rango evaluado.

## Lo que no se modela

- `SUMIFS`/`COUNTIFS`/`AVERAGEIF(S)`.
- Criterios con expresiones complejas o referencias al criterio distintas de las anteriores.
- Escapes `~` de comodines.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para COUNTIF/SUMIF (criterio numérico,
  comparación y comodines básicos).
- Comportamiento observado en: pruebas propias del motor; sin comparación directa con Excel en esta
  sesión.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsCountIfAndSumIf`.
