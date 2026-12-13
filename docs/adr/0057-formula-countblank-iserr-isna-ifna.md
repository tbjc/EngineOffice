# ADR 0057 — Funciones COUNTBLANK, ISERR, ISNA e IFNA

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.13 (cálculo)

## Contexto

El motor de fórmulas ya soportaba 32 funciones. Faltaban variantes comunes para tratar errores y
contar celdas vacías.

## Decisión

- Se añaden `COUNTBLANK`, `ISERR`, `ISNA` e `IFNA` (con alias en español `CONTAR.BLANCO`, `ESERR`,
  `ESNOD`, `SI.ND`).
- `ISERR`/`ISNA` reciben errores como argumento (`acceptsErrors: true`).
- `IFNA` se evalúa de forma perezosa como `IF`/`IFERROR`: solo usa la alternativa cuando el primer
  argumento es `#N/A`.

## Lo que no se modela

- No se añaden otras funciones ni semántica de comodines/criterios.
- El separador de argumentos del motor sigue siendo coma.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de las funciones Excel (COUNTBLANK cuenta celdas vacías;
  ISERR excluye #N/A; ISNA detecta #N/A; IFNA solo captura #N/A).
- Comportamiento observado en: semántica documentada públicamente por Excel; verificada con pruebas
  propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsCountBlankIsErrIsNaAndIfNa`.
