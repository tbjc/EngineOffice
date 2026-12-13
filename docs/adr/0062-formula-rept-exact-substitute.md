# ADR 0062 — Funciones REPT, EXACT y SUBSTITUTE

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.18 (cálculo)

## Contexto

Faltaban funciones de texto simples y frecuentes.

## Decisión

- Se añaden `REPT`, `EXACT`, `SUBSTITUTE` (alias `REPETIR`, `IGUAL`, `SUSTITUIR`).
- `SUBSTITUTE` reemplaza todas las ocurrencias o una instancia 1-based.
- `EXACT` compara con distinción de mayúsculas.

## Lo que no se modela

- Comodines ni opciones de localización.
- Límite de longitud máximo específico de Excel más allá de la memoria disponible.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para REPT/EXACT/SUBSTITUTE.
- Comportamiento observado en: pruebas propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsReptExactAndSubstitute`.
