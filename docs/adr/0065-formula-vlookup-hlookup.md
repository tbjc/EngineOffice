# ADR 0065 — Funciones VLOOKUP y HLOOKUP

- Estado: Aceptado
- Fecha: 2026-12-13
- Fase: 8, incremento 8.21 (cálculo)

## Contexto

Faltaban búsquedas clásicas por tabla (vertical/horizontal).

## Decisión

- Se añaden `VLOOKUP` y `HLOOKUP` (alias `BUSCARV`, `BUSCARH`).
- `range_lookup` por defecto es aproximado (`TRUE`); `FALSE` exige coincidencia exacta.
- La búsqueda aproximada asume orden ascendente y devuelve la última coincidencia <= buscado.

## Lo que no se modela

- `XLOOKUP`.
- Comodines en coincidencia exacta de VLOOKUP/HLOOKUP.
- Búsqueda binaria optimizada (recorrido lineal).

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: semántica observable de Excel para VLOOKUP/HLOOKUP.
- Comportamiento observado en: pruebas propias del motor.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios.
```

## Verificación

- `ExcelFormulaTests.EvaluateFormula_SupportsVLookupAndHLookup`.
