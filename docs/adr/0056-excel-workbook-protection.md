# ADR 0056 — Protección de estructura/ventanas del libro

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.12 (bloque M: seguridad)

## Contexto

El 8.7 añadió protección de hoja y lectura de la protección del libro. Faltaba poder crear y quitar
la protección de estructura/ventanas del libro con la misma API simple.

## Decisión

- `ExcelWorkbook.Protect(password, lockStructure, lockWindows)` escribe `workbookProtection` con el
  verificador heredado de 16 bits (el mismo de hoja).
- `ExcelWorkbook.Unprotect(password)` quita la protección si la contraseña coincide.
- Se rechaza si ambas banderas son falsas, si la contraseña no coincide o si el libro usa protección
  moderna (`workbookAlgorithmName/hash/salt/spinCount`).
- No se cifra el libro; solo se marca la protección de estructura/ventanas.

## Lo que no se modela

- Cifrado de documento.
- Protección moderna.
- Permisos finos más allá de `lockStructure` y `lockWindows`.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: ECMA-376 parte 4, sección 3.2.29 (workbookProtection, workbookPassword,
  lockStructure, lockWindows). Mismo hash heredado que sheetProtection.
- Comportamiento observado en: ninguno adicional; se reutiliza el hash verificado en 8.7 (abc ->
  0xCC1A).
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios; libros creados con OfficeEngine y con el SDK de Open XML para el caso moderno.
```

## Verificación

- `ExcelProtectionTests.Workbook_Protect_WithPassword_WritesTheLegacyVerifier`.
- `ExcelProtectionTests.Workbook_Unprotect_WithTheRightPassword_RemovesIt`.
- `ExcelProtectionTests.Workbook_Unprotect_WithWrongPassword_ThrowsAndKeepsIt`.
- `ExcelProtectionTests.Workbook_Unprotect_WhenNotProtected_DoesNothing`.
- `ExcelProtectionTests.Workbook_Protect_WithoutLocks_Throws`.
- `ExcelProtectionTests.Workbook_Protect_RejectsModernProtectionWithoutChangingIt`.
