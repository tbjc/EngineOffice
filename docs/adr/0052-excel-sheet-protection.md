# ADR 0052 — Protección de hoja y estado de protección del libro

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.7 (bloque M: seguridad)

## Contexto

OfficeEngine no exponía protección de hojas ni de libro. La matriz marcaba la protección de hoja y
libro como no iniciada. Un incremento pequeño y observable es leer el estado de protección y
permitir proteger/desproteger una hoja con el verificador heredado de SpreadsheetML.

## Decisión

### 1. Hoja

- `Worksheet.IsProtected` informa si la hoja tiene `sheetProtection` activo.
- `Worksheet.Protect(password)` activa la protección. Si hay contraseña, guarda el verificador
  heredado de 16 bits (`password`), no la contraseña.
- `Worksheet.Unprotect(password)` quita la protección cuando la contraseña coincide. Si la hoja no
  está protegida, no hace nada.
- Una contraseña incorrecta (o ausente cuando la hoja la tiene) lanza `InvalidOperationException` y
  no modifica la hoja.
- Si la hoja usa la protección moderna (`algorithmName`/`hashValue`/`saltValue`/`spinCount`), esta
  versión no la crea ni la quita: `Protect` y `Unprotect` lanzan `InvalidOperationException` y el
  XML queda intacto.

### 2. Libro

- `ExcelWorkbook.IsProtected` informa si el libro tiene `workbookProtection` con estructura o
  ventanas bloqueadas.
- Esta versión no crea ni quita la protección del libro; solo la lee y la preserva al guardar.

### 3. Algoritmo

- Se usa el verificador heredado descrito por ECMA-376 parte 4, sección 3.2.29: rotación de 15 bits
  sobre 16, XOR de los caracteres en orden inverso, longitud y mezcla con `0xCE4B`.
- Es un hash de 16 bits, no cifrado: muchos valores colisionan. La API y la documentación lo dicen
  de forma explícita.

## Lo que no se modela

- No hay cifrado de documento ni contraseña de apertura.
- No se soporta crear ni verificar la protección moderna (SHA-512 con sal y repeticiones).
- No se exponen los permisos finos de la protección (qué acciones permite); al proteger una hoja sin
  protección previa se usa el valor por defecto del elemento.
- No se modifica la protección del libro.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: ECMA-376 parte 4, sección 3.2.29 (workbookProtection/sheetProtection,
  atributo password y algoritmo de hash heredado). El valor esperado para "abc" es 0xCC1A.
- Comportamiento observado en: LibreOffice 26.8.1.1 reportó `isProtected() == True` al abrir un
  libro protegido por OfficeEngine; no se verificó la aceptación de contraseña por UNO en esta
  sesión (la llamada de prueba fue incorrecta).
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna.
- Fixtures: propios; los libros se crean con OfficeEngine o con el SDK de Open XML para el caso de
  protección moderna y para `workbookProtection`.
```

## Consecuencias

- La protección de hoja se puede crear, leer y quitar con una API pequeña.
- La contraseña incorrecta no altera la hoja.
- El libro protegido por estructura/ventanas ya no es un estado invisible: se reporta.
- Los archivos con protección moderna no se corrompen ni se "desprotegen" por error.

## Verificación

- `ExcelProtectionTests.Protect_WithAPassword_WritesTheLegacyVerifier`: hash `CC1A` para `abc`,
  round-trip y validación con el SDK.
- `ExcelProtectionTests.Protect_WithoutAPassword_WritesNoVerifier`: protección sin `password`.
- `ExcelProtectionTests.Unprotect_WithTheRightPassword_RemovesTheProtection`.
- `ExcelProtectionTests.Unprotect_WithTheWrongPassword_ThrowsAndKeepsTheProtection`.
- `ExcelProtectionTests.Unprotect_WithoutAPassword_OnAProtectedSheet_Throws`.
- `ExcelProtectionTests.Protect_Again_ReplacesThePassword`.
- `ExcelProtectionTests.Copy_KeepsTheProtectionIndependentFromTheSource`.
- `ExcelProtectionTests.Workbook_IsProtected_ReadsTheWorkbookProtection`.
- `ExcelProtectionTests.Protect_AndUnprotect_RejectModernPasswordProtectionWithoutChangingIt`.
