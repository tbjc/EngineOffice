# ADR 0053 — Contraseña del PDF generado

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.8 (bloque M: PDF y seguridad)

## Contexto

El contrato de PDF ya permitía exportar un rango de páginas. La matriz seguía marcando el cifrado
del PDF como no iniciado. El motor externo puede producir un PDF cifrado; faltaba exponerlo en
`PdfConversionOptions` con validación y una prueba observable.

## Decisión

### 1. API

- `PdfConversionOptions.PdfPassword` es un `string?`; `null` deja el PDF sin cifrar.
- Una cadena vacía se rechaza con `ArgumentOutOfRangeException` en `Validate()`.
- Cualquier otra cadena no vacía se acepta y se pasa al motor.

### 2. Adaptador

- Cuando hay contraseña, el filtro de exportación incluye `EncryptFile=true` y
  `DocumentOpenPassword`.
- El valor se escapa como cadena JSON antes de incluirlo en el filtro.
- El rango de páginas y la contraseña pueden combinarse en el mismo filtro.

### 3. Seguridad

- La contraseña viaja como argumento del proceso de LibreOffice durante la conversión. En la misma
  máquina puede ser visible para otros procesos mientras dura la conversión. La API lo documenta.

## Lo que no se modela

- No hay contraseña de permisos distinta ni permisos finos del PDF.
- No se cifra el documento de origen; solo el PDF producido.
- No se verifica la contraseña abriendo el PDF con un lector; la prueba observa el marcador
  `/Encrypt` del PDF generado.

## Procedencia (ADR 0044)

```text
## Procedencia (ADR 0044)
- Estándar y cláusula: PDF (ISO 32000) usa /Encrypt para indicar cifrado; la opción de exportación
  es del motor externo LibreOffice (filtro pdf:writer_pdf_Export), usada por línea de comandos.
- Comportamiento observado en: LibreOffice 26.8.1.1 produjo un PDF con /Encrypt y sin el texto en
  claro cuando se pasó EncryptFile + DocumentOpenPassword.
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia: ninguna; LibreOffice es MPL-2.0 y se ejecuta como proceso externo.
- Fixtures: propios; el DOCX se genera con OfficeEngine y el PDF se inspecciona como bytes.
```

## Consecuencias

- Se puede generar un PDF protegido con contraseña desde la misma API.
- El coste es visible: la contraseña pasa por argumentos de proceso.
- La matriz puede marcar el cifrado del PDF como probado, pero el cifrado del documento de origen
  sigue sin iniciar.

## Verificación

- `PdfContractTests.Options_WithAnEmptyPdfPassword_RejectIt` / `WithAPdfPassword_AcceptIt`.
- `LibreOfficePdfConverterTests.Convert_WithAPdfPassword_ProducesAnEncryptedPdf`: el PDF empieza por
  `%PDF-` y contiene `/Encrypt`.
