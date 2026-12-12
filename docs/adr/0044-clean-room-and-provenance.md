# ADR 0044 — Reimplementación limpia y procedencia

- Estado: Aceptado
- Fecha: 2026-12-12
- Fase: 8, incremento 8.0

## Contexto

La hoja de ruta se amplía para cubrir capacidades que hoy no existen y que Spire sí ofrece: edición
de bloques, estilos, campos, protección, cifrado, firmas, tablas dinámicas, formato condicional,
cálculo completo, PDF propio y maquetación.

El `AGENT.md` ya prohíbe copiar código y hacer ingeniería inversa, pero no define **qué fuentes son
admisibles**, **cómo se demuestra la independencia** de un módulo ni **qué se hace con las
dependencias y las fuentes tipográficas**. Sin ese contrato, un incremento puede ser técnicamente
correcto y estar contaminado.

La funcionalidad no es el problema: los formatos que se implementan son estándares públicos
(ECMA-376, ISO 32000, OpenFormula) y el comportamiento se puede observar sin leer el código de
nadie. El riesgo está en el **cómo**: copiar código, documentación o API; descompilar; o usar una
edición gratuita como base de un producto competidor.

## Decisión

### 1. Fuentes admitidas

Toda especificación nueva se apoya en fuentes públicas y citables:

- **Word/Excel:** ECMA-376 (Office Open XML, partes 1–5) y las notas de implementación de Microsoft.
- **PDF:** ISO 32000-1 / PDF Reference y, para firma, ETSI EN 319 142 (PAdES).
- **Fórmulas:** OpenFormula (ODF 1.3, parte 4) y la documentación pública de funciones de Microsoft.
- **Criptografía y contenedores:** FIPS 197 (AES), RFC 8018 (PBKDF2), W3C XML Signature, RFC 1950/1951
  (ZIP) y las cláusulas de cifrado *agile* de ECMA-376 parte 4.
- **Comportamiento:** observación de entrada y salida en Excel, LibreOffice u otro motor independiente.

La lista no es cerrada: se puede ampliar con otro estándar público, dejándolo escrito en el ADR del
incremento.

### 2. Prácticas prohibidas

- Descompilar, desensamblar o depurar los binarios de Spire, o leer su código fuente si estuviera
  disponible.
- Copiar textos de su documentación, ejemplos, mensajes de error o nombres de sus archivos de
  muestra.
- Replicar su API pública: mismos *namespaces*, nombres de clases, métodos, parámetros o estructura
  interna. Los conceptos genéricos (`Document`, `Paragraph`, `Cell`) no son de nadie, pero la
  interfaz concreta se diseña desde el modelo de OfficeEngine.
- Usar la edición gratuita de Spire como base del producto o como dependencia de desarrollo.
- Incluir binarios, instaladores o *fixtures* generados con Spire en el repositorio o en los paquetes.

### 3. Evidencia de independencia

Cada incremento que añada una capacidad nueva deja constancia de su procedencia en su ADR o informe,
con esta plantilla:

```text
## Procedencia (ADR 0044)
- Estándar y cláusula:
- Comportamiento observado en: (Excel / LibreOffice / ninguno)
- ¿Se consultó código, documentación o API de Spire? No
- ¿Se copiaron nombres o firmas de su API? No
- Dependencias nuevas y licencia:
- Fixtures: propios / generados por OfficeEngine o LibreOffice / estándar público
```

La plantilla no es burocracia decorativa: es la prueba de creación independiente si alguna vez hay
que defenderla. Se revisa al aceptar el incremento, no al final del proyecto.

### 4. Pruebas diferenciales

El contraste se hace contra **Excel, LibreOffice u otro motor independiente**, como ya ocurre con
`FormulaDifferentialTests` y la conversión heredada. Spire **no** se usa como dependencia de pruebas
ni de ejecución. Si en el futuro se quiere comparar con él, exige licencia comercial, comprobación de
su EULA y un ADR propio; nunca se convierte en una dependencia del producto.

### 5. Dependencias y fuentes tipográficas

- Solo se aceptan licencias permisivas para lo que se distribuye: **MIT, Apache-2.0 o BSD**. Nada de
  GPL/AGPL en el producto.
- Las licencias de copyleft débil (MPL-2.0) se admiten únicamente para **procesos externos** que el
  usuario instala, como LibreOffice; no se enlazan ni se redistribuyen con la biblioteca.
- Toda dependencia nueva se documenta en `docs/risks-and-dependencies.md` con versión, licencia,
  mantenimiento y consecuencia de distribución, según la regla 9 de `AGENT.md`.
- **Fuentes:** en ejecución se usan las del sistema. Solo se incrustan o distribuyen fuentes con
  licencia OFL/Apache o equivalente; nunca las fuentes propietarias de Microsoft.
- Los *fixtures* se generan con OfficeEngine, con LibreOffice o proceden de un conjunto público con
  licencia compatible.

### 6. Marca y comunicación

- "Spire" no aparece en el nombre, el paquete ni la promoción de OfficeEngine.
- Una comparación nominativa ("alternativa a…", "cubre estas tareas que Spire también ofrece") es
  admisible si no sugiere respaldo, patrocinio ni compatibilidad total.
- La matriz de compatibilidad sigue siendo la única afirmación de alcance: nada sube de estado sin
  implementación y prueba.

### 7. Puerta legal antes de publicar

Antes de comercializar o publicar en NuGet:

1. Revisión de patentes de las técnicas implementadas (búsqueda de patentes de E-iceblue y de
   terceros en PDF, cifrado y firmas).
2. Auditoría de licencias de todas las dependencias y fuentes distribuidas.
3. Revisión del texto de marca y de las comparaciones públicas.

Esto **no bloquea el desarrollo**: bloquea la publicación comercial. La licencia MIT del proyecto
no cambia por este ADR.

## Consecuencias

- Cada módulo nuevo cuesta un poco más: hay que citar la fuente y dejar el registro de procedencia.
- Se renuncia a la vía rápida de "mirar cómo lo hace Spire"; a cambio, el diseño no queda atado a su
  API y el producto puede defenderse como implementación independiente.
- Las dependencias quedan acotadas a licencias permisivas, lo que reduce el riesgo de distribución.
- El motor de maquetación (bloque XL) hereda una obligación extra: política de fuentes y pruebas
  visuales propias.

## Verificación

- El incremento 8.1 y todos los siguientes aplican la plantilla de procedencia.
- `docs/risks-and-dependencies.md` mantiene el inventario actualizado de dependencias candidatas y
  adoptadas.
- No hay prueba automatizada de esta regla: es una revisión de proceso en cada ADR, igual que la
  matriz de compatibilidad.

## Lo que este ADR no decide

- No es asesoría legal: la revisión de patentes y la auditoría de licencias son un paso aparte.
- No fija la licencia final del proyecto (la propuesta sigue siendo MIT).
- No elige todavía las dependencias concretas de PDF, firmas o maquetación; solo su criterio de
  admisión.
