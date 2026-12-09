# Completar documentos PDF

**Usala online:** https://alejoaseijas.github.io/completar-documentos-pdf/

Completá un PDF modelo con los datos de un Excel o un TXT y obtené un documento por cada fila. Sirve para cualquier documento con datos que cambian: certificados, diplomas, constancias, invitaciones, credenciales, etc.

Funciona en **Windows, macOS y Linux** sin instalar nada: no usa npm ni node_modules ni servidor. Las librerías ya vienen en `lib/` y todo se procesa en el navegador, en tu computadora. Ningún archivo se sube a internet.

## Cómo usarla

1. Entrá al link de arriba, o descargá el repo y abrí `index.html` con doble click (Chrome, Edge, Firefox o Safari).
2. **Modelo:** cargá el PDF que querés completar.
3. **Datos:** cargá un `.xlsx`, `.xls`, `.csv` o `.txt`.
   - Excel/CSV: la primera fila son los encabezados y cada columna puede ser una etiqueta.
   - Si el Excel tiene varias hojas, aparece la lista **Hojas a usar** con la cantidad de registros de cada una. Podés tildar una o varias; si tildás varias, se juntan todos sus registros.
   - TXT: un valor por línea (la columna se llama `Nombre`). Si la primera línea tiene tabs o `;`, se toma como encabezados de columnas.
4. Tocá **+** en cada columna para ubicar su etiqueta sobre el documento.
   - Arrastrala con el mouse. Las flechas del teclado la mueven 1 pt, y con Shift 10 pt. Supr la borra.
   - Podés ajustar fuente, tamaño, color y alineación. El **ancho máximo** achica la letra si el texto no entra, lo que sirve para nombres largos.
   - El punto azul es el ancla: con alineación centrada, el texto crece hacia los dos lados desde ahí.
5. Recorré los registros con **Vista previa ◀ ▶** para controlar cómo queda cada uno.
6. **Crear documentos:**
   - **PDF único:** un solo PDF con un documento por hoja, para imprimir.
   - **ZIP individual:** un PDF por fila. El nombre del archivo sale de la columna que elijas, con un prefijo opcional (por ejemplo `Certificado - `). Si hay nombres repetidos, se numeran.

## Notas

- Se usan las fuentes estándar de PDF (Helvetica, Times y Courier). Soportan tildes, ñ y ü. Si aparece un carácter que no existe en esas fuentes, se reemplaza y se muestra un aviso.
- Si el modelo tiene varias páginas, cada documento las repite todas, y cada etiqueta va en la página donde la ubicaste.
- El modelo se copia como contenido fijo, así que se pierden los links y los campos de formulario que tuviera el PDF original.
- Si creás ambos archivos a la vez, el navegador puede preguntar si permitís descargas múltiples.
- En `ejemplos/` hay un modelo (un diploma), un Excel con dos hojas y un TXT para probar.

## Estructura

```
index.html   interfaz
styles.css   estilos
app.js       lógica (visor, etiquetas, lectura de datos, creación de PDFs)
lib/         pdf.js 3.11 (visor), pdf-lib 1.17 (escritura de PDF), SheetJS 0.18 (Excel), JSZip 3.10
ejemplos/    archivos de prueba
```
