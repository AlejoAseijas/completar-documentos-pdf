# Generador de Diplomas PDF

**Usala online:** https://alejoaseijas.github.io/generador-diplomas-pdf/

Herramienta local para completar un PDF modelo (por ejemplo un diploma) con los datos de un Excel o un TXT. Genera un diploma por registro.

Funciona en **Windows, macOS y Linux** sin instalar nada: no usa npm ni node_modules ni servidor. Las librerías ya vienen en `lib/` y todo se procesa en el navegador, en tu computadora.

## Cómo usarla

1. Entrá al link de arriba, o descargá el repo y abrí `index.html` con doble click (Chrome, Edge, Firefox o Safari).
2. **Modelo:** cargá el PDF del diploma.
3. **Datos:** cargá un `.xlsx`, `.xls`, `.csv` o `.txt`.
   - Excel/CSV: la primera fila son los encabezados y cada columna puede ser una etiqueta.
   - Si el Excel tiene varias hojas, aparece la lista **Hojas a usar** con la cantidad de registros de cada una. Podés tildar una o varias; si tildás varias, se juntan todos sus registros.
   - TXT: un nombre por línea (la columna se llama `Nombre`). Si la primera línea tiene tabs o `;`, se toma como encabezados de columnas.
4. Tocá **+** en cada columna para poner su etiqueta en el diploma.
   - Arrastrala con el mouse. Las flechas del teclado la mueven 1 pt, y con Shift 10 pt. Supr la borra.
   - Podés ajustar fuente, tamaño, color y alineación. El ancho máximo achica la letra si el texto no entra, lo que sirve para nombres largos.
   - El punto azul es el ancla: con alineación centrada, el texto crece hacia los dos lados desde ahí.
5. Recorré los registros con **Vista previa ◀ ▶** para controlar cómo queda cada uno.
6. **Generar:**
   - **PDF único:** un solo PDF con un diploma por hoja, para imprimir.
   - **ZIP individual:** un PDF por persona. El nombre del archivo sale de la columna elegida más el prefijo. Si hay nombres repetidos, se numeran.

## Notas

- Se usan las fuentes estándar de PDF (Helvetica, Times y Courier). Soportan tildes, ñ y ü. Si aparece un carácter que no existe en esas fuentes, se reemplaza y se muestra un aviso.
- Si el modelo tiene varias páginas, cada diploma repite todas, y cada etiqueta va en la página donde la ubicaste.
- El modelo se copia como contenido fijo, así que se pierden los links y los campos de formulario que tuviera el PDF original.
- Si generás ambos archivos a la vez, el navegador puede preguntar si permitís descargas múltiples.
- En `ejemplos/` hay un modelo, un Excel y un TXT para probar.

## Estructura

```
index.html   interfaz
styles.css   estilos
app.js       lógica (visor, etiquetas, lectura de datos, generación)
lib/         pdf.js 3.11 (visor), pdf-lib 1.17 (generación), SheetJS 0.18 (Excel), JSZip 3.10
ejemplos/    archivos de prueba
```
