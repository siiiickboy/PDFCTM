# PDFCTM — Suite de oficina y PDF

Aplicación web instalable (PWA) para editar PDF, documentos, hojas de cálculo y presentaciones, y convertir entre formatos. Todo se procesa en el equipo del usuario: los archivos no se suben a ningún servidor. Funciona sin internet después de la primera visita.

© página creada por leonardo perez ruz · *see you space cowboy*

## Qué incluye

| Módulo | Qué hace |
|---|---|
| **Editor PDF** | Editar textos existentes, agregar cuadros de texto, tapar zonas, firmar (dibujo o foto), insertar imágenes, rotar / insertar / mover / eliminar / extraer páginas, unir PDF |
| **Documento** (tipo Word) | Estilos de párrafo, fuentes, tamaños, colores, resaltado, alineación, listas, sangrías, interlineado, tablas, imágenes, enlaces, firmas, saltos de página, buscar y reemplazar, tamaño Carta / A4 / Oficio |
| **Hoja de cálculo** (tipo Excel) | Varias hojas, barra de fórmulas, +400 funciones (acepta nombres en español: `=SUMA(A1;A5)`, `SI`, `BUSCARV`, `SUMAR.SI`…), formato de celdas, moneda, porcentaje, combinar celdas, ordenar, autosuma |
| **Presentación** (tipo PowerPoint) | Diseños de diapositiva, textos, formas, imágenes, tablas, temas de color, notas del orador, modo presentar a pantalla completa |
| **Convertir** | PDF ⇄ Word ⇄ Excel ⇄ PowerPoint, imágenes a PDF, PDF a imágenes, HTML, texto, CSV, unir PDF |

Cada editor guarda automáticamente el trabajo en el equipo (no aplica al editor PDF: ahí hay que descargar el resultado).

## Estructura

```
PDFCTM/
├── index.html              Estructura de la app
├── manifest.webmanifest    Datos para instalarla (nombre, íconos, orientación vertical)
├── sw.js                   Service worker: funcionamiento sin conexión
├── css/                    Estilos (app, cada editor y conversor)
├── js/
│   ├── core/               Núcleo: router, diálogos, íconos, arranque
│   ├── convert/            Lectores (importers), escritores (exporters) y pantalla de conversión
│   └── editors/            Editor PDF, firma, documento, hoja de cálculo y presentación
├── vendor/                 Librerías de código abierto (incluidas, sin CDN) y sus licencias
├── icons/                  Íconos de la app
└── windows/                Script opcional para poner el ícono de PDFCTM a los archivos en Windows
```

## Cómo probarla en tu PC

Por seguridad, los navegadores no permiten instalar la app ni usar el modo sin conexión si abres `index.html` con doble clic. Ábrela con un servidor local:

```bash
cd PDFCTM
python -m http.server 8080
# luego abre http://localhost:8080
```

(o con la extensión *Live Server* de VS Code).

## Publicarla e instalarla

1. Sube la carpeta a un hosting con **HTTPS**. Por ejemplo GitHub Pages: sube el contenido al repositorio, y en *Settings → Pages* elige la rama `main` y la carpeta raíz.
2. **En PC (Chrome o Edge):** abre la página y presiona el botón **"Instalar en este equipo"** (o el ícono de instalar en la barra de direcciones). Queda como programa en el menú de inicio, y en Windows puedes usar "Abrir con → PDFCTM" para PDF, Word, Excel y PowerPoint.
3. **En Android:** menú de Chrome → *Instalar aplicación*. Instalada, queda bloqueada en vertical.
4. **En iPhone/iPad:** Safari → Compartir → *Agregar a inicio*.

### Íconos de los archivos en Windows

Chrome y Edge registran PDFCTM para abrir los archivos, pero en Windows no les ponen ícono propio (por eso se ven en blanco). Para arreglarlo, en el PC donde la instalaste:

1. Elige PDFCTM como programa predeterminado (clic derecho en un PDF > Abrir con > Elegir otra aplicación > PDFCTM > Usar siempre). Repite con .docx, .xlsx, .pptx si quieres.
2. Abre la carpeta `windows/` y haz doble clic en **PONER-ICONOS.cmd**.
3. Si aún se ven en blanco, reinicia el PC.

Solo cambia la configuración de tu usuario (no pide permisos de administrador). Para deshacerlo: **QUITAR-ICONOS.cmd**. Si reinstalas la app, vuelve a ejecutarlo.

Cuando cambies archivos, sube el número de `VERSION` en `sw.js` para que los usuarios reciban la actualización.

## Orientación vertical

- Instalada en Android: la orientación queda bloqueada en vertical.
- En el navegador o en iPhone (que no permiten bloquearla): si el celular se pone de lado aparece el aviso "Gira tu celular".
- En PC y tablets no se aplica.
- El modo presentar sí permite horizontal.

## Límites (para ser honestos)

- **No es Microsoft Office.** Cubre lo que más se usa, pero no tiene, por ejemplo, gráficos en hojas de cálculo, animaciones o transiciones en presentaciones, control de cambios, comentarios ni encabezados/pies de página en documentos.
- **PDF a Word/Excel:** funciona bien con PDF de texto normal. Diseños con varias columnas o tablas sin líneas pueden requerir ajustes. Los PDF escaneados se convierten como imagen (no hay reconocimiento de texto / OCR).
- **Al abrir archivos de Office** se pierden detalles poco comunes (por ejemplo, WordArt, gráficos incrustados, fórmulas entre hojas, formato distinto dentro de un mismo cuadro de texto en PowerPoint).
- **Los formatos antiguos `.doc` y `.ppt`** (Office 97-2003) no se pueden leer; hay que guardarlos antes como `.docx` / `.pptx`. Los `.xls` sí se abren.
- **PDF desde Documento:** la opción "PDF (.pdf)" usa la fuente Roboto. Para un PDF idéntico a la pantalla, usa "Imprimir o guardar PDF exacto".

## Librerías usadas (código abierto)

pdf.js (Apache 2.0), pdf-lib (MIT), docx 9 (MIT), mammoth (BSD-2), ExcelJS (MIT), SheetJS CE (Apache 2.0), PptxGenJS (MIT), JSZip (MIT/GPLv3), Jspreadsheet CE 4 y jSuites (MIT), pdfmake (MIT), html-to-pdfmake (MIT), jsPDF (MIT). Licencias en `vendor/licenses/`.

Cambios hechos a `vendor/jspreadsheet.js` (permitidos por su licencia MIT):
1. Se quitó la descarga del logo desde internet, para que funcione sin conexión.
2. Los rangos (`A1:B3`) se entregan a las fórmulas como matrices, con lo que funcionan bien `SUMAR.SI`, `CONTAR.SI`, `BUSCARV`, `PROMEDIO.SI`, etc.
