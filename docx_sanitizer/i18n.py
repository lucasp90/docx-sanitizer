"""Spanish translations for the web UI, keyed by the English text shown on the page."""

ES = {
    # page
    "DOCX Sanitizer for InDesign": "DOCX Sanitizer para InDesign",
    "Trim, clean and sanitize Word files so they place cleanly in InDesign.":
        "Recorta, limpia y sanea archivos de Word para que se coloquen limpios en InDesign.",
    "Runs entirely in your browser: your files never leave your computer.":
        "Funciona por completo en tu navegador: tus archivos nunca salen de tu computadora.",
    "Files are processed in memory and not stored.": "Los archivos se procesan en memoria y no se guardan.",
    "Drop .docx files here": "Suelta aquí los archivos .docx",
    "or tap to choose": "o toca para elegirlos",
    "Multiple files are returned as a .zip": "Si son varios archivos, se descargan en un .zip",
    "max": "máx.",
    "Clean & download": "Limpiar y descargar",
    "Reset options to defaults": "Restablecer opciones predeterminadas",
    "Options": "Opciones",
    "Remove": "Quitar",
    "Nothing to clean — file was already tidy.": "Nada que limpiar: el archivo ya estaba ordenado.",
    "Loading the cleaning engine… (about 10 MB the first time, then cached)":
        "Cargando el motor de limpieza… (unos 10 MB la primera vez; después queda en caché)",
    "Could not load the cleaning engine: {error}. Check your internet connection and reload the page.":
        "No se pudo cargar el motor de limpieza: {error}. Revisa tu conexión a internet y recarga la página.",
    "Cleaning…": "Limpiando…",
    "Done — downloaded {name}": "Listo: se descargó {name}",
    "{name}: only .docx files are supported": "{name}: solo se admiten archivos .docx",
    # errors
    "Not a valid .docx file (expected a Word 2007+ document)":
        "No es un archivo .docx válido (se esperaba un documento de Word 2007 o posterior)",
    "Not a Word document: word/document.xml is missing": "No es un documento de Word: falta word/document.xml",
    "Upload at least one .docx file": "Sube al menos un archivo .docx",
    "only .docx files are supported (save .doc files as .docx first)":
        "solo se admiten archivos .docx (guarda primero los .doc como .docx)",
    # option groups
    "Word junk": "Basura de Word",
    "Formatting & styles": "Formato y estilos",
    "Whitespace": "Espacios",
    "Typography": "Tipografía",
    # options
    "Accept tracked changes": "Aceptar control de cambios",
    "Insertions are kept, deletions removed, revision marks dropped.":
        "Se mantiene el texto insertado; se quitan el texto eliminado y las marcas de revisión.",
    "Remove comments": "Eliminar comentarios",
    "Deletes comments and their anchors.": "Borra los comentarios y sus anclas.",
    "Remove hidden text": "Eliminar texto oculto",
    "Deletes runs formatted as hidden.": "Borra el texto con formato oculto.",
    "Flatten fields": "Convertir campos en texto",
    "Replaces fields (TOC, cross-refs, dates...) with their current text.":
        "Reemplaza los campos (índices, referencias cruzadas, fechas…) por su texto actual.",
    "Flatten hyperlinks": "Quitar hipervínculos",
    "Keeps link text, drops the link.": "Conserva el texto y quita el enlace.",
    "Remove bookmarks": "Eliminar marcadores",
    "Flatten content controls": "Quitar controles de contenido",
    "Removes content-control, smart-tag and custom-XML wrappers, keeping their text.":
        "Quita los controles de contenido, etiquetas inteligentes y XML personalizado, conservando su texto.",
    "Remove images and text boxes": "Eliminar imágenes y cuadros de texto",
    "Useful when you place images separately in InDesign.": "Útil si colocas las imágenes por separado en InDesign.",
    "Remove page and column breaks": "Eliminar saltos de página y de columna",
    "Strip revision IDs (rsid)": "Quitar identificadores de revisión (rsid)",
    "Invisible editing-session IDs that fragment text into many runs.":
        "Identificadores invisibles de sesiones de edición que fragmentan el texto en muchos tramos.",
    "Strip local formatting": "Quitar formato local",
    "Removes fonts, sizes, colors, highlights, spacing, indents and alignment applied by hand. "
    "Bold, italic, underline, strike, small caps, super/subscript are kept.":
        "Elimina fuentes, tamaños, colores, resaltados, espaciados, sangrías y alineaciones aplicados a mano. "
        "Se conservan negrita, cursiva, subrayado, tachado, versalitas, superíndice y subíndice.",
    "Convert bold/italic/etc. to character styles": "Convertir negrita, cursiva, etc. en estilos de carácter",
    "Creates character styles like 'Bold', 'Italic', 'Bold Italic', 'Superscript' that map cleanly to InDesign "
    "character styles.":
        "Crea estilos de carácter como 'Bold', 'Italic', 'Bold Italic' o 'Superscript' que se asignan fácilmente "
        "a estilos de carácter de InDesign.",
    "Normalize paragraph styles": "Normalizar estilos de párrafo",
    "Maps Word's many built-in styles to a small set: Normal, Title, Subtitle, Heading 1-9, Quote, list styles "
    "(List Bullet, List Number...), Caption, Footnote/Endnote Text, TOC.":
        "Reduce los muchos estilos integrados de Word a un conjunto pequeño: Normal, Title, Subtitle, Heading 1-9, "
        "Quote, estilos de lista (List Bullet, List Number…), Caption, Footnote/Endnote Text, TOC.",
    "Keep custom styles": "Conservar estilos personalizados",
    "Styles you created yourself are left untouched by normalization.":
        "La normalización no toca los estilos que creaste tú.",
    "Delete unused styles": "Borrar estilos sin usar",
    "So InDesign does not import dozens of unused Word styles.":
        "Para que InDesign no importe decenas de estilos de Word que no se usan.",
    "Remove empty paragraphs": "Eliminar párrafos vacíos",
    "Removes the extra returns used as spacing.": "Quita los retornos de más usados como espaciado.",
    "Collapse multiple spaces": "Unificar espacios múltiples",
    "Also trims spaces at the start/end of paragraphs.":
        "También quita los espacios al principio y al final de los párrafos.",
    "Fix space before punctuation": "Corregir espacios antes de la puntuación",
    "'word ,' becomes 'word,'; '( text )' becomes '(text)'; '¿ text' becomes '¿text'.":
        "'palabra ,' pasa a 'palabra,'; '( texto )' pasa a '(texto)'; '¿ texto' pasa a '¿texto'.",
    "Remove tabs at paragraph start": "Quitar tabulaciones al inicio del párrafo",
    "Manual first-line indents; use a paragraph style indent in InDesign instead.":
        "Sangrías de primera línea hechas a mano; en InDesign usa la sangría del estilo de párrafo.",
    "Convert all other tabs to spaces": "Convertir las demás tabulaciones en espacios",
    "Manual line breaks (Shift+Enter)": "Saltos de línea manuales (Mayús+Intro)",
    "Remove at start/end and duplicates": "Quitar al inicio/final y duplicados",
    "Convert all to spaces": "Convertir todos en espacios",
    "Keep": "Conservar",
    "Quotes": "Comillas",
    "Curly “ ” ‘ ’": "Inglesas curvas “ ” ‘ ’",
    "Angular « » (Spanish/French)": "Angulares « » (español/francés)",
    "Leave as is": "Dejar como está",
    "Spaced hyphen ' - '": "Guion entre espacios ' - '",
    "En dash ' – '": "Semirraya ' – '",
    "Em dash ' — '": "Raya ' — '",
    "'--' to em dash '—'": "'--' a raya '—'",
    "'...' to ellipsis '…'": "'...' a puntos suspensivos '…'",
    "Non-breaking space in '50 %' / '20 €'": "Espacio de no separación en '50 %' / '20 €'",
    "Remove soft hyphens and zero-width characters": "Quitar guiones opcionales y caracteres de ancho cero",
    "Let InDesign handle hyphenation.": "Deja que InDesign se encargue de la división de palabras.",
    # report
    "bookmarks removed": "marcadores eliminados",
    "comment parts removed": "partes de comentarios eliminadas",
    "comments removed": "comentarios eliminados",
    "content controls/smart tags flattened": "controles de contenido/etiquetas inteligentes quitados",
    "empty paragraphs removed": "párrafos vacíos eliminados",
    "fields flattened": "campos convertidos en texto",
    "hidden text runs removed": "fragmentos de texto oculto eliminados",
    "hyperlinks flattened": "hipervínculos quitados",
    "images/text boxes removed": "imágenes/cuadros de texto eliminados",
    "leading tabs removed": "tabulaciones iniciales eliminadas",
    "line breaks converted to spaces": "saltos de línea convertidos en espacios",
    "page/column breaks removed": "saltos de página/columna eliminados",
    "paragraph styles normalized": "estilos de párrafo normalizados",
    "paragraphs with local formatting cleaned": "párrafos con formato local limpiados",
    "quotes fixed": "comillas corregidas",
    "runs with local formatting cleaned": "fragmentos con formato local limpiados",
    "soft hyphens removed": "guiones opcionales eliminados",
    "stray line breaks removed": "saltos de línea sobrantes eliminados",
    "tabs converted to spaces": "tabulaciones convertidas en espacios",
    "text runs merged": "fragmentos de texto unidos",
    "tracked changes accepted": "cambios aceptados",
    "unused styles deleted": "estilos sin usar eliminados",
    "character style '{name}' applied": "estilo de carácter '{name}' aplicado",
    "double hyphens to em dash": "guiones dobles convertidos en raya",
    "ellipses fixed": "puntos suspensivos corregidos",
    "invisible characters removed": "caracteres invisibles eliminados",
    "leading/trailing spaces trimmed": "espacios al inicio/final eliminados",
    "multiple spaces collapsed": "espacios múltiples unificados",
    "non-breaking spaces before units": "espacios de no separación antes de unidades",
    "spaced hyphens to dash": "guiones entre espacios convertidos en raya",
    "spaces after opening punctuation removed": "espacios tras signos de apertura eliminados",
    "spaces before punctuation removed": "espacios antes de la puntuación eliminados",
}
