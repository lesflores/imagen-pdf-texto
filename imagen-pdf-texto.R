# =========================================================
# Convertir PDF (imagen) a texto y guardar en Word
# =========================================================
# Profesora: Lesly Flores (@lesssflo)
# Objetivo: Extrae texto de un PDF con Tesseract (en español)
#           y guarda el resultado en un archivo .docx
# =========================================================

library(tesseract) # Paquete
# Descargar modelo en español
tesseract_download("spa")
ocr_es <- tesseract("spa")

# (1) Extraer texto del PDF
texto  <- ocr("pdf_imagen.pdf", engine = ocr_es)

# (2) Unir todas las páginas con separador
texto <- paste(texto, collapse = "\n\n---\n\n")

# (3) Exportar a Word
library(officer)

doc <- read_docx()
doc <- body_add_par(doc, value = texto, style = "Normal")
print(doc, target = "nuevo_texto.docx")