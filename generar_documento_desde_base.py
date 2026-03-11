from docx import Document # pyright: ignore[reportMissingImports]
import shutil
import os

DOCUMENTO_BASE = "modificable.docx"
DOCUMENTO_SALIDA = "documento_generado.docx"

# Validar que el documento base existe
if not os.path.exists(DOCUMENTO_BASE):
    raise FileNotFoundError(f"No existe el archivo base: {DOCUMENTO_BASE}")

# Copiar el documento base (NO se modifica el original)
shutil.copy(DOCUMENTO_BASE, DOCUMENTO_SALIDA)

# Abrir la copia
doc = Document(DOCUMENTO_SALIDA)

# Modificar SOLO el cuerpo del documento
for paragraph in doc.paragraphs:
    texto = paragraph.text.strip()

    if texto.startswith("Dirección:"):
        paragraph.text = "Dirección: Calle 50 #10-20"

    elif texto.startswith("Teléfono:"):
        paragraph.text = "Teléfono: 300 123 4567"

# Guardar el documento final
doc.save(DOCUMENTO_SALIDA)

print("✔ Documento generado a partir de 'modificable.docx'")
print("✔ Encabezado intacto, cuerpo modificado")
