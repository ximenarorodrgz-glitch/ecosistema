from docx2pdf import convert
import os

word_file = "documento word a pdf.docx"
pdf_file = "salida/documento_word_a_pdf.pdf"

if not os.path.exists(word_file):
    raise FileNotFoundError("No se encuentra el archivo Word")

os.makedirs("salida", exist_ok=True)

convert(word_file, pdf_file)

print("✔ Conversión exitosa")
print("PDF creado en:", pdf_file)
