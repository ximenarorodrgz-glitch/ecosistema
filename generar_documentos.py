import sys
import os
from datetime import datetime
import pandas as pd # pyright: ignore[reportMissingModuleSource]
from docx import Document # pyright: ignore[reportMissingImports]


def main():
    # =============================
    # VALIDAR ARGUMENTO
    # =============================
    if len(sys.argv) < 2:
        raise ValueError("Debes pasar el número de proyecto")

    numero_proyecto = sys.argv[1]

    # =============================
    # CONFIGURACIÓN
    # =============================
    base_path = f"salida/Proyecto_{numero_proyecto}"
    os.makedirs(base_path, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    titulo = f"Proyecto_{numero_proyecto}_{timestamp}"

    # =============================
    # EXCEL (pandas USADO)
    # =============================
    df = pd.DataFrame({
        "Proyecto": [numero_proyecto],
        "Título": [titulo],
        "Estado": ["Generado correctamente"],
        "Fecha": [datetime.now()]
    })

    ruta_excel = os.path.join(base_path, f"{titulo}.xlsx")
    df.to_excel(ruta_excel, index=False)

    # =============================
    # WORD (Document USADO)
    # =============================
    doc = Document()
    doc.add_heading(titulo, level=1)
    doc.add_paragraph(f"Número de proyecto: {numero_proyecto}")
    doc.add_paragraph("Documento generado automáticamente.")
    doc.add_paragraph(f"Fecha: {datetime.now()}")

    ruta_word = os.path.join(base_path, f"{titulo}.docx")
    doc.save(ruta_word)

    # =============================
    # RESULTADO
    # =============================
    print("✔ Proceso finalizado correctamente")
    print("Excel:", ruta_excel)
    print("Word :", ruta_word)


if __name__ == "__main__":
    main()
