import os
from datetime import datetime

import pandas as pd
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# Rutas absolutas seguras (trabaja desde la carpeta del script)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CSV_PATH = os.path.join(BASE_DIR, "datosdealumnos.CSV")
TEMPLATE_PATH = os.path.join(BASE_DIR, "Plantilla de carta para el proyecto.docx")
OUTPUT_DIR = os.path.join(BASE_DIR, "salida_cartas")

os.makedirs(OUTPUT_DIR, exist_ok=True)

# Leer CSV
if not os.path.exists(CSV_PATH):
    raise FileNotFoundError(f"No se encontró el CSV en {CSV_PATH}")

df = pd.read_csv(CSV_PATH)

# Validar columnas requeridas
required_cols = ["nombre", "matematicas", "espanol", "programacion", "base_datos", "ingles"]
if not all(col in df.columns for col in required_cols):
    raise ValueError(f"El CSV debe contener las columnas: {required_cols}")

# Calcular promedio
df["promedio"] = df[["matematicas", "espanol", "programacion", "base_datos", "ingles"]].mean(axis=1)

# Fecha actual format
fecha = datetime.now().strftime("%d/%m/%Y")

# Reemplaza texto de marcador (placeholder) en todo el documento
def reemplazar_placeholder(doc, placeholder, valor):
    for p in doc.paragraphs:
        if placeholder in p.text:
            inline = p.runs
            for i in range(len(inline)):
                if placeholder in inline[i].text:
                    inline[i].text = inline[i].text.replace(placeholder, str(valor))

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if placeholder in cell.text:
                    cell.text = cell.text.replace(placeholder, str(valor))


def aplicar_sombra_celda(cell, color="D9D9D9"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def insertar_tabla(doc, placeholder, alumno):
    placeholders_tabla = ["{{TABLA}}", "{TABLA}", "{TABLA}"]
    detectado = False

    for p in doc.paragraphs:
        if any(ph in p.text for ph in placeholders_tabla):
            for ph in placeholders_tabla:
                if ph in p.text:
                    p.text = p.text.replace(ph, "")
                    detectado = True

            tabla = doc.add_table(rows=6, cols=2)
            tabla.style = "Table Grid"
            materias = ["matematicas", "espanol", "programacion", "base_datos", "ingles"]

            for i, materia in enumerate(materias):
                tabla.rows[i].cells[0].text = materia.capitalize()
                tabla.rows[i].cells[1].text = str(alumno[materia])

            tabla.rows[5].cells[0].text = "Promedio"
            tabla.rows[5].cells[1].text = f"{alumno['promedio']:.2f}"

            for row in tabla.rows:
                for cell in row.cells:
                    aplicar_sombra_celda(cell, color="D9D9D9")

            p._p.addnext(tabla._tbl)
            return

    # Si no se encuentra el placeholder, crea tabla al final como plan de respaldo
    tabla = doc.add_table(rows=6, cols=2)
    tabla.style = "Table Grid"
    materias = ["matematicas", "espanol", "programacion", "base_datos", "ingles"]

    for i, materia in enumerate(materias):
        tabla.rows[i].cells[0].text = materia.capitalize()
        tabla.rows[i].cells[1].text = str(alumno[materia])

    tabla.rows[5].cells[0].text = "Promedio"
    tabla.rows[5].cells[1].text = f"{alumno['promedio']:.2f}"

    for row in tabla.rows:
        for cell in row.cells:
            aplicar_sombra_celda(cell, color="D9D9D9")



for _, alumno in df.iterrows():
    if os.path.exists(TEMPLATE_PATH):
        doc = Document(TEMPLATE_PATH)
    else:
        doc = Document()
        doc.add_paragraph("[Plantilla no encontrada - generando carta básica]")

    reemplazar_placeholder(doc, "{{nombre}}", alumno["nombre"])
    reemplazar_placeholder(doc, "{{fecha}}", fecha)
    reemplazar_placeholder(doc, "{{promedio}}", f"{alumno['promedio']:.2f}")

    if alumno["promedio"] <= 6:
        recomendacion = "Se recomienda reforzar el estudio y mejorar hábitos académicos."
    else:
        recomendacion = ""  # Se elimina placeholder de recomendacion

    reemplazar_placeholder(doc, "{{recomendacion}}", recomendacion)

    insertar_tabla(doc, "{{TABLA}}", alumno)

    nombre_archivo = os.path.join(OUTPUT_DIR, f"{alumno['nombre'].replace(' ', '_')}.docx")
    doc.save(nombre_archivo)

print("Cartas generadas correctamente en:", OUTPUT_DIR)