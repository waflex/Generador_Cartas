"""Genera datos de ejemplo propios, sin información de personas reales."""
from pathlib import Path
from openpyxl import Workbook
from docx import Document


def crear_ejemplo(base: Path) -> dict:
    base.mkdir(parents=True, exist_ok=True)

    def excel(nombre, filas, titulo="Hoja1"):
        ruta = base / nombre
        libro = Workbook()
        ws = libro.active
        ws.title = titulo
        for fila in filas:
            ws.append(fila)
        libro.save(ruta)
        libro.close()
        return ruta

    maestro = excel("Alumnos_DEMO.xlsx", [
        ["RUT", "NOMBRE", "CORREO", "AREA", "TIPO"],
        ["00000001-0", "Ejemplo Alfa, Ada", "ada@example.invalid", "Preclínica", "Práctica"],
        ["00000002-0", "Ejemplo Beta, Bruno", "bruno@example.invalid", "Preclínica", "Práctica"],
        ["00000003-0", "Ejemplo Gamma, Clara", "clara@example.invalid", "Preclínica", "Práctica"],
        ["00000004-0", "Ejemplo Delta, Diego", "diego@example.invalid", "Preclínica", "Práctica"],
    ], "PRECLÍNICA II")
    grilla = excel("Rotaciones_DEMO.xlsx", [
        ["Campo clinico", "R1", "R2", "R3"],
        ["", "04-01-2027", "11-01-2027", "18-01-2027"],
        ["Centro Clínico Ficticio Norte", "Ejemplo Alfa, Ada", "Ejemplo Beta, Bruno", "Ejemplo Gamma, Clara"],
        ["", "Ejemplo Beta, Bruno", "Ejemplo Delta, Diego", "Ejemplo Delta, Diego"],
        ["Centro Clínico Ficticio Sur", "Ejemplo Gamma, Clara", "Ejemplo Alfa, Ada", "Ejemplo Alfa, Ada"],
        ["", "Ejemplo Delta, Diego", "Ejemplo Gamma, Clara", "Ejemplo Beta, Bruno"],
    ])
    tutores = excel("Tutores_DEMO.xlsx", [
        ["Campo Clinico", "Direccion", "Contacto", "Tutor(a)", "Correo_Tutor"],
        ["Centro Clínico Ficticio Norte", "Dirección de ejemplo", "centro-norte@example.invalid", "Tutor Ejemplo Norte tutor-norte@example.invalid", ""],
        ["Centro Clínico Ficticio Sur", "Dirección de ejemplo", "centro-sur@example.invalid", "Tutor Ejemplo Sur", ""],
    ])
    carta = base / "Carta_DEMO.docx"
    doc = Document()
    doc.add_heading("Carta de presentación · DEMOSTRACIÓN", 0)
    doc.add_paragraph("Documento ficticio, sin validez institucional.")
    doc.add_paragraph("{{Fecha_Envio}} · {{Campo_Clinico}} · {{Carrera}} · {{Tipo}}")
    tabla = doc.add_table(rows=2, cols=4)
    tabla.style = "Table Grid"
    for celda, titulo in zip(tabla.rows[0].cells, ("Estudiante", "RUT ficticio", "Área", "Fecha")):
        celda.text = titulo
    doc.save(carta)

    def plantilla(nombre, encabezado):
        archivo = base / nombre
        d = Document()
        d.add_heading(encabezado, 1)
        d.add_paragraph("Ejemplo ficticio. Campo: {{Campo_clinico}}")
        d.add_paragraph("Estudiantes: {{Alumnos}}")
        d.save(archivo)
        return archivo

    salida = base / "salidas"
    salida.mkdir(exist_ok=True)
    return {"maestro": maestro, "grilla": grilla, "tutores": tutores,
            "carta": carta, "correo": plantilla("Presentacion_DEMO.docx", "Presentación"),
            "recordatorio": plantilla("Recordatorio_DEMO.docx", "Recordatorio"),
            "salida": salida}
