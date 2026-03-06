from flask import Flask, render_template, request, jsonify, send_file
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

app = Flask(__name__)

archivo_excel = "visitas.xlsx"

# Crear Excel con formato profesional
if not os.path.exists(archivo_excel):

    wb = openpyxl.Workbook()
    hoja = wb.active
    hoja.title = "Registro de Visitas"

    # TITULO
    hoja.merge_cells('A1:E1')
    titulo = hoja['A1']
    titulo.value = "REPORTE DE VISITAS "
    titulo.font = Font(size=16, bold=True)
    titulo.alignment = Alignment(horizontal="center")

    encabezados = ["N°", "Fecha", "Nombre", "Motivo", "Solución"]

    hoja.append(encabezados)

    # Estilo encabezados
    color = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")

    for col in range(1, len(encabezados)+1):

        celda = hoja.cell(row=2, column=col)

        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = color
        celda.alignment = Alignment(horizontal="center")

        hoja.column_dimensions[get_column_letter(col)].width = 25

    hoja.freeze_panes = "A3"

    wb.save(archivo_excel)


@app.route("/")
def formulario():
    return render_template("index.html")


@app.route("/guardar", methods=["POST"])
def guardar():

    fecha = request.form["fecha"]
    nombre = request.form["nombre"]
    motivo = request.form["motivo"]
    solucion = request.form["solucion"]

    wb = openpyxl.load_workbook(archivo_excel)
    hoja = wb.active

    fila = hoja.max_row + 1

    numero = fila - 2

    hoja.append([numero, fecha, nombre, motivo, solucion])

    # bordes
    borde = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )

    for col in range(1,6):

        celda = hoja.cell(row=fila, column=col)
        celda.border = borde
        celda.alignment = Alignment(vertical="center")

    wb.save(archivo_excel)

    return jsonify({"mensaje":"guardado"})


@app.route("/descargar")
def descargar():
    return send_file(archivo_excel, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True)