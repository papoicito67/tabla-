
from django.shortcuts import render
from openpyxl import load_workbook
from pathlib import Path

def index(request):
    archivo = Path(__file__).resolve().parent / "data" / "datos.xlsx"

    libro = load_workbook(archivo, data_only=False)
    hoja = libro.active

    alumnos = []

    for fila in hoja.iter_rows(min_row=3, max_row=32, values_only=True):
        nombre = fila[0]
        grado = fila[1]
        cal1 = fila[2]
        cal2 = fila[3]
        cal3 = fila[4]

        promedio = round((cal1 + cal2 + cal3) / 3, 2)

        estatus = "Aprobado" if promedio >= 6 else "Reprobado"

        alumnos.append({
            "nombre": nombre,
            "grado": grado,
            "cal1": cal1,
            "cal2": cal2,
            "cal3": cal3,
            "promedio": promedio,
            "estatus": estatus
        })

    return render(request, "index.html", {
        "alumnos": alumnos
    })
