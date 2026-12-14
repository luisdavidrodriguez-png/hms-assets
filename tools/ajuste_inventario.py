#!/usr/bin/env python3
"""Genera el AJUSTE DE INVENTARIO (columnas A–H) a partir del AUXILIAR del mes.

Uso:
    python3 -I ajuste_inventario.py AUXILIAR.xlsx PLANTILLA_AJUSTE.xlsx SALIDA.xlsx

Reglas (definidas por Luis David, 14/12/2026, y verificadas con noviembre 2026):
  A Sociedad          = CR01 (fijo)
  B Material          = AUXILIAR Sheet1 col E (Material)
  C Motivo del ajuste = 6. Ajuste por nivelación de inventarios (fijo)
  D Centro            = NGAM (fijo)
  E Alm.              = PT01 (fijo)
  F Centro de Coste   = AUXILIAR col U (CECO)
  G Alta/Baja         = AUXILIAR col V (Alta/Baja)
  H Cant. a Ajustar   = AUXILIAR col W (Cant. a Ajustar)
  I–M quedan vacías (las llena SAP al subir el archivo).

Entran solo las filas del auxiliar que tienen CONTEO (col M) y Cant. a Ajustar
distinta de 0, en el mismo orden del auxiliar. Las filas sin CONTEO no se
contaron y no se ajustan.

El auxiliar debe venir guardado desde Excel (con los valores de las fórmulas).
Si alguna fila contada tiene errores (#REF!, #N/A) o no cuadra con el RESUMEN,
el script se detiene y explica por qué, sin generar el archivo.
"""
import sys
from collections import OrderedDict

import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation

FIJOS = {"sociedad": "CR01",
         "motivo": "6. Ajuste por nivelación de inventarios",
         "centro": "NGAM", "alm": "PT01"}
CECOS_VALIDOS = {"2017CRNGAM", "2027CRNGAM", "2047CRNGAM", "2057CRNGAM", "2077CRNGAM"}
ALTA_BAJA = {"1Baja/Faltante", "2Alta/Sobrante"}


def norm(s):
    return " ".join(str(s or "").split()).lower()


def leer_auxiliar(ruta):
    wb = openpyxl.load_workbook(ruta, data_only=True)
    if "Sheet1" not in wb.sheetnames:
        raise SystemExit("El auxiliar no tiene la hoja 'Sheet1'.")
    ws = wb["Sheet1"]
    # buscar la fila de encabezados (la que tiene 'Material' y 'CONTEO')
    hdr_row, hdr = None, None
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
        vals = [norm(v) for v in row]
        if "material" in vals and "conteo" in vals:
            hdr_row, hdr = i, vals
            break
    if hdr_row is None:
        raise SystemExit("No encontré los encabezados (Material / CONTEO) en Sheet1.")

    def col(nombre):
        try:
            return hdr.index(norm(nombre))
        except ValueError:
            raise SystemExit(f"Falta la columna '{nombre}' en el auxiliar.")

    c = {k: col(n) for k, n in [("mat", "Material"), ("txt", "Texto breve de material"),
                                 ("conteo", "CONTEO"), ("costo", "Costo Ajuste"),
                                 ("cat", "CATEGORIA"), ("ceco", "CECO"),
                                 ("ab", "Alta/Baja"), ("cant", "Cant. a Ajustar"),
                                 ("cantaj", "Cantidad Ajuste")]}
    filas = []
    for n, row in enumerate(ws.iter_rows(min_row=hdr_row + 1, values_only=True), start=hdr_row + 1):
        if row[c["mat"]] in (None, ""):
            continue
        filas.append((n, row))

    resumen = None
    if "RESUMEN" in wb.sheetnames:
        for row in wb["RESUMEN"].iter_rows(values_only=True):
            if row and norm(row[0]) == "total general":
                resumen = row
    return filas, c, resumen


def es_error(v):
    return isinstance(v, str) and v.startswith("#")


def construir(ruta_aux):
    filas, c, resumen = leer_auxiliar(ruta_aux)
    problemas, lineas, vistos = [], [], set()
    contadas = 0
    costo_total = 0.0
    por_cat = OrderedDict()
    for n, r in filas:
        mat, conteo = r[c["mat"]], r[c["conteo"]]
        if mat in vistos:
            problemas.append(f"Fila {n}: el material {mat} está repetido en el auxiliar.")
        vistos.add(mat)
        if conteo in (None, ""):
            continue  # no se contó: no se ajusta
        contadas += 1
        cant, ab, ceco = r[c["cant"]], r[c["ab"]], r[c["ceco"]]
        if es_error(cant) or es_error(ab) or es_error(ceco) or es_error(r[c["costo"]]):
            problemas.append(f"Fila {n} ({mat} {r[c['txt']]}): tiene errores "
                             f"(CECO={ceco}, Alta/Baja={ab}, Cant.={cant}).")
            continue
        if not isinstance(cant, (int, float)):
            problemas.append(f"Fila {n} ({mat}): Cant. a Ajustar vacía o no numérica ({cant!r}). "
                             "¿El archivo se guardó desde Excel?")
            continue
        if abs(cant) < 1e-9:
            continue
        if ceco not in CECOS_VALIDOS:
            problemas.append(f"Fila {n} ({mat}): CECO desconocido '{ceco}'.")
        if ab not in ALTA_BAJA:
            problemas.append(f"Fila {n} ({mat}): Alta/Baja desconocido '{ab}'.")
        cantaj = r[c["cantaj"]]
        if isinstance(cantaj, (int, float)) and cantaj != 0:
            esperado = "1Baja/Faltante" if cantaj < 0 else "2Alta/Sobrante"
            if ab != esperado:
                problemas.append(f"Fila {n} ({mat}): Alta/Baja '{ab}' no coincide con el signo de la diferencia ({cantaj}).")
        costo = r[c["costo"]] or 0
        costo_total += costo
        cat = r[c["cat"]] or "SIN CATEGORÍA"
        d = por_cat.setdefault(cat, [0, 0.0])
        d[0] += 1
        d[1] += costo
        lineas.append((mat, ceco, ab, round(float(cant), 6), r[c["txt"]]))

    if contadas == 0:
        problemas.append("Ninguna fila tiene CONTEO: el auxiliar todavía no tiene el conteo cargado.")
    if resumen is not None and isinstance(resumen[2], (int, float)):
        if abs(resumen[2] - costo_total) > 1:
            problemas.append(f"El costo de las líneas ({costo_total:,.2f}) no cuadra con el "
                             f"Total general del RESUMEN ({resumen[2]:,.2f}).")
    return lineas, problemas, contadas, costo_total, por_cat, resumen


def escribir(plantilla, salida, lineas):
    wb = openpyxl.load_workbook(plantilla)
    ws = wb["Datos"]
    estilos = [ws.cell(row=2, column=j)._style for j in range(1, 14)]
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for i, (mat, ceco, ab, cant, _txt) in enumerate(lineas, start=2):
        vals = [FIJOS["sociedad"], mat, FIJOS["motivo"], FIJOS["centro"], FIJOS["alm"],
                ceco, ab, cant] + [None] * 5
        for j, v in enumerate(vals, start=1):
            cell = ws.cell(row=i, column=j, value=v)
            cell._style = estilos[j - 1]
    ultima = max(2, len(lineas) + 1)
    ws.data_validations.dataValidation = []
    dv = DataValidation(type="list", formula1="Catalogo!$B$2:$B$15", allow_blank=True)
    dv.add(f"C2:C{ultima}")
    ws.add_data_validation(dv)
    dv2 = DataValidation(type="list", formula1="Catalogo!$A$2:$A$3", allow_blank=True)
    dv2.add(f"G2:G{ultima}")
    ws.add_data_validation(dv2)
    wb.save(salida)


def main():
    if len(sys.argv) != 4:
        raise SystemExit(__doc__)
    aux, plantilla, salida = sys.argv[1:]
    lineas, problemas, contadas, costo, por_cat, resumen = construir(aux)
    print(f"Filas contadas: {contadas}. Líneas a ajustar: {len(lineas)}. Costo del ajuste: {costo:,.2f}")
    for cat, (k, v) in por_cat.items():
        print(f"  {cat}: {k} líneas, {v:,.2f}")
    if resumen is not None:
        print(f"RESUMEN Total general: valor {resumen[1]:,.2f}, costo ajuste {resumen[2]:,.2f}")
    if problemas:
        print("NO SE GENERÓ EL ARCHIVO. Problemas:")
        for p in problemas:
            print(" -", p)
        sys.exit(2)
    escribir(plantilla, salida, lineas)
    print(f"Archivo generado: {salida}")


if __name__ == "__main__":
    main()
