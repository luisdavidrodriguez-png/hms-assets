#!/usr/bin/env python3
"""Genera el AJUSTE DE INVENTARIO (columnas A–H) a partir del AUXILIAR del mes.

Uso:
  Ajuste mensual:
    python3 -I ajuste_inventario.py AUXILIAR.xlsx PLANTILLA_AJUSTE.xlsx SALIDA.xlsx
  Ajuste mensual de diciembre, sin los artículos que auditó EY:
    python3 -I ajuste_inventario.py AUXILIAR.xlsx PLANTILLA.xlsx SALIDA.xlsx --excluir 10085125,10085111,...
  Mes con conteo semestral de COLUMNAS: agregar --columnas.
  Ajuste de EY (solo los artículos que EY pidió ajustar, máximo 25):
    python3 -I ajuste_inventario.py AUXILIAR.xlsx PLANTILLA.xlsx SALIDA.xlsx --ey EY_AJUSTES.xlsx [--excluir <los auditados>]

Diciembre lleva DOS ajustes (regla de Luis David, 14/12/2026):
  1) Ajuste de EY: el auditor elige hasta 25 artículos. Las líneas salen de la hoja
     "Ajustes por conteo" del Excel de EY (columna "Ajuste + / -"). Las de ajuste 0
     (p. ej. cambio de uso a Activos Fijos) no entran. El CECO sale de la categoría
     del material (hoja Categoria del auxiliar). Si se pasa --excluir con los
     auditados del acta, se verifica que cada línea de EY esté en esa lista.
  2) Ajuste mensual: igual que siempre, pero sin ninguno de los artículos auditados
     (--excluir con la lista del acta), aunque tengan diferencia en el auxiliar.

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

FIJOS = {"sociedad": "CR01",
         "motivo": "6. Ajuste por nivelación de inventarios",
         "centro": "NGAM", "alm": "PT01"}
CECOS_VALIDOS = {"2017CRNGAM", "2027CRNGAM", "2047CRNGAM", "2057CRNGAM", "2077CRNGAM"}
ALTA_BAJA = {"1Baja/Faltante", "2Alta/Sobrante"}
CECO_POR_CATEGORIA = {"TUBOS Y CUNETAS": "2017CRNGAM", "VIGUETAS": "2027CRNGAM",
                      "COLUMNAS": "2047CRNGAM", "ORNAMENTALES": "2057CRNGAM",
                      "OTROS": "2077CRNGAM", "PT REVENTA": "2077CRNGAM",
                      "CENTRAL DE MEZCLADO": "2077CRNGAM", "ACERO": "2077CRNGAM"}
MAX_EY = 25
CATEGORIAS_MENSUALES = {"ACERO", "CENTRAL DE MEZCLADO", "ORNAMENTALES", "OTROS",
                        "TUBOS Y CUNETAS", "VIGUETAS"}
# COLUMNAS se cuenta una vez por semestre (no en diciembre 2026): ese mes se pasa --columnas.
EXTRA_CATS = set()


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


def construir(ruta_aux, excluir=frozenset()):
    filas, c, resumen = leer_auxiliar(ruta_aux)
    problemas, lineas, vistos = [], [], set()
    contadas = 0
    costo_total = 0.0
    costo_excluido = 0.0
    excluidas = []
    omitidas_cat = []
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
        # Regla de Luis (17/12/2026): solo entran las categorías de la toma mensual.
        # Una fila con categoría #N/A u otra categoría (p. ej. COLUMNAS fuera de EY)
        # no va al ajuste; se informa, pero no detiene el archivo.
        if es_error(r[c["cat"]]) or r[c["cat"]] not in (CATEGORIAS_MENSUALES | EXTRA_CATS):
            omitidas_cat.append((n, mat, r[c["txt"]], r[c["cat"]], r[c["costo"]]))
            continue
        if es_error(cant) or es_error(ab) or es_error(ceco) or es_error(r[c["costo"]]):
            problemas.append(f"Fila {n} ({mat} {r[c['txt']]}): tiene errores "
                             f"(CECO={ceco}, Alta/Baja={ab}, Cant.={cant}).")
            continue
        if not isinstance(cant, (int, float)):
            problemas.append(f"Fila {n} ({mat}): Cant. a Ajustar vacía o no numérica ({cant!r}). "
                             "¿El archivo se guardó desde Excel?")
            continue
        if round(abs(cant), 2) == 0:
            # SAP lo toma como 0 (p. ej. 0.001 kg) y da alerta: se omite (Luis, 17/12/2026).
            if abs(cant) > 1e-9:
                print(f"Fuera del ajuste (cantidad {cant} = 0 para SAP): fila {n} {mat} {r[c['txt']]}")
                costo_excluido += r[c["costo"]] or 0
            continue
        if str(mat) in excluir:
            costo_excluido += r[c["costo"]] or 0
            excluidas.append((mat, r[c["txt"]], r[c["cantaj"]]))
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
        if abs(resumen[2] - costo_total - costo_excluido) > 1:
            problemas.append(f"El costo de las líneas ({costo_total:,.2f}) más lo excluido por EY "
                             f"({costo_excluido:,.2f}) no cuadra con el Total general del RESUMEN "
                             f"({resumen[2]:,.2f}).")
    for n, mat, txt, cat, costo in omitidas_cat:
        print(f"Fuera del ajuste (categoría {cat}): fila {n} {mat} {txt}")
    return lineas, problemas, contadas, costo_total, por_cat, resumen, excluidas


def categorias(ruta_aux):
    wb = openpyxl.load_workbook(ruta_aux, data_only=True)
    if "Categoria" not in wb.sheetnames:
        raise SystemExit("El auxiliar no tiene la hoja 'Categoria' (material → categoría).")
    out = {}
    for row in wb["Categoria"].iter_rows(values_only=True):
        if row and row[0] not in (None, "") and len(row) > 2 and row[2]:
            out[str(row[0]).strip()] = str(row[2]).strip()
    return out


def construir_ey(ruta_ey, ruta_aux, auditados=frozenset()):
    wb = openpyxl.load_workbook(ruta_ey, data_only=True)
    ws = None
    for nombre in wb.sheetnames:
        if norm(nombre).startswith("ajustes por conteo"):
            ws = wb[nombre]
    if ws is None:
        raise SystemExit("El Excel de EY no tiene la hoja 'Ajustes por conteo'.")
    hdr_row = c_id = c_desc = c_aj = c_imp = None
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=15, values_only=True), start=1):
        vals = [norm(v) for v in row]
        if any(v.startswith("identificador") for v in vals) and any(v.startswith("ajuste") for v in vals):
            hdr_row = i
            c_id = next(j for j, v in enumerate(vals) if v.startswith("identificador"))
            c_desc = next(j for j, v in enumerate(vals) if v.startswith("descrip"))
            c_aj = next(j for j, v in enumerate(vals) if v.startswith("ajuste"))
            c_imp = next((j for j, v in enumerate(vals) if v.startswith("importe")), None)
            break
    if hdr_row is None:
        raise SystemExit("No encontré los encabezados (Identificador / Ajuste + / -) en la hoja de EY.")
    cat = categorias(ruta_aux)
    lineas, problemas, omitidas, vistos = [], [], [], set()
    por_cat, total = OrderedDict(), 0.0
    for n, row in enumerate(ws.iter_rows(min_row=hdr_row + 1, values_only=True), start=hdr_row + 1):
        mat = row[c_id]
        if not isinstance(mat, (int, float)) and not str(mat or "").strip().isdigit():
            continue  # fila de total, comentarios o vacía
        mat = int(mat)
        aj, desc = row[c_aj], row[c_desc]
        imp = row[c_imp] if c_imp is not None else None
        if not isinstance(aj, (int, float)):
            problemas.append(f"Fila {n} ({mat}): el ajuste de EY no es un número ({aj!r}).")
            continue
        if abs(aj) < 1e-9:
            omitidas.append((mat, desc, imp))
            continue
        if mat in vistos:
            problemas.append(f"Fila {n}: el material {mat} está repetido en el Excel de EY.")
        vistos.add(mat)
        if auditados and str(mat) not in auditados:
            problemas.append(f"Fila {n} ({mat} {desc}): no está en la lista de auditados del acta.")
        categoria = cat.get(str(mat))
        ceco = CECO_POR_CATEGORIA.get(categoria or "")
        if ceco is None:
            problemas.append(f"Fila {n} ({mat} {desc}): no sé su CECO (categoría {categoria!r}).")
            continue
        ab = "1Baja/Faltante" if aj < 0 else "2Alta/Sobrante"
        lineas.append((mat, ceco, ab, round(abs(float(aj)), 6), desc))
        d = por_cat.setdefault(categoria, [0, 0.0])
        d[0] += 1
        d[1] += imp or 0
        total += imp or 0
    if not lineas:
        problemas.append("El Excel de EY no trae ningún artículo con ajuste.")
    if len(lineas) > MAX_EY:
        problemas.append(f"EY trae {len(lineas)} artículos con ajuste; el máximo es {MAX_EY}.")
    return lineas, problemas, omitidas, total, por_cat


def escribir(plantilla, salida, lineas):
    """Escribe el ajuste editando el XML de la plantilla original (la de Luis).

    No se usa openpyxl para guardar: openpyxl escribe los textos como "inlineStr" y
    descarta partes del archivo, y SAP rechaza ese archivo al cargarlo
    ("500 Internal Server Error - No es posible cargar la hoja de trabajo", 14/12/2026).
    Aquí se conserva todo el archivo de la plantilla (textos compartidos, catálogo,
    validación de la columna C, metadatos) y solo se cambian las filas de datos.
    """
    import re, zipfile
    from xml.sax.saxutils import escape
    zin = zipfile.ZipFile(plantilla)
    partes = {n: zin.read(n) for n in zin.namelist()}
    infos = zin.infolist()
    sst = partes["xl/sharedStrings.xml"].decode("utf-8")
    textos = [re.sub(r"<[^>]+>", "", m) for m in re.findall(r"<si>(.*?)</si>", sst, re.S)]
    import html
    textos = [html.unescape(t) for t in textos]
    nuevos = []

    def idx(t):
        if t in textos:
            return textos.index(t)
        textos.append(t)
        nuevos.append(t)
        return len(textos) - 1

    hoja = partes["xl/worksheets/sheet1.xml"].decode("utf-8")
    fila2 = re.search(r'<row r="2"([^>]*)>', hoja).group(1)
    attrs = re.sub(r'\s*spans="[^"]*"', "", fila2)
    filas = []
    usos = 0
    for k, (mat, ceco, ab, cant, _txt) in enumerate(lineas, start=2):
        celdas = [
            f'<c r="A{k}" t="s"><v>{idx(FIJOS["sociedad"])}</v></c>',
            f'<c r="B{k}" s="7"><v>{int(mat)}</v></c>',
            f'<c r="C{k}" s="2" t="s"><v>{idx(FIJOS["motivo"])}</v></c>',
            f'<c r="D{k}" s="8" t="s"><v>{idx(FIJOS["centro"])}</v></c>',
            f'<c r="E{k}" t="s"><v>{idx(FIJOS["alm"])}</v></c>',
            f'<c r="F{k}" s="9" t="s"><v>{idx(ceco)}</v></c>',
            f'<c r="G{k}" s="9" t="s"><v>{idx(ab)}</v></c>',
            f'<c r="H{k}" s="9"><v>{repr(float(cant)) if float(cant) != int(cant) else int(cant)}</v></c>',
        ]
        usos += 6
        filas.append(f'<row r="{k}" spans="1:8"{attrs}>' + "".join(celdas) + "</row>")
    ultima = max(2, len(lineas) + 1)
    hoja = re.sub(r'<row r="(?!1")\d+".*?</row>', "", hoja, flags=re.S)
    hoja = hoja.replace("</sheetData>", "".join(filas) + "</sheetData>", 1)
    hoja = re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:M{ultima}"/>', hoja)
    hoja = re.sub(r"(<xm:sqref>)C2:C\d+(</xm:sqref>)", rf"\g<1>C2:C{ultima}\g<2>", hoja)
    hoja = re.sub(r'<sheetView([^>]*?) topLeftCell="[^"]*"', r"<sheetView\1", hoja)
    hoja = re.sub(r'<selection activeCell="[^"]*" sqref="[^"]*"/>', '<selection activeCell="A2" sqref="A2"/>', hoja)
    partes["xl/worksheets/sheet1.xml"] = hoja.encode("utf-8")
    if nuevos:
        extra = "".join(f"<si><t>{escape(t)}</t></si>" for t in nuevos)
        sst = sst.replace("</sst>", extra + "</sst>")
    sst = re.sub(r'uniqueCount="\d+"', f'uniqueCount="{len(textos)}"', sst)
    partes["xl/sharedStrings.xml"] = sst.encode("utf-8")
    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            zout.writestr(info, partes[info.filename])


def leer_lista(valor):
    if not valor:
        return frozenset()
    try:
        with open(valor, encoding="utf-8") as f:
            valor = f.read()
    except OSError:
        pass
    return frozenset(x for x in valor.replace(";", ",").replace("\n", ",").replace(" ", ",").split(",") if x.strip())


def main():
    args = sys.argv[1:]
    opts = {}
    if "--columnas" in args:
        args.remove("--columnas")
        EXTRA_CATS.add("COLUMNAS")
    for flag in ("--excluir", "--ey"):
        if flag in args:
            i = args.index(flag)
            if i + 1 >= len(args):
                raise SystemExit(__doc__)
            opts[flag] = args[i + 1]
            del args[i:i + 2]
    if len(args) != 3:
        raise SystemExit(__doc__)
    aux, plantilla, salida = args
    auditados = leer_lista(opts.get("--excluir"))
    if len(auditados) > MAX_EY:
        raise SystemExit(f"La lista de auditados tiene {len(auditados)} artículos; el máximo de EY es {MAX_EY}.")

    if "--ey" in opts:
        lineas, problemas, omitidas, total, por_cat = construir_ey(opts["--ey"], aux, auditados)
        print(f"AJUSTE DE EY. Líneas: {len(lineas)}. Importe según EY: {total:,.2f}")
        for cat, (k, v) in por_cat.items():
            print(f"  {cat}: {k} líneas, {v:,.2f}")
        for mat, desc, imp in omitidas:
            print(f"  No entra (ajuste 0 en EY): {mat} {desc}, importe {imp}")
        if problemas:
            print("NO SE GENERÓ EL ARCHIVO. Problemas:")
            for p in problemas:
                print(" -", p)
            sys.exit(2)
        escribir(plantilla, salida, lineas)
        print(f"Archivo generado: {salida}")
        return

    lineas, problemas, contadas, costo, por_cat, resumen, excluidas = construir(aux, auditados)
    print(f"Filas contadas: {contadas}. Líneas a ajustar: {len(lineas)}. Costo del ajuste: {costo:,.2f}")
    if auditados:
        print(f"Excluidos por auditoría de EY: {len(auditados)} artículos; "
              f"{len(excluidas)} tenían diferencia en el auxiliar y no entran:")
        for mat, txt, cantaj in excluidas:
            print(f"  {mat} {txt}: {cantaj}")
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
