#!/usr/bin/env python3
"""Lee un DWG de un elemento prefabricado convertido con LibreDWG y muestra sus medidas.

Uso:
  dwgread -O JSON -o elemento.json elemento.dwg
  python3 -I leer_solido.py elemento.json

Muestra: extensión del dibujo (HEADER EXTMIN/EXTMAX), textos de cotas (MTEXT),
y los puntos de cada 3DSOLID sacados del ACIS binario (SAB), agrupados por altura z.
Los puntos de ACIS están en coordenadas locales del sólido: puede haber un corrimiento
en x/y respecto al dibujo (compararlo con EXTMIN/EXTMAX). Puntos con z negativa o
fuera de la caja suelen ser centros de superficies, no vértices.
"""
import json, struct, sys
from collections import Counter, defaultdict

d = json.load(open(sys.argv[1]))
h = d["HEADER"]
print("Extensión:", h.get("EXTMIN"), "→", h.get("EXTMAX"), "| INSUNITS", h.get("INSUNITS"))
for o in d["OBJECTS"]:
    e = o.get("entity")
    if e == "MTEXT":
        print("Cota/texto:", repr(o.get("text")), "en", [round(v, 3) for v in o.get("ins_pt", [])])
print("Entidades:", dict(Counter(o.get("entity") for o in d["OBJECTS"] if o.get("entity"))))

for n, o in enumerate(x for x in d["OBJECTS"] if x.get("entity") in ("3DSOLID", "BODY", "REGION")):
    a = o.get("acis_data")
    if not a:
        continue
    if isinstance(a, list) and a and a[0].startswith("ACIS BinaryFile"):
        b = bytes.fromhex("".join(a[1:]))
    else:
        print(f"Sólido {n}: ACIS en texto (SAT), revisar a mano"); continue
    pts = set()
    for i in range(len(b) - 24):
        if b[i] == 0x13:  # posición: 3 doubles
            p = struct.unpack("<3d", b[i + 1:i + 25])
            if all(abs(v) < 1000 for v in p):
                pts.add(tuple(round(v, 4) for v in p))
    porz = defaultdict(list)
    for p in pts:
        porz[p[2]].append(p)
    print(f"\nSólido {n}: {len(pts)} puntos")
    for z in sorted(porz):
        xs = [p[0] for p in porz[z]]; ys = [p[1] for p in porz[z]]
        print(f"  z={z:7.3f}  x {min(xs):.3f}..{max(xs):.3f}  y {min(ys):.3f}..{max(ys):.3f}  ({len(porz[z])} pts)")
