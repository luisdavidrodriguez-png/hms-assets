#!/usr/bin/env python3
"""Arma el index.html del artifact "Patio HMS 3D" a partir de apps-script/Index.html.
Uso: python3 herramientas/armar_artifact.py salida/index.html
Diferencias con la versión de Apps Script: título, viewport y sitio.json leído junto a la página."""
import re, sys, os
raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
s = open(os.path.join(raiz, 'apps-script', 'Index.html'), encoding='utf-8').read()
s = s.replace('<title>Modelo 3D HMS</title>', '<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">\n<title>Patio HMS 3D</title>', 1)
s, n = re.subn(r'const SITIO_URLS=\[.*?\];', 'const SITIO_URLS=["sitio.json"];', s, count=1, flags=re.S)
assert n == 1
open(sys.argv[1], 'w', encoding='utf-8').write(s)
