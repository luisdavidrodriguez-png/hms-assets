# Elementos prefabricados desde DWG

Proceso para pasar al modelo 3D un elemento que manda Fernando Prado (coordinación de dibujo) en DWG.
Primer caso: `PCs_3D.dwg` → **Placa de fundación 2.40 × 2.40** (tipo `pc`).

1. **Convertir con LibreDWG** (no hace falta AutoCAD). Bajar el release de GitHub
   (`https://github.com/LibreDWG/libredwg/releases`, ftp.gnu.org está bloqueado en la nube),
   `./configure --disable-bindings --disable-docs && make`, y luego:
   ```
   programs/dwg2dxf -y -o elemento.dxf elemento.dwg
   programs/dwgread -O JSON -o elemento.json elemento.dwg
   ```
2. **Leer medidas**: `python3 -I leer_solido.py elemento.json`. Da la extensión, las cotas (MTEXT)
   y los puntos del sólido 3D agrupados por altura. Las unidades reales suelen ser metros
   aunque el header diga mm: confirmar contra las cotas.
3. **Armar la forma** en `apps-script/Index.html`:
   - agregar el tipo en `TIPOS` y la pieza en `CAT_BASE` (y en `CATALOGO_BASE` de `Code.gs`);
   - si la forma no es una caja, crear su geometría (ver `pcGeo()`: perfil de cuadrados apilados)
     y una rama en `unitMesh()` que la escale con largo/ancho/alto.
4. **Revisar** con una captura y confirmar con Luis el nombre y qué representa.
5. **Publicar**: PR en el repo y el mismo cambio en el artifact Patio HMS 3D.
