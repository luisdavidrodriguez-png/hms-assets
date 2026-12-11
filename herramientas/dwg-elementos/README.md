# Elementos prefabricados desde DWG

Proceso para pasar al modelo 3D un elemento que manda Fernando Prado (coordinación de dibujo) en DWG.
Primer caso: `PCs_3D.dwg` → **Placa de fundación 2.40 × 2.40** (tipo `pc`, forma escrita a mano en `pcGeo()`).
Segundo lote (9 dic 2026): 13 DXF de Fernando → malla real de cada sólido en `MODELOS` dentro de `Index.html`.

## Camino rápido (DXF con 3DSOLID)
```
pip install numpy mapbox_earcut
python3 generar_modelos.py <carpeta con los DXF>   # escribe modelos.json y medidas.json
```
Agregar la pieza nueva a la lista `E` de `generar_modelos.py` (archivo, sólido, clave, nombre, eje largo, eje arriba).
`mesher.py` lee el ACIS binario (planos, cilindros, toros, aristas rectas y arcos) y lo vuelve triángulos;
las piezas paradas en el dibujo (columnas, paneles) se acuestan con el eje largo en x.
Si el DXF trae dos sólidos, usar el del modelspace (el otro es historial de un bloque).
Después, pegar el JSON en `const MODELOS=` y agregar la pieza a `TIPOS`, `CAT_BASE` y `CATALOGO_BASE`.

## Camino largo (DWG)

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
