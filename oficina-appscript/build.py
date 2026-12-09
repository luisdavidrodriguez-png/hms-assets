import re, pathlib
src = pathlib.Path('../oficina-hms.html').read_text(encoding='utf-8')
shim = pathlib.Path('shim.js').read_text(encoding='utf-8')
anchor = '<script src="https://cdnjs.cloudflare.com/ajax/libs/three.js/0.149.0/three.min.js"></script>'
assert src.count(anchor) == 1
out = src.replace(anchor, shim + anchor)
out = out.replace("'El chat funciona cuando abres la oficina dentro de Claude.'", "'No se pudo conectar el chat. Revisa la clave ANTHROPIC_API_KEY en Propiedades del script.'")
out = out.replace('<meta name="claude:viewport-fit-sides" content="cover">\n', '')
out = '<!DOCTYPE html>\n<html lang="es">\n<head>\n<meta charset="utf-8">\n<base target="_top">\n' + out.replace('<style>', '</head-marker><style>', 0) + '\n</html>\n'
pathlib.Path('Index.html').write_text(out, encoding='utf-8')
print(len(out))
