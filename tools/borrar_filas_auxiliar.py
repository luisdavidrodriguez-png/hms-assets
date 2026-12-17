"""Borra filas de Sheet1 de un .xlsx editando el XML (conserva tabla dinámica, tablas, estilos)."""
import sys, re, zipfile
src, dst, filas = sys.argv[1], sys.argv[2], sorted(int(x) for x in sys.argv[3].split(','))
D=set(filas); k=len(D)
def nr(r): return r - sum(1 for d in filas if d < r)
zi=zipfile.ZipFile(src); parts={i.filename:zi.read(i.filename) for i in zi.infolist()}; infos=zi.infolist()
wb=parts['xl/workbook.xml'].decode(); rels=parts['xl/_rels/workbook.xml.rels'].decode()
rid=re.search(r'<sheet [^>]*name="Sheet1"[^>]*r:id="([^"]+)"',wb).group(1)
tgt=re.search(r'<Relationship [^>]*Id="%s"[^>]*>'%rid,rels).group(0)
path='xl/'+re.search(r'Target="([^"]+)"',tgt).group(1).replace('/xl/','')
x=parts[path].decode()
# 1) plantillas de fórmulas compartidas
shared={}
for m in re.finditer(r'<c r="([A-Z]+)(\d+)"[^>]*><f t="shared" ref="[^"]*" si="(\d+)">([^<]*)</f>',x):
    shared[m.group(3)]=(int(m.group(2)),m.group(4))
def rebase(f,old,new):
    # cambia referencias de la misma fila (sin $ en la fila) de old a new
    return re.sub(r'(?<![A-Za-z\[\$])(\$?[A-Z]{1,2})%d(?!\d)'%old, lambda mm: mm.group(1)+str(new), f)
def fix_cell(m):
    col,row,attrs,inner=m.group(1),int(m.group(2)),m.group(3),m.group(4)
    n=nr(row)
    def fx(fm):
        fa,ft=fm.group(1),fm.group(2)
        si=re.search(r'si="(\d+)"',fa or '')
        if fa and 't="shared"' in fa:
            base,tpl=shared[si.group(1)]
            # la plantilla del maestro usa su fila base; el hijo usa su fila original
            txt=rebase(tpl,base,row)
        else:
            txt=ft or ''
        if col+str(row) in ('K1','S1'):
            txt=re.sub(r'([KS])3:([KS])(\d+)',lambda q:f'{q.group(1)}3:{q.group(2)}{int(q.group(3))-k}',txt)
        else:
            txt=rebase(txt,row,n)
        return '<f>'+txt+'</f>'
    inner=re.sub(r'<f([^>]*)/>|<f([^>]*)>([^<]*)</f>',lambda fm: fx(type('M',(),{'group':lambda s,i:(fm.group(1) if fm.group(1) is not None else fm.group(2)) if i==1 else fm.group(3)})()),inner)
    return f'<c r="{col}{n}"{attrs}>{inner}</c>'
def fix_cell_empty(m):
    col,row,attrs=m.group(1),int(m.group(2)),m.group(3)
    return f'<c r="{col}{nr(row)}"{attrs}/>'
def fix_row(m):
    r=int(m.group(1))
    if r in D: return ''
    body=m.group(3)
    body=re.sub(r'<c r="([A-Z]+)(\d+)"([^>]*?)/>',fix_cell_empty,body)
    body=re.sub(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?<!/)>(.*?)</c>',fix_cell,body,flags=re.S)
    return f'<row r="{nr(r)}"{m.group(2)}>{body}</row>'
x=re.sub(r'<row r="(\d+)"([^>]*)>(.*?)</row>',fix_row,x,flags=re.S)
x=re.sub(r'<row r="(\d+)"([^>]*)/>',lambda m:'' if int(m.group(1)) in D else f'<row r="{nr(int(m.group(1)))}"{m.group(2)}/>',x)
def shrink(ref):
    return re.sub(r'([A-Z]+)(\d+)',lambda q:q.group(1)+str(nr(int(q.group(2))) if int(q.group(2)) not in D else int(q.group(2))-sum(1 for d in filas if d<=int(q.group(2)))),ref)
x=re.sub(r'(<dimension ref=")([^"]+)(")',lambda m:m.group(1)+shrink(m.group(2))+m.group(3),x)
x=re.sub(r'(<autoFilter ref=")([^"]+)(")',lambda m:m.group(1)+shrink(m.group(2))+m.group(3),x)
x=re.sub(r'(<sortState ref=")([^"]+)(")',lambda m:m.group(1)+shrink(m.group(2))+m.group(3),x)
x=re.sub(r'(<sortCondition ref=")([^"]+)(")',lambda m:m.group(1)+shrink(m.group(2))+m.group(3),x)
x=re.sub(r'<selection pane="bottomLeft" activeCell="[^"]*" sqref="[^"]*"/>','<selection pane="bottomLeft" activeCell="E3" sqref="E3"/>',x)
x=re.sub(r'(<pane [^>]*topLeftCell=")[^"]*(")',r'\g<1>A3\2',x)
parts[path]=x.encode()
# workbook: nombre del filtro y recalcular al abrir
wb=re.sub(r"(Sheet1!\$A\$2:\$W\$)(\d+)",lambda m:m.group(1)+str(int(m.group(2))-k),wb)
if 'fullCalcOnLoad' not in wb: wb=re.sub(r'<calcPr ',r'<calcPr fullCalcOnLoad="1" ',wb)
parts['xl/workbook.xml']=wb.encode()
# tabla dinámica: rango origen
for p in list(parts):
    if p.startswith('xl/pivotCache/pivotCacheDefinition') and p.endswith('.xml'):
        t=parts[p].decode()
        t=re.sub(r'(<worksheetSource ref="A2:T)(\d+)(" sheet="Sheet1")',lambda m:m.group(1)+str(int(m.group(2))-k)+m.group(3),t)
        parts[p]=t.encode()
# otras hojas que apuntan a Sheet1 con rango absoluto
for p in list(parts):
    if p.startswith('xl/worksheets/sheet') and p!=path and p.endswith('.xml'):
        t=parts[p].decode()
        t2=re.sub(r'(Sheet1!\$E\$2:\$H\$)(\d+)',lambda m:m.group(1)+str(int(m.group(2))-k),t)
        if t2!=t: parts[p]=t2.encode()
# quitar calcChain (Excel la rehace)
drop=set()
if 'xl/calcChain.xml' in parts:
    drop.add('xl/calcChain.xml')
    rels=re.sub(r'<Relationship [^>]*Target="calcChain.xml"/>','',parts['xl/_rels/workbook.xml.rels'].decode()); parts['xl/_rels/workbook.xml.rels']=rels.encode()
    ct=re.sub(r'<Override PartName="/xl/calcChain.xml"[^>]*/>','',parts['[Content_Types].xml'].decode()); parts['[Content_Types].xml']=ct.encode()
with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as zo:
    for i in infos:
        if i.filename in drop: continue
        zo.writestr(i,parts[i.filename])
print('borradas',k,'hoja',path)
