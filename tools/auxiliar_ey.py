import sys, copy, openpyxl
from openpyxl.worksheet.table import Table, TableStyleInfo
ey_path, nov_path, out = sys.argv[1:4]
# Muestra del acta EY 12/12/2026 (libro→piso 15, piso→libro 10)
AUD=[10085125,10085111,10085147,10085144,10085379,10085481,10085362,10085462,10085495,10085445,10085493,10085509,10085355,10085431,10085604,
     10085423,10085218,10085217,10085231,10085247,10087188,10085235,10085249,10085448,10085259]
ING={}   # Ingresos: todos estaban cargados en SAP (Erika, 14/12/2026)
# Descargas = consumos pendientes: Erika (desde el jueves 10-12) + Jason (viernes 11-12 al 12-12)
DES=[(10085144,15.705,'Consumo pendiente desde el jueves 10-12-2026 (Erika)'),
     (10085144,71.294,'Consumo viernes 11-12 al 12-12-2026 (Jason): Arena Río 71,294 kg'),
     (10085147,9.53,'Consumo pendiente desde el jueves 10-12-2026 (Erika)'),
     (10085147,16.970,'Consumo viernes 11-12 al 12-12-2026 (Jason): Piedra 19 16,970 kg')]
nov=openpyxl.load_workbook(nov_path)
ney=openpyxl.load_workbook(ey_path,data_only=True)
src={r[7]:r for r in ney['Auxiliar'].iter_rows(min_row=3,values_only=True) if r[7]}
ajs=[]
for r in ney['Ajustes por conteo'].iter_rows(values_only=True):
    if isinstance(r[1],int): ajs.append(dict(mat=r[1],desc=r[2],cont=r[3],ic=r[4],aux=r[5],aj=r[6],imp=r[7],razon=r[8]))
ITEMS=[a['mat'] for a in ajs]
catnov={r[0]:r[2] for r in nov['Categoria'].iter_rows(min_row=2,values_only=True) if r[0]}
def num(v):
    try: return int(v)
    except: return v
rows=[]
for a in ajs:
    m=a['mat']
    if m in src:
        r=src[m]
        rows.append([r[2],num(r[3]),num(r[4]),r[5],m,r[12],r[13],r[16],r[17],r[18],r[20],r[21]])
    else:  # 10085448: stock 0 en SAP (baja en marzo); datos maestros iguales a las demás columnas
        ref=src[10085423]; p=round(a['imp']/a['aj'],2)
        rows.append([ref[2],num(ref[3]),num(ref[4]),ref[5],m,a['desc'].upper(),'UN',p,p,0,0,0])
order={'ACERO':0,'CENTRAL DE MEZCLADO':1,'COLUMNAS':2,'TUBOS Y CUNETAS':3}
cat={r[4]:(src[r[4]][47] if r[4] in src else catnov.get(r[4],'COLUMNAS')) for r in rows}
wb=openpyxl.Workbook(); wb.remove(wb.active)
def clone_style(dst,srcc):
    dst.font=copy.copy(srcc.font); dst.fill=copy.copy(srcc.fill); dst.border=copy.copy(srcc.border)
    dst.alignment=copy.copy(srcc.alignment); dst.number_format=srcc.number_format
def widths(dst,srcws):
    for k,d in srcws.column_dimensions.items():
        if d.width: dst.column_dimensions[k].width=d.width
# ---- RESUMEN
res=wb.create_sheet('RESUMEN'); nres=nov['RESUMEN']; widths(res,nres)
# ---- Sheet1
s1=wb.create_sheet('Sheet1'); ns=nov['Sheet1']; widths(s1,ns)
for c in ns[2]:
    d=s1.cell(row=2,column=c.column,value=c.value); clone_style(d,c)
n=len(rows)+2
for col,f in (('K',f'=SUBTOTAL(9, K3:K{n})'),('R','=S1/K1'),('S',f'=SUBTOTAL(9, S3:S{n})')):
    s1[f'{col}1']=f; clone_style(s1[f'{col}1'],ns[f'{col}1'])
a_by={a['mat']:a for a in ajs}
for i,r in enumerate(rows,3):
    m=r[4]
    vals=r+[a_by[m]['cont'],
        f'=SUMIF(Logistica[CODIGO],Sheet1!E{i},Logistica[CANTIDAD])',
        f'=SUMIF(Ingresos[CODIGO],Sheet1!E{i},Ingresos[CANTIDAD])',
        f'=SUMIF(Descargas[CODIGO], Sheet1!E{i}, Descargas[CANTIDAD])',
        f'=J{i}-N{i}+O{i}-P{i}', f'=M{i}-Q{i}', f'=R{i}*H{i}',
        f'=VLOOKUP(E{i}, Categoria[], 3, FALSE)',
        f'=IF(T{i}="TUBOS Y CUNETAS", "2017CRNGAM", IF(T{i}="VIGUETAS", "2027CRNGAM", IF(T{i}="BALDOSAS", "2047CRNGAM", IF(T{i}="COLUMNAS", "2047CRNGAM", IF(T{i}="ORNAMENTALES", "2057CRNGAM", "2077CRNGAM")))))',
        f'=IF(R{i}<0, "1Baja/Faltante", "2Alta/Sobrante")', f'=ABS(R{i})']
    for j,v in enumerate(vals,1):
        d=s1.cell(row=i,column=j,value=v); clone_style(d,ns.cell(row=3,column=j))
s1.freeze_panes=ns.freeze_panes; s1.auto_filter.ref=f'A2:W{n}'
# ---- tablas auxiliares con los mismos nombres y encabezados que noviembre
def tabla(nombre_hoja,tname,data,h0=1):
    w=wb.create_sheet(nombre_hoja); sw=nov[nombre_hoja]; widths(w,sw)
    hdr=[c.value for c in sw[h0] if c.value is not None]
    for j,h in enumerate(hdr,1):
        d=w.cell(row=h0,column=j,value=h); clone_style(d,sw.cell(row=h0,column=j))
    for i,row in enumerate(data,h0+1):
        for j,v in enumerate(row,1):
            d=w.cell(row=i,column=j,value=v); clone_style(d,sw.cell(row=h0+1,column=j))
    last=max(h0+1,len(data)+h0)
    from openpyxl.utils import get_column_letter
    t=Table(displayName=tname,ref=f'A{h0}:{get_column_letter(len(hdr))}{last}')
    t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True)
    w.add_table(t); return hdr
desc={r[4]:r[5] for r in rows}
h=tabla('Ingresos pendientes','Ingresos',[[m,desc[m],q,None,'',None] for m,q in ING.items()])
tabla('Descargas pendientes','Descargas',[[m,desc[m],q,c,None] for m,q,c in DES])
tabla('No facturación Logistica','Logistica',[],h0=2)
tabla('Categoria','Categoria',[[r[4],r[5],cat[r[4]],r[4]] for r in rows])
# ---- RESUMEN (mismo formato que la dinámica de noviembre)
for j,c in enumerate(nres[3],1):
    d=res.cell(row=3,column=j,value=c.value); clone_style(d,c)
cats=sorted({cat[r[4]] for r in rows},key=lambda c:order.get(c,9))
for k,c in enumerate(cats,4):
    vals=[c,f'=SUMIF(Sheet1!$T$3:$T${n},A{k},Sheet1!$K$3:$K${n})',f'=SUMIF(Sheet1!$T$3:$T${n},A{k},Sheet1!$S$3:$S${n})',f'=1-E{k}',f'=ABS(C{k}/B{k})']
    for j,v in enumerate(vals,1):
        d=res.cell(row=k,column=j,value=v); clone_style(d,nres.cell(row=4,column=j))
t=4+len(cats)
vals=['Total general',f'=SUM(B4:B{t-1})',f'=SUM(C4:C{t-1})',f'=1-E{t}',f'=ABS(C{t}/B{t})']
for j,v in enumerate(vals,1):
    d=res.cell(row=t,column=j,value=v); clone_style(d,nres.cell(row=11,column=j))
res['A1']='AUXILIAR TOMA FÍSICA EY 12/12/2026: 10 artículos con ajuste de los 25 auditados. Arena y piedra 19 corregidas por HMS: todo lo pendiente era consumo (sin ingresos pendientes).'
res['A1'].font=copy.copy(nres['D3'].font)
# ---- Muestra EY (los 25) y comparación
mu=wb.create_sheet('Muestra EY (25)')
hdr=['N.º','Tipo de muestra','Material','Descripción','Stock SAP','Contado EY','Ajuste EY','¿Va al ajuste de EY?','Observación']
for j,v in enumerate(hdr,1):
    d=mu.cell(row=1,column=j,value=v); clone_style(d,ns.cell(row=2,column=j))
for k,m in enumerate(AUD,1):
    a=a_by.get(m); r=src.get(m)
    stock=r[18] if r else 0; des_=(r[12] if r else a['desc'].upper())
    if a and a['aj']: va='Sí'; ob=a['razon'].split('\n')[0]
    elif a: va='No'; ob='Ajuste 0: traslado a Activos Fijos (comentario AF de EY)'
    else: va='No'; ob='Sin diferencia en el conteo de EY'
    row=[k,'Libro → piso' if k<=15 else 'Piso → libro',m,des_,stock,a['cont'] if a else None,a['aj'] if a else 0,va,ob]
    for j,v in enumerate(row,1):
        d=mu.cell(row=k+1,column=j,value=v); clone_style(d,ns.cell(row=3,column=6 if j in (4,9) else 10))
        if j in (1,2,3,8): d.number_format='General'
for col,w in zip('ABCDEFGHI',[5,14,12,42,13,13,13,20,60]): mu.column_dimensions[col].width=w
cp=wb.create_sheet('Comparación EY')
hdr=['Material','Descripción','Contado EY','Ingreso / Consumo EY','Ajuste EY','Ajuste HMS (este auxiliar)','Diferencia','Importe EY','Costo HMS (este auxiliar)']
for j,v in enumerate(hdr,1):
    d=cp.cell(row=1,column=j,value=v); clone_style(d,ns.cell(row=2,column=j))
fila={r[4]:i for i,r in enumerate(rows,3)}
for k,a in enumerate(ajs,2):
    m=a['mat']
    row=[m,desc[m],a['cont'],a['ic'],a['aj'],f'=Sheet1!R{fila[m]}',f'=F{k}-E{k}',a['imp'],f'=Sheet1!S{fila[m]}']
    for j,v in enumerate(row,1):
        d=cp.cell(row=k,column=j,value=v); clone_style(d,ns.cell(row=3,column={1:5,2:6,8:19,9:19}.get(j,18)))
for col,w in zip('ABCDEFGHI',[12,42,13,14,13,15,12,16,16]): cp.column_dimensions[col].width=w
wb.active=1
wb.save(out); print('ok',len(rows))
