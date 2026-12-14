import sys, time, subprocess, uno
from com.sun.star.beans import PropertyValue
src, dst = sys.argv[1], sys.argv[2]
mats = {int(x) for x in sys.argv[3].split(',')}
p = subprocess.Popen(['soffice','--headless','--invisible','--norestore','--accept=socket,host=localhost,port=2099;urp;'])
ctx=None
for _ in range(60):
    try:
        local=uno.getComponentContext()
        res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2099;urp;StarOffice.ComponentContext'); break
    except Exception: time.sleep(1)
try:
    desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
    def pv(n,v):
        x=PropertyValue(); x.Name=n; x.Value=v; return x
    doc=desk.loadComponentFromURL(uno.systemPathToFileUrl(src),'_blank',0,(pv('Hidden',True),))
    sh=doc.Sheets.getByName('Sheet1')
    borrar=[]
    for r in range(2,2000):   # índice 0 = fila 1
        v=sh.getCellByPosition(4,r).getValue(); t=sh.getCellByPosition(4,r).getString()
        if not t: 
            if r>400: break
            continue
        m=int(v) if v else (int(t) if t.strip().isdigit() else None)
        if m in mats: borrar.append((r,m,sh.getCellByPosition(5,r).getString()))
    for r,m,d in sorted(borrar,reverse=True):
        sh.Rows.removeByIndex(r,1)
    doc.calculateAll()
    res=doc.Sheets.getByName('RESUMEN')
    doc.calculateAll()
    cs=set()
    for r in range(2,2000):
        if not sh.getCellByPosition(4,r).getString(): continue
        c=sh.getCellByPosition(19,r)
        t=c.getString()
        if t and not t.startswith('#') and c.getError()==0: cs.add(t)
    cats=sorted(cs)
    dp=res.getDataPilotTables()
    for n in list(dp.getElementNames()): dp.removeByName(n)
    hdr=['CATEGORIA','Suma de Valor total en ML','Suma de Costo  Ajuste','% Confiabilidad','% Error']
    for j,h in enumerate(hdr):
        c=res.getCellByPosition(j,2); c.setString(h); c.CharWeight=150
    nf=doc.NumberFormats; loc=uno.createUnoStruct('com.sun.star.lang.Locale')
    def fmt(code):
        k=nf.queryKey(code,loc,False)
        return k if k!=-1 else nf.addNew(code,loc)
    f2=fmt('#,##0.00'); fp=fmt('0.00%')
    for i,cname in enumerate(cats):
        r=3+i; R=r+1
        res.getCellByPosition(0,r).setString(cname)
        res.getCellByPosition(1,r).setFormula(f'=SUMIF($Sheet1.$T$3:$T$2000;A{R};$Sheet1.$K$3:$K$2000)')
        res.getCellByPosition(2,r).setFormula(f'=SUMIF($Sheet1.$T$3:$T$2000;A{R};$Sheet1.$S$3:$S$2000)')
        res.getCellByPosition(3,r).setFormula(f'=1-E{R}')
        res.getCellByPosition(4,r).setFormula(f'=ABS(C{R}/B{R})')
        for j,k in ((1,f2),(2,f2),(3,fp),(4,fp)): res.getCellByPosition(j,r).NumberFormat=k
    t=3+len(cats); T=t+1
    res.getCellByPosition(0,t).setString('Total general')
    res.getCellByPosition(1,t).setFormula(f'=SUM(B4:B{t})'); res.getCellByPosition(2,t).setFormula(f'=SUM(C4:C{t})')
    res.getCellByPosition(3,t).setFormula(f'=1-E{T}'); res.getCellByPosition(4,t).setFormula(f'=ABS(C{T}/B{T})')
    for j,k in ((1,f2),(2,f2),(3,fp),(4,fp)):
        c=res.getCellByPosition(j,t); c.NumberFormat=k; c.CharWeight=150
    res.getCellByPosition(0,t).CharWeight=150
    for r in range(t+1,t+12):
        for j in range(5): res.getCellByPosition(j,r).setString('')
    print('categorias',cats)
    doc.calculateAll()
    doc.storeToURL(uno.systemPathToFileUrl(dst),(pv('FilterName','Calc MS Excel 2007 XML'),))
    doc.close(True)
    for r,m,d in sorted(borrar): print('borrada fila',r+1,m,d)
    print('total',len(borrar))
    try: desk.terminate()
    except Exception: pass
    pass
finally:
    try: p.kill()
    except Exception: pass
