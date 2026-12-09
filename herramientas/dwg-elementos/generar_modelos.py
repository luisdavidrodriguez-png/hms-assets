import sys, json, numpy as np
import os; sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
D=sys.argv[1]  # carpeta con los DXF
from mesher import Solid; from dxf_sab import extract
X,Y,Z=np.eye(3)
# archivo, índice del sólido de modelspace, clave, nombre, eje largo, eje arriba (en coords del DWG)
E=[('Alcantarillas cuadradas',0,'alc','Alcantarilla cuadrada',X,Z),
   ('Cercha',0,'cercha','Cercha',X,Y),
   ('Cercha rellena',0,'cercha-r','Cercha rellena',X,Y),
   ('columna emperador',0,'col-emp','Columna emperador',Z,Y),
   ('columna mensula intermedia',0,'col-mi','Columna ménsula intermedia',Z,X),
   ('columna mensula lateral',0,'col-ml','Columna ménsula lateral',Z,X),
   ('largueros',0,'larguero','Larguero',X,Z),
   ('panel vertical',0,'panel-v','Panel vertical',Z,Y),
   ('viga canoa',0,'viga-canoa','Viga canoa',Y,Z),
   ('viga nave',0,'viga-nave','Viga nave',X,Z),
   ('viga puenta hiper te',0,'viga-ht','Viga puente hiper T',X,Z),
   ('viga techo torre',1,'viga-tt','Viga techo torre',X,Z),
   ('vigas de entrepiso',1,'viga-ep','Viga de entrepiso',X,Z)]
out={}; rows=[]
for f,k,key,nm,L,U in E:
    T=Solid(extract(f'{D}/{f}.dxf')[k]).faces()
    W=np.cross(L,U); M=np.stack([L,U,W],1)  # p @ M -> (x,y,z) three
    P=T.reshape(-1,3)@M
    mn,mx=P.min(0),P.max(0); P=P-mn; P[:,0]-=(mx-mn)[0]/2; P[:,2]-=(mx-mn)[2]/2
    S=np.round(mx-mn,3)
    vol=abs(np.einsum('ij,ij->i',T[:,0],np.cross(T[:,1],T[:,2])).sum()/6)
    q=np.round(P*1000).astype(int); key2={}; V=[]; I=[]
    for p in map(tuple,q):
        if p not in key2: key2[p]=len(V); V.append(p)
        I.append(key2[p])
    out[key]={'s':S.tolist(),'p':[int(c) for p in V for c in p],'i':I}
    rows.append((key,nm,*S.tolist(),round(vol,2),round(vol*2.4,1)))
    print(f'{nm:30s} L={S[0]:6.2f} A={S[2]:5.2f} H={S[1]:5.2f}  vol={vol:6.2f} m3  ~{vol*2.4:5.1f} t  tris={len(I)//3}')
js=json.dumps(out,separators=(',',':'))
open('modelos.json','w').write(js); json.dump(rows,open('medidas.json','w'),ensure_ascii=False)
print(len(js))
