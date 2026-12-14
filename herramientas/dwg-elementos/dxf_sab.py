import sys
def extract(path):
    L=open(path,encoding='latin-1').read().splitlines()
    P=[(L[i].strip(),L[i+1].rstrip('\r')) for i in range(0,len(L)-1,2)]
    out=[];k=0
    while k<len(P):
        if P[k]==('2','ASM_Data') and any(P[k+m][0]=='94' for m in (1,2) if k+m<len(P)):
            m=1 if P[k+1][0]=='94' else 2
            n=int(P[k+m][1]); j=k+m+1; h=[]
            while j<len(P) and P[j][0]=='310': h.append(P[j][1].strip()); j+=1
            b=bytes.fromhex(''.join(h)); 
            if len(b)>=n and n>0: out.append(b[:n])
            k=j
        else: k+=1
    return out
if __name__=='__main__':
    for f in sys.argv[1:]:
        bs=extract(f); print(f.split('/')[-1],[len(b) for b in bs],[b[:15] for b in bs])
