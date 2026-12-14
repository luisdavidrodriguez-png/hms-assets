import struct
def parse(b):
    magic=b[:15]; i=15
    asm=magic.startswith(b'ASM')
    hdr=struct.unpack('<4i',b[i:i+16]); i+=16
    recs=[]; cur=[]; names=[]
    def rd(n):
        nonlocal i; v=b[i:i+n]; i+=n; return v
    while i<len(b):
        t=b[i]; i+=1
        if t==0x02: v=rd(1)[0]
        elif t==0x03: v=struct.unpack('<h',rd(2))[0]
        elif t==0x04: v=struct.unpack('<i',rd(4))[0]
        elif t==0x05: v=struct.unpack('<f',rd(4))[0]
        elif t==0x06: v=struct.unpack('<d',rd(8))[0]
        elif t in (0x07,0x0D,0x0E): n=rd(1)[0]; v=rd(n).decode('latin-1')
        elif t==0x08: n=struct.unpack('<H',rd(2))[0]; v=rd(n).decode('latin-1')
        elif t in (0x09,0x12): n=struct.unpack('<I',rd(4))[0]; v=rd(n).decode('latin-1')
        elif t in (0x0A,0x0B,0x0F,0x10): v=None
        elif t==0x0C: v=struct.unpack('<i',rd(4))[0]
        elif t in (0x13,0x14): v=struct.unpack('<3d',rd(24))
        elif t==0x15: v=struct.unpack('<i',rd(4))[0]
        elif t==0x16: v=struct.unpack('<2d',rd(16))
        elif t==0x17: v=struct.unpack('<d',rd(8))[0]
        elif t==0x11:
            recs.append(cur); cur=[]; 
            if recs[-1] and recs[-1][0][0]==0x0D and recs[-1][0][1].startswith('End-of-'): break
            continue
        else: raise ValueError(f'tag {t:#x} at {i-1} prev {cur[-4:]}')
        cur.append((t,v))
    return hdr,recs
def name(rec):
    s=[]
    for t,v in rec:
        if t in(0x0D,0x0E): s.append(v)
        if t==0x0D: break
    return '-'.join(s)
