"""ACIS SAB (3DSOLID de DXF/DWG) -> malla de triángulos.
Soporta caras planas, conos/cilindros y toros; aristas rectas y elípticas (las intcurve van rectas)."""
import math, sys
import numpy as np, mapbox_earcut as earcut
sys.path.insert(0, __import__('os').path.dirname(__file__))
from sab import parse, name

SEG = 24  # segmentos por vuelta completa

def ptrs(r): return [v for t, v in r if t == 0x0C]
def vecs(r): return [np.array(v) for t, v in r if t in (0x13, 0x14)]
def dbls(r): return [v for t, v in r if t == 0x06]
def bools(r): return [t == 0x0A for t, v in r if t in (0x0A, 0x0B)]

class Solid:
    def __init__(self, b):
        self.hdr, self.R = parse(b)
        self.N = [name(r) for r in self.R]
        self.fails = []

    def pt(self, vi):
        p = ptrs(self.R[vi])[3]  # vertex: attr, extra, edge, point (int between)
        return vecs(self.R[p])[0]

    def edge_pts(self, ei):
        r = self.R[ei]; p = ptrs(r)
        sv, ev, curve = p[2], p[3], p[5]
        d = dbls(r); sp, ep = d[0], d[1]
        a, b = self.pt(sv), self.pt(ev)
        cn = self.N[curve]
        if cn != 'ellipse-curve':
            return [a, b]
        cr = self.R[curve]; c, n, maj = vecs(cr)[:3]; ratio = dbls(cr)[0]
        sense_rev = bools(r)[0] if bools(r) else False
        n = n / np.linalg.norm(n); rmaj = np.linalg.norm(maj); u = maj / rmaj; w = np.cross(n, u)
        ang = lambda q: math.atan2(np.dot(q - c, w) / ratio, np.dot(q - c, u))
        a0 = ang(a); span = ep - sp
        if span <= 0: span += 2 * math.pi
        def at(t): return c + u * rmaj * math.cos(t) + w * rmaj * ratio * math.sin(t)
        best = None
        for s in ((-1, 1) if sense_rev else (1, -1)):
            e = at(a0 + s * span); err = np.linalg.norm(e - b)
            if best is None or err < best[0] - 1e-9: best = (err, s)
        s = best[1]
        k = max(2, int(math.ceil(SEG * span / (2 * math.pi))))
        pts = [at(a0 + s * span * i / k) for i in range(k + 1)]
        pts[0], pts[-1] = a, b
        return pts

    def loop_pts(self, li):
        first = ptrs(self.R[li])[3]; ce = first; out = []; guard = 0
        while True:
            r = self.R[ce]; p = ptrs(r); edge = p[5]; rev = bools(r)[0]
            e = self.edge_pts(edge)
            if rev: e = e[::-1]
            out.extend(e[:-1]); ce = p[2]; guard += 1
            if ce == first or ce < 0 or guard > 10000: break
        return out

    def faces(self):
        body = next(i for i, n in enumerate(self.N) if n == 'body')
        bp = ptrs(self.R[body]); tr = bp[4] if len(bp) > 4 else -1
        M = None
        if tr >= 0 and self.N[tr] == 'transform':
            v = vecs(self.R[tr]); s = dbls(self.R[tr])[0]
            M = (np.array(v[:3]) * s, v[3])
        tris = []
        for fi, n in enumerate(self.N):
            if n != 'face': continue
            try:
                tris.extend(self.face_tris(fi))
            except Exception as ex:
                self.fails.append((fi, repr(ex)))
        T = np.array(tris).reshape(-1, 3)
        if M is not None: T = T @ M[0] + M[1]
        return T.reshape(-1, 3, 3)

    def face_tris(self, fi):
        r = self.R[fi]; p = ptrs(r); bl = bools(r)
        loop, surf = p[3], p[6]; rev = bl[0]
        loops = []; li = loop
        while li >= 0:
            loops.append([np.array(q) for q in self.loop_pts(li)]); li = ptrs(self.R[li])[2]
        sn = self.N[surf]; sr = self.R[surf]; V = vecs(sr)
        if sn == 'plane-surface':
            nrm = V[1] / np.linalg.norm(V[1]); nrm = -nrm if rev else nrm
            u = np.cross(nrm, [1, 0, 0] if abs(nrm[0]) < .9 else [0, 1, 0]); u /= np.linalg.norm(u); w = np.cross(nrm, u)
            uv = lambda q: (np.dot(q, u), np.dot(q, w))
            outn = lambda q: nrm
        elif sn in ('cone-surface', 'torus-surface'):
            c, ax = V[0], V[1] / np.linalg.norm(V[1])
            if sn == 'cone-surface':
                maj = V[2]; u = maj / np.linalg.norm(maj); w = np.cross(ax, u)
                def uv(q):
                    d = q - c; return (math.atan2(np.dot(d, w), np.dot(d, u)), np.dot(d, ax))
                def outn(q):
                    d = q - c; d = d - ax * np.dot(d, ax); d /= (np.linalg.norm(d) or 1); return -d if rev else d
            else:
                R0 = dbls(sr)[0]; u = np.cross(ax, [1, 0, 0] if abs(ax[0]) < .9 else [0, 1, 0]); u /= np.linalg.norm(u); w = np.cross(ax, u)
                def ring(q):
                    d = q - c; t = math.atan2(np.dot(d, w), np.dot(d, u)); return c + R0 * (u * math.cos(t) + w * math.sin(t)), t
                def uv(q):
                    rc, t = ring(q); d = q - rc; rd = (rc - c) / R0
                    return (t, math.atan2(np.dot(d, ax), np.dot(d, rd)))
                def outn(q):
                    rc, _ = ring(q); d = q - rc; d /= np.linalg.norm(d); return -d if (rev ^ (dbls(sr)[1] < 0)) else d
        else:
            raise ValueError('surface ' + sn)
        # coordenadas 2D desenrolladas por lazo
        P2 = []
        for L in loops:
            pts = [list(uv(q)) for q in L]
            if sn != 'plane-surface':
                for i in range(1, len(pts)):
                    for k in (0, 1) if sn == 'torus-surface' else (0,):
                        while pts[i][k] - pts[i - 1][k] > math.pi: pts[i][k] -= 2 * math.pi
                        while pts[i][k] - pts[i - 1][k] < -math.pi: pts[i][k] += 2 * math.pi
            P2.append(np.array(pts))
        tris = []
        closed = [abs(P[-1][0] - P[0][0]) > math.pi for P in P2] if sn != 'plane-surface' else [False] * len(P2)
        if sn != 'plane-surface' and len(loops) == 2 and all(closed):
            # banda cilíndrica entre dos círculos completos
            A, B = loops
            tris += band(A, B)
        else:
            # lazo exterior = mayor área en 2D
            areas = [abs(poly_area(P)) for P in P2]; o = int(np.argmax(areas))
            order = [o] + [i for i in range(len(P2)) if i != o]
            flat = np.vstack([P2[i] for i in order]); pts3 = [q for i in order for q in loops[i]]
            ends = np.cumsum([len(P2[i]) for i in order]).astype(np.uint32)
            idx = earcut.triangulate_float64(flat, ends).reshape(-1, 3)
            for a, b, c3 in idx: tris.append([pts3[a], pts3[b], pts3[c3]])
        # orientar cada triángulo según la normal hacia afuera
        out = []
        for t in tris:
            t = [np.array(x) for x in t]; nn = np.cross(t[1] - t[0], t[2] - t[0])
            if np.linalg.norm(nn) < 1e-12: continue
            cen = (t[0] + t[1] + t[2]) / 3
            if np.dot(nn, outn(cen)) < 0: t = [t[0], t[2], t[1]]
            out.append(t)
        return out

def poly_area(P):
    x, y = P[:, 0], P[:, 1]; return 0.5 * (np.dot(x, np.roll(y, -1)) - np.dot(y, np.roll(x, -1)))

def band(A, B):
    # une dos lazos cerrados del mismo número aproximado de puntos, alineando por cercanía
    A = list(A); B = list(B)
    j0 = int(np.argmin([np.linalg.norm(b - A[0]) for b in B])); B = B[j0:] + B[:j0]
    if len(B) > 2 and np.linalg.norm(B[1] - A[1]) > np.linalg.norm(B[-1] - A[1]): B = [B[0]] + B[1:][::-1]
    tris = []; n, m = len(A), len(B); i = j = 0
    while i < n or j < m:
        a0, a1 = A[i % n], A[(i + 1) % n]; b0, b1 = B[j % m], B[(j + 1) % m]
        if j >= m or (i < n and i / n <= j / m): tris.append([a0, a1, b0]); i += 1
        else: tris.append([a0, b1, b0]); j += 1
    return tris
