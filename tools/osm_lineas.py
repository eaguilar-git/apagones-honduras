"""Corrige subestaciones con OSM y busca el trazado real de cada linea del PERT."""
import json, math, sys, heapq
red = json.load(open(sys.argv[1])); osm = json.load(open(sys.argv[2])); coin = json.load(open(sys.argv[3]))
S = {k: list(v) for k, v in red["subestaciones"].items()}
def km(a, b):
    la = math.radians((a[0]+b[0])/2)
    return math.hypot((a[0]-b[0])*111.2, (a[1]-b[1])*111.2*math.cos(la))
# 1) validar con longitudes del PERT: recta / km de la linea, antes y despues
antes = {k: (v[1], v[2]) for k, v in S.items()}
for cd, v in coin.items():
    if cd in S: S[cd][1], S[cd][2] = v["lat"], v["lon"]
despues = {k: (v[1], v[2]) for k, v in S.items()}
def malas(pos):
    n = 0
    for lid, a, b, L, kv in red["lineas"]:
        if L >= 2 and km(pos[a], pos[b]) > L * 1.15 + 1: n += 1
    return n
print("tramos imposibles (recta > largo de la linea):", "antes", malas(antes), "despues", malas(despues), "de", len(red["lineas"]))
# 1b) las que no estan en OSM y dejan lineas imposibles se mueven lo minimo
#     necesario para que cada linea quepa en su longitud del PERT
fijas = set(coin)
grado = {}
for l in red["lineas"]:
    for x in l[1:3]: grado[x] = grado.get(x, 0) + 1
ajustadas = set()
for it in range(0):  # ajuste automatico desactivado: movia nodos bien ubicados
    grad = {}
    for lid, a, b2, L, kv in red["lineas"]:
        if L < 2: continue
        pa, pb = S[a][1:3], S[b2][1:3]
        d = km(pa, pb); exceso = d - 0.95 * L
        if exceso <= 0: continue
        for x, y, sg in ((a, pb, 1), (b2, pa, 1)):
            if x in fijas: continue
            px = S[x][1:3]
            gx = grad.setdefault(x, [0.0, 0.0])
            gx[0] += exceso * (px[0] - y[0]) / max(d, 1e-6) / 111.2
            gx[1] += exceso * (px[1] - y[1]) / max(d, 1e-6) / 111.2
    if not grad: break
    # resorte hacia la ubicacion original, mas fuerte cuantas mas lineas tiene
    # el nodo: se mueve el que esta mal, no el vecino bien ubicado
    for x, gx in grad.items():
        k = 0.006 * grado[x]
        gx[0] += k * (S[x][1] - antes[x][0]); gx[1] += k * (S[x][2] - antes[x][1])
    for x, (g0, g1) in grad.items():
        S[x][1] -= 0.05 * g0; S[x][2] -= 0.05 * g1; ajustadas.add(x)
for x in ajustadas:
    S[x][1], S[x][2] = round(S[x][1], 4), round(S[x][2], 4)
print("ajustadas por longitudes:", {x: round(km(antes[x], tuple(S[x][1:3])), 1) for x in sorted(ajustadas)})
print("tramos imposibles tras ajuste:", malas({k: (v[1], v[2]) for k, v in S.items()}))

# 2) grafo de lineas OSM (solo dentro de Honduras aprox y con tension conocida o vacia)
nodos, ady = {}, {}
def nid(p):
    k = (round(p[0], 5), round(p[1], 5))
    if k not in nodos: nodos[k] = len(nodos); ady[nodos[k]] = []
    return nodos[k]
coords = {}
for e in osm["elements"]:
    v = e.get("tags", {}).get("voltage", "")
    kvs = {int(x)//1000 for x in v.split(";") if x.isdigit()} or {0}
    g = [(p["lat"], p["lon"]) for p in e["geometry"]]
    for i in range(len(g)-1):
        a, b = nid(g[i]), nid(g[i+1]); coords[a], coords[b] = g[i], g[i+1]
        d = km(g[i], g[i+1]); ady[a].append((b, d, kvs)); ady[b].append((a, d, kvs))
def cerca(p, radio):
    return [(km(p, c), n) for n, c in coords.items() if abs(c[0]-p[0]) < 0.05 and abs(c[1]-p[1]) < 0.05 and km(p, c) <= radio]
def camino(a, b, kv):
    ini = cerca(a, 2.0); fin = {n: d for d, n in cerca(b, 2.0)}
    if not ini or not fin: return None
    dist = {}; prev = {}; h = []
    for d, n in ini: dist[n] = d; heapq.heappush(h, (d, n))
    while h:
        d, n = heapq.heappop(h)
        if d > dist.get(n, 1e18): continue
        if n in fin:
            ruta = [n]
            while ruta[-1] in prev: ruta.append(prev[ruta[-1]])
            return d + fin[n], [coords[x] for x in reversed(ruta)]
        for m, w, kvs in ady[n]:
            if 0 not in kvs and kv not in kvs: continue
            nd = d + w
            if nd < dist.get(m, 1e18): dist[m] = nd; prev[m] = n; heapq.heappush(h, (nd, m))
    return None
rutas, ok = {}, 0
for lid, a, b, L, kv in red["lineas"]:
    if L < 2: continue
    r = camino(tuple(S[a][1:3]), tuple(S[b][1:3]), kv)
    if r and 0.75 * L - 2 <= r[0] <= 1.3 * L + 2:
        pts = r[1]
        # simplificar a ~1 punto cada 300 m
        sim = [pts[0]]
        for p in pts[1:-1]:
            if km(sim[-1], p) > 0.3: sim.append(p)
        sim.append(pts[-1])
        rutas[f"{lid}|{a}|{b}"] = [[round(p[0], 4), round(p[1], 4)] for p in sim]; ok += 1
print("lineas con trazado real de OSM:", ok, "de", sum(1 for l in red["lineas"] if l[4] and l[3] >= 2))
red["subestaciones"] = S
red["rutas"] = rutas
red["fuente"] = ("Lineas: ENEE, PERT 2026-2035, Anexo Tabla 1. Subestaciones: OpenStreetMap (ODbL) cuando "
                 "estan mapeadas con nombre; las demas, ubicacion aproximada a nivel de localidad (POTENCIA). "
                 "Trazados: OpenStreetMap cuando el recorrido coincide con la longitud del PERT; si no, recta.")
red["osm"] = sorted(coin)
red["ajustadas"] = sorted(ajustadas)
json.dump(red, open(sys.argv[4], "w"), ensure_ascii=False, separators=(",", ":"))
