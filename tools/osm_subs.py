import json, math, sys
red = json.load(open(sys.argv[1])); osm = json.load(open(sys.argv[2]))
S = red["subestaciones"]
# nombre en OSM -> codigo (solo coincidencias claras por nombre o ref)
NOMBRES = {
 "Subestacion electrica El Cajon":"CJN", "Subestacion electrica Cerro de Hula CDH":"CDH",
 "Subestacion electrica Los Prados":"PRD", "La Entrada":"LEC", "Subestacion SB":"SBV",
 "Subestación Comayagua":"CYG", "Subestación Eléctrica Santa Lucía":"SLU",
 "Subestación Eléctrica El Progreso (PGR)":"PGR", "Subestacion electrica Vegona":"VEG",
 "Subestacion electrica ENEE Pavana":"PAV", "Subestacion electrica Agua Caliente (AGC)":"AGC",
 "Agua Fria":"AGF", "Nueva Nacaome":"NNC", "Subestacion electrica Toncontin":"TON",
 "Subestacion electrica Amarateca AMT":"AMT", "Subestación Suyapa":"SUY",
 "Subestación de Coyotes Central":"CCE", "Subestación Yoro":"YOR", "Subestación La Cañada":"CDA",
 "ZAM":"ZAM", "Subestacion El Bijagual":"EBI", "El Retorno":"RET", "Subestación Juticalpa 2":"JUD",
 "Subestación Juticalpa 1":"JUT", "Subestación Laínez":"LNZ", "Subestación Eléctrica Danlí (DAN)":"DAN",
 "Subestación Eléctrica Calpules":"CAL", "Subestación Eléctrica El Estadio":"EST",
 "@Subestacion Eléctrica Guaimaca":"GMC",
}
def km(a, b):
    la = math.radians((a[0]+b[0])/2)
    return math.hypot((a[0]-b[0])*111.2, (a[1]-b[1])*111.2*math.cos(la))
osm_pts = {}
for e in osm["elements"]:
    t = e.get("tags", {}); c = e.get("center") or {"lat": e.get("lat"), "lon": e.get("lon")}
    n = t.get("name") or ("@" + t["operator"] if "operator" in t else None)
    if n in NOMBRES: osm_pts[NOMBRES[n]] = (round(c["lat"], 5), round(c["lon"], 5))
out = {}
for cd, (la, lo) in sorted(osm_pts.items()):
    viejo = S.get(cd)
    d = km((viejo[1], viejo[2]), (la, lo)) if viejo else None
    out[cd] = {"lat": la, "lon": lo, "antes": [viejo[1], viejo[2]] if viejo else None, "km": round(d, 1) if d is not None else None}
json.dump(out, open(sys.argv[3], "w"), ensure_ascii=False, indent=1)
for cd, v in sorted(out.items(), key=lambda kv: -(kv[1]["km"] or 0)):
    print(cd, (S.get(cd) or ["(no esta en la red)"])[0], v["km"], "km")
