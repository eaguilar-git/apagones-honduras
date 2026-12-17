"""
Ubicar las subestaciones que nombra el CND
==========================================
Cruza los eventos de Observaciones con Referencias/circuitos.xlsx (circuitos de
distribucion con coordenadas) y deja en Salidas/ubicaciones.csv la tabla de
equivalencias, cada fila con la fuente de donde salio y su nivel de confianza.

Las coordenadas del archivo son de los CIRCUITOS, no del edificio de la
subestacion: marcan donde esta la gente conectada. Para un mapa de quien se
queda sin luz eso es lo correcto, pero hay que rotularlo asi.

Uso:
    python3 ubicar_subestaciones.py
"""

import math
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from extraer_ens_cnd import subestaciones_de  # noqa: E402

BASE_DIR = Path(__file__).resolve().parent.parent
EVENTOS = BASE_DIR / "Salidas" / "ENS_CND.xlsx"
CIRCUITOS = BASE_DIR / "Referencias" / "circuitos.xlsx"
SALIDA = BASE_DIR / "Salidas" / "ubicaciones.csv"

TIPOS_APAGON = [
    "Desconexion por criterios de calidad y seguridad", "Falla en transmision",
    "Falla en transformador", "Desconexion / racionamiento de carga",
    "Falla en interconexion regional",
    "Desconexion automatica por baja frecuencia (EDACBF)",
    "Desconexion por falla", "Mantenimiento programado", "Perdida de generacion",
]

# Alias confirmados contra el municipio que trae circuitos.xlsx.
ALIAS = {
    "SUYAPA": "SUY", "TONCONTIN": "TON", "CIRCUNVALACION": "CIR",
    "BERMEJO": "BER", "ISLETAS": "ISL", "VILLANUEVA": "VNU",
    "LA VICTORIA": "LVI", "AMARATECA": "AMT", "ZAMORANO": "ZAM",
    "ZAMORANOL": "ZAM", "SANTA MARTA": "SMT", "BELLAVISTA": "BVI",
    "CARACOL": "CAR", "RIO NANCE": "RNA", "LA PUERTA": "LPT",
    "CHICHICASTE": "CHI", "CERRO DE HULA": "CDH", "MASCA": "MAS",
    "TERMICA SULZER": "TSZ", "LAINEZ": "LNZ", "LA LEONA": "LLN",
    "EL PROGRESO": "PGR", "PROGRESO": "PGR", "COMAYAGUA": "CYG",
    "SIGUATEPEQUE": "SGT", "CHOLOMA": "CHM", "YORO": "YOR",
    "MORAZAN": "MOR", "BONITO ORIENTAL": "BOR", "CATACAMAS": "CAT",
    "TELA": "TEL", "ERANDIQUE": "ERA", "JUTICALPA": "JUT",
    "JUTICALPA II": "JUT", "SAN ISIDRO": "SIS", "CEIBA TERMICA": "CTE",
    "COYOLES CENTRAL": "CCE", "GUAYMAS": "GUA", "MIRAFLORES": "MFL",
    "LAS FLORES": "LFL", "SANTA FE": "SFE",
}

# Nombres que NO son subestaciones de distribucion: son plantas de generacion,
# por eso no estan en un archivo de circuitos. Van en otra capa del mapa.
GENERACION = {
    "CANAVERAL", "RIO LINDO", "PATUCA III", "LA VEGONA", "EL BIJAGUAL",
    "TOCOA ENERGY", "PECSA", "TERMICA ALSTHOM", "EL NISPERO", "NISPERO",
    "EL CAJON", "CHIRIPA", "AGUA CALIENTE", "LA ENSENADA",
}

# Casos que no doy por buenos sin confirmacion humana.
DUDOSOS = {
    "LOS PRADOS": "PRD puede ser Los Prados de Tegucigalpa, pero en el archivo "
                  "PRD cae en Choluteca. Confirmar cual es.",
    "PANALUYA": "PNU figura en Distrito Central; Panaluya esta en la frontera "
                "con Guatemala. Confirmar.",
    "LEON": "Sin codigo claro en el archivo.",
    "MERENDON": "Sin codigo claro en el archivo.",
    "SANDINO": "Sin codigo claro en el archivo.",
    "CALPULES": "Sin codigo claro en el archivo.",
}


def sin_tildes(s):
    return "".join(c for c in unicodedata.normalize("NFD", str(s or ""))
                   if unicodedata.category(c) != "Mn").upper().strip()


def utm16n_a_latlon(este, norte):
    """UTM zona 16N (WGS84) a grados. Serie inversa de Snyder.

    Va en Python puro a proposito: pyproj no esta disponible en todos los
    entornos donde corre esto y es la unica cuenta que hace falta.
    """
    a, f, k0 = 6378137.0, 1 / 298.257223563, 0.9996
    e2 = f * (2 - f)
    ep2 = e2 / (1 - e2)
    lon0 = math.radians(-87.0)                 # meridiano central de la zona 16

    x, y = este - 500000.0, norte
    M = y / k0
    mu = M / (a * (1 - e2 / 4 - 3 * e2 ** 2 / 64 - 5 * e2 ** 3 / 256))
    e1 = (1 - math.sqrt(1 - e2)) / (1 + math.sqrt(1 - e2))
    phi1 = (mu
            + (3 * e1 / 2 - 27 * e1 ** 3 / 32) * math.sin(2 * mu)
            + (21 * e1 ** 2 / 16 - 55 * e1 ** 4 / 32) * math.sin(4 * mu)
            + (151 * e1 ** 3 / 96) * math.sin(6 * mu)
            + (1097 * e1 ** 4 / 512) * math.sin(8 * mu))
    s, c_ = math.sin(phi1), math.cos(phi1)
    C1 = ep2 * c_ ** 2
    T1 = math.tan(phi1) ** 2
    N1 = a / math.sqrt(1 - e2 * s ** 2)
    R1 = a * (1 - e2) / (1 - e2 * s ** 2) ** 1.5
    D = x / (N1 * k0)
    lat = phi1 - (N1 * math.tan(phi1) / R1) * (
        D ** 2 / 2
        - (5 + 3 * T1 + 10 * C1 - 4 * C1 ** 2 - 9 * ep2) * D ** 4 / 24
        + (61 + 90 * T1 + 298 * C1 + 45 * T1 ** 2 - 252 * ep2 - 3 * C1 ** 2)
        * D ** 6 / 720)
    lon = lon0 + (
        D - (1 + 2 * T1 + C1) * D ** 3 / 6
        + (5 - 2 * C1 + 28 * T1 - 3 * C1 ** 2 + 8 * ep2 + 24 * T1 ** 2)
        * D ** 5 / 120) / math.cos(phi1)
    return math.degrees(lat), math.degrees(lon)


def cargar_circuitos():
    """circuitos.xlsx con las coordenadas pasadas de UTM 16N a lat/lon."""
    c = pd.read_excel(CIRCUITOS)
    coords = [utm16n_a_latlon(e, n)
              for e, n in zip(c.LONGITUD.values, c.LATITUD.values)]
    c["lat"] = [p[0] for p in coords]
    c["lon"] = [p[1] for p in coords]
    fuera = ((c.lat < 12.9) | (c.lat > 16.6) | (c.lon < -89.4) | (c.lon > -83.1))
    if fuera.any():
        print(f"AVISO: {fuera.sum()} puntos caen fuera de Honduras, se descartan.")
        c = c[~fuera]
    return c


def aprender_del_corpus(ev, codigos):
    """'Danli (DAN T432/T433)' ensena que Danli = DAN."""
    pat = re.compile(
        r"([A-ZÁÉÍÓÚÑ][\wÁÉÍÓÚÑáéíóúñ]*"
        r"(?:\s+(?:de|del|la|el)?\s*[A-ZÁÉÍÓÚÑ][\wÁÉÍÓÚÑáéíóúñ]*){0,3})"
        r"\s*\(\s*([A-Z]{3})\s*(?:T|UM)?\s*\d*")
    pares = defaultdict(Counter)
    for t in ev["texto"].astype(str):
        for nombre, cod in pat.findall(t):
            if cod in codigos:
                pares[sin_tildes(nombre)][cod] += 1
    return {n: cs.most_common(1)[0][0] for n, cs in pares.items()}


def main():
    for f in (EVENTOS, CIRCUITOS):
        if not f.exists():
            print(f"No encuentro {f}")
            return

    c = cargar_circuitos()
    codigos = set(c.SUBESTACION.astype(str).str.upper())
    por_codigo = c.groupby(c.SUBESTACION.str.upper()).agg(
        lat=("lat", "median"), lon=("lon", "median"),
        departamento=("Nombre_Dep", lambda s: s.dropna().mode().iloc[0]
                      if s.notna().any() else ""),
        municipio=("Nombre_Mun", lambda s: s.dropna().mode().iloc[0]
                   if s.notna().any() else ""),
        circuitos=("CIRCUITO", "nunique"))

    ev = pd.read_excel(EVENTOS, "Eventos")
    ap = ev[ev["tipo_evento"].isin(TIPOS_APAGON)]
    aprendido = aprender_del_corpus(ev, codigos)

    menciones = Counter()
    for t in ap["texto"].astype(str):
        for n in subestaciones_de(t):
            menciones[n] += 1

    filas = []
    for nombre, n in sorted(menciones.items(), key=lambda x: -x[1]):
        k = sin_tildes(nombre)
        if k in aprendido:
            cod, fuente, conf = aprendido[k], "aprendido del corpus", "alta"
        elif k in ALIAS:
            cod, fuente, conf = ALIAS[k], "alias confirmado", "alta"
        elif k in GENERACION:
            cod, fuente, conf = "", "planta de generacion", "otra capa"
        elif k in DUDOSOS:
            cod, fuente, conf = "", "sin resolver", "revisar"
        else:
            cod, fuente, conf = "", "sin resolver", "revisar"
        fila = {"subestacion": nombre, "menciones": n, "codigo": cod,
                "fuente": fuente, "confianza": conf, "lat": "", "lon": "",
                "departamento": "", "municipio": "", "circuitos": "",
                "nota": DUDOSOS.get(k, "")}
        if cod and cod in por_codigo.index:
            r = por_codigo.loc[cod]
            fila.update(lat=round(r.lat, 5), lon=round(r.lon, 5),
                        departamento=r.departamento, municipio=r.municipio,
                        circuitos=int(r.circuitos))
        filas.append(fila)

    df = pd.DataFrame(filas)
    SALIDA.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(SALIDA, index=False, encoding="utf-8-sig")

    ubic = (df.lat != "").sum()
    print(f"{len(df)} nombres citados por el CND")
    print(f"  {ubic} con coordenada")
    print(f"  {(df.confianza == 'otra capa').sum()} son plantas de generacion")
    print(f"  {(df.confianza == 'revisar').sum()} sin resolver, marcados para revisar")
    print(f"\nTabla: {SALIDA}")
    sr = df[df.confianza == "revisar"]
    if len(sr):
        print("\nRevisar a mano:")
        for _, r in sr.iterrows():
            print(f"  {r.subestacion:<22} {r.menciones:>3} menciones  {r.nota}")


# --------------------------------------------------------------------------
# API para los tableros
# --------------------------------------------------------------------------

def indice_ubicaciones(ev):
    """(puntos de circuitos, info por codigo, funcion resolver).

    `resolver(texto)` devuelve los codigos de subestacion que menciona un
    parrafo, sea por codigo explicito ('SRS L338'), por equivalencia aprendida
    del propio corpus ('Danli (DAN T432)') o por alias confirmado.
    """
    c = cargar_circuitos()
    codigos = set(c.SUBESTACION.astype(str).str.upper())

    agrupado = c.groupby(c.SUBESTACION.str.upper()).agg(
        lat=("lat", "median"), lon=("lon", "median"),
        departamento=("Nombre_Dep", lambda s: s.dropna().mode().iloc[0]
                      if s.notna().any() else ""),
        municipio=("Nombre_Mun", lambda s: s.dropna().mode().iloc[0]
                   if s.notna().any() else ""),
        circuitos=("CIRCUITO", "nunique"))

    # nombre legible: el que mas use el CND, si no el municipio
    aprendido = aprender_del_corpus(ev, codigos)
    bonito = {}
    for nombre, cod in aprendido.items():
        bonito.setdefault(cod, nombre.title())
    for nombre, cod in ALIAS.items():
        bonito.setdefault(cod, nombre.title())

    por_codigo = {}
    for cod, r in agrupado.iterrows():
        por_codigo[cod] = {
            "nombre": bonito.get(cod) or (r.municipio or cod),
            "lat": round(float(r.lat), 5), "lon": round(float(r.lon), 5),
            "departamento": r.departamento or "", "municipio": r.municipio or "",
            "circuitos": int(r.circuitos),
        }

    def resolver(texto):
        t = str(texto or "")
        cods = {m for m in re.findall(r"\b([A-Z]{3})\b", t) if m in codigos}
        for n in subestaciones_de(t):
            k = sin_tildes(n)
            if k in aprendido:
                cods.add(aprendido[k])
            elif k in ALIAS and ALIAS[k] in codigos:
                cods.add(ALIAS[k])
        return sorted(cods)

    puntos = [[round(float(la), 4), round(float(lo), 4)]
              for la, lo in zip(c.lat, c.lon)]
    return puntos, por_codigo, resolver


if __name__ == "__main__":
    main()
