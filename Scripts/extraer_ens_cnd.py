"""
Extractor de Informes Diarios del CND — v3
==========================================
Lee los PDF "INFORME DIARIO DDMMYY.pdf" y genera ENS_CND.xlsx.

NUEVO en v3 (vs v2):
  - Hoja "Eventos": cada apagon / desconexion descrito en OBSERVACIONES
    (pagina 4) con hora de inicio y fin, MW de carga y de generacion perdida,
    linea / subestacion / circuito / zona, tension y tipo de evento.
    Esta es la CAUSA REAL de cada apagon, no solo el bucket agregado.
  - Hoja "Indisponibilidades": tabla INDISPONIBILIDADES RELEVANTES (pagina 3)
    con unidad, MW, causa en texto y fecha de restablecimiento.
  - Hoja "Archivos": control de que PDF ya se proceso (base del incremental).
  - Maneja PDF corruptos y archivos que no son PDF sin abortar la corrida.

Instalacion (una vez):
    pip3 install pdfplumber pandas openpyxl

Uso:
    python3 extraer_ens_cnd.py            # incremental (solo PDF nuevos)
    python3 extraer_ens_cnd.py --rehacer  # reprocesa todo el historico
"""

import itertools
import re
import sys
import unicodedata
import warnings
from datetime import datetime
from pathlib import Path

import pandas as pd
import pdfplumber

# Estructura del proyecto (las rutas se resuelven desde la ubicacion de este
# archivo, asi que la carpeta completa se puede mover o renombrar sin tocar
# el codigo):
#   Informes_diarios_CND/
#       PDFs/     <- los informes descargados
#       Scripts/  <- este archivo
#       Salidas/  <- ENS_CND.xlsx
BASE_DIR = Path(__file__).resolve().parent.parent
CARPETA_PDF = BASE_DIR / "PDFs"
CARPETA_SALIDA = BASE_DIR / "Salidas"
SALIDA = CARPETA_SALIDA / "ENS_CND.xlsx"

NUM = r"([\d,]+\.?\d*)"

# Parrafos de OBSERVACIONES que son texto fijo, no eventos.
BOILERPLATE = (
    "El grafico de curva de demanda",
    "El grafico de la curva de demanda",
    "Las unidades del Cajon",
    "Los datos de",
    "Signo de interconexion",
)

MESES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}


# --------------------------------------------------------------------------
# utilidades
# --------------------------------------------------------------------------

def sin_tildes(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s or "")
                   if unicodedata.category(c) != "Mn")


def a_num(s):
    if s is None:
        return None
    try:
        return float(str(s).replace(",", ""))
    except ValueError:
        return None


def fecha_desde_nombre(nombre: str):
    """'INFORME DIARIO 060726.pdf' -> date(2026,7,6)"""
    m = re.search(r"(\d{2})(\d{2})(\d{2})", nombre)
    if m:
        d, mes, aa = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return datetime(2000 + aa, mes, d).date()
        except ValueError:
            return None
    return None


def lineas_con_posicion(pagina, top_min=115):
    """[(top, texto, x0_primera_palabra, [palabras])] agrupadas por renglon."""
    ws = [w for w in pagina.extract_words() if w["top"] > top_min]
    ws.sort(key=lambda w: (round(w["top"], 0), w["x0"]))
    salida = []
    for top, grp in itertools.groupby(ws, key=lambda w: round(w["top"], 0)):
        g = list(grp)
        txt = " ".join(w["text"] for w in g).strip()
        if txt:
            salida.append((top, txt, g[0]["x0"], g))
    return salida


def buscar_pagina(pdf, marcador: str):
    """Devuelve la primera pagina cuyo texto contiene el marcador."""
    for pagina in pdf.pages:
        if marcador in (pagina.extract_text() or ""):
            return pagina
    return None


# --------------------------------------------------------------------------
# PAGINA 1 — resumen diario (igual que v2)
# --------------------------------------------------------------------------

def extraer_resumen(texto: str, ruta: Path) -> dict:
    fila = {"archivo": ruta.name, "fecha": fecha_desde_nombre(ruta.name)}

    m = re.search(r"D[ée]ficit\s+Generaci[óo]n\s+" + NUM, texto)
    fila["ens_deficit_generacion_mwh"] = a_num(m.group(1)) if m else None

    m = re.search(r"Criterios\s+Calidad,?\s+Seguridad\s+y\s+" + NUM, texto)
    fila["ens_criterios_calidad_mwh"] = a_num(m.group(1)) if m else None

    m = re.search(r"Mantenimiento\s+y/o\s+fallas\s+Transmisi[óo]n\s+" + NUM, texto)
    fila["ens_fallas_td_mwh"] = a_num(m.group(1)) if m else None

    totales = re.findall(r"\bTotal\s+" + NUM, texto)
    fila["ens_total_mwh"] = a_num(totales[-1]) if totales else None

    parte = texto.split("PROYECCIÓN")[0].split("PROYECCION")[0]
    patron_pico = (r"Hora pico de la {} (\d{{1,2}}:\d{{2}}) " +
                   NUM + r" " + NUM + r" " + NUM + r" " + NUM + r" " + NUM + r" " + NUM)

    for clave, etiqueta in (("manana", "mañana"), ("noche", "noche")):
        m = re.search(patron_pico.format(etiqueta), parte)
        if m:
            hora, _disp_int, _exp, _imp, disp_tot, dem, cns = m.groups()
            fila[f"hora_pico_{clave}"] = hora
            fila[f"disponibilidad_total_{clave}_mw"] = a_num(disp_tot)
            fila[f"demanda_pico_{clave}_mw"] = a_num(dem)
            fila[f"carga_no_suplida_{clave}_mw"] = a_num(cns)
            if a_num(disp_tot) and a_num(dem):
                margen = a_num(disp_tot) - a_num(dem)
                fila[f"margen_reserva_{clave}_mw"] = round(margen, 2)
                fila[f"margen_reserva_{clave}_pct"] = round(100 * margen / a_num(dem), 2)
        else:
            for c in (f"hora_pico_{clave}", f"disponibilidad_total_{clave}_mw",
                      f"demanda_pico_{clave}_mw", f"carga_no_suplida_{clave}_mw",
                      f"margen_reserva_{clave}_mw", f"margen_reserva_{clave}_pct"):
                fila[c] = None
    return fila


# --------------------------------------------------------------------------
# PAGINA 3 — INDISPONIBILIDADES RELEVANTES
# --------------------------------------------------------------------------

def _bordes_columnas(ws, W):
    """Bordes izquierdos de las columnas de la tabla, deducidos de la propia
    pagina. Los informes del CND no siempre usan las mismas coordenadas, asi
    que no se pueden fijar posiciones a mano."""
    from collections import Counter

    xs = Counter(round(w["x0"]) for w in ws)
    dominantes = sorted(x for x, c in xs.items() if c >= 3)
    if not dominantes:
        return None

    x_unidad = dominantes[0]

    derecha = [(x, xs[x]) for x in dominantes if x > 0.40 * W]
    x_fecha = max(derecha, key=lambda t: t[1])[0] if derecha else round(0.535 * W)

    nums = Counter(round(w["x0"]) for w in ws
                   if re.fullmatch(r"\d{1,3}\.\d{2}", w["text"])
                   and x_unidad + 5 < w["x0"] < x_fecha - 20)
    if not nums:
        return None
    x_mw = nums.most_common(1)[0][0]

    cand = [x for x in dominantes if x_mw + 8 <= x <= x_fecha - 30]
    x_causa = cand[0] if cand else x_mw + 28
    return x_unidad, x_mw, x_causa, x_fecha


def clasificar_causa_indisp(causa: str) -> str:
    c = sin_tildes(causa).lower()
    if "no cumplir con la fecha" in c or "no cumplio" in c:
        return "Incumplimiento de fecha de entrega"
    if "contrato" in c or "ppa" in c:
        return "Fin de contrato / PPA"
    if "overhaul" in c or "mantenimiento mayor" in c:
        return "Mantenimiento mayor"
    if "mantenimiento" in c or "orden no" in c or "orden 2" in c:
        return "Mantenimiento programado"
    if "prueba" in c:
        return "Pruebas"
    if any(k in c for k in ("falla", "disparo", "avería", "averia", "fuga",
                            "quebrad", "vibracion", "alta temperatura", "sale de linea")):
        return "Falla"
    return "Otro"


def extraer_indisponibilidades(pdf, ruta: Path, fecha) -> list[dict]:
    pagina = buscar_pagina(pdf, "INDISPONIBILIDADES")
    if pagina is None:
        return []

    W = pagina.width
    todas = pagina.extract_words()
    hdr = [w for w in todas if w["text"] == "UNIDAD"]
    top_min = (hdr[0]["top"] + 6) if hdr else 115
    ws = [w for w in todas if w["top"] > top_min]
    if not ws:
        return []

    bordes = _bordes_columnas(ws, W)
    if bordes is None:
        return []
    _x_unidad, _x_mw, x_causa, x_fecha = bordes

    filas, actual = [], None
    for _top, _txt, _x0, palabras in lineas_con_posicion(pagina, top_min):
        # Una fila nueva empieza donde aparece el valor de MW (numero con dos
        # decimales) a la izquierda de la columna CAUSA.
        num = next((w for w in palabras
                    if re.fullmatch(r"\d{1,3}\.\d{2}", w["text"])
                    and w["x0"] < x_causa - 4), None)

        if num is not None:
            if actual:
                filas.append(actual)
            unidad = " ".join(w["text"] for w in palabras if w["x0"] < num["x0"])
            causa = " ".join(w["text"] for w in palabras
                             if num["x0"] < w["x0"] < x_fecha - 4)
            fech = " ".join(w["text"] for w in palabras if w["x0"] >= x_fecha - 4)
            actual = {"archivo": ruta.name, "fecha": fecha,
                      "unidad": unidad.strip(),
                      "mw_indisponibles": a_num(num["text"]),
                      "causa": causa.strip(), "fecha_restablecimiento": fech.strip()}
        elif actual:
            izq = " ".join(w["text"] for w in palabras if w["x0"] < x_causa - 4)
            med = " ".join(w["text"] for w in palabras
                           if x_causa - 4 <= w["x0"] < x_fecha - 4)
            der = " ".join(w["text"] for w in palabras if w["x0"] >= x_fecha - 4)
            if izq:
                actual["unidad"] = (actual["unidad"] + " " + izq).strip()
            if med:
                actual["causa"] = (actual["causa"] + " " + med).strip()
            if der:
                actual["fecha_restablecimiento"] = (
                    actual["fecha_restablecimiento"] + " " + der).strip()
    if actual:
        filas.append(actual)

    for f in filas:
        f["tipo_causa"] = clasificar_causa_indisp(f["causa"])
        txt = sin_tildes(f["fecha_restablecimiento"]).lower()
        f["sin_fecha_de_entrega"] = ("no han definido" in txt or "no definido" in txt)
        f["ya_restablecida"] = bool(re.search(r"\ba\s+\d{1,2}:\d{2}\s*hrs", txt))
        m = re.search(r"(\d{1,2})\s+de\s+([a-z]+)\s+(?:de\s+)?(\d{4})", txt)
        if m and m.group(2) in MESES:
            try:
                f["indisponible_desde"] = datetime(
                    int(m.group(3)), MESES[m.group(2)], int(m.group(1))).date()
            except ValueError:
                f["indisponible_desde"] = None
        else:
            f["indisponible_desde"] = None
        # marca filas donde el nombre de unidad salio raro, para revision manual
        f["revisar"] = (not f["unidad"] or len(f["unidad"]) > 40
                        or not f["causa"])
    return filas


# --------------------------------------------------------------------------
# PAGINA 4 — OBSERVACIONES (eventos reales de apagon)
# --------------------------------------------------------------------------

def parrafos_observaciones(pdf) -> list[str]:
    pagina = buscar_pagina(pdf, "OBSERVACIONES")
    if pagina is None:
        return []
    lineas = lineas_con_posicion(pagina, top_min=115)
    parrafos, actual, prev = [], [], None
    for top, txt, _x0, _w in lineas:
        if prev is not None and top - prev >= 13 and actual:
            parrafos.append(" ".join(actual))
            actual = []
        actual.append(txt)
        prev = top
    if actual:
        parrafos.append(" ".join(actual))
    return [p.strip() for p in parrafos if p.strip()]


def valores_de_carga(texto: str):
    """(MW de carga, MWh de carga, MW de generacion) de un parrafo.

    El CND redacta el mismo dato de varias formas ("desconectar N MW de
    carga", "realizo la desconexion de N MW del circuito", "EDACBF con un
    total de N MW", "desconectar N KWh de demanda"), asi que se prueban en
    orden de mas especifico a mas general.
    """
    t = sin_tildes(texto or "")

    def primero(patrones):
        for pat in patrones:
            m = re.search(pat, t, re.I)
            if m:
                return a_num(m.group(1))
        return None

    n = r"([\d,]+\.?\d*)"
    mw = primero([
        n + r"\s*MW\b(?!h)\s+de\s+(?:carga|demanda)",
        r"desconexion\s+de\s+" + n + r"\s*MW\b(?!h)",
        r"desconect\w*\s+(?:manualmente\s+)?" + n + r"\s*MW\b(?!h)",
        r"desligue\s+de\s+" + n + r"\s*MW\b(?!h)",
        r"total\s+de\s+" + n + r"\s*MW\b(?!h)",
        r"perdida\s+de\s+(?:aproximadamente\s+)?" + n +
        r"\s*MW\b(?!h)(?!\s+de\s+generacion)",
    ])
    mwh = primero([
        n + r"\s*MWh\s+de\s+(?:carga|demanda)",
        r"desconect\w*\s+" + n + r"\s*MWh",
        r"desligue\s+de\s+" + n + r"\s*MWh",
        n + r"\s*MWh\s+segun\s+CCSD",
    ])
    if mwh is None:
        m = re.search(n + r"\s*KWh\s+de\s+(?:carga|demanda)", t, re.I)
        if m and a_num(m.group(1)) is not None:
            mwh = round(a_num(m.group(1)) / 1000, 3)
    gen = primero([
        n + r"\s*MW\s+de\s+generacion",
        r"perdida\s+de\s+(?:aproximadamente\s+)?" + n +
        r"\s*MW\s+de\s+generacion",
    ])
    return mw, mwh, gen


# En los informes la prosa va en minuscula y los nombres propios en mayuscula,
# asi que la capitalizacion es la senal mas fiable para saber donde termina el
# nombre de la subestacion y empieza la explicacion.
_PAL = r"(?:[A-ZÁÉÍÓÚÑ][\wÁÉÍÓÚÑáéíóúñ'’]*|[IVX]{1,4}\b|\d{1,2}\b)"
_NEXO = r"(?:de|del|la|el|los|las)"
_NOMBRE = _PAL + r"(?:\s+(?:" + _NEXO + r"\s+)?" + _PAL + r"){0,3}"
_LISTA = _NOMBRE + r"(?:\s*(?:,|\sy\s|\se\s)\s*" + _NOMBRE + r")*"

_NO_SON_NOMBRES = {
    "criterios", "calidad", "seguridad", "desempeno", "transmision", "linea",
    "lineas", "radial", "transformador", "circuito", "circuitos", "energizada",
    "perdida", "apertura", "falla", "horas", "mw", "kv", "utcd", "enee", "eor",
    "sin", "esta", "este", "operacion", "mencionadas", "afectadas", "sube",
}

_ALIAS_SE = {
    "oja de agua": "Ojo de Agua", "zamoranol": "Zamorano",
    "la entrada copan": "La Entrada", "la entrada a copan": "La Entrada",
    "santa rosa de copan": "Santa Rosa", "chichayote": "Chinchayote",
    "bonito orien": "Bonito Oriental", "bonito orienta": "Bonito Oriental",
    "nispero": "El Níspero", "progreso": "El Progreso",
}


def _titulo_se(n: str) -> str:
    """Title case que respeta numerales romanos y nexos en minuscula."""
    fuera = []
    for i, p in enumerate(n.split()):
        if re.fullmatch(r"[IVXivx]{1,4}", p):
            fuera.append(p.upper())
        elif i and p.lower() in ("de", "del", "la", "el", "los", "las", "y"):
            fuera.append(p.lower())
        else:
            fuera.append(p[:1].upper() + p[1:])
    return " ".join(fuera)


def subestaciones_de(texto: str) -> list:
    """Subestaciones nombradas en un parrafo de Observaciones.

    Devuelve una lista: un mismo evento suele nombrar varias, sea porque afecto
    a un grupo ("subestaciones de Juticalpa, Catacamas y Terrero Blanco") o
    porque la linea que fallo une dos ("L412, subestacion Morazan - subestacion
    Yoro"). Los codigos de equipo (DAN T432, SUY T61) se descartan.
    """
    t = re.sub(r"\bS/E\s+", "subestación ", str(texto or ""), flags=re.I)
    salida = []
    for m in re.finditer(r"subestaci(?:ón|on|ones)\s+(?:de\s+)?", t, re.I):
        lista = re.match(_LISTA, t[m.end():])
        if not lista:
            continue
        for parte in re.split(r",|\sy\s|\se\s", lista.group(0)):
            n = parte.strip(" .,;:-)(")
            n = re.sub(r"\s*\b[A-Z]{2,4}\s*(?:T|UM)\s*\d{2,4}\b", "", n).strip()
            if not n or len(n) < 3:
                continue
            if re.fullmatch(r"[A-Z]{1,4}\s*(?:T|UM)?\s*\d{1,4}", n):
                continue
            k = sin_tildes(n).lower()
            if k in _NO_SON_NOMBRES:
                continue
            salida.append(_ALIAS_SE.get(k, _titulo_se(n)))
    vistos, unicas = set(), []
    for s in salida:
        if sin_tildes(s).lower() not in vistos:
            vistos.add(sin_tildes(s).lower())
            unicas.append(s)
    return unicas


def clasificar_evento(p: str) -> str:
    t = sin_tildes(p).lower()
    if re.match(r"^\s*(no envi|no report|no entreg|no se recib|no se report)", t):
        return "Dato de produccion no reportado"
    if "edacbf" in t or "baja frecuencia" in t:
        return "Desconexion automatica por baja frecuencia (EDACBF)"
    if "interconexion" in t and re.search(r"disparo|falla|apertura|eor", t):
        return "Falla en interconexion regional"
    if "criterios de calidad" in t or "ccsd" in t:
        return "Desconexion por criterios de calidad y seguridad"
    if "transformador" in t and re.search(r"apertura|falla|disparo", t):
        return "Falla en transformador"
    if re.search(r"apertura|falla|disparo", t) and re.search(r"linea|transmision", t):
        return "Falla en transmision"
    if re.search(r"desconect|desligue|desconexion", t):
        return "Desconexion por falla" if re.search(r"falla|apertura", t) \
            else "Desconexion / racionamiento de carga"
    if re.search(r"apertura|falla|disparo", t):
        return "Falla en transmision"
    if "perdida de" in t and "generacion" in t:
        return "Perdida de generacion"
    if "mantenimiento" in t:
        return "Mantenimiento programado"
    if "embalse" in t:
        return "Nota de embalse"
    return "Otra observacion"


def extraer_evento(p: str, ruta: Path, fecha) -> dict:
    t = sin_tildes(p)
    ev = {"archivo": ruta.name, "fecha": fecha, "tipo_evento": clasificar_evento(p)}

    horas = re.findall(r"\b(\d{1,2}:\d{2})\b", p)
    ev["hora_inicio"] = horas[0] if horas else None
    ev["hora_fin"] = horas[1] if len(horas) > 1 else None
    if ev["hora_inicio"] and ev["hora_fin"]:
        try:
            h1 = datetime.strptime(ev["hora_inicio"], "%H:%M")
            h2 = datetime.strptime(ev["hora_fin"], "%H:%M")
            mins = (h2 - h1).total_seconds() / 60
            ev["duracion_min"] = round(mins if mins >= 0 else mins + 1440)
        except ValueError:
            ev["duracion_min"] = None
    else:
        ev["duracion_min"] = None

    ev["mw_carga"], ev["mwh_carga"], ev["mw_generacion"] = valores_de_carga(p)

    m = re.search(r"(\d{2,3})\s*kV", t)
    ev["tension_kv"] = int(m.group(1)) if m else None

    lineas = re.findall(r"\bL[-\s]?(\d{3,4})\b", t)
    ev["linea"] = ", ".join("L" + x for x in dict.fromkeys(lineas)) or None

    # el nombre de la subestacion termina donde arranca la explicacion
    corte = (r"(?=\s+(?:por|para|debido|al\s+quedar|quedando|y\s+se|luego"
             r"|de\s+subestacion)\b|[.;])")
    m = re.search(r"subestacion(?:es)?\s+(?:de\s+)?(.+?)" + corte, t, re.I)
    ev["subestaciones"] = m.group(1).strip()[:200] if m else None

    m = re.search(r"circuito[s]?\s+(.+?)" + corte, t, re.I)
    ev["circuitos"] = m.group(1).strip()[:200] if m else None

    m = re.search(r"zona\s+([a-z\s]{3,25}?)(?:[.,;]|\s+(?:de|del|por|con|y)\s)", t, re.I)
    ev["zona"] = m.group(1).strip().lower() if m else None

    ev["radial"] = "radial" in t.lower()
    m = re.search(r"[Ee]nergizad[ao][^.]*?(\d{1,2}:\d{2})", t)
    ev["hora_reposicion"] = m.group(1) if m else None

    ev["texto"] = p
    return ev


def extraer_eventos(pdf, ruta: Path, fecha) -> list[dict]:
    salida = []
    for p in parrafos_observaciones(pdf):
        # descarta glifos sueltos y fragmentos sin contenido real
        if len(re.sub(r"[^A-Za-zÁÉÍÓÚÑáéíóúñ]", "", p)) < 20:
            continue
        cabeza = sin_tildes(p)[:45]
        if any(b in cabeza for b in BOILERPLATE):
            continue
        salida.append(extraer_evento(p, ruta, fecha))
    return salida


# --------------------------------------------------------------------------
# orquestacion
# --------------------------------------------------------------------------

def energia_producida(texto: str):
    """MWh producidos en el dia, de la pagina 2 (PRODUCCION BRUTA POR TIPO).

    El grafico de dona trae cada tipo como 'MWh (pct%)' y el total en el
    centro, sin porcentaje. Si el total no aparece se estima dividiendo la
    suma de los tipos rotulados entre la suma de sus porcentajes.
    """
    if not texto or "PRODUCCI" not in sin_tildes(texto).upper():
        return None
    partes = [(float(v.replace(",", "")), float(pct)) for v, pct in
              re.findall(r"([\d,]+\.\d{2})\s*\((\d+(?:\.\d+)?)\s*%\)", texto)]
    sueltos = [float(v.replace(",", "")) for v in
               re.findall(r"(?<![\d,.])([\d,]{4,}\.\d{2})(?!\s*\()", texto)]
    suma = sum(v for v, _ in partes)
    pct = sum(p for _, p in partes)
    estimado = suma / (pct / 100) if partes and pct > 50 else None
    # el total es el suelto que mejor coincide con lo que implican los porcentajes
    if estimado:
        cerca = [v for v in sueltos if abs(v - estimado) / estimado < 0.03]
        if cerca:
            return round(max(cerca), 2)
        return round(estimado, 2)
    return None


def procesar_pdf(ruta: Path):
    """Devuelve (resumen, eventos, indisponibilidades). Lanza excepcion si falla."""
    with pdfplumber.open(ruta) as pdf:
        fecha = fecha_desde_nombre(ruta.name)
        resumen = extraer_resumen(pdf.pages[0].extract_text() or "", ruta)
        if len(pdf.pages) > 1:
            resumen["energia_producida_mwh"] = energia_producida(
                pdf.pages[1].extract_text() or "")
        eventos = extraer_eventos(pdf, ruta, fecha)
        indisp = extraer_indisponibilidades(pdf, ruta, fecha)
    return resumen, eventos, indisp


def leer_hoja(nombre: str) -> pd.DataFrame:
    try:
        return pd.read_excel(SALIDA, sheet_name=nombre)
    except Exception:
        return pd.DataFrame()


def cargar_previo(rehacer: bool):
    """Devuelve (diario, eventos, indisp, procesados). Vacio si se rehace."""
    vacio = (pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), set())
    if rehacer or not SALIDA.exists():
        return vacio
    try:
        diario = leer_hoja("Diario")
        archivos = leer_hoja("Archivos")
        # sin la hoja Archivos el Excel viene de v2: no trae Eventos ni
        # Indisponibilidades, asi que se reprocesa todo una sola vez.
        if diario.empty or archivos.empty or "archivo" not in archivos.columns:
            print("El Excel existente no tiene las hojas nuevas (v2). "
                  "Se reprocesa todo el historico una vez.")
            return vacio
        diario["fecha"] = pd.to_datetime(diario["fecha"], errors="coerce").dt.date
        return (diario.dropna(subset=["fecha"]), leer_hoja("Eventos"),
                leer_hoja("Indisponibilidades"), set(archivos["archivo"]))
    except Exception as exc:
        print(f"AVISO: no se pudo leer el Excel anterior ({exc}). Se reprocesa todo.")
        return vacio


def agregar(df: pd.DataFrame, periodo: str) -> pd.DataFrame:
    d = df.copy()
    d["fecha"] = pd.to_datetime(d["fecha"])
    if periodo == "semana":
        d["periodo"] = d["fecha"].dt.strftime("%G-S%V")
    elif periodo == "mes":
        d["periodo"] = d["fecha"].dt.strftime("%Y-%m")
    else:
        d["periodo"] = d["fecha"].dt.strftime("%Y")

    g = d.groupby("periodo")
    out = pd.DataFrame({
        "dias_con_datos": g["fecha"].count(),
        "ens_total_mwh": g["ens_total_mwh"].sum(),
        "ens_deficit_generacion_mwh": g["ens_deficit_generacion_mwh"].sum(),
        "ens_criterios_calidad_mwh": g["ens_criterios_calidad_mwh"].sum(),
        "ens_fallas_td_mwh": g["ens_fallas_td_mwh"].sum(),
        "dias_con_deficit_generacion": g["ens_deficit_generacion_mwh"]
            .apply(lambda s: int((s.fillna(0) > 0).sum())),
        "demanda_pico_max_mw": g[["demanda_pico_manana_mw", "demanda_pico_noche_mw"]]
            .max().max(axis=1),
        "margen_reserva_noche_min_mw": g["margen_reserva_noche_mw"].min(),
        "margen_reserva_noche_prom_pct": g["margen_reserva_noche_pct"].mean().round(2),
        "carga_no_suplida_pico_prom_mw": g[["carga_no_suplida_manana_mw",
                                            "carga_no_suplida_noche_mw"]]
            .mean().mean(axis=1).round(2),
    })
    return out.reset_index()


def resumen_eventos(ev: pd.DataFrame, periodo: str) -> pd.DataFrame:
    """Conteo de eventos y MW perdidos por periodo y tipo."""
    if ev.empty:
        return pd.DataFrame()
    d = ev.copy()
    d["fecha"] = pd.to_datetime(d["fecha"], errors="coerce")
    d = d.dropna(subset=["fecha"])
    d["periodo"] = (d["fecha"].dt.strftime("%Y-%m") if periodo == "mes"
                    else d["fecha"].dt.strftime("%Y"))
    g = d.groupby(["periodo", "tipo_evento"])
    out = pd.DataFrame({
        "eventos": g.size(),
        "mw_carga_total": g["mw_carga"].sum().round(2),
        "mw_generacion_total": g["mw_generacion"].sum().round(2),
        "duracion_prom_min": g["duracion_min"].mean().round(1),
    }).reset_index()
    return out.sort_values(["periodo", "eventos"], ascending=[True, False])


def elegir_informes(rutas) -> list[Path]:
    """Un informe por fecha. Si el CND publico una version corregida
    ('INFORME DIARIO_C DDMMYY.pdf') se usa esa y se descarta la original."""
    por_fecha: dict = {}
    for r in rutas:
        f = fecha_desde_nombre(r.name)
        if f is None:
            continue
        previo = por_fecha.get(f)
        if previo is None or ("DIARIO_C" in r.name.upper()
                              and "DIARIO_C" not in previo.name.upper()):
            por_fecha[f] = r
    return [por_fecha[f] for f in sorted(por_fecha)]


def main():
    rehacer = "--rehacer" in sys.argv

    CARPETA_SALIDA.mkdir(parents=True, exist_ok=True)
    pdfs = elegir_informes(p for p in CARPETA_PDF.glob("*.pdf")
                           if p.name.upper().startswith("INFORME DIARIO"))
    if not pdfs:
        print(f"No hay informes en {CARPETA_PDF}")
        return

    prev_diario, prev_ev, prev_ind, procesados = cargar_previo(rehacer)
    pendientes = [p for p in pdfs if p.name not in procesados]

    print(f"{len(pdfs)} informes en el folder, {len(procesados)} ya en el Excel, "
          f"{len(pendientes)} por procesar.")
    if not pendientes:
        print("Nada nuevo que extraer.")
        return

    resumenes, eventos, indisps, errores, ok = [], [], [], [], []
    for i, ruta in enumerate(pendientes, 1):
        try:
            r, ev, ind = procesar_pdf(ruta)
            if not r.get("fecha"):
                errores.append({"archivo": ruta.name,
                                "error": "no se pudo leer la fecha del nombre"})
                continue
            resumenes.append(r)
            eventos.extend(ev)
            indisps.extend(ind)
            ok.append({"archivo": ruta.name, "fecha": r["fecha"],
                       "eventos": len(ev), "indisponibilidades": len(ind)})
        except Exception as exc:
            errores.append({"archivo": ruta.name, "error": str(exc)})
        if i % 25 == 0:
            print(f"  {i}/{len(pendientes)} procesados...")

    if not resumenes:
        print("Ningun informe se pudo procesar. Revisa los errores.")
        for e in errores[:10]:
            print("  ", e)
        return

    def unir(previo, nuevo_lista, llaves):
        """Junta lo que ya estaba en el Excel con lo recien extraido.

        Las fechas que vuelven de leer el Excel son Timestamp de pandas y las
        que salen del nombre del PDF son datetime.date. Si se mezclan en una
        misma columna, sort_values no puede compararlas, asi que se normalizan
        las dos a date antes de ordenar.
        """
        partes = [d for d in (previo, pd.DataFrame(nuevo_lista))
                  if d is not None and not d.empty]
        if not partes:
            return pd.DataFrame()
        if len(partes) == 1:
            df = partes[0]
        else:
            # pandas avisa que en el futuro cambiara como deduce dtypes cuando
            # una columna viene toda vacia (pasa con eventos sin MW). El
            # comportamiento actual es el que queremos, asi que se silencia.
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", FutureWarning)
                df = pd.concat(partes, ignore_index=True)
        if llaves:
            df = df.drop_duplicates(subset=llaves, keep="last")
        if "fecha" in df.columns:
            df["fecha"] = pd.to_datetime(df["fecha"], errors="coerce").dt.date
        return df.sort_values("fecha").reset_index(drop=True)

    diario = unir(prev_diario, resumenes, ["archivo"])
    ev_df = unir(prev_ev, eventos, None)
    ind_df = unir(prev_ind, indisps, None)
    archivos_df = unir(pd.DataFrame(), ok, ["archivo"])
    if procesados:
        archivos_df = pd.concat(
            [pd.DataFrame({"archivo": sorted(procesados)}), archivos_df],
            ignore_index=True).drop_duplicates(subset=["archivo"], keep="last")

    fechas = pd.to_datetime(diario["fecha"])
    rango = pd.date_range(fechas.min(), fechas.max(), freq="D")
    faltantes = sorted(set(rango.date) - set(fechas.dt.date))

    with pd.ExcelWriter(SALIDA, engine="openpyxl") as xl:
        diario.to_excel(xl, sheet_name="Diario", index=False)
        if not ev_df.empty:
            ev_df.to_excel(xl, sheet_name="Eventos", index=False)
            resumen_eventos(ev_df, "mes").to_excel(
                xl, sheet_name="Eventos_Mensual", index=False)
        if not ind_df.empty:
            ind_df.to_excel(xl, sheet_name="Indisponibilidades", index=False)
        agregar(diario, "semana").to_excel(xl, sheet_name="Semanal", index=False)
        agregar(diario, "mes").to_excel(xl, sheet_name="Mensual", index=False)
        agregar(diario, "anio").to_excel(xl, sheet_name="Anual", index=False)
        archivos_df.to_excel(xl, sheet_name="Archivos", index=False)
        if faltantes:
            pd.DataFrame({"fecha_sin_informe": faltantes}).to_excel(
                xl, sheet_name="Dias_faltantes", index=False)
        if errores:
            pd.DataFrame(errores).to_excel(xl, sheet_name="Errores", index=False)

    print(f"\n{len(resumenes)} informes nuevos. Total en el Excel: {len(diario)} "
          f"({fechas.min().date()} a {fechas.max().date()})")
    print(f"Eventos de OBSERVACIONES: {len(ev_df)} | "
          f"Indisponibilidades: {len(ind_df)}")
    if faltantes:
        print(f"AVISO: {len(faltantes)} dias sin informe en el rango.")
    if errores:
        print(f"AVISO: {len(errores)} archivos con error (ver hoja Errores).")
    print(f"Excel generado: {SALIDA}")


if __name__ == "__main__":
    main()
