"""
Tablero web de apagones — CND
=============================
Lee Salidas/ENS_CND.xlsx y escribe Salidas/Tablero_Apagones.html: una pagina
autocontenida (sin internet salvo las tipografias) con filtros de fecha,
causa y zona, graficos y la tabla de eventos.

Uso:
    python3 tablero_web.py
"""

import base64
import json
import re
import unicodedata
from pathlib import Path

import pandas as pd

from costo_ens import (CENS_CREE, CENS_CRIE, CENS_IMPREVISTO, CRIE_ESCALONES, FUENTE_CREE, FUENTE_CRIE,
                       costo_crie_escalonado, demanda_diaria)
from extraer_ens_cnd import valores_de_carga
from ubicar_subestaciones import indice_ubicaciones

BASE_DIR = Path(__file__).resolve().parent.parent
ENTRADA = BASE_DIR / "Salidas" / "ENS_CND.xlsx"
SALIDA = BASE_DIR / "Salidas" / "Tablero_Apagones.html"
DEPARTAMENTOS = BASE_DIR / "Referencias" / "honduras_departamentos.json"
RED = BASE_DIR / "Referencias" / "red_transmision.json"

# causas fisicas que el CND menciona en el texto de Observaciones
CAUSAS_FISICAS = [
    ("Vegetación", r"[áa]rbol|vegetaci|rama[s]?\b|maleza|bamb[uú]"),
    ("Incendio o quema", r"incendio|quema|fuego"),
    ("Lluvia o tormenta", r"lluvi|tormenta|descarga[s]? atmosf|rayo|tempestad|viento"),
    ("Daño en equipo o estructura", r"aislador|cruce[t]?a?|estructura|conductor|poste|torre"),
    ("Animal", r"animal|\baves?\b|zopilote|iguana|garrobo|ardilla|serpiente"),
    ("Vandalismo o robo", r"vandal|robo|hurto"),
]
NOMBRE_DEPTO = {"Bay Islands": "Islas de la Bahía"}


def causas_fisicas(texto):
    t = sin_tildes(str(texto or "")).lower()
    return [n for n, pat in CAUSAS_FISICAS if re.search(sin_tildes(pat), t)]


def cargar_red():
    if not RED.exists():
        return {"subestaciones": {}, "lineas": []}
    r = json.loads(RED.read_text(encoding="utf-8"))
    return {"subestaciones": r["subestaciones"], "lineas": r["lineas"],
            "rutas": r.get("rutas", {}), "osm": r.get("osm", [])}


def cargar_indisponibilidades(x, fechas):
    """Unidades fuera de servicio por dia: [dia, unidad, MW, tipo]."""
    if "Indisponibilidades" not in x.sheet_names:
        return {"u": [], "t": [], "r": []}
    i = pd.read_excel(x, "Indisponibilidades")
    i = i[~i["ya_restablecida"].fillna(False).astype(bool)]
    i = i.dropna(subset=["mw_indisponibles", "unidad"])
    i["fecha"] = pd.to_datetime(i["fecha"]).dt.strftime("%Y-%m-%d")
    # un mismo nombre aparece con y sin tilde: se agrupa sin tildes y se
    # muestra la grafia mas comun, en mayusculas iniciales
    i["unidad"] = i["unidad"].astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    clave = i["unidad"].map(lambda u: sin_tildes(u).upper())
    grafia = i.groupby(clave)["unidad"].agg(
        lambda s: max(s.value_counts().items(),
                      key=lambda kv: (any(ord(ch) > 127 for ch in kv[0]), kv[1]))[0])
    i["unidad"] = clave.map(grafia).str.title().str.replace(r"\bU(\d)", r"U\1", regex=True)
    i = i[i["fecha"].isin(fechas)]
    pos = {f: k for k, f in enumerate(fechas)}
    unidades = sorted(i["unidad"].unique())
    tipos = sorted(i["tipo_causa"].fillna("Otro").unique())
    iu = {u: k for k, u in enumerate(unidades)}
    it = {t: k for k, t in enumerate(tipos)}
    filas = [[pos[r.fecha], iu[r.unidad], round(float(r.mw_indisponibles), 1),
              it[r.tipo_causa if isinstance(r.tipo_causa, str) else "Otro"]]
             for r in i.itertuples()]
    return {"u": unidades, "t": tipos, "r": filas}


def cargar_departamentos():
    """Contornos simplificados de los 18 departamentos (geoBoundaries / OSM)."""
    if not DEPARTAMENTOS.exists():
        return []
    datos = json.loads(DEPARTAMENTOS.read_text(encoding="utf-8"))
    return [{"n": NOMBRE_DEPTO.get(d["n"], d["n"]), "r": d["r"]}
            for d in datos["departamentos"]]

TIPOS_APAGON = [
    "Desconexion por criterios de calidad y seguridad",
    "Falla en transmision",
    "Falla en transformador",
    "Desconexion / racionamiento de carga",
    "Falla en interconexion regional",
    "Desconexion automatica por baja frecuencia (EDACBF)",
    "Desconexion por falla",
    "Mantenimiento programado",
    "Perdida de generacion",
]

BONITO = {
    "Desconexion por criterios de calidad y seguridad": "Criterios de calidad y seguridad",
    "Falla en transmision": "Falla en transmisión",
    "Falla en transformador": "Falla en transformador",
    "Desconexion / racionamiento de carga": "Racionamiento de carga",
    "Falla en interconexion regional": "Falla en interconexión regional",
    "Desconexion automatica por baja frecuencia (EDACBF)": "Baja frecuencia (EDACBF)",
    "Desconexion por falla": "Desconexión por falla",
    "Mantenimiento programado": "Mantenimiento programado",
    "Perdida de generacion": "Pérdida de generación",
}


def sin_tildes(s):
    return "".join(c for c in unicodedata.normalize("NFD", str(s or ""))
                   if unicodedata.category(c) != "Mn")


def normalizar_zona(z):
    if not isinstance(z, str) or not z.strip():
        return None
    t = sin_tildes(z).lower().strip()
    t = re.sub(r"^(de|del|la|el)\s+", "", t)
    primera = t.split()[0] if t.split() else ""
    for clave, etiqueta in (("orient", "Oriente"), ("occident", "Occidente"),
                            ("litoral", "Litoral Atlántico"), ("sur", "Sur"),
                            ("norte", "Norte"), ("centro", "Centro")):
        if primera.startswith(clave) or clave in primera:
            return etiqueta
    return None


def normalizar_se(s):
    if not isinstance(s, str) or not s.strip():
        return None
    t = re.sub(r"\s*\([^)]*\)", "", s).strip(" .,-")
    t = re.split(r"\s+y\s+transformador|\s*-\s*subestacion", t)[0].strip(" .,-")
    return t.title() if len(t) > 2 else None


def limpio(v, dec=2):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    return round(float(v), dec)



def rellenar_carga(ev: pd.DataFrame) -> pd.DataFrame:
    """Recalcula MW / MWh desde el texto cuando la columna viene vacia.

    Permite aprovechar la lectura mejorada sin reprocesar los PDF: el parrafo
    completo ya esta guardado en la columna 'texto'.
    """
    ev = ev.copy()
    faltan = ev["mw_carga"].isna() & ev["mwh_carga"].isna()
    for i in ev.index[faltan]:
        mw, mwh, gen = valores_de_carga(ev.at[i, "texto"])
        if mw is not None:
            ev.at[i, "mw_carga"] = mw
        if mwh is not None:
            ev.at[i, "mwh_carga"] = mwh
        if gen is not None and pd.isna(ev.at[i, "mw_generacion"]):
            ev.at[i, "mw_generacion"] = gen
    return ev


def construir_datos():
    x = pd.ExcelFile(ENTRADA)
    d = pd.read_excel(x, "Diario")
    ev = rellenar_carga(pd.read_excel(x, "Eventos"))

    d["fecha"] = pd.to_datetime(d["fecha"])
    d = d.sort_values("fecha")
    demanda, _ = demanda_diaria(d)
    d["dem_mwh"] = demanda
    d["cx"] = [costo_crie_escalonado(e, m) for e, m in zip(d["ens_total_mwh"], demanda)]
    dias = [{
        "f": r["fecha"].strftime("%Y-%m-%d"),
        "t": limpio(r["ens_total_mwh"]), "td": limpio(r["ens_fallas_td_mwh"]),
        "c": limpio(r["ens_criterios_calidad_mwh"]),
        "g": limpio(r["ens_deficit_generacion_mwh"]),
        "dem": limpio(r["demanda_pico_noche_mw"]),
        "e": limpio(r["dem_mwh"]),
        "mar": limpio(r["margen_reserva_noche_mw"]),
        "cx": round(r["cx"]), "pr": limpio(100 * (r["ens_total_mwh"] or 0) / r["dem_mwh"], 3),
    } for _, r in d.iterrows()]

    ev["fecha"] = pd.to_datetime(ev["fecha"])
    ap = ev[ev["tipo_evento"].isin(TIPOS_APAGON)].sort_values("fecha")

    # ubicacion: codigos de subestacion por evento, y el mapa base
    try:
        circuitos, subestaciones, resolver = indice_ubicaciones(ev)
    except Exception as exc:
        print(f"AVISO: sin mapa ({exc}). Falta Referencias/circuitos.xlsx.")
        circuitos, subestaciones, resolver = [], {}, lambda t: []
    eventos = []
    for _, r in ap.iterrows():
        lineas = (re.findall(r"L\d{3,4}", r["linea"])
                  if isinstance(r["linea"], str) else [])
        eventos.append({
            "f": r["fecha"].strftime("%Y-%m-%d"),
            "tp": BONITO.get(r["tipo_evento"], r["tipo_evento"]),
            "hi": r["hora_inicio"] if isinstance(r["hora_inicio"], str) else None,
            "hf": r["hora_fin"] if isinstance(r["hora_fin"], str) else None,
            "h": limpio(r["duracion_min"] / 60 if pd.notna(r["duracion_min"]) else None),
            "mw": limpio(r["mw_carga"]), "mwh": limpio(r["mwh_carga"]),
            "mg": limpio(r["mw_generacion"]),
            "kv": int(r["tension_kv"]) if pd.notna(r["tension_kv"]) else None,
            "ln": lineas, "se": normalizar_se(r["subestaciones"]),
            "zo": normalizar_zona(r["zona"]),
            "se_cods": resolver(r["texto"]),
            "cf": causas_fisicas(r["texto"]),
            "tx": re.sub(r"\s+", " ", str(r["texto"]))[:600],
        })

    # donde OpenStreetMap tiene la subestacion mapeada con nombre, se usa ese
    # punto en vez de la mediana de sus circuitos
    red = cargar_red()
    for cod in red["osm"]:
        if cod in subestaciones and cod in red["subestaciones"]:
            _, la, lo = red["subestaciones"][cod]
            subestaciones[cod] = {**subestaciones[cod], "lat": la, "lon": lo, "osm": True}

    usados = {c for e in eventos for c in e["se_cods"]}
    return {"dias": dias, "eventos": eventos,
            "tipos": [BONITO[t] for t in TIPOS_APAGON
                      if (ap["tipo_evento"] == t).any()],
            "circuitos": circuitos,
            "deptos": cargar_departamentos(),
            "red": red,
            "ind": cargar_indisponibilidades(x, [di["f"] for di in dias]),
            "causas_fisicas": [n for n, _ in CAUSAS_FISICAS],
            "cens": {"cree": CENS_CREE, "crie": CENS_CRIE, "imp": CENS_IMPREVISTO,
                     "escalones": [[t * 100, v] for t, v in CRIE_ESCALONES],
                     "url_cree": FUENTE_CREE, "url_crie": FUENTE_CRIE},
            "subestaciones": {k: v for k, v in subestaciones.items()
                              if k in usados},
            "actualizado": d["fecha"].max().strftime("%d/%m/%Y")}


CABEZA = r"""<title>Apagones del SIN · Potencia Honduras</title>
<meta name="robots" content="noindex, nofollow, noarchive, nosnippet, noimageindex">
<meta name="googlebot" content="noindex, nofollow">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500;600&family=Lato:wght@400;700;900&family=Outfit:wght@500;600;700;800&display=swap">
<style>
:root{
  /* marca Potencia Honduras: rojo #9b0202, cian #00adef, oro #ffde59 */
  --rojo:#9b0202; --cian:#00adef; --oro:#ffde59; --oro-tinta:#8a6d00;
  --ground:#f8fafc; --panel:#ffffff; --panel-2:#eef2f6; --line:#e5e9f0;
  --ink:#1a2332; --ink-2:#3a4759; --ink-3:#6b7a8f;
  --s1:#00a3e0; --s2:#9b0202; --s3:#e0ad00; --s4:#6d4fb3;
  --crit:#c01818; --warn:#e0ad00; --good:#1a8870;
  --sombra:0 1px 2px rgba(16,20,24,.06), 0 8px 24px -16px rgba(16,20,24,.28);
  color-scheme:light;
}
@media (prefers-color-scheme:dark){
  :root:not([data-theme="light"]){
    --ground:#0e131b; --panel:#161d28; --panel-2:#202938; --line:#2a3445;
    --ink:#eef2f6; --ink-2:#a9b4c3; --ink-3:#7a889b;
    --s1:#29bdf5; --s2:#e2453f; --s3:#f0c42c; --s4:#a98be8; --oro-tinta:#f0c42c;
    --sombra:0 1px 2px rgba(0,0,0,.4), 0 8px 24px -16px rgba(0,0,0,.7);
    color-scheme:dark;
  }
}
:root[data-theme="dark"]{
  --ground:#0e131b; --panel:#161d28; --panel-2:#202938; --line:#2a3445;
  --ink:#eef2f6; --ink-2:#a9b4c3; --ink-3:#7a889b;
  --s1:#29bdf5; --s2:#e2453f; --s3:#f0c42c; --s4:#a98be8; --oro-tinta:#f0c42c;
  --sombra:0 1px 2px rgba(0,0,0,.4), 0 8px 24px -16px rgba(0,0,0,.7);
  color-scheme:dark;
}
*{box-sizing:border-box}
body{
  margin:0; background:var(--ground); color:var(--ink);
  font-family:"Lato",-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;
  font-size:14px; line-height:1.5; -webkit-font-smoothing:antialiased;
}
.marca-barra{background:var(--rojo); color:#fff}
.marca-barra .dentro{max-width:1360px; margin:0 auto; padding:14px 22px;
  display:flex; align-items:center; justify-content:space-between; gap:16px; flex-wrap:wrap}
.marca-barra img{height:34px; width:auto; display:block}
.marca-barra a{color:#fff; text-decoration:none; font-size:12px; font-weight:700;
  letter-spacing:.06em; text-transform:uppercase; opacity:.92}
.marca-barra a:hover{opacity:1; text-decoration:underline}
.marca-franja{height:4px; background:linear-gradient(90deg, var(--oro) 0 22%, var(--cian) 22% 100%)}
.envoltura{max-width:1360px; margin:0 auto; padding:28px 22px 64px;
  display:flex; flex-direction:column; gap:18px}
.eyebrow{margin:0; font-size:11px; font-weight:600; letter-spacing:.13em;
  text-transform:uppercase; color:var(--ink-3)}
h1{margin:4px 0 2px; font-family:"Outfit",sans-serif; font-size:clamp(24px,3.2vw,36px);
  font-weight:800; letter-spacing:-.015em; text-wrap:balance}
.sub{margin:0; color:var(--ink-2); font-size:13px}
h2{margin:0; font-family:"Outfit",sans-serif; font-size:15px; font-weight:700; letter-spacing:-.005em}

/* ---------- filtros ---------- */
.barra{position:sticky; top:0; z-index:30; background:var(--panel);
  border:1px solid var(--line); border-radius:10px; padding:12px 14px;
  display:flex; flex-wrap:wrap; gap:14px; align-items:flex-end;
  box-shadow:var(--sombra)}
.campo{display:flex; flex-direction:column; gap:4px}
.campo.crece{flex:1 1 200px; min-width:170px}
label{font-size:10px; font-weight:600; letter-spacing:.1em;
  text-transform:uppercase; color:var(--ink-3)}
input[type="date"],input[type="search"]{
  font:inherit; font-size:13px; color:var(--ink); background:var(--panel);
  border:1px solid var(--line); border-radius:7px; padding:7px 9px; min-height:34px}
input[type="search"]{width:100%}
input:focus-visible,button:focus-visible{outline:2px solid var(--s1); outline-offset:2px}
.presets{display:flex; gap:6px; flex-wrap:wrap; padding-bottom:1px}
.btn{font:inherit; font-size:12px; font-weight:500; color:var(--ink-2);
  background:var(--panel-2); border:1px solid transparent; border-radius:7px;
  padding:7px 11px; cursor:pointer; min-height:34px; white-space:nowrap}
.btn:hover{color:var(--ink); border-color:var(--line)}
.btn[aria-pressed="true"]{background:var(--rojo); border-color:var(--rojo); color:#fff}
.fila-chips{display:flex; flex-wrap:wrap; gap:6px; align-items:center}
.fila-chips .etq{font-size:10px; font-weight:600; letter-spacing:.1em;
  text-transform:uppercase; color:var(--ink-3); margin-right:2px}
.chip{font:inherit; font-size:12px; background:var(--panel); color:var(--ink-2);
  border:1px solid var(--line); border-radius:999px; padding:4px 11px;
  cursor:pointer; display:inline-flex; align-items:center; gap:6px}
.chip:hover{color:var(--ink)}
.chip[aria-pressed="true"]{background:var(--ink); border-color:var(--ink); color:var(--ground)}
.chip .pt{width:7px; height:7px; border-radius:50%; background:var(--ink-3)}
.chip[aria-pressed="true"] .pt{background:var(--ground)}

/* ---------- filtros desplegables, seleccion multiple ---------- */
.filtros-dd{display:flex; flex-wrap:wrap; gap:8px; position:sticky; top:var(--barra-h,0px); z-index:29;
  background:var(--ground); padding:10px 0; margin:-10px 0}
.nav-sec{flex:1 0 100%; display:flex; gap:4px; overflow-x:auto; scrollbar-width:none; order:-1}
.nav-sec a{flex:none; font-size:12.5px; font-weight:600; color:var(--ink-2); text-decoration:none;
  padding:6px 11px; border-radius:999px}
.nav-sec a:hover{color:var(--ink); background:var(--panel-2)}
.nav-sec a.activa{background:var(--ink); color:var(--ground)}
.bloque{display:flex; flex-direction:column; gap:16px; scroll-margin-top:var(--pegado-h,0px)}
.bloque + .bloque{margin-top:18px; padding-top:22px; border-top:1px solid var(--line)}
.bloque-cab{display:flex; flex-direction:column; gap:4px}
.bloque-t{margin:0; font-size:12px; font-weight:700; letter-spacing:.1em; text-transform:uppercase; color:var(--rojo)}
.bloque-h{margin:0; font-family:Outfit,system-ui,sans-serif; font-size:clamp(19px,2.2vw,25px); font-weight:600;
  line-height:1.25; color:var(--ink); max-width:62ch}
.bloque-h:empty{display:none}
.hallazgos{margin:0; padding:0; list-style:none; counter-reset:hz; border-top:2px solid var(--ink)}
.hallazgos li{counter-increment:hz; border-bottom:1px solid var(--line)}
.hallazgos a{display:grid; grid-template-columns:34px 1fr; column-gap:10px; padding:14px 2px 15px;
  color:var(--ink); text-decoration:none; font-size:14.5px; line-height:1.45}
.hallazgos a::before{content:counter(hz, decimal-leading-zero); grid-column:1; grid-row:1 / 3; font:600 22px/1 Outfit,system-ui,sans-serif;
  color:var(--c,var(--rojo)); padding-top:2px}
.hallazgos span{grid-column:2}
.hallazgos small{grid-column:2; display:block; margin-bottom:3px; font-size:10.5px; font-weight:700; letter-spacing:.1em;
  text-transform:uppercase; color:var(--ink-3)}
.hallazgos a:hover small{color:var(--ink)}
.hallazgos a:hover{background:linear-gradient(90deg, var(--panel-2), transparent)}
.filtros-dd.pegado{box-shadow:0 8px 14px -12px rgba(0,0,0,.35)}
.dd{position:relative}
.dd summary{list-style:none; cursor:pointer; display:flex; align-items:center; gap:8px;
  font-size:12.5px; background:var(--panel); border:1px solid var(--line); border-radius:8px;
  padding:8px 32px 8px 12px; min-height:38px; position:relative; user-select:none}
.dd summary::-webkit-details-marker{display:none}
.dd summary::after{content:""; position:absolute; right:12px; top:50%; width:7px; height:7px;
  border-right:1.6px solid var(--ink-3); border-bottom:1.6px solid var(--ink-3);
  transform:translateY(-70%) rotate(45deg)}
.dd[open] summary::after{transform:translateY(-25%) rotate(-135deg)}
.dd summary:focus-visible{outline:2px solid var(--s1); outline-offset:2px}
.dd-et{font-size:10px; font-weight:600; letter-spacing:.08em; text-transform:uppercase; color:var(--ink-3)}
.dd-v{color:var(--ink-2); max-width:190px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap}
.dd.activo summary{border-color:var(--ink)}
.dd.activo .dd-v{color:var(--ink); font-weight:600}
.dd-panel{position:absolute; z-index:30; top:calc(100% + 4px); left:0; min-width:230px; max-width:min(340px,92vw);
  max-height:330px; overflow:auto; background:var(--panel); border:1px solid var(--line);
  border-radius:10px; padding:6px; box-shadow:0 10px 30px rgba(0,0,0,.14); display:flex; flex-direction:column; gap:1px}
.dd-panel .chip{border:0; border-radius:6px; background:transparent; color:var(--ink); padding:8px 10px;
  width:100%; text-align:left; justify-content:flex-start; font-size:13px; min-height:36px}
.dd-panel .chip:hover{background:var(--panel-2)}
.dd-panel .chip::before{content:""; flex:none; width:15px; height:15px; border:1.5px solid var(--ink-3);
  border-radius:4px; box-sizing:border-box}
.dd-panel .chip[aria-pressed="true"]{background:transparent; color:var(--ink); font-weight:600}
.dd-panel .chip[aria-pressed="true"]::before{background:var(--rojo); border-color:var(--rojo);
  box-shadow:inset 0 0 0 2.5px var(--panel)}
.dd-panel .chip[aria-pressed="true"] .pt{background:var(--ink-3)}
.dd-panel .chip[data-dur]::before{border-radius:50%}
@media (max-width:600px){ .barra{position:static} .filtros-dd{top:0; gap:6px; padding:8px 0} .dd{flex:1 1 calc(33% - 6px)}
  .dd summary{min-height:34px; padding:6px 24px 6px 8px; flex-direction:column; align-items:flex-start; gap:0}
  .dd summary::after{right:9px} .dd-et{font-size:9px} .dd-v{font-size:12px; max-width:100%}
  .dd-panel{min-width:0; width:max(100%,240px)}
  .dd:nth-child(3n) .dd-panel{left:auto; right:0} }

/* ---------- alerta ---------- */
.alerta{display:flex; gap:14px; align-items:flex-start; background:var(--panel);
  border:1px solid var(--line); border-left:4px solid var(--warn);
  border-radius:10px; padding:15px 18px}
.alerta .marca{font-size:10px; font-weight:700; letter-spacing:.12em;
  text-transform:uppercase; color:var(--oro-tinta); white-space:nowrap; padding-top:2px}
.alerta p{margin:0; font-size:14.5px; max-width:78ch}
.alerta strong{font-weight:600}
@media (max-width:560px){.alerta{flex-direction:column; gap:6px}}

/* ---------- KPIs ---------- */
.kpis{display:grid; grid-template-columns:repeat(auto-fit,minmax(148px,1fr)); gap:1px;
  background:var(--line); border:1px solid var(--line); border-radius:10px;
  overflow:hidden}
.kpi{background:var(--panel); padding:14px 16px; display:flex;
  flex-direction:column; gap:3px}
.kpi .et{font-size:10.5px; font-weight:600; letter-spacing:.08em;
  text-transform:uppercase; color:var(--ink-3)}
.kpi .vl{font-family:"Outfit",sans-serif; font-size:27px; font-weight:700; letter-spacing:-.02em; line-height:1.15; white-space:nowrap}
.kpi.costo{background:linear-gradient(0deg, color-mix(in srgb, var(--oro) 16%, var(--panel)), var(--panel))}
.kpi.costo .vl{color:var(--rojo)}
@media (min-width:900px){.kpis{grid-template-columns:repeat(8,1fr)} .kpi.costo{grid-column:span 3} .kpi.costo:nth-child(11){grid-column:span 2}}
:root[data-theme="dark"] .kpi.costo .vl{color:var(--s2)}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]) .kpi.costo .vl{color:var(--s2)}}
.kpi .un{font-size:11px; color:var(--ink-3); font-weight:500}
.kpi .vl.neg{color:var(--crit)}

/* ---------- paneles y graficos ---------- */
.rejilla{display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:16px}
@media (max-width:860px){.rejilla{grid-template-columns:1fr}}
.panel{background:var(--panel); border:1px solid var(--line); border-radius:10px;
  padding:16px 18px 14px; display:flex; flex-direction:column; gap:10px;
  box-shadow:var(--sombra)}
.panel.ancho{grid-column:1 / -1}
.panel > header{display:flex; justify-content:space-between; align-items:baseline;
  gap:12px; flex-wrap:wrap}
.panel .pista{font-size:11.5px; color:var(--ink-3)}
.leyenda{display:flex; gap:16px; flex-wrap:wrap; font-size:12px; color:var(--ink-2)}
.leyenda span{display:inline-flex; align-items:center; gap:6px}
.leyenda i{width:9px; height:9px; border-radius:2px; display:inline-block}
.lienzo{width:100%; overflow:hidden}
.lienzo svg{display:block; width:100%; height:auto}
.vacio{color:var(--ink-3); font-size:13px; padding:26px 0; text-align:center}
.lienzo .se{cursor:pointer}
.lienzo .se:hover{stroke-width:2.5}
.lienzo .se.apagada{opacity:.22}
.aviso-filtro{display:flex; align-items:center; gap:10px; font-size:12.5px;
  color:var(--ink-2); background:var(--panel-2); border-radius:8px; padding:7px 12px}
.aviso-filtro button{font:inherit; font-size:12px; border:0; background:none;
  color:var(--s1); cursor:pointer; text-decoration:underline; padding:0}
.oculto{display:none}
.fila-chips .etq.sep{margin-left:10px}
.lienzo .tramo{cursor:pointer}
.lienzo .tramo:hover{stroke-opacity:1}
.calor-celda{stroke:var(--panel); stroke-width:1.5}

/* ---------- tablas ---------- */
.scroll-x{overflow-x:auto}
table{border-collapse:collapse; width:100%; font-size:12.5px}
th,td{text-align:left; padding:7px 10px; border-bottom:1px solid var(--line);
  vertical-align:top}
th{font-size:10px; font-weight:600; letter-spacing:.08em; text-transform:uppercase;
  color:var(--ink-3); position:sticky; top:0; background:var(--panel);
  border-bottom:1px solid var(--line); white-space:nowrap}
td.num,th.num{text-align:right; font-family:"IBM Plex Mono",ui-monospace,monospace;
  font-variant-numeric:tabular-nums; white-space:nowrap}
td.cod{font-family:"IBM Plex Mono",ui-monospace,monospace; white-space:nowrap}
td.desc{color:var(--ink-2); min-width:280px; max-width:520px}
tbody tr:hover{background:var(--panel-2)}
.marca-tipo{display:inline-flex; align-items:center; gap:6px; white-space:nowrap}
.marca-tipo i{width:8px; height:8px; border-radius:2px; flex:none}

/* ---------- tooltip ---------- */
.info{flex:none; width:18px; height:18px; border-radius:50%; border:1.5px solid var(--ink-3); background:transparent;
  color:var(--ink-3); font:700 11px/1 Lato,system-ui,sans-serif; font-style:italic; cursor:help; padding:0;
  display:inline-grid; place-items:center; margin-left:7px; vertical-align:2px}
.info:hover,.info:focus-visible{border-color:var(--ink); color:var(--ink); outline:none}
.tip.ancho{max-width:340px; white-space:normal; line-height:1.45}
.abre-cajon{font:inherit}
.nav-sec .abre-cajon{flex:none; font-size:12.5px; font-weight:700; color:var(--ground); background:var(--rojo);
  border:0; border-radius:6px; padding:5px 11px; cursor:pointer}
.nav-sec .abre-cajon:hover{filter:brightness(1.1)}
.pestana{position:fixed; right:0; top:50%; z-index:55; transform:translateY(-50%); writing-mode:vertical-rl;
  rotate:180deg; background:var(--rojo); color:#fff; border:0; border-radius:0 8px 8px 0; padding:14px 8px;
  font-size:12.5px; font-weight:700; letter-spacing:.06em; cursor:pointer; box-shadow:0 4px 18px -6px rgba(0,0,0,.45)}
.pestana:hover{padding-right:11px}
.velo{position:fixed; inset:0; z-index:70; background:rgba(10,15,25,.38)}
.cajon{position:fixed; top:0; right:0; bottom:0; z-index:71; width:min(440px,92vw); background:var(--ground);
  border-left:1px solid var(--line); box-shadow:-12px 0 40px -18px rgba(0,0,0,.5); overflow-y:auto;
  padding:20px 20px 28px; display:flex; flex-direction:column; gap:14px;
  transform:translateX(105%); transition:transform .22s ease; visibility:hidden}
.cajon.abierto{transform:none; visibility:visible}
@media (prefers-reduced-motion: reduce){.cajon{transition:none}}
.cajon-cab{display:flex; align-items:center; justify-content:space-between}
.cajon-x{border:0; background:var(--panel-2); color:var(--ink); width:34px; height:34px; border-radius:50%;
  font-size:22px; line-height:1; cursor:pointer}
.cajon-x:hover{background:var(--line)}
.cj-filtros{margin:0; font-size:12px; color:var(--ink-3); line-height:1.5}
.cj-filtros b{color:var(--ink-2); font-weight:700}
.cj-titular{margin:0; font:600 22px/1.25 Outfit,system-ui,sans-serif; color:var(--ink); text-wrap:balance}
.cj-cifras{margin:4px 0 0; display:grid; grid-template-columns:repeat(3,1fr); border-top:1px solid var(--line); border-bottom:1px solid var(--line)}
.cj-cifras div{padding:11px 10px 10px 0}
.cj-cifras div + div{padding-left:12px; border-left:1px solid var(--line)}
.cj-cifras dd{margin:0; font:600 21px/1.1 Outfit,system-ui,sans-serif; color:var(--ink); font-variant-numeric:tabular-nums}
.cj-cifras dt{margin-top:3px; font-size:11px; color:var(--ink-3); font-weight:600; line-height:1.3}
.cj-texto{margin:0; font-size:14px; line-height:1.55; color:var(--ink-2)}
.cj-texto b{color:var(--ink); font-weight:700}
.fondo{margin:0; padding:0; list-style:none; display:flex; flex-direction:column; gap:12px}
.fondo li{font-size:14px; line-height:1.5; color:var(--ink-2); padding-left:14px; position:relative}
.fondo li::before{content:""; position:absolute; left:0; top:.62em; width:6px; height:6px; background:var(--rojo)}
.fondo b{color:var(--ink); font-weight:700}
.fondo li > b:first-child{display:block; font-family:Outfit,system-ui,sans-serif; font-size:15px; font-weight:600; margin-bottom:1px}
.cj-sub{margin:10px 0 -6px; font-size:11px; font-weight:700; letter-spacing:.12em; text-transform:uppercase; color:var(--rojo)}
.plegable > summary{list-style:none; cursor:pointer; display:inline-flex; align-items:center; gap:8px;
  font-size:13px; font-weight:600; color:var(--ink); background:var(--panel-2); border-radius:8px;
  padding:9px 14px; min-height:38px; user-select:none}
.plegable > summary::-webkit-details-marker{display:none}
.plegable > summary::before{content:""; width:7px; height:7px; border-right:1.6px solid currentColor;
  border-bottom:1.6px solid currentColor; transform:rotate(-45deg); transition:transform .15s}
.plegable[open] > summary::before{transform:rotate(45deg)}
.plegable > summary:hover{background:var(--line)}
.plegable > summary:focus-visible{outline:2px solid var(--s1); outline-offset:2px}
.plegable .cerrar, .plegable[open] .abrir{display:none}
.plegable[open] .cerrar{display:inline}
.plegable[open] > summary{margin-bottom:12px}
.tip{position:fixed; z-index:60; pointer-events:none; background:var(--ink);
  color:var(--ground); border-radius:7px; padding:8px 11px; font-size:12px;
  line-height:1.45; box-shadow:0 6px 22px -8px rgba(0,0,0,.5); max-width:280px}
.tip b{font-weight:600}
.tip .r{display:flex; justify-content:space-between; gap:14px}
.tip .r span:last-child{font-family:"IBM Plex Mono",ui-monospace,monospace;
  font-variant-numeric:tabular-nums}
footer{color:var(--ink-3); font-size:11.5px; border-top:3px solid var(--rojo);
  padding-top:14px}
footer .firma{font-family:"Outfit",sans-serif; color:var(--ink); font-size:13px;
  font-weight:700; margin:0 0 8px}
footer a{color:var(--ink-2)}
.lienzo .depto{fill:var(--panel-2); stroke:var(--line); stroke-width:1}
.lienzo .depto-n{fill:var(--ink-3); font-size:10px; letter-spacing:.04em;
  text-transform:uppercase; pointer-events:none}
.lienzo .etq-se{paint-order:stroke; stroke:var(--panel); stroke-width:3px;
  stroke-linejoin:round; pointer-events:none}
@media (prefers-reduced-motion:no-preference){
  .btn,.chip{transition:background-color .12s ease, color .12s ease, border-color .12s ease}
}
</style>"""


CUERPO = r"""<div class="marca-barra"><div class="dentro">
  <img src="__LOGO__" alt="Potencia Honduras">
  <a href="https://potenciahonduras.asjhonduras.com/">Una iniciativa de ASJ</a>
</div></div>
<div class="marca-franja"></div>
<div class="envoltura">

<header>
  <p class="eyebrow">Tablero de apagones · datos del Centro Nacional de Despacho</p>
  <h1>Apagones del Sistema Interconectado Nacional</h1>
  <p class="sub">Reconstruido de los informes diarios del CND · datos al <span id="actualizado"></span></p>
</header>

<div class="barra">
  <div class="campo"><label for="desde">Desde</label><input type="date" id="desde"></div>
  <div class="campo"><label for="hasta">Hasta</label><input type="date" id="hasta"></div>
  <div class="campo">
    <label>Rango rapido</label>
    <div class="presets">
      <button class="btn" data-preset="30">30 dias</button>
      <button class="btn" data-preset="90">90 dias</button>
      <button class="btn" data-preset="anio" id="btn-anio">Este año</button>
    </div>
  </div>
  <div class="campo crece"><label for="buscar">Buscar</label>
    <input type="search" id="buscar" placeholder="L442, Danli, transformador..."></div>
  <div class="campo"><label>&nbsp;</label><div class="presets">
    <button class="btn" id="limpiar">Limpiar filtros</button>
    <button class="btn" id="copiar">Copiar enlace</button></div></div>
</div>

<div class="filtros-dd">
  <nav class="nav-sec" aria-label="Secciones">
    <button type="button" class="abre-cajon" aria-controls="cajon" aria-expanded="false">Resumen</button><a href="#sec-resumen" data-ir="resumen">Panorama</a><a href="#sec-donde" data-ir="donde">Dónde</a><a href="#sec-porque" data-ir="porque">Por qué</a><a href="#sec-cuando" data-ir="cuando">Cuándo</a><a href="#sec-gen" data-ir="gen">Generación</a><a href="#sec-datos" data-ir="datos">Datos</a>
  </nav>
  <details class="dd"><summary><span class="dd-et">Causa</span><span class="dd-v" data-todo="Todas">Todas</span></summary>
    <div class="dd-panel" id="chips-tipo"></div></details>
  <details class="dd"><summary><span class="dd-et">Zona</span><span class="dd-v" data-todo="Todas">Todas</span></summary>
    <div class="dd-panel" id="chips-zona"></div></details>
  <details class="dd"><summary><span class="dd-et">Tensión</span><span class="dd-v" data-todo="Todas">Todas</span></summary>
    <div class="dd-panel" id="chips-kv">
      <button class="chip" data-kv="69" aria-pressed="false">69 kV</button>
      <button class="chip" data-kv="138" aria-pressed="false">138 kV</button>
      <button class="chip" data-kv="230" aria-pressed="false">230 kV</button></div></details>
  <details class="dd"><summary><span class="dd-et">Duración</span><span class="dd-v" data-todo="Cualquiera">Cualquiera</span></summary>
    <div class="dd-panel" id="chips-dur">
      <button class="chip" data-dur="1" aria-pressed="false">Más de 1 h</button>
      <button class="chip" data-dur="4" aria-pressed="false">Más de 4 h</button></div></details>
  <details class="dd"><summary><span class="dd-et">Días</span><span class="dd-v" data-todo="Todos">Todos</span></summary>
    <div class="dd-panel" id="chips-dias">
      <button class="chip" data-sem="lab" aria-pressed="false">Entre semana</button>
      <button class="chip" data-sem="fin" aria-pressed="false">Fin de semana</button>
      <button class="chip" data-def="1" aria-pressed="false">Con déficit de generación</button></div></details>
  <details class="dd"><summary><span class="dd-et">Causa física</span><span class="dd-v" data-todo="Todas">Todas</span></summary>
    <div class="dd-panel" id="chips-cf"></div></details>
</div>

<section class="bloque" id="sec-resumen">
  <div class="bloque-cab"><h2 class="bloque-t">Panorama</h2></div>
<section class="kpis" id="kpis"></section>
<div class="rejilla">
  <article class="panel ancho">
    <header>
      <h2>Energia no suministrada por causa</h2>
      <span class="pista" id="nota-ens">Clasificación del propio CND</span>
    </header>
    <div class="leyenda" id="leyenda-ens"></div>
    <div class="lienzo" id="ch-ens"></div>
    <div class="scroll-x oculto" id="tb-ens"></div>
    <button class="btn" id="alt-ens" style="align-self:flex-start">Ver como tabla</button>
  </article>
</div>
</section>
<section class="bloque" id="sec-donde">
  <div class="bloque-cab"><h2 class="bloque-t">Dónde falla</h2><p class="bloque-h" id="h-donde"></p></div>
<div class="rejilla">
  <article class="panel ancho">
    <header>
      <h2>Dónde ocurren los incidentes</h2>
      <div class="presets" role="group" aria-label="Vista del mapa">
        <button class="btn" data-vista="se" aria-pressed="true">Subestaciones</button>
        <button class="btn" data-vista="red" aria-pressed="false">Líneas de transmisión</button>
        <button class="btn" data-vista="def" aria-pressed="false">Déficit por zona</button>
      </div>
    </header>
    <div id="vista-se">
      <div class="presets" role="group" aria-label="Tamaño de los círculos" style="margin-bottom:10px">
        <span class="pista" style="align-self:center">Tamaño por</span>
        <button class="btn" data-tam="n" aria-pressed="true">Eventos</button>
        <button class="btn" data-tam="mw">MW desconectados</button>
      </div>
      <div class="leyenda" id="leyenda-mapa"></div>
      <div id="aviso-mapa"></div>
      <div class="lienzo" id="ch-mapa"></div>
      <p class="pista" id="pie-mapa"></p>
    </div>
    <div id="vista-def" hidden>
      <div class="leyenda" id="leyenda-def"></div>
      <div class="lienzo" id="ch-def"></div>
      <p class="pista" id="pie-def"></p>
    </div>
    <div id="vista-red" hidden>
      <p class="pista" style="margin:0 0 8px">Clic en una línea para filtrar el tablero por ella.</p>
      <div class="leyenda" id="leyenda-red"></div>
      <div class="lienzo" id="ch-red"></div>
      <p class="pista" id="pie-red"></p>
    </div>
  </article>
  <article class="panel">
    <header><h2>Subestaciones mas afectadas</h2><span class="pista">Top 10</span></header>
    <div class="lienzo" id="ch-se"></div>
  </article>
  <article class="panel">
    <header><h2>Lineas con mas fallas</h2><span class="pista">Top 10</span></header>
    <div class="lienzo" id="ch-lineas"></div>
  </article>
</div>
<section class="panel">
  <header><h2>Líneas crónicas</h2><span class="pista">Las que más se repiten en el rango y cada cuánto fallan</span></header>
  <div class="scroll-x"><table id="tabla-cronicas"></table></div>
</section>
</section>
<section class="bloque" id="sec-porque">
  <div class="bloque-cab"><h2 class="bloque-t">Por qué falla</h2><p class="bloque-h" id="h-porque"></p></div>
<div class="rejilla">
  <article class="panel">
    <header><h2>Eventos por tipo</h2><span class="pista" id="n-tipos"></span></header>
    <div class="leyenda" id="leyenda-fam"></div>
    <div class="lienzo" id="ch-tipos"></div>
  </article>
  <article class="panel">
    <header><h2>Causas físicas que menciona el CND</h2><span class="pista" id="n-cf"></span></header>
    <div class="lienzo" id="ch-cf"></div>
    <p class="pista">Solo cuentan los eventos cuyo texto nombra la causa. La mayoría no la dice.</p>
  </article>
</div>
</section>
<section class="bloque" id="sec-cuando">
  <div class="bloque-cab"><h2 class="bloque-t">Cuándo y cuánto dura</h2><p class="bloque-h" id="h-cuando"></p></div>
<div class="rejilla">
  <article class="panel">
    <header><h2>Cuándo empiezan los eventos</h2><span class="pista">Hora de inicio por día de la semana</span></header>
    <div class="lienzo" id="ch-calor"></div>
    <p class="pista" id="pie-calor"></p>
  </article>
  <article class="panel">
    <header><h2>Cuánto tarda en volver la luz</h2><span class="pista">Mediana de horas por evento</span></header>
    <div class="presets" role="group" aria-label="Agrupar por">
      <button class="btn" data-rest="zo" aria-pressed="true">Por zona</button>
      <button class="btn" data-rest="tp" aria-pressed="false">Por tipo</button>
    </div>
    <div class="lienzo" id="ch-rest"></div>
    <p class="pista" id="pie-rest"></p>
  </article>
</div>
</section>
<section class="bloque" id="sec-gen">
  <div class="bloque-cab"><h2 class="bloque-t">Generación y déficit</h2><p class="bloque-h" id="h-gen"></p></div>
<div class="rejilla">
  <article class="panel ancho">
    <header>
      <h2>Generación fuera de servicio y déficit</h2>
      <span class="pista">MW indisponibles promedio (línea) y ENS por déficit de generación (barras)</span>
    </header>
    <div class="leyenda" id="leyenda-gen"></div>
    <div class="lienzo" id="ch-gen"></div>
  </article>
  <article class="panel">
    <header><h2>Unidades más tiempo fuera</h2><span class="pista">MW promedio indisponibles en el rango · Top 10</span></header>
    <div class="lienzo" id="ch-unid"></div>
  </article>
  <article class="panel">
    <header><h2>Margen de reserva en la punta nocturna</h2>
      <span class="pista">Disponibilidad menos demanda (MW)</span></header>
    <div class="lienzo" id="ch-margen"></div>
  </article>
</div>
</section>
<section class="bloque" id="sec-datos">
  <div class="bloque-cab"><h2 class="bloque-t">Datos</h2><p class="bloque-h" id="h-datos"></p></div>
<section class="panel">
  <header><h2>Detalle de eventos</h2>
    <div class="presets"><span class="pista" id="conteo-tabla" style="align-self:center"></span>
    <button class="btn" id="csv">Descargar CSV</button></div></header>
  <details class="plegable" id="pleg-tabla">
    <summary><span class="abrir">Mostrar la tabla de eventos</span><span class="cerrar">Ocultar la tabla</span></summary>
    <div class="scroll-x"><table id="tabla"></table></div>
  </details>
</section>
</section>


<button type="button" class="pestana abre-cajon" aria-controls="cajon" aria-expanded="false">Resumen</button>
<div class="velo" id="velo" hidden></div>
<aside class="cajon" id="cajon" role="dialog" aria-modal="true" aria-labelledby="cajon-t" aria-hidden="true">
  <div class="cajon-cab">
    <h2 class="bloque-t" id="cajon-t">Resumen</h2>
    <button type="button" class="cajon-x" aria-label="Cerrar resumen">×</button>
  </div>
  <p class="cj-filtros" id="cj-filtros"></p>
  <p class="cj-titular" id="h-resumen"></p>
  <dl class="cj-cifras" id="cj-cifras"></dl>
  <p class="cj-texto" id="alerta-txt"></p>
  <h3 class="cj-sub">Por qué pasa</h3>
  <ul class="fondo" id="fondo"></ul>
  <h3 class="cj-sub">Hallazgos</h3>
  <ol class="hallazgos" id="hallazgos"></ol>
</aside>

<footer>
  <p class="firma">Potencia Honduras · una iniciativa de ASJ, Asociación para una Sociedad más Justa</p>
  <p style="margin:0 0 8px">Costo de la energía no suministrada. <b>CRIE escalonado:</b>
  cada día la ENS se compara con la demanda de energía del día (producción bruta de la
  página 2 del informe más la ENS) y se cobra por tramos, como en la
  <a href="__URL_CRIE__">Resolución CRIE-44-2023</a> (vigente desde diciembre de 2023): hasta el 5% de la demanda a
  USD 508/MWh, del 5% al 10% a 1,110, del 10% al 30% a 1,570 y más allá a 2,445. Al usar el
  día completo y no la hora, el escalonado tiende a quedarse corto en las horas pico.
  <b>CREE:</b> <a href="__URL_CREE__">USD __CREE__/MWh</a>, el valor regulatorio de
  Honduras. <b>Horas sin luz por usuario:</b> la energía no suministrada dividida entre la carga media
  del rango (demanda de energía ÷ horas). Es el tiempo equivalente en que todo el país habría estado sin
  luz, suponiendo que los cortes se reparten en proporción al consumo; no cuenta clientes reales.
  <b>Corte imprevisto:</b> USD 2,143/MWh, el cuarto bloque que la misma resolución CRIE-44-2023
  calcula para Honduras y que describe como un corte de suministro imprevisto; como casi todos los
  eventos del CND son fallas no programadas, es el techo del rango. Los tres son el costo estimado
  para los usuarios, no una pérdida contable de la ENEE.</p>
  Mapas: departamentos de geoBoundaries; subestaciones y trazados de líneas de OpenStreetMap
  (© colaboradores de OpenStreetMap, ODbL) donde están mapeados; líneas del PERT 2026-2035 (ENEE).
  Fuente: informes diarios del Centro Nacional de Despacho (ENEE). La energia no
  suministrada y sus tres causas vienen de la tabla &laquo;Desconexiones y Carga No
  Suplida&raquo;; los eventos individuales, de la seccion &laquo;Observaciones&raquo; de cada
  informe. Los valores en MW y MWh son los que el CND reporta en el texto: no todos
  los eventos traen cifra.
</footer>
</div>
<div class="tip" id="tip" hidden></div>

<script>
const D = __DATOS__;

/* ---------- utilidades ---------- */
const $ = s => document.querySelector(s);
const MESES = ["ene","feb","mar","abr","may","jun","jul","ago","sep","oct","nov","dic"];
const nf = (v, d=0) => v==null || isNaN(v) ? "—" :
  v.toLocaleString("es-HN",{minimumFractionDigits:d, maximumFractionDigits:d});
const tinta = n => getComputedStyle(document.documentElement).getPropertyValue(n).trim();
const pelar = s => (s||"").toString().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
function fechaCorta(f){
  const [a,m,d] = f.split("-");
  return d + " " + MESES[+m-1] + " " + a.slice(2);
}
function etiquetaBucket(k, modo){
  if(modo==="mes"){ const [a,m]=k.split("-"); return MESES[+m-1]+" "+a.slice(2); }
  return fechaCorta(k);
}

const FAMILIAS = [
  {id:"falla", nombre:"Fallas de red", color:"--s2",
   test:t => /falla|interconexi/i.test(t)},
  {id:"deficit", nombre:"Déficit de generación", color:"--s4",
   test:t => /racionamiento|frecuencia|p[eé]rdida de generaci/i.test(t)},
  {id:"desconexion", nombre:"Desconexion de carga", color:"--s1",
   test:t => /criterios|desconexi/i.test(t)},
  {id:"otro", nombre:"Mantenimiento y otros", color:"--s3", test:() => true},
];
const familia = t => FAMILIAS.find(f => f.test(t));

/* ---------- estado ---------- */
const st = {desde:null, hasta:null, tipos:new Set(), zonas:new Set(), ses:new Set(), q:"", tam:"n", vista:"se",
            kv:new Set(), dur:0, sem:"", def:false, cf:new Set(), rest:"zo"};
const DIA_SEM = f => new Date(f+"T00:00:00").getDay();   // 0 = domingo
const finde = f => { const d = DIA_SEM(f); return d===0 || d===6; };
const DEFICIT = new Set(D.dias.filter(d => (d.g||0) > 0).map(d => d.f));
const diaOk = f => (!st.sem || (st.sem==="fin") === finde(f)) && (!st.def || DEFICIT.has(f));
const CENS = D.cens;
const usdM = mwh => "USD " + nf(mwh*CENS.cree/1e6, 1) + " M";
const ZONAS = [...new Set(D.eventos.map(e=>e.zo).filter(Boolean))].sort();

const dias = () => D.dias.filter(d => d.f>=st.desde && d.f<=st.hasta && diaOk(d.f));
function eventos(){
  return D.eventos.filter(e =>
    e.f>=st.desde && e.f<=st.hasta && diaOk(e.f) &&
    (st.kv.size===0 || (e.kv && st.kv.has(String(e.kv)))) &&
    (!st.dur || (e.h!=null && e.h >= st.dur)) &&
    (st.cf.size===0 || (e.cf||[]).some(c => st.cf.has(c))) &&
    (st.tipos.size===0 || st.tipos.has(e.tp)) &&
    (st.zonas.size===0 || (e.zo && st.zonas.has(e.zo))) &&
    (st.ses.size===0 || (e.se_cods||[]).some(c => st.ses.has(c))) &&
    (!st.q || pelar(e.tx+" "+e.tp+" "+(e.se||"")+" "+(e.zo||"")+" "+e.ln.join(" ")).includes(st.q)));
}

/* ---------- tooltip ---------- */
const tip = $("#tip");
function verTip(ev, html){
  tip.innerHTML = html; tip.hidden = false;
  const r = tip.getBoundingClientRect();
  let x = ev.clientX + 14, y = ev.clientY - r.height - 12;
  if(x + r.width > innerWidth - 8) x = ev.clientX - r.width - 14;
  if(y < 8) y = ev.clientY + 18;
  tip.style.left = x+"px"; tip.style.top = y+"px";
}
const ocultarTip = () => { tip.hidden = true; };
document.addEventListener("scroll", ocultarTip, true);

/* ---------- helpers svg ---------- */
const esc = s => (s||"").toString().replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
function ejes(lo, hi, n){
  const bruto = (hi-lo)/n || 1;
  const pot = Math.pow(10, Math.floor(Math.log10(bruto)));
  const paso = [1,2,2.5,5,10].map(m=>m*pot).find(v=>v>=bruto) || 10*pot;
  const ini = Math.floor(lo/paso)*paso, fin = Math.ceil(hi/paso)*paso;
  const vals = [];
  for(let v=ini; v<=fin+paso/1000; v+=paso) vals.push(+v.toFixed(6));
  return {vals, lo:ini, hi:fin};
}
function techo(v){
  if(v<=0) return 1;
  const p = Math.pow(10, Math.floor(Math.log10(v)));
  return Math.ceil(v/(p/2))*(p/2);
}
function marco(cont, alto){
  const w = Math.max(280, cont.clientWidth || 560);
  return {w, h:alto};
}
function pintar(cont, svg, manejadores){
  cont.innerHTML = svg;
  (manejadores||[]).forEach(([sel, html]) => {
    cont.querySelectorAll(sel).forEach(el => {
      el.addEventListener("mousemove", e => verTip(e, html(el)));
      el.addEventListener("mouseleave", ocultarTip);
    });
  });
}

/* ---------- grafico: columnas apiladas ---------- */
function apiladas(cont, filas, series, modo){
  if(!filas.length){ cont.innerHTML = '<p class="vacio">Sin datos en el rango.</p>'; return; }
  const {w,h} = marco(cont, 290);
  const pL=56, pR=8, pT=12, pB=38;
  const ah = h-pT-pB, aw = w-pL-pR;
  const banda = aw/filas.length;
  const bw = Math.max(4, Math.min(42, banda*0.64));
  const tope = techo(Math.max(...filas.map(f=>f.total)));
  const y = v => pT + ah - (v/tope)*ah;
  const linea = tinta("--line"), ink3 = tinta("--ink-3");
  let s = `<svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" role="img" aria-label="Energia no suministrada por causa">`;
  for(let i=0;i<=4;i++){
    const v = tope*i/4, yy = y(v);
    s += `<line x1="${pL}" y1="${yy}" x2="${w-pR}" y2="${yy}" stroke="${linea}" stroke-width="1"/>`;
    s += `<text x="${pL-8}" y="${yy+4}" text-anchor="end" font-size="10.5" fill="${ink3}" font-family="IBM Plex Mono, monospace">${nf(v)}</text>`;
  }
  const paso = Math.ceil(filas.length/Math.max(4, Math.floor(aw/64)));
  filas.forEach((f,i) => {
    const cx = pL + banda*i + banda/2, x0 = cx - bw/2;
    let acum = 0;
    series.forEach((se,j) => {
      const v = f.vals[j]; if(!(v>0)) return;
      const yTop = y(acum+v), yBot = y(acum);
      const alto = Math.max(1, yBot-yTop - (acum>0 ? 2 : 0));
      s += `<rect x="${x0}" y="${yTop}" width="${bw}" height="${alto}" fill="${tinta(se.color)}"/>`;
      acum += v;
    });
    if(i % paso === 0){
      s += `<text x="${cx}" y="${h-14}" text-anchor="middle" font-size="10.5" fill="${ink3}" font-family="IBM Plex Mono, monospace">${esc(etiquetaBucket(f.k,modo))}</text>`;
    }
    s += `<rect class="zona" x="${pL+banda*i}" y="${pT}" width="${banda}" height="${ah}" fill="transparent" data-i="${i}"/>`;
  });
  s += `<line x1="${pL}" y1="${pT+ah}" x2="${w-pR}" y2="${pT+ah}" stroke="${ink3}" stroke-width="1"/></svg>`;
  pintar(cont, s, [[".zona", el => {
    const f = filas[+el.dataset.i];
    let html = `<b>${esc(etiquetaBucket(f.k,modo))}</b>`;
    series.forEach((se,j) => {
      html += `<div class="r"><span>${esc(se.nombre)}</span><span>${nf(f.vals[j])}</span></div>`;
    });
    return html + `<div class="r"><span><b>Total MWh</b></span><span><b>${nf(f.total)}</b></span></div>`;
  }]]);
}

/* ---------- mapa ---------- */
function mapa(cont, ev){
  const pts = D.circuitos || [], SE = D.subestaciones || {}, DEP = D.deptos || [];
  if(!pts.length){ cont.innerHTML = '<p class="vacio">Falta Referencias/circuitos.xlsx.</p>'; return; }
  const w = Math.max(320, cont.clientWidth || 900);
  const h = Math.max(260, Math.min(560, w * 0.56));

  // caja: el pais entero si hay contornos, si no la red
  let laMin=90, laMax=-90, loMin=180, loMax=-180;
  const ampliar = (la,lo) => { laMin=Math.min(laMin,la); laMax=Math.max(laMax,la);
                               loMin=Math.min(loMin,lo); loMax=Math.max(loMax,lo); };
  if(DEP.length) DEP.forEach(d => d.r.forEach(r => r.forEach(([lo,la]) => ampliar(la,lo))));
  else pts.forEach(([la,lo]) => ampliar(la,lo));
  const m = DEP.length ? 0.04 : 0.12;
  laMin-=m; laMax+=m; loMin-=m; loMax+=m;
  // a esta latitud un grado de longitud mide menos que uno de latitud
  const k = Math.cos((laMin+laMax)/2 * Math.PI/180);
  const anchoG = (loMax-loMin)*k, altoG = laMax-laMin;
  // ojo: no llamar a esto "esc", que es el escapador de HTML
  const escala = Math.min((w-16)/anchoG, (h-16)/altoG);
  const dx = (w - anchoG*escala)/2, dy = (h - altoG*escala)/2;
  const X = lo => dx + (lo-loMin)*k*escala;
  const Y = la => dy + (laMax-la)*escala;

  // cuenta eventos por subestacion, con su familia dominante
  const cuenta = {};
  ev.forEach(e => (e.se_cods||[]).forEach(cd => {
    const a = cuenta[cd] || (cuenta[cd] = {n:0, mw:0, fam:{}});
    a.n++; a.mw += e.mw||0;
    const f = familia(e.tp).id; a.fam[f] = (a.fam[f]||0)+1;
  }));
  const conUbic = ev.filter(e => (e.se_cods||[]).length).length;

  const gris = tinta("--ink-3");
  let s = `<svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" role="img" aria-label="Mapa de incidentes">`;
  // departamentos
  const centros = [];
  DEP.forEach(d => {
    let path = "", mayor = null, aMayor = 0;
    d.r.forEach(r => {
      path += "M" + r.map(([lo,la]) => X(lo).toFixed(1)+","+Y(la).toFixed(1)).join("L") + "Z";
      let ar = 0, cx = 0, cy = 0;
      for(let i=0;i<r.length-1;i++){
        const [x1,y1] = [X(r[i][0]), Y(r[i][1])], [x2,y2] = [X(r[i+1][0]), Y(r[i+1][1])];
        const c = x1*y2 - x2*y1; ar += c; cx += (x1+x2)*c; cy += (y1+y2)*c;
      }
      if(Math.abs(ar) > aMayor){ aMayor = Math.abs(ar); mayor = [cx/(3*ar), cy/(3*ar)]; }
    });
    s += `<path class="depto" d="${path}"><title>${esc(d.n)}</title></path>`;
    if(mayor) centros.push([d.n, mayor, aMayor/2]);
  });
  s += "__ETQ_DEPTO__";
  pts.forEach(([la,lo]) => {
    s += `<circle cx="${X(lo).toFixed(1)}" cy="${Y(la).toFixed(1)}" r="1.3" fill="${gris}" opacity="0.28"/>`;
  });
  const peso = a => st.tam === "mw" ? a.mw : a.n;
  const maxPeso = Math.max(1, ...Object.values(cuenta).map(peso));
  // en pantallas angostas los circulos se encogen con el mapa
  const f = Math.max(0.5, Math.min(1, w/900));
  const radio = a => f * (st.tam === "mw"
    ? 3 + 26*Math.sqrt((a.mw||0)/maxPeso)
    : 3.2 + 2.4*Math.sqrt(a.n));
  const orden = Object.keys(cuenta).filter(cd => SE[cd])
                      .sort((a,b) => peso(cuenta[b]) - peso(cuenta[a]));
  orden.forEach(cd => {
    const a = cuenta[cd], p = SE[cd];
    const dom = Object.keys(a.fam).sort((x,y) => a.fam[y]-a.fam[x])[0];
    const color = tinta(FAMILIAS.find(f => f.id === dom).color);
    const r = radio(a);
    const apagada = st.ses.size && !st.ses.has(cd) ? " apagada" : "";
    s += `<circle class="se${apagada}" data-cd="${cd}" cx="${X(p.lon).toFixed(1)}"`
       + ` cy="${Y(p.lat).toFixed(1)}" r="${r.toFixed(1)}" fill="${color}"`
       + ` fill-opacity="0.72" stroke="${tinta("--panel")}" stroke-width="1.4"/>`;
  });
  // nombres de departamento solo donde caben y no los tapa un circulo
  let etq = "";
  if(w >= 640) centros.filter(c => c[2] > w*w*0.004).forEach(([n,[cx,cy]]) => {
    const libre = orden.every(cd => {
      const p = SE[cd], r = radio(cuenta[cd]);
      return Math.hypot(X(p.lon)-cx, Y(p.lat)-(cy-4)) > r + 10;
    });
    if(libre) etq += `<text class="depto-n" x="${cx.toFixed(1)}" y="${cy.toFixed(1)}" text-anchor="middle">${esc(n)}</text>`;
  });
  s = s.replace("__ETQ_DEPTO__", etq);

  // nombre solo de los mayores, para no tapar el mapa
  // sin encimar etiquetas: se salta la que choca con una ya puesta
  const puestas = [];
  orden.slice(0, w < 640 ? 5 : 8).forEach(cd => {
    const a = cuenta[cd], p = SE[cd];
    const r = radio(a);
    const valor = st.tam === "mw" ? nf(a.mw) + " MW" : a.n;
    const txt = `${p.nombre} · ${valor}`;
    const x = X(p.lon)+r+5, y = Y(p.lat)+4, ancho = txt.length*6.3;
    if(puestas.some(q => x < q.x+q.w && q.x < x+ancho && Math.abs(q.y-y) < 14)) return;
    puestas.push({x, y, w:ancho});
    s += `<text class="etq-se" x="${x.toFixed(1)}" y="${y.toFixed(1)}"`
       + ` font-size="11.5" fill="${tinta("--ink")}">${esc(txt)}</text>`;
  });
  s += `</svg>`;

  pintar(cont, s, [[".se", el => {
    const cd = el.dataset.cd, a = cuenta[cd], p = SE[cd];
    let html = `<b>${esc(p.nombre)}</b><div class="r"><span>${esc(p.departamento||"")}</span><span></span></div>`;
    html += `<div class="r"><span>Eventos</span><span>${nf(a.n)}</span></div>`;
    if(a.mw) html += `<div class="r"><span>MW de carga</span><span>${nf(a.mw,1)}</span></div>`;
    html += `<div class="r"><span>Circuitos</span><span>${nf(p.circuitos)}</span></div>`;
    return html;
  }]]);
  cont.querySelectorAll(".se").forEach(el => el.addEventListener("click", () => {
    const cd = el.dataset.cd;
    st.ses.has(cd) ? st.ses.delete(cd) : st.ses.add(cd);
    ocultarTip(); render();
  }));

  $("#leyenda-mapa").innerHTML = FAMILIAS.map(f =>
    `<span><i style="background:${tinta(f.color)}"></i>${f.nombre}</span>`).join("");
  $("#pie-mapa").textContent =
    `Los puntos grises son los ${nf(pts.length)} circuitos de distribución. Las subestaciones mapeadas en `
    + `OpenStreetMap van en su punto exacto; las demás, en la mediana de sus circuitos. `
    + (st.tam === "mw" ? `El tamaño de cada círculo es la suma de MW de carga desconectada que reporta el CND. `
                         : `El tamaño de cada círculo es el número de eventos, no la energía perdida. `)
    + `${nf(ev.length - conUbic)} de ${nf(ev.length)} eventos del período no dicen dónde y no aparecen aquí.`;

  const aviso = $("#aviso-mapa");
  if(st.ses.size){
    const nombres = [...st.ses].map(c => (SE[c]||{}).nombre || c).join(", ");
    aviso.innerHTML = `<div class="aviso-filtro">Filtrando por <b>${esc(nombres)}</b>`
      + `<button id="quitar-se">quitar</button></div>`;
    $("#quitar-se").addEventListener("click", () => { st.ses.clear(); render(); });
  } else aviso.innerHTML = "";
  // si la mayoria de los eventos filtrados no dice donde (tipico del deficit), avisar y ofrecer la vista por zona
  const sinUbic = ev.length - conUbic, nDef = ev.filter(e => familia(e.tp).id === "deficit").length;
  if(ev.length && sinUbic / ev.length > 0.5){
    aviso.insertAdjacentHTML("beforeend", `<div class="aviso-filtro">${nf(sinUbic)} de ${nf(ev.length)} eventos filtrados no nombran una subestación`
      + (nDef ? `: el CND reporta casi todo el racionamiento y la baja frecuencia "a nivel nacional"` : "")
      + `. <button id="ir-def">Ver déficit por zona</button></div>`);
    $("#ir-def").addEventListener("click", () => { st.vista = "def";
      document.querySelectorAll("[data-vista]").forEach(x => x.setAttribute("aria-pressed", String(x.dataset.vista === "def"))); render(); });
  }
}

/* ---------- grafico: barras horizontales ---------- */
function barrasH(cont, items, altoFila, colorFijo){
  if(!items.length){ cont.innerHTML = '<p class="vacio">Sin datos en el rango.</p>'; return; }
  const {w} = marco(cont, 0);
  const h = items.length*altoFila + 14;
  const anchoEt = Math.min(210, Math.max(70, ...items.map(i => i.etiqueta.length*6.4 + 8)));
  const xIni = anchoEt + 10, xFin = w - 52;
  const tope = Math.max(...items.map(i=>i.valor), 1);
  const ink = tinta("--ink"), ink2 = tinta("--ink-2");
  let s = `<svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" role="img">`;
  items.forEach((it,i) => {
    const yy = 7 + i*altoFila, bh = Math.min(15, altoFila-9);
    const bw = Math.max(2, (it.valor/tope)*(xFin-xIni));
    const c = tinta(colorFijo || it.color);
    const r = Math.min(4, bw);
    s += `<text x="${anchoEt}" y="${yy+bh-3}" text-anchor="end" font-size="12" fill="${ink2}">${esc(it.etiqueta)}</text>`;
    s += `<path d="M${xIni} ${yy} H${xIni+bw-r} a${r} ${r} 0 0 1 ${r} ${r} V${yy+bh-r} a${r} ${r} 0 0 1 -${r} ${r} H${xIni} Z" fill="${c}"/>`;
    s += `<text x="${w-4}" y="${yy+bh-3}" text-anchor="end" font-size="12" fill="${ink}" font-family="IBM Plex Mono, monospace">${nf(it.valor, it.dec||0)}${it.suf||""}</text>`;
    s += `<rect class="zona" x="0" y="${yy-4}" width="${w}" height="${altoFila}" fill="transparent" data-i="${i}"/>`;
  });
  s += `</svg>`;
  pintar(cont, s, [[".zona", el => {
    const it = items[+el.dataset.i];
    return `<b>${esc(it.etiqueta)}</b>` + (it.detalle||"");
  }]]);
}

/* ---------- grafico: linea con cero ---------- */
function lineaCero(cont, pts, modo){
  if(pts.length<2){ cont.innerHTML = '<p class="vacio">Se necesitan al menos dos dias.</p>'; return; }
  const {w,h} = marco(cont, 250);
  const pL=52, pR=26, pT=14, pB=34;
  const ah=h-pT-pB, aw=w-pL-pR;
  const vs = pts.map(p=>p.v);
  const esc0 = ejes(Math.min(...vs, 0), Math.max(...vs, 0), 4);
  const lo = esc0.lo, hi = esc0.hi;
  const y = v => pT + ah - ((v-lo)/(hi-lo))*ah;
  const x = i => pL + (aw*i)/(pts.length-1);
  const linea = tinta("--line"), ink3 = tinta("--ink-3"), ink = tinta("--ink");
  const col = tinta("--s1"), crit = tinta("--crit");
  let s = `<svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" role="img" aria-label="Margen de reserva">`;
  esc0.vals.forEach(v => {
    const yy = y(v);
    s += `<line x1="${pL}" y1="${yy}" x2="${w-pR}" y2="${yy}" stroke="${linea}" stroke-width="1"/>`;
    s += `<text x="${pL-8}" y="${yy+4}" text-anchor="end" font-size="10.5" fill="${ink3}" font-family="IBM Plex Mono, monospace">${nf(v)}</text>`;
  });
  if(lo < 0 && hi > 0){
    const y0 = y(0);
    s += `<rect x="${pL}" y="${y0}" width="${aw}" height="${pT+ah-y0}" fill="${crit}" opacity="0.09"/>`;
    s += `<line x1="${pL}" y1="${y0}" x2="${w-pR}" y2="${y0}" stroke="${crit}" stroke-width="1.5"/>`;
    s += `<text x="${w-pR}" y="${y0-5}" text-anchor="end" font-size="10" fill="${crit}">deficit de reserva</text>`;
  }
  s += `<path d="${pts.map((p,i)=>(i?"L":"M")+x(i)+" "+y(p.v)).join(" ")}" fill="none" stroke="${col}" stroke-width="2" stroke-linejoin="round"/>`;
  const iMin = vs.indexOf(Math.min(...vs));
  s += `<circle cx="${x(iMin)}" cy="${y(vs[iMin])}" r="4" fill="${vs[iMin]<0?crit:col}" stroke="${tinta("--panel")}" stroke-width="2"/>`;
  s += `<text x="${x(iMin)}" y="${y(vs[iMin])+18}" text-anchor="middle" font-size="11" fill="${ink}" font-family="IBM Plex Mono, monospace">${nf(vs[iMin])}</text>`;
  const paso = Math.ceil(pts.length/Math.max(3, Math.floor(aw/72)));
  pts.forEach((p,i) => { if(i % paso === 0)
    s += `<text x="${x(i)}" y="${h-12}" text-anchor="middle" font-size="10.5" fill="${ink3}" font-family="IBM Plex Mono, monospace">${esc(etiquetaBucket(p.k,modo))}</text>`; });
  pts.forEach((p,i) => {
    s += `<rect class="zona" x="${x(i)-aw/pts.length/2}" y="${pT}" width="${aw/pts.length}" height="${ah}" fill="transparent" data-i="${i}"/>`;
  });
  s += `</svg>`;
  pintar(cont, s, [[".zona", el => {
    const p = pts[+el.dataset.i];
    return `<b>${esc(etiquetaBucket(p.k,modo))}</b><div class="r"><span>Margen minimo</span><span>${nf(p.v,1)} MW</span></div>`;
  }]]);
}
</script>"""


CUERPO += r"""
<script>
/* ---------- agregacion ---------- */
function modoDe(n){ return n<=62 ? "dia" : n<=200 ? "semana" : "mes"; }
function clave(f, modo){
  if(modo==="dia") return f;
  if(modo==="mes") return f.slice(0,7);
  const d = new Date(f+"T00:00:00");
  d.setDate(d.getDate() - ((d.getDay()+6)%7));
  return d.toISOString().slice(0,10);
}
function porBucket(ds, modo){
  const m = new Map();
  ds.forEach(d => {
    const k = clave(d.f, modo);
    const a = m.get(k) || {k, vals:[0,0,0], total:0, cx:0, mar:Infinity};
    a.vals[0]+=d.td||0; a.vals[1]+=d.c||0; a.vals[2]+=d.g||0;
    a.total += d.t||0; a.cx += d.cx||0;
    if(d.mar!=null) a.mar = Math.min(a.mar, d.mar);
    m.set(k,a);
  });
  return [...m.values()].sort((x,y)=>x.k<y.k?-1:1);
}
const SERIES_ENS = [
  {nombre:"Fallas de transmisión y distribución", color:"--s1", campo:"td"},
  {nombre:"Criterios de calidad y seguridad", color:"--s2", campo:"c"},
  {nombre:"Déficit de generación", color:"--s4", campo:"g"},
];
// cada tipo de evento del CND cae en una de las tres categorias de ENS del resumen diario
const ENS_DE_TIPO = t => /racionamiento|frecuencia|p[eé]rdida de generaci/i.test(t) ? 2 : /criterios/i.test(t) ? 1 : 0;

function conteo(lista, llave){
  const m = new Map();
  lista.forEach(e => {
    const ks = llave(e);
    (Array.isArray(ks) ? ks : [ks]).filter(Boolean).forEach(k => {
      const a = m.get(k) || {n:0, mw:0, h:0};
      a.n++; a.mw += e.mw||0; a.h += e.h||0; m.set(k,a);
    });
  });
  return [...m.entries()].map(([k,v]) => ({k, ...v})).sort((a,b)=>b.n-a.n||b.mw-a.mw);
}

/* ---------- render ---------- */
/* ---------- proyeccion comun para los mapas ---------- */
function proyectar(w, h){
  const DEP = D.deptos || [];
  let laMin=90, laMax=-90, loMin=180, loMax=-180;
  DEP.forEach(d => d.r.forEach(r => r.forEach(([lo,la]) => {
    laMin=Math.min(laMin,la); laMax=Math.max(laMax,la); loMin=Math.min(loMin,lo); loMax=Math.max(loMax,lo); })));
  laMin-=0.04; laMax+=0.04; loMin-=0.04; loMax+=0.04;
  const k = Math.cos((laMin+laMax)/2 * Math.PI/180);
  const escala = Math.min((w-16)/((loMax-loMin)*k), (h-16)/(laMax-laMin));
  const dx = (w - (loMax-loMin)*k*escala)/2, dy = (h - (laMax-laMin)*escala)/2;
  const X = lo => dx + (lo-loMin)*k*escala, Y = la => dy + (laMax-la)*escala;
  let base = "";
  DEP.forEach(d => {
    const path = d.r.map(r => "M" + r.map(([lo,la]) => X(lo).toFixed(1)+","+Y(la).toFixed(1)).join("L") + "Z").join("");
    base += `<path class="depto" d="${path}"><title>${esc(d.n)}</title></path>`;
  });
  return {X, Y, base};
}

/* ---------- mapa de la red de transmision ---------- */
function mapaRed(cont, ev){
  const R = D.red || {subestaciones:{}, lineas:[]};
  if(!R.lineas.length || !(D.deptos||[]).length){ cont.innerHTML = '<p class="vacio">Falta Referencias/red_transmision.json.</p>'; return; }
  const w = Math.max(320, cont.clientWidth || 900);
  const h = Math.max(260, Math.min(600, w * 0.56));
  const {X, Y, base} = proyectar(w, h);
  const cuenta = {};
  ev.forEach(e => (e.ln||[]).forEach(l => {
    const a = cuenta[l] || (cuenta[l] = {n:0, mw:0, h:0});
    a.n++; a.mw += e.mw||0; a.h += e.h||0;
  }));
  const maxN = Math.max(1, ...Object.values(cuenta).map(a => a.n));
  const gris = tinta("--ink-3"), rojo = tinta("--s2"), panel = tinta("--panel");
  const ancho = kv => kv >= 230 ? 2.2 : kv >= 138 ? 1.6 : 1.1;
  let s = `<svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" role="img" aria-label="Red de transmision">` + base;
  const orden = R.lineas.slice().sort((a,b) => ((cuenta[a[0]]||{}).n||0) - ((cuenta[b[0]]||{}).n||0));
  const RUTAS = R.rutas || {};
  orden.forEach(([lid, a, b, km, kv], i) => {
    const pa = R.subestaciones[a], pb = R.subestaciones[b];
    const ruta = RUTAS[lid+"|"+a+"|"+b];
    const c = cuenta[lid], sel = st.q && pelar(lid) === st.q;
    const color = c ? rojo : gris;
    const sw = c ? ancho(kv) + 5*Math.sqrt(c.n/maxN) : ancho(kv);
    const op = c ? 0.55 + 0.45*(c.n/maxN) : 0.45;
    const d = ruta ? "M" + ruta.map(([la,lo]) => X(lo).toFixed(1)+" "+Y(la).toFixed(1)).join("L")
                   : `M${X(pa[2]).toFixed(1)} ${Y(pa[1]).toFixed(1)}L${X(pb[2]).toFixed(1)} ${Y(pb[1]).toFixed(1)}`;
    s += `<path class="tramo" data-l="${lid}" data-a="${a}" data-b="${b}" data-kv="${kv}" data-km="${km}" data-r="${ruta?1:0}" d="${d}" fill="none"`
       + ` stroke="${color}" stroke-width="${sw.toFixed(1)}" stroke-opacity="${sel?1:op.toFixed(2)}" stroke-linecap="round" stroke-linejoin="round"`
       + (kv < 138 && !c ? ` stroke-dasharray="3 3"` : "") + `/>`;
  });
  Object.entries(R.subestaciones).forEach(([cd, [nom, la, lo]]) => {
    s += `<circle cx="${X(lo).toFixed(1)}" cy="${Y(la).toFixed(1)}" r="2.4" fill="${panel}" stroke="${tinta("--ink-2")}" stroke-width="1"><title>${esc(nom)}</title></circle>`;
  });
  // nombres de las lineas que mas fallan
  const top = Object.entries(cuenta).filter(([l]) => R.lineas.some(t => t[0]===l))
    .sort((a,b) => b[1].n - a[1].n).slice(0, w < 640 ? 4 : 7);
  const puestas = [];
  top.forEach(([l, a]) => {
    const t = R.lineas.find(x => x[0]===l), pa = R.subestaciones[t[1]], pb = R.subestaciones[t[2]];
    const x = (X(pa[2])+X(pb[2]))/2 + 6, y = (Y(pa[1])+Y(pb[1]))/2 - 6, txt = `${l} · ${a.n}`;
    if(puestas.some(q => Math.abs(q.x-x) < 60 && Math.abs(q.y-y) < 14)) return;
    puestas.push({x, y});
    s += `<text class="etq-se" x="${x.toFixed(1)}" y="${y.toFixed(1)}" font-size="11.5" font-weight="700" fill="${tinta("--ink")}">${esc(txt)}</text>`;
  });
  s += `</svg>`;
  pintar(cont, s, [[".tramo", el => {
    const c = cuenta[el.dataset.l], S = R.subestaciones;
    let html = `<b>${esc(el.dataset.l)}</b> · ${el.dataset.kv} kV<div class="r"><span>${esc(S[el.dataset.a][0])} – ${esc(S[el.dataset.b][0])}</span><span>${nf(+el.dataset.km,1)} km</span></div>`;
    html += `<div class="r"><span>Fallas en el rango</span><span>${nf(c?c.n:0)}</span></div>`;
    html += `<div class="r"><span>Trazado</span><span>${el.dataset.r==="1" ? "real (OSM)" : "recto"}</span></div>`;
    if(c && c.mw) html += `<div class="r"><span>MW de carga</span><span>${nf(c.mw,1)}</span></div>`;
    if(c && c.h) html += `<div class="r"><span>Horas</span><span>${nf(c.h,1)}</span></div>`;
    return html;
  }]]);
  cont.querySelectorAll(".tramo").forEach(el => el.addEventListener("click", () => {
    const l = el.dataset.l;
    st.q = st.q === pelar(l) ? "" : pelar(l);
    $("#buscar").value = st.q ? l : "";
    ocultarTip(); render();
  }));
  $("#leyenda-red").innerHTML = `<span><i style="background:${rojo}"></i>Con fallas en el rango (más gruesa, más fallas)</span>`
    + `<span><i style="background:${gris}"></i>Sin fallas reportadas</span><span>Punteada: 69 kV</span>`;
  const conLinea = ev.filter(e => (e.ln||[]).length).length;
  const fuera = Object.keys(cuenta).filter(l => !R.lineas.some(t => t[0]===l));
  const nRutas = R.lineas.filter(t => RUTAS[t[0]+"|"+t[1]+"|"+t[2]]).length;
  $("#pie-red").textContent = `Líneas existentes según el Anexo del PERT 2026-2035 (ENEE). ${nRutas} de ${R.lineas.length} tramos `
    + `siguen su trazado real de OpenStreetMap; los demás van rectos. ${(R.osm||[]).filter(c => R.subestaciones[c]).length} subestaciones están en su punto `
    + `exacto de OpenStreetMap y el resto a nivel de localidad. `
    + `${nf(conLinea)} de ${nf(ev.length)} eventos del período nombran una línea`
    + (fuera.length ? `; ${fuera.length} de las líneas nombradas no están en el mapa (${fuera.slice(0,6).join(", ")}${fuera.length>6?"…":""}).` : ".");
}

/* ---------- mapa de calor: hora x dia ---------- */
const DIAS_CORTOS = ["Dom","Lun","Mar","Mié","Jue","Vie","Sáb"];
function calor(cont, ev){
  const m = Array.from({length:7}, () => Array(24).fill(0));
  let n = 0;
  ev.forEach(e => {
    if(!e.hi) return;
    const hh = parseInt(e.hi.split(":")[0], 10);
    if(isNaN(hh) || hh < 0 || hh > 23) return;
    m[DIA_SEM(e.f)][hh]++; n++;
  });
  if(!n){ cont.innerHTML = '<p class="vacio">Sin eventos con hora en el rango.</p>'; return; }
  const orden = [1,2,3,4,5,6,0];
  const {w} = marco(cont, 0);
  const pL = 34, pT = 6, pB = 22, cw = (w - pL - 4)/24, ch = Math.min(26, Math.max(16, cw*1.1));
  const h = pT + 7*ch + pB;
  const max = Math.max(...m.flat(), 1), base = tinta("--s2"), vacio = tinta("--panel-2"), ink3 = tinta("--ink-3");
  let s = `<svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" role="img" aria-label="Eventos por hora y dia">`;
  orden.forEach((d, fi) => {
    s += `<text x="${pL-6}" y="${pT+fi*ch+ch/2+4}" text-anchor="end" font-size="10.5" fill="${ink3}">${DIAS_CORTOS[d]}</text>`;
    for(let hh=0; hh<24; hh++){
      const v = m[d][hh];
      s += `<rect class="calor-celda" data-d="${d}" data-h="${hh}" x="${(pL+hh*cw).toFixed(1)}" y="${(pT+fi*ch).toFixed(1)}" width="${cw.toFixed(1)}" height="${ch.toFixed(1)}" rx="2"`
         + ` fill="${v ? base : vacio}" fill-opacity="${v ? (0.15 + 0.85*v/max).toFixed(2) : 1}"/>`;
    }
  });
  [0,6,12,18,23].forEach(hh => s += `<text x="${(pL+hh*cw+cw/2).toFixed(1)}" y="${h-6}" text-anchor="middle" font-size="10" fill="${ink3}" font-family="IBM Plex Mono, monospace">${hh}h</text>`);
  s += `</svg>`;
  pintar(cont, s, [[".calor-celda", el => {
    const d = +el.dataset.d, hh = +el.dataset.h;
    return `<b>${DIAS_CORTOS[d]} · ${hh}:00–${hh}:59</b><div class="r"><span>Eventos</span><span>${nf(m[d][hh])}</span></div>`;
  }]]);
  const porHora = Array(24).fill(0); m.forEach(f => f.forEach((v,hh) => porHora[hh]+=v));
  const pico = porHora.indexOf(Math.max(...porHora));
  const noche = porHora.slice(17,23).reduce((a,b)=>a+b,0);
  $("#pie-calor").textContent = `${nf(n)} eventos con hora de inicio. La hora con más eventos es de ${pico}:00 a ${pico}:59; `
    + `el ${nf(100*noche/n,0)}% empieza entre las 17:00 y las 22:59, la punta de la noche.`;
}

/* ---------- mediana ---------- */
const mediana = a => { if(!a.length) return null; const b = a.slice().sort((x,y)=>x-y), k = b.length>>1;
  return b.length % 2 ? b[k] : (b[k-1]+b[k])/2; };

/* ---------- barras + linea (dos ejes) ---------- */
function barrasLinea(cont, filas, modo){
  if(!filas.length){ cont.innerHTML = '<p class="vacio">Sin datos en el rango.</p>'; return; }
  const {w,h} = marco(cont, 270);
  const pL=56, pR=52, pT=30, pB=36, ah=h-pT-pB, aw=w-pL-pR;
  const banda = aw/filas.length, bw = Math.max(3, Math.min(36, banda*0.6));
  // tope "redondo" y divisible en 4 marcas limpias (1, 2, 2.5 o 5 x 10^k por marca)
  const topeLimpio = v => { if(v <= 0) return 4; const paso = v/4, p = 10 ** Math.floor(Math.log10(paso));
    return 4 * p * [1, 2, 2.5, 5, 10].find(m => m*p >= paso); };
  const topeB = topeLimpio(Math.max(...filas.map(f=>f.b))), topeL = topeLimpio(Math.max(...filas.map(f=>f.l||0)));
  const yB = v => pT + ah - (v/topeB)*ah, yL = v => pT + ah - (v/topeL)*ah;
  const linea = tinta("--line"), ink3 = tinta("--ink-3"), cB = tinta("--s4"), cL = tinta("--s2");
  let s = `<svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" role="img" aria-label="Generacion fuera y deficit">`;
  s += `<text x="${pL-8}" y="12" text-anchor="end" font-size="10.5" font-weight="700" fill="${cB}">MWh</text>`
     + `<text x="${w-pR+8}" y="12" font-size="10.5" font-weight="700" fill="${cL}">MW</text>`;
  for(let i=0;i<=4;i++){
    const yy = pT + ah - ah*i/4;
    s += `<line x1="${pL}" y1="${yy}" x2="${w-pR}" y2="${yy}" stroke="${linea}"/>`;
    s += `<text x="${pL-8}" y="${yy+4}" text-anchor="end" font-size="10.5" fill="${cB}" font-family="IBM Plex Mono, monospace">${nf(topeB*i/4)}</text>`;
    s += `<text x="${w-pR+8}" y="${yy+4}" font-size="10.5" fill="${cL}" font-family="IBM Plex Mono, monospace">${nf(topeL*i/4)}</text>`;
  }
  filas.forEach((f,i) => {
    const x = pL + banda*i + (banda-bw)/2;
    if(f.b > 0) s += `<rect x="${x.toFixed(1)}" y="${yB(f.b).toFixed(1)}" width="${bw.toFixed(1)}" height="${(pT+ah-yB(f.b)).toFixed(1)}" fill="${cB}" rx="2"/>`;
  });
  const pts = filas.map((f,i) => [pL + banda*i + banda/2, yL(f.l||0)]);
  s += `<path d="${pts.map((p,i)=>(i?"L":"M")+p[0].toFixed(1)+" "+p[1].toFixed(1)).join(" ")}" fill="none" stroke="${cL}" stroke-width="2.2" stroke-linejoin="round"/>`;
  const paso = Math.ceil(filas.length/Math.max(3, Math.floor(aw/72)));
  filas.forEach((f,i) => { if(i % paso === 0)
    s += `<text x="${(pL+banda*i+banda/2).toFixed(1)}" y="${h-12}" text-anchor="middle" font-size="10.5" fill="${ink3}" font-family="IBM Plex Mono, monospace">${esc(etiquetaBucket(f.k,modo))}</text>`; });
  filas.forEach((f,i) => s += `<rect class="zona" x="${(pL+banda*i).toFixed(1)}" y="${pT}" width="${banda.toFixed(1)}" height="${ah}" fill="transparent" data-i="${i}"/>`);
  s += `</svg>`;
  pintar(cont, s, [[".zona", el => { const f = filas[+el.dataset.i];
    return `<b>${esc(etiquetaBucket(f.k,modo))}</b><div class="r"><span>MW indisponibles (prom.)</span><span>${nf(f.l||0)}</span></div>`
      + `<div class="r"><span>ENS por déficit de generación</span><span>${nf(f.b)} MWh</span></div>`; }]]);
}

/* ---------- indisponibilidades por dia ---------- */
const IND_DIA = (() => {
  const tot = Array(D.dias.length).fill(0);
  (D.ind.r||[]).forEach(([d,,mw]) => tot[d] += mw);
  const m = {}; D.dias.forEach((d,i) => m[d.f] = tot[i]); return m;
})();
const IDX_DIA = (() => { const m = {}; D.dias.forEach((d,i) => m[d.f] = i); return m; })();

/* ---------- lineas cronicas ---------- */
function cronicas(ev){
  const R = D.red || {subestaciones:{}, lineas:[]}, info = {};
  R.lineas.forEach(([l,a,b,km,kv]) => { const x = info[l] || (info[l] = {kv, km:0, tramos:[]});
    x.km += km; x.tramos.push((R.subestaciones[a]||[a])[0] + " – " + (R.subestaciones[b]||[b])[0]); });
  const por = {};
  ev.forEach(e => (e.ln||[]).forEach(l => { const a = por[l] || (por[l] = {f:[], mw:0, h:0}); a.f.push(e.f); a.mw += e.mw||0; a.h += e.h||0; }));
  const filas = Object.entries(por).map(([l,a]) => {
    const f = [...new Set(a.f)].sort(), n = a.f.length;
    const dias = f.length > 1 ? (new Date(f[f.length-1]) - new Date(f[0]))/864e5/(f.length-1) : null;
    return {l, n, dias, ult:f[f.length-1], mw:a.mw, h:a.h, i:info[l]};
  }).filter(x => x.n >= 2).sort((a,b) => b.n - a.n || (a.dias||1e9) - (b.dias||1e9)).slice(0, 15);
  $("#tabla-cronicas").innerHTML = filas.length ? `<thead><tr><th>Línea</th><th class="num">kV</th><th>Tramo</th>
    <th class="num">Fallas</th><th class="num">Cada cuántos días</th><th>Última</th><th class="num">MW de carga</th><th class="num">Horas</th></tr></thead><tbody>`
    + filas.map(x => `<tr><td class="cod">${esc(x.l)}</td><td class="num">${x.i ? x.i.kv : "—"}</td>
      <td>${x.i ? esc(x.i.tramos.join("; ")) : "—"}</td><td class="num">${nf(x.n)}</td>
      <td class="num">${x.dias==null ? "—" : nf(x.dias,0)}</td><td class="cod">${fechaCorta(x.ult)}</td>
      <td class="num">${nf(x.mw,1)}</td><td class="num">${nf(x.h,1)}</td></tr>`).join("") + `</tbody>`
    : `<tbody><tr><td class="vacio">Ninguna línea falló dos veces en el rango.</td></tr></tbody>`;
}

/* ---------- enlace con filtros ---------- */
function aHash(){
  const p = new URLSearchParams();
  if(st.desde !== INICIO_ANIO) p.set("desde", st.desde);
  if(st.hasta !== ULTIMA) p.set("hasta", st.hasta);
  [["tipo",st.tipos],["zona",st.zonas],["se",st.ses],["kv",st.kv],["cf",st.cf]].forEach(([k,v]) => { if(v.size) p.set(k, [...v].join("|")); });
  if(st.q) p.set("q", $("#buscar").value.trim());
  if(st.dur) p.set("dur", st.dur);
  if(st.sem) p.set("sem", st.sem);
  if(st.def) p.set("def", "1");
  if(st.tam !== "n") p.set("tam", st.tam);
  if(st.vista !== "se") p.set("vista", st.vista);
  const h = p.toString();
  history.replaceState(null, "", h ? "#" + h : location.pathname + location.search);
}
function deHash(){
  const p = new URLSearchParams(location.hash.slice(1));
  const lista = k => (p.get(k)||"").split("|").filter(Boolean);
  lista("tipo").forEach(v => st.tipos.add(v)); lista("zona").forEach(v => st.zonas.add(v));
  lista("se").forEach(v => st.ses.add(v)); lista("kv").forEach(v => st.kv.add(v)); lista("cf").forEach(v => st.cf.add(v));
  if(p.get("q")){ $("#buscar").value = p.get("q"); st.q = pelar(p.get("q")); }
  st.dur = +(p.get("dur")||0); st.sem = p.get("sem")||""; st.def = p.get("def")==="1";
  if(p.get("tam")) st.tam = p.get("tam");
  st.vista = ["red","def"].includes(p.get("vista")) ? p.get("vista") : "se";
  const marcar = (sel, ok) => document.querySelectorAll(sel).forEach(b => b.setAttribute("aria-pressed", String(ok(b))));
  marcar("[data-tipo]", b => st.tipos.has(b.dataset.tipo)); marcar("[data-zona]", b => st.zonas.has(b.dataset.zona));
  marcar("[data-kv]", b => st.kv.has(b.dataset.kv)); marcar("[data-cf]", b => st.cf.has(b.dataset.cf));
  marcar("[data-dur]", b => +b.dataset.dur === st.dur); marcar("[data-sem]", b => b.dataset.sem === st.sem);
  marcar("[data-def]", () => st.def); marcar("[data-tam]", b => b.dataset.tam === st.tam);
  marcar("[data-vista]", b => b.dataset.vista === st.vista);
  const d = p.get("desde") || INICIO_ANIO, h = p.get("hasta") || ULTIMA;
  if(!p.get("desde") && !p.get("hasta")) marcarAnio();
  if(p.get("desde") || p.get("hasta")) document.querySelectorAll("[data-preset]").forEach(o => o.setAttribute("aria-pressed","false"));
  fijarRango(d < PRIMERA ? PRIMERA : d, h > ULTIMA ? ULTIMA : h);
}

/* ---------- CSV de los eventos filtrados ---------- */
function descargarCSV(){
  const ev = eventos().slice().sort((a,b)=> a.f<b.f?-1:1);
  const col = ["fecha","causa","hora_inicio","hora_fin","horas","mw","mwh","tension_kv","lineas","subestacion","zona","causa_fisica","descripcion"];
  const q = v => { const t = v==null ? "" : String(v); return /[",\n;]/.test(t) ? '"' + t.replace(/"/g,'""') + '"' : t; };
  const filas = ev.map(e => [e.f, e.tp, e.hi, e.hf, e.h, e.mw, e.mwh, e.kv, (e.ln||[]).join(" "), e.se, e.zo, (e.cf||[]).join(" | "), e.tx].map(q).join(","));
  const blob = new Blob(["\ufeff" + col.join(",") + "\n" + filas.join("\n")], {type:"text/csv;charset=utf-8"});
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob); a.download = `apagones_${st.desde}_${st.hasta}.csv`;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

/* ---------- deficit de generacion por zona ---------- */
// Zonas operativas que nombra el CND, asignadas por departamento (aproximado)
const ZONA_DEPTO = {"Cortés":"Norte","Santa Bárbara":"Norte","Yoro":"Norte",
  "Atlántida":"Litoral Atlántico","Colón":"Litoral Atlántico","Islas de la Bahía":"Litoral Atlántico","Gracias a Dios":"Litoral Atlántico",
  "Copán":"Occidente","Ocotepeque":"Occidente","Lempira":"Occidente","Intibucá":"Occidente",
  "Francisco Morazán":"Centro","Comayagua":"Centro","La Paz":"Centro",
  "El Paraíso":"Oriente","Olancho":"Oriente","Choluteca":"Sur","Valle":"Sur"};
function mapaDeficit(cont, ev, ds){
  const DEP = D.deptos || [];
  const w = Math.max(320, cont.clientWidth || 900), h = Math.max(260, Math.min(600, w * 0.56));
  const {X, Y} = proyectar(w, h);
  const def = ev.filter(e => familia(e.tp).id === "deficit");
  const z = {}, nac = {n:0, mw:0, mwh:0};
  def.forEach(e => { const a = e.zo ? (z[e.zo] || (z[e.zo] = {n:0, mw:0, mwh:0})) : nac;
    a.n++; a.mw += e.mw||0; a.mwh += e.mwh||0; });
  const maxN = Math.max(1, ...Object.values(z).map(a => a.n));
  const color = tinta("--s4"), ink = tinta("--ink"), ink2 = tinta("--ink-2"), panel = tinta("--panel"), linea = tinta("--line");
  let s = `<svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" role="img" aria-label="Deficit de generacion por zona">`;
  const caja = {};
  DEP.forEach(d => {
    const zo = ZONA_DEPTO[d.n], a = z[zo];
    const path = d.r.map(r => "M" + r.map(([lo,la]) => X(lo).toFixed(1)+","+Y(la).toFixed(1)).join("L") + "Z").join("");
    s += `<path class="depto dz" data-z="${esc(zo||"")}" d="${path}"`
       + (a ? ` style="fill:${color};fill-opacity:${(0.18 + 0.6*a.n/maxN).toFixed(2)}"` : "") + `/>`;
    d.r.forEach(r => r.forEach(([lo,la]) => { const b = caja[zo] || (caja[zo] = [1e9,1e9,-1e9,-1e9]);
      b[0]=Math.min(b[0],X(lo)); b[1]=Math.min(b[1],Y(la)); b[2]=Math.max(b[2],X(lo)); b[3]=Math.max(b[3],Y(la)); }));
  });
  Object.entries(caja).forEach(([zo, b]) => {
    const a = z[zo], x = (b[0]+b[2])/2, y = (b[1]+b[3])/2;
    s += `<text x="${x.toFixed(1)}" y="${y.toFixed(1)}" text-anchor="middle" font-size="11" font-weight="700" fill="${ink}" style="pointer-events:none">${esc(zo)}</text>`;
    s += `<text x="${x.toFixed(1)}" y="${(y+14).toFixed(1)}" text-anchor="middle" font-size="10.5" fill="${ink2}" style="pointer-events:none">${a ? nf(a.n)+(a.n===1?" evento":" eventos") : "sin eventos"}</text>`;
  });
  // recuadro de alcance nacional
  const ensDef = ds.reduce((t,d) => t + (d.g||0), 0);
  const bw = Math.min(270, w*0.44), bx = w - bw - 8, by = 8;
  s += `<rect x="${bx}" y="${by}" width="${bw}" height="92" rx="8" fill="${panel}" stroke="${color}" stroke-width="1.5"/>`
     + `<text x="${bx+12}" y="${by+20}" font-size="10" font-weight="700" fill="${color}" letter-spacing=".06em">A NIVEL NACIONAL, SIN ZONA</text>`
     + `<text x="${bx+12}" y="${by+42}" font-size="17" font-weight="700" fill="${ink}">${nf(nac.n)} eventos</text>`
     + `<text x="${bx+12}" y="${by+61}" font-size="11" fill="${ink2}">${nf(nac.mw)} MW desconectados en total</text>`
     + `<text x="${bx+12}" y="${by+80}" font-size="11" fill="${ink2}">ENS por déficit (resumen diario): <tspan font-weight="700" fill="${ink}">${nf(ensDef)} MWh</tspan></text>`;
  s += `</svg>`;
  pintar(cont, s, [[".dz", el => { const zo = el.dataset.z, a = z[zo];
    return `<b>${esc(zo)}</b>` + (a ? `<div class="r"><span>Eventos</span><span>${nf(a.n)}</span></div><div class="r"><span>MW desconectados</span><span>${nf(a.mw,1)}</span></div>`
      + (a.mwh ? `<div class="r"><span>MWh reportados</span><span>${nf(a.mwh,1)}</span></div>` : "") : `<div class="r"><span>Sin eventos de déficit en el rango</span></div>`); }]]);
  $("#leyenda-def").innerHTML = `<span><i style="background:${color}"></i>Racionamiento, baja frecuencia y pérdida de generación (más oscuro, más eventos)</span>`;
  $("#pie-def").textContent = `${nf(def.length)} eventos de déficit en el rango; ${nf(nac.n)} el CND los reporta "a nivel nacional" sin decir dónde, `
    + `por eso van en el recuadro y no en el mapa. Los eventos dan MW desconectados; la energía (MWh) sale del resumen diario del CND `
    + `y es la misma cifra que usa la tarjeta de energía no suministrada cuando filtrás por una causa de déficit. `
    + `Las zonas son las que nombra el CND; su asignación por departamento es aproximada.`;
}

/* ---------- hallazgos y titulares de cada seccion ---------- */
function hallazgos(ds, ev){
  const T = ds.reduce((a,d) => (a.t+=d.t||0, a.td+=d.td||0, a.c+=d.c||0, a.g+=d.g||0, a), {t:0, td:0, c:0, g:0});
  const pc = (x, y) => y ? nf(100*x/y, 0) + "%" : "—";
  const H = {};
  // resumen
  const act = st.tipos.size ? new Set([...st.tipos].map(ENS_DE_TIPO)) : new Set([0,1,2]);
  const soloEv = st.zonas.size || st.ses.size || st.kv.size || st.dur || st.cf.size || st.q;
  const causas = [["fallas de transmisión y distribución", T.td, 0], ["criterios de calidad y seguridad", T.c, 1], ["déficit de generación", T.g, 2]];
  const enAct = causas.filter(c => act.has(c[2])), ensAct = enAct.reduce((a,c)=>a+c[1],0);
  const topC = [...enAct].sort((a,b)=>b[1]-a[1])[0];
  const mwEv = ev.reduce((a,e)=>a+(e.mw||0),0);
  H.resumen = !ds.length ? "No hay informes en este rango."
    : soloEv ? (ev.length ? `${nf(ev.length)} eventos coinciden con los filtros, con ${nf(mwEv)} MW desconectados en total.` : "Ningún evento coincide con estos filtros.")
    : act.size < 3 ? `${topC[0][0].toUpperCase() + topC[0].slice(1)}${enAct.length > 1 ? " y otras causas filtradas" : ""}: ${nf(ensAct)} MWh sin servir, el ${pc(ensAct, T.t)} de toda la energía no suministrada.`
    : T.t ? `El ${pc(topC[1], T.t)} de la energía no suministrada viene de ${topC[0]}.` : "";
  // donde
  const porSe = {}; ev.forEach(e => (e.se_cods||[]).forEach(c => porSe[c] = (porSe[c]||0) + 1));
  const topSe = Object.entries(porSe).sort((a,b)=>b[1]-a[1])[0];
  const porL = {}; ev.forEach(e => (e.ln||[]).forEach(l => porL[l] = (porL[l]||0) + 1));
  const conL = ev.filter(e => (e.ln||[]).length).length, topL = Object.entries(porL).sort((a,b)=>b[1]-a[1]).slice(0,3);
  const sumL = topL.reduce((t,x)=>t+x[1],0);
  H.donde = topL.length >= 3 && conL ? `Tres líneas, ${topL.map(x=>x[0]).join(", ")}, suman ${nf(sumL)} fallas: el ${pc(sumL, conL)} de los eventos que nombran una línea.`
          : topSe ? `${esc((D.subestaciones[topSe[0]]||{}).nombre || topSe[0])} es la subestación con más eventos (${nf(topSe[1])}).` : "";
  // por que
  const porT = {}; ev.forEach(e => porT[e.tp] = (porT[e.tp]||0) + 1);
  const topT = Object.entries(porT).sort((a,b)=>b[1]-a[1])[0];
  const cfP = {}; ev.forEach(e => (e.cf||[]).forEach(c => cfP[c] = (cfP[c]||0) + 1));
  const cfTopP = Object.entries(cfP).sort((a,b)=>b[1]-a[1])[0], nCf = ev.filter(e => (e.cf||[]).length).length;
  const nSob = ev.filter(e => /criterios/i.test(e.tp) && /sobrecarga/i.test(e.tx||"")).length;
  H.porque = !topT ? ""
    : Object.keys(porT).length > 1 ? `"${esc(topT[0])}" es el tipo de evento más frecuente: ${nf(topT[1])} de ${nf(ev.length)} (${pc(topT[1], ev.length)}).`
        + (nSob ? ` ${nf(nSob)} son cortes para no sobrecargar transformadores.` : "")
    : nSob ? `Los ${nf(ev.length)} eventos son "${esc(topT[0])}"; ${nf(nSob)} (${pc(nSob, ev.length)}) son cortes para no sobrecargar un transformador.`
    : cfTopP ? `Los ${nf(ev.length)} eventos son "${esc(topT[0])}". Solo ${nf(nCf)} dicen la causa física; la más común es ${cfTopP[0].toLowerCase()} (${nf(cfTopP[1])}).`
    : `Los ${nf(ev.length)} eventos son "${esc(topT[0])}"; el CND no dice la causa física en ninguno.`;
  // cuando
  const hrs = Array(24).fill(0); let nh = 0;
  ev.forEach(e => { const hh = e.hi ? parseInt(e.hi, 10) : NaN; if(hh>=0 && hh<24){ hrs[hh]++; nh++; } });
  const pico = hrs.indexOf(Math.max(...hrs)), noche = hrs.slice(17,23).reduce((a,b)=>a+b,0);
  const durs = ev.map(e => e.h).filter(x => x > 0);
  H.cuando = nh ? `El ${pc(noche, nh)} de los eventos empieza entre las 17:00 y las 22:59; la hora más cargada es de ${pico}:00 a ${pico}:59.`
    + (durs.length ? ` La luz tarda ${nf(mediana(durs),1)} h en volver, en la mediana.` : "") : "";
  // generacion
  const diasDef = ds.filter(d => (d.g||0) > 0);
  const evDef = ev.filter(e => ENS_DE_TIPO(e.tp) === 2), mwDef = evDef.reduce((a,e)=>a+(e.mw||0),0);
  let genFuera = 0;
  if(D.ind && D.ind.r && ds.length){ const ix = new Map(D.dias.map((d,i) => [d.f, i])), en = new Set(ds.map(d => ix.get(d.f)));
    genFuera = D.ind.r.reduce((a,[di,,mw]) => a + (en.has(di) ? mw : 0), 0) / ds.length; }
  const nacional = diasDef.length ? `en todo el país hubo racionamiento por falta de generación en ${nf(diasDef.length)} días (${nf(T.g)} MWh)` : "en todo el país no hubo racionamiento por falta de generación";
  H.gen = !act.has(2) ? `La causa filtrada no es déficit de generación. Como contexto, ${nacional}, con ${nf(genFuera)} MW de generación fuera de servicio en promedio por día.`
    : soloEv ? (evDef.length ? `Con estos filtros hay ${nf(evDef.length)} eventos de déficit (racionamiento o baja frecuencia), con ${nf(mwDef)} MW desconectados; ${nacional}.`
                             : `Con estos filtros no hay eventos de déficit de generación; ${nacional}.`)
    : diasDef.length ? `Hubo racionamiento por falta de generación en ${nf(diasDef.length)} días, con ${nf(T.g)} MWh sin servir, entre ${fechaCorta(diasDef[0].f)} y ${fechaCorta(diasDef[diasDef.length-1].f)}. Había ${nf(genFuera)} MW de generación fuera de servicio en promedio por día.`
    : `No hubo racionamiento por déficit de generación en este rango; había ${nf(genFuera)} MW de generación fuera de servicio en promedio por día.`;
  H.datos = `${nf(ev.length)} eventos en el rango, con su descripción original del CND.`;
  Object.entries(H).forEach(([k,v]) => { const el = $("#h-"+k); if(el) el.innerHTML = v; });
  /* causas de fondo: lo que dicen los textos del CND y la indisponibilidad de generacion */
  const F = [], mesesTop = xs => { const c = {}; xs.forEach(f => c[f.slice(5,7)] = (c[f.slice(5,7)]||0) + 1);
    return Object.entries(c).sort((a,b)=>b[1]-a[1]).slice(0,2).map(([m]) => MESES[+m-1]).join(" y "); };
  // 1. transformadores saturados
  const sob = ev.filter(e => /criterios/i.test(e.tp) && /sobrecarga/i.test(e.tx||""));
  if(sob.length >= 3){
    const porT = {};
    sob.forEach(e => new Set([...(e.tx||"").matchAll(/\b([A-Z]{2,4})\s?(T\d{3})\b/g)].map(m => m[1]+" "+m[2])).forEach(t => porT[t] = (porT[t]||0) + 1));
    const top = Object.entries(porT).sort((a,b)=>b[1]-a[1]).slice(0,4);
    const hs = sob.map(e => parseInt(e.hi,10)).filter(h => h>=0), noc = hs.filter(h => h>=17 && h<=22).length;
    F.push(`<b>Transformadores al límite</b>${nf(sob.length)} de los ${nf(ev.length)} eventos (${pc(sob.length, ev.length)}) son cortes de carga hechos a propósito para que un transformador no se sobrecargue.`
      + (top.length ? ` Se repiten en ${top.map(([t,n]) => `${esc((D.subestaciones[t.split(" ")[0]]||{}).nombre || t.split(" ")[0])} (${t.split(" ")[1]}, ${n})`).join(", ")}.` : "")
      + (hs.length ? ` El ${pc(noc, hs.length)} empieza entre las 17:00 y las 22:59, cuando sube la demanda, y se concentran en ${mesesTop(sob.map(e=>e.f))}.` : "")
      + ` Es falta de capacidad de transformación, no fallas.`);
  }
  // 2. generacion fuera de servicio
  if(D.ind && D.ind.r && ds.length){
    const idx = new Map(D.dias.map((d,i) => [d.f, i])), enRango = new Set(ds.map(d => idx.get(d.f)));
    const diasDef = new Set(ds.filter(d => (d.g||0) > 0).map(d => idx.get(d.f)));
    const porDia = {}, porTipo = {};
    D.ind.r.forEach(([di,ui,mw,ti]) => { if(!enRango.has(di)) return; porDia[di] = (porDia[di]||0) + mw; porTipo[ti] = (porTipo[ti]||0) + mw; });
    const tot = Object.values(porDia).reduce((a,b)=>a+b,0), prom = tot / ds.length;
    const conDef = [...diasDef].map(i => porDia[i]||0), resto = ds.map(d => idx.get(d.f)).filter(i => !diasDef.has(i)).map(i => porDia[i]||0);
    const avg = xs => xs.length ? xs.reduce((a,b)=>a+b,0)/xs.length : 0;
    const nuevos = ["Incumplimiento de fecha de entrega", "Fin de contrato / PPA"].map(t => D.ind.t.indexOf(t)).reduce((a,i) => a + (porTipo[i]||0), 0);
    const fallaI = D.ind.t.indexOf("Falla");
    if(prom > 0) F.push(`<b>Generación fuera de servicio</b>En promedio había ${nf(prom)} MW de generación indisponible cada día, ${pc(porTipo[fallaI]||0, tot)} por falla.`
      + (conDef.length && resto.length ? ` En los ${nf(conDef.length)} días con racionamiento por déficit eran ${nf(avg(conDef))} MW, contra ${nf(avg(resto))} MW el resto de días.` : "")
      + (nuevos > 0 ? ` Un ${pc(nuevos, tot)} es capacidad que no llegó: plantas nuevas atrasadas o contratos vencidos.` : ""));
  }
  // 3. combustible
  const comb = ev.filter(e => /combustible/i.test(e.tx||""));
  if(comb.length){
    const plantas = [...new Set(comb.map(e => ((e.tx||"").match(/planta\s+([A-ZÁÉÍÓÚ][\wáéíóúñ]*(?:\s+[A-ZÁÉÍÓÚ][\wáéíóúñ]*){0,4})/)||[])[1]).filter(Boolean))].slice(0,3);
    F.push(`<b>Plantas sin combustible</b>${nf(comb.length)} eventos ocurrieron porque una planta térmica se quedó sin combustible${plantas.length ? ` (${plantas.map(esc).join("; ")})` : ""}.`);
  }
  // 4. fallas en la red: causa fisica
  const fr = ev.filter(e => /transmisi|transformador/i.test(e.tp) && !/criterios/i.test(e.tp));
  const conCf = fr.filter(e => (e.cf||[]).length), cfc = {};
  conCf.forEach(e => e.cf.forEach(c => cfc[c] = (cfc[c]||0) + 1));
  const cfTop = Object.entries(cfc).sort((a,b)=>b[1]-a[1]).slice(0,3);
  if(fr.length) F.push(`<b>Fallas en líneas y transformadores</b>${nf(fr.length)} eventos son fallas de la red.`
    + (cfTop.length ? ` Solo ${nf(conCf.length)} dicen la causa física; entre esos dominan ${cfTop.map(([c,n]) => `${c.toLowerCase()} (${n})`).join(", ")}.` : " El CND casi nunca dice la causa física.")
    + (cfc["Incendio o quema"] ? ` Las quemas pesan en la temporada seca.` : ""));
  // 5. interconexion regional
  const reg = ev.filter(e => /interconexi/i.test(e.tp));
  if(reg.length) F.push(`<b>Problemas que vienen de la región</b>${nf(reg.length)} eventos empezaron en la interconexión con los países vecinos y desconectaron ${nf(reg.reduce((a,e)=>a+(e.mw||0),0))} MW en total.`);
  $("#fondo").innerHTML = F.length ? F.map(x => `<li>${x}</li>`).join("") : "<li>No hay suficientes eventos en este rango para explicar las causas.</li>";
  const items = [["donde","--s2"],["porque","--s1"],["cuando","--s3"],["gen","--s4"]].filter(([k]) => H[k]);
  const nombres = {donde:"Dónde falla", porque:"Por qué", cuando:"Cuándo", gen:"Generación"};
  $("#hallazgos").innerHTML = items.map(([k,c]) => `<li style="--c:var(${c})"><a href="#sec-${k}" data-ir="${k}"><small>${nombres[k]} →</small><span>${H[k]}</span></a></li>`).join("");
}

function render(){
  const ds = dias(), ev = eventos(), modo = modoDe(ds.length);
  const buckets = porBucket(ds, modo);

  $("#actualizado").textContent = D.actualizado;

  /* KPIs: la ENS sigue al filtro de causa (sus tres categorias); el costo CRIE
     del dia se reparte en proporcion a la parte seleccionada */
  const activas = st.tipos.size ? new Set([...st.tipos].map(ENS_DE_TIPO)) : new Set([0,1,2]);
  const parte = d => [d.td||0, d.c||0, d.g||0].reduce((t,v,j) => t + (activas.has(j) ? v : 0), 0);
  const ensTot = ds.reduce((a,d)=>a+parte(d),0);
  const cxTot = ds.reduce((a,d)=>a+(d.t ? (d.cx||0)*parte(d)/d.t : 0),0);
  const soloEventos = st.zonas.size || st.ses.size || st.kv.size || st.dur || st.cf.size || st.q;
  const unEns = soloEventos ? "MWh · total del país, no filtra por zona ni línea" : "MWh";
  const prMax = ds.reduce((a,d)=>Math.max(a, d.pr||0),0);
  const horas = ev.reduce((a,e)=>a+(e.h||0),0);
  // duracion por evento; se descartan las de 23 h o mas: son horas de fin escritas
  // antes que la de inicio en el informe (p. ej. "de 14:21 h a 14:11 h"), no apagones de un dia
  const dursEv = ev.map(e => e.h).filter(x => x > 0 && x < 23);
  const durProm = dursEv.length ? dursEv.reduce((a,b)=>a+b,0) / dursEv.length : null;
  // horas sin luz por usuario (equivalente): ENS / carga media del rango. Supone que los
  // cortes se reparten en proporcion al consumo, como el TIEPI; no cuenta clientes
  const conE = ds.filter(d => d.e > 0), cargaMedia = conE.length ? conE.reduce((a,d)=>a+d.e,0) / (24*conE.length) : 0;
  const hUsuario = cargaMedia ? ensTot / cargaMedia : null;
  const mayor = ev.reduce((a,e)=>Math.max(a, e.mw||0), 0);
  const mars = ds.map(d=>d.mar).filter(v=>v!=null);
  const marMin = mars.length ? Math.min(...mars) : null;
  const tiles = [
    ["Energia no suministrada", nf(ensTot), unEns],
    ["Promedio por dia", nf(ds.length ? ensTot/ds.length : 0), "MWh"],
    ["Eventos de apagon", nf(ev.length), ds.length+" dias con informe"],
    ["Horas de interrupcion", nf(horas,1), "suma de eventos"],
    ["Horas sin luz por usuario", hUsuario == null ? "—" : nf(hUsuario,1) + " h", (soloEventos ? "equivalente, promedio del país (no filtra por zona)" : "equivalente en el rango" + (hUsuario != null && ds.length >= 28 ? " · " + nf(hUsuario/ds.length*30,1) + " h al mes" : ""))],
    ["Duración promedio", durProm == null ? "—" : nf(durProm,1) + " h", dursEv.length ? "por evento · mediana " + nf(mediana(dursEv),1) + " h" : "sin horas de inicio y fin"],
    ["Mayor evento", mayor ? nf(mayor,1) : "—", "MW desconectados"],
    ["Margen minimo de reserva", marMin==null?"—":nf(marMin), "MW en punta nocturna"],
    ["Costo ENS · CRIE", "$" + nf(cxTot/1e6,1) + " M", "USD, escalonado (prom. " + nf(ensTot ? cxTot/ensTot : 0) + "/MWh)"],
    ["Costo ENS · CREE", "$" + nf(ensTot*CENS.cree/1e6,1) + " M", "USD, a " + nf(CENS.cree) + "/MWh"],
    ["Costo · corte imprevisto", "$" + nf(ensTot*CENS.imp/1e6,1) + " M", "USD, a " + nf(CENS.imp) + "/MWh (CRIE, Honduras)"],
  ];
  $("#kpis").innerHTML = tiles.map(([et,vl,un],i) =>
    `<div class="kpi${i>=8 ? " costo" : ""}"><span class="et">${et}</span>
     <span class="vl${i===7 && marMin<0 ? " neg":""}">${vl}</span>
     <span class="un">${un}</span></div>`).join("");

  /* alerta */
  const tot = SERIES_ENS.map((s,j) => activas.has(j) ? buckets.reduce((a,b)=>a+b.vals[j],0) : 0);
  const suma = tot.reduce((a,b)=>a+b,0);
  const iMax = tot.indexOf(Math.max(...tot));
  const porTipo = conteo(ev, e=>e.tp);
  let txt;
  if(!ds.length){ txt = "No hay informes en el rango seleccionado."; }
  else {
    const queEns = activas.size < 3 ? ` por ${[...activas].sort().map(j => SERIES_ENS[j].nombre.toLowerCase()).join(" y ")}` : "";
    txt = `En los <b>${ds.length} días</b> entre ${fechaCorta(st.desde)} y ${fechaCorta(st.hasta)}
      el sistema dejó de servir <b>${nf(ensTot)} MWh</b>${queEns}${soloEventos ? " en todo el país (la energía no se reporta por zona ni línea)" : ""}.`;
    if(activas.size > 1) txt += ` La causa dominante es <b>${SERIES_ENS[iMax].nombre.toLowerCase()}</b>,
      con ${nf(tot[iMax])} MWh, el <b>${nf(suma?100*tot[iMax]/suma:0,1)}%</b>.`;
    txt += ` Con la metodología escalonada de la CRIE esa energía le costó a los usuarios
      unos <b>USD ${nf(cxTot/1e6,1)} M</b>; al precio regulatorio de la CREE
      (USD ${nf(CENS.cree)}/MWh) serían USD ${nf(ensTot*CENS.cree/1e6,1)} M, y valorada toda como
      corte imprevisto (USD ${nf(CENS.imp)}/MWh), USD ${nf(ensTot*CENS.imp/1e6,1)} M. El día más
      hondo faltó el ${nf(prMax,1)}% de la demanda.`;
    if(porTipo.length) txt += ` De los ${ev.length} eventos ${soloEventos ? "que coinciden con los filtros" : "descritos"}, el más frecuente fue
      <b>${esc(porTipo[0].k.toLowerCase())}</b> (${porTipo[0].n} veces).`;
  }
  $("#alerta-txt").innerHTML = txt;
  const mwTot = ev.reduce((a,e)=>a+(e.mw||0),0);
  $("#cj-cifras").innerHTML = [
    soloEventos ? [nf(mwTot), "MW desconectados en estos eventos"] : [nf(ensTot), "MWh sin servir" + (activas.size < 3 ? " (causa filtrada)" : "")],
    soloEventos ? [nf(ensTot), "MWh sin servir en todo el país"] : ["$" + nf(cxTot/1e6,1) + " M", "costo para usuarios (CRIE)"],
    [nf(ev.length), "eventos"]].map(([v,t]) => `<div><dd>${v}</dd><dt>${t}</dt></div>`).join("");
  if(typeof resumirDD === "function") resumirDD();
  { const partes = [`<b>${fechaCorta(st.desde)} – ${fechaCorta(st.hasta)}</b>`];
    document.querySelectorAll(".filtros-dd .dd").forEach(d => { const v = d.querySelector(".dd-v");
      if(v && v.textContent !== v.dataset.todo) partes.push(`${esc(d.querySelector(".dd-et").textContent)}: <b>${esc(v.textContent)}</b>`); });
    if(st.q) partes.push(`Búsqueda: <b>${esc(st.q)}</b>`);
    $("#cj-filtros").innerHTML = (partes.length > 1 ? "Con filtros · " : "Sin filtros · ") + partes.join(" · "); }

  /* grafico ENS: el filtro de causa elige cuales de las tres categorias se ven */
  const idx = [0,1,2].filter(j => activas.has(j));
  const serVis = idx.map(j => SERIES_ENS[j]);
  const bVis = buckets.map(b => ({...b, vals: idx.map(j => b.vals[j]), total: idx.reduce((t,j) => t + b.vals[j], 0)}));
  $("#leyenda-ens").innerHTML = SERIES_ENS.map((s,j) =>
    `<span style="${activas.has(j) ? "" : "opacity:.35"}"><i style="background:${tinta(s.color)}"></i>${s.nombre}
     <b style="color:var(--ink)">${nf(suma?100*tot[j]/suma:0,1)}%</b></span>`).join("");
  apiladas($("#ch-ens"), bVis, serVis, modo);
  $("#nota-ens").textContent = st.tipos.size
    ? `Filtrado por causa: muestra ${serVis.map(s => s.nombre.toLowerCase()).join(" y ")}. Zona, tensión y subestación no aplican: el CND da la ENS como total diario del país.`
    : "Clasificación del propio CND. Es el total diario del país: responde a fechas, días y causa, no a zona, tensión ni subestación.";
  $("#tb-ens").innerHTML = `<table><thead><tr><th>Periodo</th>` +
    serVis.map(s=>`<th class="num">${s.nombre} (MWh)</th>`).join("") +
    `<th class="num">Total</th><th class="num">Costo CRIE (USD M)</th><th class="num">Costo CREE (USD M)</th><th class="num">Corte imprevisto (USD M)</th></tr></thead><tbody>` +
    bVis.map(b=>`<tr><td class="cod">${esc(etiquetaBucket(b.k,modo))}</td>` +
      b.vals.map(v=>`<td class="num">${nf(v)}</td>`).join("") +
      `<td class="num">${nf(b.total)}</td><td class="num">${nf(b.cx/1e6,2)}</td><td class="num">${nf(b.total*CENS.cree/1e6,2)}</td><td class="num">${nf(b.total*CENS.imp/1e6,2)}</td></tr>`).join("") + `</tbody></table>`;

  /* mapa */
  $("#vista-se").hidden = st.vista !== "se"; $("#vista-red").hidden = st.vista !== "red"; $("#vista-def").hidden = st.vista !== "def";
  if(st.vista === "se") mapa($("#ch-mapa"), ev);
  if(st.vista === "def") mapaDeficit($("#ch-def"), ev, ds);

  /* red de transmision */
  if(st.vista === "red") mapaRed($("#ch-red"), ev);

  /* mapa de calor */
  calor($("#ch-calor"), ev);

  /* tiempo de restablecimiento */
  const grupos = {};
  ev.forEach(e => { if(e.h==null || e.h<=0) return; const k = st.rest==="zo" ? e.zo : e.tp; if(!k) return; (grupos[k] = grupos[k]||[]).push(e.h); });
  const rest = Object.entries(grupos).filter(([,v]) => v.length >= 3)
    .map(([k,v]) => ({etiqueta:k, valor:+mediana(v).toFixed(2), n:v.length, max:Math.max(...v)}))
    .sort((a,b) => b.valor - a.valor);
  barrasH($("#ch-rest"), rest.map(r => ({etiqueta:r.etiqueta, valor:r.valor, dec:1, suf:" h", color: st.rest==="tp" ? familia(r.etiqueta).color : "--s1",
    detalle:`<div class="r"><span>Mediana</span><span>${nf(r.valor,1)} h</span></div><div class="r"><span>Eventos con duración</span><span>${nf(r.n)}</span></div><div class="r"><span>Más largo</span><span>${nf(r.max,1)} h</span></div>`})), 26);
  const conH = ev.filter(e => e.h!=null && e.h>0).length;
  $("#pie-rest").textContent = `Con ${nf(conH)} de ${nf(ev.length)} eventos que traen hora de inicio y de fin. Grupos con al menos 3 eventos.`;

  /* generacion fuera de servicio */
  const gen = new Map();
  ds.forEach(d => { const k = clave(d.f, modo); const a = gen.get(k) || {k, b:0, mw:0, n:0};
    a.b += d.g||0; a.mw += IND_DIA[d.f]||0; a.n++; gen.set(k, a); });
  const filasGen = [...gen.values()].sort((x,y)=>x.k<y.k?-1:1).map(a => ({k:a.k, b:a.b, l:a.n ? a.mw/a.n : 0}));
  $("#leyenda-gen").innerHTML = `<span><i style="background:${tinta("--s2")}"></i>MW de generación indisponibles, promedio diario</span>`
    + `<span><i style="background:${tinta("--s4")}"></i>ENS por déficit de generación (MWh)</span>`;
  barrasLinea($("#ch-gen"), filasGen, modo);

  /* unidades mas tiempo fuera */
  const enRango = new Set(ds.map(d => IDX_DIA[d.f]));
  const porU = {};
  (D.ind.r||[]).forEach(([d,u,mw,t]) => { if(!enRango.has(d)) return;
    const a = porU[u] || (porU[u] = {mw:0, dias:new Set(), t:{}}); a.mw += mw; a.dias.add(d); a.t[t] = (a.t[t]||0)+1; });
  const topU = Object.entries(porU).map(([u,a]) => ({u:D.ind.u[+u], prom:a.mw/Math.max(1,ds.length), dias:a.dias.size,
      tipo:D.ind.t[+Object.keys(a.t).sort((x,y)=>a.t[y]-a.t[x])[0]]}))
    .sort((a,b) => b.prom - a.prom).slice(0,10);
  barrasH($("#ch-unid"), topU.map(x => ({etiqueta:x.u, valor:Math.round(x.prom), detalle:
    `<div class="r"><span>MW promedio fuera</span><span>${nf(x.prom,1)}</span></div><div class="r"><span>Días reportada fuera</span><span>${nf(x.dias)} de ${nf(ds.length)}</span></div><div class="r"><span>Causa más común</span><span>${esc(x.tipo)}</span></div>`})), 26, "--s2");

  /* causas fisicas */
  const porCf = {};
  ev.forEach(e => (e.cf||[]).forEach(c => { const a = porCf[c] || (porCf[c] = {n:0, mw:0}); a.n++; a.mw += e.mw||0; }));
  const conCf = ev.filter(e => (e.cf||[]).length).length;
  $("#n-cf").textContent = `${nf(conCf)} de ${nf(ev.length)} eventos`;
  barrasH($("#ch-cf"), Object.entries(porCf).sort((a,b)=>b[1].n-a[1].n).map(([k,a]) => ({etiqueta:k, valor:a.n,
    detalle:`<div class="r"><span>Eventos</span><span>${nf(a.n)}</span></div><div class="r"><span>MW de carga</span><span>${nf(a.mw,1)}</span></div>`})), 26, "--s3");

  /* lineas cronicas */
  cronicas(ev);

  /* eventos por tipo */
  $("#leyenda-fam").innerHTML = FAMILIAS.map(f =>
    `<span><i style="background:${tinta(f.color)}"></i>${f.nombre}</span>`).join("");
  $("#n-tipos").textContent = ev.length + " eventos";
  barrasH($("#ch-tipos"), porTipo.map(t => ({
    etiqueta:t.k, valor:t.n, color:familia(t.k).color,
    detalle:`<div class="r"><span>Eventos</span><span>${nf(t.n)}</span></div>
             <div class="r"><span>MW de carga</span><span>${nf(t.mw,1)}</span></div>
             <div class="r"><span>Horas</span><span>${nf(t.h,1)}</span></div>`,
  })), 26);

  /* margen de reserva */
  lineaCero($("#ch-margen"), buckets.filter(b=>isFinite(b.mar)).map(b=>({k:b.k, v:b.mar})), modo);

  /* lineas y subestaciones */
  const det = o => `<div class="r"><span>Eventos</span><span>${nf(o.n)}</span></div>
    <div class="r"><span>MW de carga</span><span>${nf(o.mw,1)}</span></div>
    <div class="r"><span>Horas</span><span>${nf(o.h,1)}</span></div>`;
  barrasH($("#ch-lineas"), conteo(ev, e=>e.ln).slice(0,10)
    .map(o=>({etiqueta:o.k, valor:o.n, detalle:det(o)})), 26, "--s1");
  barrasH($("#ch-se"), conteo(ev, e=>e.se).slice(0,10)
    .map(o=>({etiqueta:o.k, valor:o.n, detalle:det(o)})), 26, "--s1");

  hallazgos(ds, ev);
  aHash();
  if(typeof resumirDD === "function") resumirDD();

  /* tabla */
  const filas = ev.slice().sort((a,b)=> a.f<b.f?1:a.f>b.f?-1:0);
  const tope = 250;
  $("#conteo-tabla").textContent = filas.length > tope
    ? `mostrando los ${tope} mas recientes de ${filas.length}`
    : `${filas.length} eventos`;
  $("#tabla").innerHTML = `<thead><tr>
      <th>Fecha</th><th>Causa</th><th>Horario</th><th class="num">Horas</th>
      <th class="num">MW</th><th class="num">MWh</th><th>Linea</th>
      <th>Subestacion</th><th>Zona</th><th>Descripcion del CND</th>
    </tr></thead><tbody>` + filas.slice(0,tope).map(e => `<tr>
      <td class="cod">${fechaCorta(e.f)}</td>
      <td><span class="marca-tipo"><i style="background:${tinta(familia(e.tp).color)}"></i>${esc(e.tp)}</span></td>
      <td class="cod">${e.hi ? esc(e.hi) + (e.hf ? "–"+esc(e.hf) : "") : "—"}</td>
      <td class="num">${e.h==null?"—":nf(e.h,1)}</td>
      <td class="num">${e.mw==null?"—":nf(e.mw,1)}</td>
      <td class="num">${e.mwh==null?"—":nf(e.mwh,1)}</td>
      <td class="cod">${e.ln.length?esc(e.ln.join(", ")):"—"}</td>
      <td>${esc(e.se||"—")}</td><td>${esc(e.zo||"—")}</td>
      <td class="desc">${esc(e.tx)}</td></tr>`).join("") + `</tbody>`;
}

/* ---------- controles ---------- */
function fijarRango(desde, hasta){
  st.desde = desde; st.hasta = hasta;
  $("#desde").value = desde; $("#hasta").value = hasta;
  render();
}
const PRIMERA = D.dias[0].f, ULTIMA = D.dias[D.dias.length-1].f;
// vista por defecto: el año del informe mas reciente (en 2027 sera 2027)
const INICIO_ANIO = ULTIMA.slice(0,4) + "-01-01" < PRIMERA ? PRIMERA : ULTIMA.slice(0,4) + "-01-01";
const marcarAnio = () => document.querySelectorAll("[data-preset]").forEach(o =>
  o.setAttribute("aria-pressed", String(o.dataset.preset === "anio")));
function menos(dias){
  const d = new Date(ULTIMA+"T00:00:00");
  d.setDate(d.getDate()-dias+1);
  const s = d.toISOString().slice(0,10);
  return s < PRIMERA ? PRIMERA : s;
}

$("#chips-tipo").insertAdjacentHTML("beforeend", D.tipos.map(t =>
  `<button class="chip" data-tipo="${esc(t)}" aria-pressed="false">
     <i class="pt" style="background:${"var("+familia(t).color+")"}"></i>${esc(t)}</button>`).join(""));
$("#chips-zona").insertAdjacentHTML("beforeend", ZONAS.map(z =>
  `<button class="chip" data-zona="${esc(z)}" aria-pressed="false">${esc(z)}</button>`).join(""));

function alternar(btn, conjunto, valor){
  const activo = btn.getAttribute("aria-pressed") === "true";
  btn.setAttribute("aria-pressed", String(!activo));
  activo ? conjunto.delete(valor) : conjunto.add(valor);
  render();
}
document.querySelectorAll("[data-tipo]").forEach(b =>
  b.addEventListener("click", () => alternar(b, st.tipos, b.dataset.tipo)));
document.querySelectorAll("[data-zona]").forEach(b =>
  b.addEventListener("click", () => alternar(b, st.zonas, b.dataset.zona)));

/* ---------- boton (i): que muestra cada panel ---------- */
const INFO = {
  "Energia no suministrada por causa": "Energía que el sistema dejó de entregar (MWh), según el resumen diario del CND, en tres categorías: fallas de transmisión y distribución, criterios de calidad y seguridad (carga desconectada a propósito para proteger la red) y déficit de generación (no hubo suficiente generación). Es un total del país: responde a fechas, días y causa, no a zona ni línea.",
  "Dónde ocurren los incidentes": "Tres vistas. Subestaciones: un círculo por subestación que el CND nombra en el evento, del tamaño de sus eventos o MW y del color de la causa más común. Líneas de transmisión: la red del PERT, más gruesa y roja donde más falla. Déficit por zona: racionamientos y baja frecuencia por zona; la mayoría no dice dónde y va en el recuadro nacional.",
  "Subestaciones mas afectadas": "Las 10 subestaciones que más aparecen en los eventos del rango filtrado. Un evento puede nombrar varias subestaciones.",
  "Lineas con mas fallas": "Las 10 líneas de transmisión (código L###) que más aparecen en los eventos del rango filtrado.",
  "Líneas crónicas": "Líneas que fallaron al menos dos veces en el rango: cuántas veces, cada cuántos días en promedio, la última falla, y la carga (MW) y horas afectadas. Sirve para priorizar mantenimiento.",
  "Eventos por tipo": "Cuántos eventos hubo de cada tipo, con la clasificación que usa el CND en su informe. El color agrupa los tipos en fallas de red, desconexión de carga, déficit de generación y mantenimiento.",
  "Causas físicas que menciona el CND": "Causas que aparecen escritas en la descripción del evento: vegetación, incendio o quema, lluvia, daño en equipo, animales o vandalismo. La mayoría de los eventos no dice la causa física, así que esto es indicativo, no una estadística completa.",
  "Cuándo empiezan los eventos": "Cada celda es una hora del día en un día de la semana. Más oscuro, más eventos empezaron a esa hora. Usa la hora de inicio que reporta el CND.",
  "Cuánto tarda en volver la luz": "Mediana de la duración de los eventos (de la hora de inicio a la de restablecimiento), por zona o por tipo. Solo cuenta eventos con ambas horas y grupos con al menos 3 eventos.",
  "Generación fuera de servicio y déficit": "Línea roja (eje derecho, MW): promedio diario de capacidad de generación indisponible por falla o mantenimiento, según la página 3 del informe. Barras moradas (eje izquierdo, MWh): energía no servida por déficit de generación. Son dos escalas distintas; lo importante es si suben juntas.",
  "Unidades más tiempo fuera": "Las 10 unidades generadoras con más MW indisponibles en promedio durante el rango, con los días que estuvieron reportadas fuera y su causa más común.",
  "Margen de reserva en la punta nocturna": "Generación disponible menos la demanda en la hora pico de la noche (MW), según el CND. Si es positivo, sobraba generación; si es negativo, la demanda superó lo disponible y hubo que racionar o importar. La línea en cero marca el límite.",
  "Detalle de eventos": "Cada evento del rango filtrado con la descripción original del CND. Se puede descargar en CSV desde el sitio público."
};
document.querySelectorAll(".panel header h2").forEach(h => {
  const txt = INFO[h.textContent.trim()]; if(!txt) return;
  const b = document.createElement("button");
  b.className = "info"; b.type = "button"; b.textContent = "i"; b.setAttribute("aria-label", "Qué muestra este gráfico: " + txt);
  const ver = e => { const r = b.getBoundingClientRect(); tip.classList.add("ancho");
    verTip({clientX: e.clientX ?? r.right, clientY: e.clientY ?? r.top}, txt); };
  const ocultar = () => { ocultarTip(); tip.classList.remove("ancho"); };
  b.addEventListener("mouseenter", ver); b.addEventListener("mouseleave", ocultar);
  b.addEventListener("focus", e => { const r = b.getBoundingClientRect(); ver({clientX:r.right, clientY:r.top}); });
  b.addEventListener("blur", ocultar);
  b.addEventListener("click", e => { e.stopPropagation(); tip.hidden ? ver(e) : ocultar(); });
  h.append(b);
});
document.addEventListener("click", e => { if(!e.target.closest(".info") && tip.classList.contains("ancho")){ ocultarTip(); tip.classList.remove("ancho"); } });

// el boton del año toma el año del dato mas reciente: en 2027 dira 2027
$("#btn-anio").textContent = ULTIMA.slice(0,4);
document.querySelectorAll("[data-preset]").forEach(b => b.addEventListener("click", () => {
  const yaActivo = b.getAttribute("aria-pressed") === "true";
  document.querySelectorAll("[data-preset]").forEach(o => o.setAttribute("aria-pressed","false"));
  const p = b.dataset.preset;
  // un segundo clic sobre el mismo boton vuelve a todo el historial
  if(yaActivo){ fijarRango(PRIMERA, ULTIMA); return; }
  b.setAttribute("aria-pressed","true");
  if(p==="todo") fijarRango(PRIMERA, ULTIMA);
  else if(p==="anio") fijarRango(INICIO_ANIO, ULTIMA);
  else fijarRango(menos(+p), ULTIMA);
}));
["#desde","#hasta"].forEach(sel => $(sel).addEventListener("change", () => {
  document.querySelectorAll("[data-preset]").forEach(o => o.setAttribute("aria-pressed","false"));
  st.desde = $("#desde").value || PRIMERA;
  st.hasta = $("#hasta").value || ULTIMA;
  render();
}));
let temporizador;
$("#buscar").addEventListener("input", e => {
  clearTimeout(temporizador);
  temporizador = setTimeout(() => { st.q = pelar(e.target.value.trim()); render(); }, 180);
});
$("#limpiar").addEventListener("click", () => {
  st.tipos.clear(); st.zonas.clear(); st.ses.clear(); st.q = "";
  st.kv.clear(); st.cf.clear(); st.dur = 0; st.sem = ""; st.def = false;
  $("#buscar").value = "";
  document.querySelectorAll(".chip").forEach(c => c.setAttribute("aria-pressed","false"));
  marcarAnio();
  fijarRango(INICIO_ANIO, ULTIMA);
});
$("#chips-cf").insertAdjacentHTML("beforeend", (D.causas_fisicas||[]).map(c =>
  `<button class="chip" data-cf="${esc(c)}" aria-pressed="false">${esc(c)}</button>`).join(""));
document.querySelectorAll("[data-kv]").forEach(b => b.addEventListener("click", () => alternar(b, st.kv, b.dataset.kv)));
document.querySelectorAll("[data-cf]").forEach(b => b.addEventListener("click", () => alternar(b, st.cf, b.dataset.cf)));
function exclusivo(sel, campo, valor, btn){
  const activo = btn.getAttribute("aria-pressed") === "true";
  document.querySelectorAll(sel).forEach(o => o.setAttribute("aria-pressed","false"));
  btn.setAttribute("aria-pressed", String(!activo));
  st[campo] = activo ? (campo==="dur" ? 0 : "") : valor;
  render();
}
document.querySelectorAll("[data-dur]").forEach(b => b.addEventListener("click", () => exclusivo("[data-dur]", "dur", +b.dataset.dur, b)));
document.querySelectorAll("[data-sem]").forEach(b => b.addEventListener("click", () => {
  b.setAttribute("aria-pressed", String(b.getAttribute("aria-pressed") !== "true"));
  const on = [...document.querySelectorAll("[data-sem]")].filter(x => x.getAttribute("aria-pressed") === "true").map(x => x.dataset.sem);
  st.sem = on.length === 1 ? on[0] : "";
  render();
}));
/* resumen de cada desplegable y cierre al tocar fuera */
function resumirDD(){
  document.querySelectorAll(".dd").forEach(d => {
    const v = d.querySelector(".dd-v"), sel = [...d.querySelectorAll('.chip[aria-pressed="true"]')].map(b => b.textContent.trim());
    const tot = d.querySelectorAll(".chip").length;
    v.textContent = !sel.length ? v.dataset.todo : sel.length === 1 ? sel[0] : `${sel.length} de ${tot}`;
    d.classList.toggle("activo", sel.length > 0);
  });
}
document.addEventListener("click", e => document.querySelectorAll(".dd[open]").forEach(d => { if(!d.contains(e.target)) d.open = false; }));
document.querySelectorAll(".dd").forEach(d => d.addEventListener("toggle", () => {
  if(d.open) document.querySelectorAll(".dd[open]").forEach(o => { if(o !== d) o.open = false; }); }));
{ const barra = $(".barra"), raiz = document.documentElement;
  const medir = () => raiz.style.setProperty("--barra-h",
    getComputedStyle(barra).position === "sticky" ? barra.offsetHeight + "px" : "0px");
  const roBarra = new ResizeObserver(medir); roBarra.observe(barra); addEventListener("resize", medir); medir(); }
/* ---------- cajon lateral del resumen ---------- */
const cajon = $("#cajon"), velo = $("#velo"), abridores = [...document.querySelectorAll(".abre-cajon")];
let antesDeCajon = null;
function cajonAbierto(si){
  if(si) antesDeCajon = document.activeElement;
  cajon.classList.toggle("abierto", si); cajon.setAttribute("aria-hidden", String(!si)); velo.hidden = !si;
  abridores.forEach(b => b.setAttribute("aria-expanded", String(si)));
  $(".pestana").hidden = si;
  if(si) $(".cajon-x").focus(); else if(antesDeCajon && antesDeCajon.focus) antesDeCajon.focus();
}
abridores.forEach(b => b.addEventListener("click", () => cajonAbierto(!cajon.classList.contains("abierto"))));
$(".cajon-x").addEventListener("click", () => cajonAbierto(false));
velo.addEventListener("click", () => cajonAbierto(false));
document.addEventListener("keydown", e => { if(e.key === "Escape" && cajon.classList.contains("abierto")) cajonAbierto(false); });
document.addEventListener("click", e => {
  const a = e.target.closest("[data-ir]"); if(!a) return;
  if(a.closest("#cajon")) { antesDeCajon = null; cajonAbierto(false); }
  e.preventDefault(); const sec = $("#sec-" + a.dataset.ir); if(sec) sec.scrollIntoView({behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth"});
});
{ const fd = $(".filtros-dd"), raiz = document.documentElement;
  const alto = () => raiz.style.setProperty("--pegado-h", (parseFloat(getComputedStyle(raiz).getPropertyValue("--barra-h"))||0) + fd.offsetHeight + 8 + "px");
  const roFd = new ResizeObserver(alto); roFd.observe(fd); addEventListener("resize", alto); alto();
  const links = [...document.querySelectorAll(".nav-sec a")];
  const obsSec = new IntersectionObserver(xs => xs.forEach(x => { if(x.isIntersecting)
    links.forEach(l => l.classList.toggle("activa", "sec-" + l.dataset.ir === x.target.id)); }), {rootMargin:"-35% 0px -60% 0px"});
  document.querySelectorAll(".bloque").forEach(b => obsSec.observe(b)); }
{ const fd = $(".filtros-dd"), centinela = document.createElement("div");
  fd.before(centinela);
  new IntersectionObserver(([x]) => fd.classList.toggle("pegado", !x.isIntersecting)).observe(centinela); }
document.addEventListener("keydown", e => { if(e.key === "Escape") document.querySelectorAll(".dd[open]").forEach(d => d.open = false); });
document.querySelectorAll("[data-def]").forEach(b => b.addEventListener("click", () => {
  st.def = !st.def; b.setAttribute("aria-pressed", String(st.def)); render(); }));
document.querySelectorAll("[data-rest]").forEach(b => b.addEventListener("click", () => {
  st.rest = b.dataset.rest;
  document.querySelectorAll("[data-rest]").forEach(x => x.setAttribute("aria-pressed", String(x === b)));
  render();
}));
$("#copiar").addEventListener("click", async e => {
  aHash();
  try { await navigator.clipboard.writeText(location.href); e.target.textContent = "Enlace copiado"; }
  catch { prompt("Copiá este enlace:", location.href); }
  setTimeout(() => e.target.textContent = "Copiar enlace", 1800);
});
$("#csv").addEventListener("click", descargarCSV);

$("#alt-ens").addEventListener("click", e => {
  const tabla = $("#tb-ens"), graf = $("#ch-ens"), ley = $("#leyenda-ens");
  const verTabla = tabla.classList.contains("oculto");
  tabla.classList.toggle("oculto", !verTabla);
  graf.classList.toggle("oculto", verTabla);
  ley.classList.toggle("oculto", verTabla);
  e.target.textContent = verTabla ? "Ver como grafico" : "Ver como tabla";
});

document.querySelectorAll("[data-vista]").forEach(b => b.addEventListener("click", () => {
  st.vista = b.dataset.vista;
  document.querySelectorAll("[data-vista]").forEach(x => x.setAttribute("aria-pressed", String(x === b)));
  render();
}));
document.querySelectorAll("[data-tam]").forEach(b => b.addEventListener("click", () => {
  st.tam = b.dataset.tam;
  document.querySelectorAll("[data-tam]").forEach(x => x.setAttribute("aria-pressed", x === b));
  render();
}));

let redibujar;
addEventListener("resize", () => { clearTimeout(redibujar); redibujar = setTimeout(render, 160); });
matchMedia("(prefers-color-scheme: dark)").addEventListener("change", render);
new MutationObserver(render).observe(document.documentElement, {attributeFilter:["data-theme"]});

$("#desde").min = $("#hasta").min = PRIMERA;
$("#desde").max = $("#hasta").max = ULTIMA;
deHash();
</script>"""


def main():
    if not ENTRADA.exists():
        print(f"No encuentro {ENTRADA}. Corre antes extraer_ens_cnd.py.")
        return
    datos = construir_datos()
    logo = BASE_DIR / "Referencias" / "logo_potencia_blanco.png"
    logo_uri = ("data:image/png;base64," + base64.b64encode(logo.read_bytes()).decode()
                if logo.exists() else "")
    cuerpo = (CUERPO.replace("__LOGO__", logo_uri)
              .replace("__URL_CREE__", FUENTE_CREE)
              .replace("__URL_CRIE__", FUENTE_CRIE)
              .replace("__CREE__", f"{CENS_CREE:,.0f}")
              .replace("__CRIE__", f"{CENS_CRIE:,.0f}"))
    inner = CABEZA + "\n" + cuerpo.replace(
        "__DATOS__", json.dumps(datos, ensure_ascii=False, separators=(",", ":")))
    html = ('<!doctype html>\n<html lang="es">\n<head>\n<meta charset="utf-8">\n'
            '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
            + inner.split("</style>")[0] + "</style>\n</head>\n<body style=\"margin:0\">\n"
            + "</style>".join(inner.split("</style>")[1:]) + "\n</body>\n</html>\n")
    SALIDA.write_text(html, encoding="utf-8")
    print(f"Tablero web generado: {SALIDA}")

    # Si el proyecto esta versionado con una carpeta docs/, se escribe ahi la
    # misma pagina como index.html: es lo que publica GitHub Pages.
    docs = BASE_DIR / "docs"
    if docs.is_dir():
        (docs / "index.html").write_text(html, encoding="utf-8")
        print(f"Copia para GitHub Pages: {docs / 'index.html'}")
    print(f"  {len(datos['dias'])} dias | {len(datos['eventos'])} eventos | "
          f"{round(len(html)/1024)} kB")


if __name__ == "__main__":
    main()
