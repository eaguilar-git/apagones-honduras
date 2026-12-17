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

from costo_ens import (CENS_CREE, CENS_CRIE, CRIE_ESCALONES, FUENTE_CREE, FUENTE_CRIE,
                       costo_crie_escalonado, demanda_diaria)
from extraer_ens_cnd import valores_de_carga
from ubicar_subestaciones import indice_ubicaciones

BASE_DIR = Path(__file__).resolve().parent.parent
ENTRADA = BASE_DIR / "Salidas" / "ENS_CND.xlsx"
SALIDA = BASE_DIR / "Salidas" / "Tablero_Apagones.html"
DEPARTAMENTOS = BASE_DIR / "Referencias" / "honduras_departamentos.json"
NOMBRE_DEPTO = {"Bay Islands": "Islas de la Bahía"}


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
            "tx": re.sub(r"\s+", " ", str(r["texto"]))[:600],
        })

    usados = {c for e in eventos for c in e["se_cods"]}
    return {"dias": dias, "eventos": eventos,
            "tipos": [BONITO[t] for t in TIPOS_APAGON
                      if (ap["tipo_evento"] == t).any()],
            "circuitos": circuitos,
            "deptos": cargar_departamentos(),
            "cens": {"cree": CENS_CREE, "crie": CENS_CRIE,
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
  --s1:#00a3e0; --s2:#9b0202; --s3:#e0ad00;
  --crit:#c01818; --warn:#e0ad00; --good:#1a8870;
  --sombra:0 1px 2px rgba(16,20,24,.06), 0 8px 24px -16px rgba(16,20,24,.28);
  color-scheme:light;
}
@media (prefers-color-scheme:dark){
  :root:not([data-theme="light"]){
    --ground:#0e131b; --panel:#161d28; --panel-2:#202938; --line:#2a3445;
    --ink:#eef2f6; --ink-2:#a9b4c3; --ink-3:#7a889b;
    --s1:#29bdf5; --s2:#e2453f; --s3:#f0c42c; --oro-tinta:#f0c42c;
    --sombra:0 1px 2px rgba(0,0,0,.4), 0 8px 24px -16px rgba(0,0,0,.7);
    color-scheme:dark;
  }
}
:root[data-theme="dark"]{
  --ground:#0e131b; --panel:#161d28; --panel-2:#202938; --line:#2a3445;
  --ink:#eef2f6; --ink-2:#a9b4c3; --ink-3:#7a889b;
  --s1:#29bdf5; --s2:#e2453f; --s3:#f0c42c; --oro-tinta:#f0c42c;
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
      <button class="btn" data-preset="anio">2026</button>
      <button class="btn" data-preset="todo" aria-pressed="true">Todo</button>
    </div>
  </div>
  <div class="campo crece"><label for="buscar">Buscar</label>
    <input type="search" id="buscar" placeholder="L442, Danli, transformador..."></div>
  <div class="campo"><label>&nbsp;</label><button class="btn" id="limpiar">Limpiar filtros</button></div>
</div>

<div class="fila-chips" id="chips-tipo"><span class="etq">Causa</span></div>
<div class="fila-chips" id="chips-zona"><span class="etq">Zona</span></div>

<section class="alerta">
  <span class="marca">Causa dominante</span>
  <p id="alerta-txt"></p>
</section>

<section class="kpis" id="kpis"></section>

<section class="rejilla">
  <article class="panel ancho">
    <header>
      <h2>Energia no suministrada por causa</h2>
      <span class="pista">Clasificacion del propio CND · responde solo al rango de fechas</span>
    </header>
    <div class="leyenda" id="leyenda-ens"></div>
    <div class="lienzo" id="ch-ens"></div>
    <div class="scroll-x oculto" id="tb-ens"></div>
    <button class="btn" id="alt-ens" style="align-self:flex-start">Ver como tabla</button>
  </article>

  <article class="panel ancho">
    <header>
      <h2>Dónde ocurren los incidentes</h2>
      <div class="presets" role="group" aria-label="Tamaño de los círculos">
        <span class="pista" style="align-self:center">Tamaño por</span>
        <button class="btn" data-tam="n" aria-pressed="true">Eventos</button>
        <button class="btn" data-tam="mw">MW desconectados</button>
      </div>
    </header>
    <div class="leyenda" id="leyenda-mapa"></div>
    <div id="aviso-mapa"></div>
    <div class="lienzo" id="ch-mapa"></div>
    <p class="pista" id="pie-mapa"></p>
  </article>

  <article class="panel">
    <header><h2>Eventos por tipo</h2><span class="pista" id="n-tipos"></span></header>
    <div class="leyenda" id="leyenda-fam"></div>
    <div class="lienzo" id="ch-tipos"></div>
  </article>

  <article class="panel">
    <header><h2>Margen de reserva en la punta nocturna</h2>
      <span class="pista">Disponibilidad menos demanda (MW)</span></header>
    <div class="lienzo" id="ch-margen"></div>
  </article>

  <article class="panel">
    <header><h2>Lineas con mas fallas</h2><span class="pista">Top 10</span></header>
    <div class="lienzo" id="ch-lineas"></div>
  </article>

  <article class="panel">
    <header><h2>Subestaciones mas afectadas</h2><span class="pista">Top 10</span></header>
    <div class="lienzo" id="ch-se"></div>
  </article>
</section>

<section class="panel">
  <header><h2>Detalle de eventos</h2><span class="pista" id="conteo-tabla"></span></header>
  <div class="scroll-x"><table id="tabla"></table></div>
</section>

<footer>
  <p class="firma">Potencia Honduras · una iniciativa de ASJ, Asociación para una Sociedad más Justa</p>
  <p style="margin:0 0 8px">Costo de la energía no suministrada. <b>CRIE escalonado:</b>
  cada día la ENS se compara con la demanda de energía del día (producción bruta de la
  página 2 del informe más la ENS) y se cobra por tramos, como en la
  <a href="__URL_CRIE__">Resolución CRIE-34-2018</a>: hasta el 5% de la demanda a
  USD 466/MWh, del 5% al 10% a 870, del 10% al 30% a 1,216 y más allá a 2,056. Al usar el
  día completo y no la hora, el escalonado tiende a quedarse corto en las horas pico.
  <b>CREE:</b> <a href="__URL_CREE__">USD __CREE__/MWh</a>, el valor regulatorio de
  Honduras. Ambos son el costo estimado para los usuarios, no una pérdida contable de la ENEE.</p>
  Mapa base: departamentos de geoBoundaries / OpenStreetMap (ODbL).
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
  {id:"desconexion", nombre:"Desconexion de carga", color:"--s1",
   test:t => /criterios|racionamiento|frecuencia|desconexi/i.test(t)},
  {id:"otro", nombre:"Generacion y mantenimiento", color:"--s3", test:() => true},
];
const familia = t => FAMILIAS.find(f => f.test(t));

/* ---------- estado ---------- */
const st = {desde:null, hasta:null, tipos:new Set(), zonas:new Set(), ses:new Set(), q:"", tam:"n"};
const CENS = D.cens;
const usdM = mwh => "USD " + nf(mwh*CENS.cree/1e6, 1) + " M";
const ZONAS = [...new Set(D.eventos.map(e=>e.zo).filter(Boolean))].sort();

const dias = () => D.dias.filter(d => d.f>=st.desde && d.f<=st.hasta);
function eventos(){
  return D.eventos.filter(e =>
    e.f>=st.desde && e.f<=st.hasta &&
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
    `Los puntos grises son los ${nf(pts.length)} circuitos de distribución: ahí llega la red. `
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
    s += `<text x="${w-4}" y="${yy+bh-3}" text-anchor="end" font-size="12" fill="${ink}" font-family="IBM Plex Mono, monospace">${nf(it.valor)}</text>`;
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
  {nombre:"Fallas de transmision y distribucion", color:"--s1", campo:"td"},
  {nombre:"Criterios de calidad y seguridad", color:"--s2", campo:"c"},
  {nombre:"Deficit de generacion", color:"--s3", campo:"g"},
];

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
function render(){
  const ds = dias(), ev = eventos(), modo = modoDe(ds.length);
  const buckets = porBucket(ds, modo);

  $("#actualizado").textContent = D.actualizado;

  /* KPIs */
  const ensTot = ds.reduce((a,d)=>a+(d.t||0),0);
  const cxTot = ds.reduce((a,d)=>a+(d.cx||0),0);
  const prMax = ds.reduce((a,d)=>Math.max(a, d.pr||0),0);
  const horas = ev.reduce((a,e)=>a+(e.h||0),0);
  const mayor = ev.reduce((a,e)=>Math.max(a, e.mw||0), 0);
  const mars = ds.map(d=>d.mar).filter(v=>v!=null);
  const marMin = mars.length ? Math.min(...mars) : null;
  const tiles = [
    ["Energia no suministrada", nf(ensTot), "MWh"],
    ["Promedio por dia", nf(ds.length ? ensTot/ds.length : 0), "MWh"],
    ["Eventos de apagon", nf(ev.length), ds.length+" dias con informe"],
    ["Horas de interrupcion", nf(horas,1), "suma de eventos"],
    ["Mayor evento", mayor ? nf(mayor,1) : "—", "MW desconectados"],
    ["Margen minimo de reserva", marMin==null?"—":nf(marMin), "MW en punta nocturna"],
    ["Costo ENS · CRIE", "$" + nf(cxTot/1e6,1) + " M", "USD, escalonado (prom. " + nf(ensTot ? cxTot/ensTot : 0) + "/MWh)"],
    ["Costo ENS · CREE", "$" + nf(ensTot*CENS.cree/1e6,1) + " M", "USD, a " + nf(CENS.cree) + "/MWh"],
  ];
  $("#kpis").innerHTML = tiles.map(([et,vl,un],i) =>
    `<div class="kpi${i>=6 ? " costo" : ""}"><span class="et">${et}</span>
     <span class="vl${i===5 && marMin<0 ? " neg":""}">${vl}</span>
     <span class="un">${un}</span></div>`).join("");

  /* alerta */
  const tot = SERIES_ENS.map((s,j) => buckets.reduce((a,b)=>a+b.vals[j],0));
  const suma = tot.reduce((a,b)=>a+b,0);
  const iMax = tot.indexOf(Math.max(...tot));
  const porTipo = conteo(ev, e=>e.tp);
  let txt;
  if(!ds.length){ txt = "No hay informes en el rango seleccionado."; }
  else {
    txt = `En los <b>${ds.length} dias</b> entre ${fechaCorta(st.desde)} y ${fechaCorta(st.hasta)}
      el sistema dejo de servir <b>${nf(ensTot)} MWh</b>.
      La causa dominante es <b>${SERIES_ENS[iMax].nombre.toLowerCase()}</b>,
      con ${nf(tot[iMax])} MWh &mdash; el <b>${nf(suma?100*tot[iMax]/suma:0,1)}%</b> del total.`;
    txt += ` Con la metodología escalonada de la CRIE esa energía le costó a los usuarios
      unos <b>USD ${nf(cxTot/1e6,1)} M</b>; al precio regulatorio de la CREE
      (USD ${nf(CENS.cree)}/MWh) serían USD ${nf(ensTot*CENS.cree/1e6,1)} M. El día más
      hondo faltó el ${nf(prMax,1)}% de la demanda.`;
    if(porTipo.length) txt += ` De los ${ev.length} eventos descritos, el mas frecuente fue
      <b>${esc(porTipo[0].k.toLowerCase())}</b> (${porTipo[0].n} veces).`;
  }
  $("#alerta-txt").innerHTML = txt;

  /* grafico ENS */
  $("#leyenda-ens").innerHTML = SERIES_ENS.map((s,j) =>
    `<span><i style="background:${tinta(s.color)}"></i>${s.nombre}
     <b style="color:var(--ink)">${nf(suma?100*tot[j]/suma:0,1)}%</b></span>`).join("");
  apiladas($("#ch-ens"), buckets, SERIES_ENS, modo);
  $("#tb-ens").innerHTML = `<table><thead><tr><th>Periodo</th>` +
    SERIES_ENS.map(s=>`<th class="num">${s.nombre} (MWh)</th>`).join("") +
    `<th class="num">Total</th><th class="num">Costo CRIE (USD M)</th><th class="num">Costo CREE (USD M)</th></tr></thead><tbody>` +
    buckets.map(b=>`<tr><td class="cod">${esc(etiquetaBucket(b.k,modo))}</td>` +
      b.vals.map(v=>`<td class="num">${nf(v)}</td>`).join("") +
      `<td class="num">${nf(b.total)}</td><td class="num">${nf(b.cx/1e6,2)}</td><td class="num">${nf(b.total*CENS.cree/1e6,2)}</td></tr>`).join("") + `</tbody></table>`;

  /* mapa */
  mapa($("#ch-mapa"), ev);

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

document.querySelectorAll("[data-preset]").forEach(b => b.addEventListener("click", () => {
  document.querySelectorAll("[data-preset]").forEach(o => o.setAttribute("aria-pressed","false"));
  b.setAttribute("aria-pressed","true");
  const p = b.dataset.preset;
  if(p==="todo") fijarRango(PRIMERA, ULTIMA);
  else if(p==="anio") fijarRango(ULTIMA.slice(0,4)+"-01-01" < PRIMERA ? PRIMERA : ULTIMA.slice(0,4)+"-01-01", ULTIMA);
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
  $("#buscar").value = "";
  document.querySelectorAll(".chip").forEach(c => c.setAttribute("aria-pressed","false"));
  document.querySelectorAll("[data-preset]").forEach(o =>
    o.setAttribute("aria-pressed", String(o.dataset.preset==="todo")));
  fijarRango(PRIMERA, ULTIMA);
});
$("#alt-ens").addEventListener("click", e => {
  const tabla = $("#tb-ens"), graf = $("#ch-ens"), ley = $("#leyenda-ens");
  const verTabla = tabla.classList.contains("oculto");
  tabla.classList.toggle("oculto", !verTabla);
  graf.classList.toggle("oculto", verTabla);
  ley.classList.toggle("oculto", verTabla);
  e.target.textContent = verTabla ? "Ver como grafico" : "Ver como tabla";
});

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
fijarRango(PRIMERA, ULTIMA);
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
