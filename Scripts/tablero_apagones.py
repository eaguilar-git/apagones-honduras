"""
Tablero de apagones — CND
=========================
Lee Salidas/ENS_CND.xlsx (lo que produce extraer_ens_cnd.py) y genera
Salidas/Tablero_Apagones.xlsx: un panel con ventana de fechas ajustable,
graficos por causa y las tablas de detalle listas para filtrar.

La hoja "Panel" es viva: cambias las fechas en B4 y B5 y todo recalcula solo
(SUMIFS / COUNTIFS), incluidos los graficos.

Uso:
    python3 tablero_apagones.py
"""

import re
import unicodedata
from datetime import timedelta
from pathlib import Path

import pandas as pd

from costo_ens import CENS_CREE, CENS_CRIE, costo_crie_escalonado, demanda_diaria
from extraer_ens_cnd import valores_de_carga
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent.parent
ENTRADA = BASE_DIR / "Salidas" / "ENS_CND.xlsx"
SALIDA = BASE_DIR / "Salidas" / "Tablero_Apagones.xlsx"

# Tipos que dejan gente sin luz. El resto (datos no reportados, notas de
# embalse) va a una hoja aparte: son avisos operativos, no apagones.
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

CAUSAS_ENS = [
    ("Mantenimiento y/o fallas Transmision y Distribucion", "ens_fallas_td_mwh"),
    ("Criterios de calidad, seguridad y desempeno", "ens_criterios_calidad_mwh"),
    ("Deficit de generacion", "ens_deficit_generacion_mwh"),
]

# paleta validada (modo claro)
AZUL, NARANJA, AQUA = "00A3E0", "9B0202", "E0AD00"  # marca Potencia
TINTA, TINTA2 = "0B0B0B", "52514E"
SUPERFICIE, BORDE_SUAVE = "FCFCFB", "E4E3DE"
CRITICO, ADVERTENCIA = "D03B3B", "FAB219"


def sin_tildes(s):
    return "".join(c for c in unicodedata.normalize("NFD", str(s or ""))
                   if unicodedata.category(c) != "Mn")


def normalizar_zona(z):
    """'oriente', 'oriental', 'de oriente' -> una sola etiqueta."""
    if not isinstance(z, str) or not z.strip():
        return None
    t = sin_tildes(z).lower().strip()
    t = re.sub(r"^(de|del|la|el)\s+", "", t)
    for clave, etiqueta in (("orient", "Oriente"), ("occident", "Occidente"),
                            ("litoral", "Litoral Atlantico"), ("sur", "Sur"),
                            ("norte", "Norte"), ("centro", "Centro")):
        if t.startswith(clave) or clave in t.split()[0]:
            return etiqueta
    return z.strip().title()


def normalizar_se(s):
    """Limpia el nombre de subestacion y le quita la coletilla del codigo."""
    if not isinstance(s, str) or not s.strip():
        return None
    t = re.sub(r"\s*\([^)]*\)", "", s).strip(" .,-")
    t = re.split(r"\s+y\s+transformador|\s*-\s*subestacion", t)[0]
    t = t.strip(" .,-")
    return t.title() if t else None


# --------------------------------------------------------------------------
# preparacion de datos
# --------------------------------------------------------------------------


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


def preparar():
    x = pd.ExcelFile(ENTRADA)
    diario = pd.read_excel(x, "Diario")
    eventos = rellenar_carga(pd.read_excel(x, "Eventos"))
    indisp = (pd.read_excel(x, "Indisponibilidades")
              if "Indisponibilidades" in x.sheet_names else pd.DataFrame())

    diario["fecha"] = pd.to_datetime(diario["fecha"])
    diario = diario.sort_values("fecha").reset_index(drop=True)
    diario["mes"] = diario["fecha"].dt.strftime("%Y-%m")
    demanda, _ = demanda_diaria(diario)
    diario["demanda_energia_mwh"] = demanda.round(1)
    diario["profundidad_deficit_pct"] = (100 * diario["ens_total_mwh"] / demanda).round(3)
    diario["costo_ens_usd_crie"] = [round(costo_crie_escalonado(e, m))
                                    for e, m in zip(diario["ens_total_mwh"], demanda)]

    eventos["fecha"] = pd.to_datetime(eventos["fecha"])
    eventos["zona_norm"] = eventos["zona"].map(normalizar_zona)
    eventos["subestacion_norm"] = eventos["subestaciones"].map(normalizar_se)
    eventos["horas"] = (eventos["duracion_min"] / 60).round(2)
    eventos["es_apagon"] = eventos["tipo_evento"].isin(TIPOS_APAGON)

    apagones = (eventos[eventos["es_apagon"]]
                .sort_values("fecha").reset_index(drop=True))
    otros = (eventos[~eventos["es_apagon"]]
             .sort_values("fecha").reset_index(drop=True))

    # una fila por (evento, linea) para poder contar lineas con COUNTIFS
    filas = []
    for _, r in apagones.iterrows():
        if not isinstance(r["linea"], str):
            continue
        for ln in re.findall(r"L\d{3,4}", r["linea"]):
            filas.append({"fecha": r["fecha"], "linea": ln,
                          "tipo_evento": r["tipo_evento"],
                          "mw_carga": r["mw_carga"], "horas": r["horas"],
                          "subestacion": r["subestacion_norm"],
                          "zona": r["zona_norm"]})
    lineas = pd.DataFrame(filas)

    mensual = diario.groupby("mes").agg(
        dias=("fecha", "size"),
        ens_total_mwh=("ens_total_mwh", "sum"),
        ens_fallas_td_mwh=("ens_fallas_td_mwh", "sum"),
        ens_criterios_calidad_mwh=("ens_criterios_calidad_mwh", "sum"),
        ens_deficit_generacion_mwh=("ens_deficit_generacion_mwh", "sum"),
        demanda_pico_max_mw=("demanda_pico_noche_mw", "max"),
        margen_reserva_min_mw=("margen_reserva_noche_mw", "min"),
    ).round(1).reset_index()
    ap_mes = apagones.groupby(apagones["fecha"].dt.strftime("%Y-%m")).size()
    mensual["eventos_apagon"] = mensual["mes"].map(ap_mes).fillna(0).astype(int)
    mensual["ens_por_dia_mwh"] = (mensual["ens_total_mwh"]
                                  / mensual["dias"]).round(1)

    return diario, apagones, otros, lineas, mensual, indisp


# --------------------------------------------------------------------------
# estilos
# --------------------------------------------------------------------------

FINO = Side(style="thin", color=BORDE_SUAVE)
CAJA = Border(left=FINO, right=FINO, top=FINO, bottom=FINO)


def titulo(ws, celda, texto, tam=14):
    ws[celda] = texto
    ws[celda].font = Font(bold=True, size=tam, color=TINTA)


def subtitulo(ws, celda, texto):
    ws[celda] = texto
    ws[celda].font = Font(bold=True, size=11, color=TINTA)


def nota(ws, celda, texto):
    ws[celda] = texto
    ws[celda].font = Font(size=9, italic=True, color=TINTA2)


def encabezado_tabla(ws, fila, col_ini, titulos):
    for i, t in enumerate(titulos):
        c = ws.cell(row=fila, column=col_ini + i, value=t)
        c.font = Font(bold=True, size=10, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TINTA2)
        c.alignment = Alignment(horizontal="center", vertical="center",
                                wrap_text=True)
        c.border = CAJA


def volcar_tabla(ws, df, titulo_hoja=None, congelar="A2"):
    if titulo_hoja:
        titulo(ws, "A1", titulo_hoja)
    inicio = 3 if titulo_hoja else 1
    encabezado_tabla(ws, inicio, 1, [str(c) for c in df.columns])
    for i, (_, fila) in enumerate(df.iterrows(), start=inicio + 1):
        for j, v in enumerate(fila, start=1):
            if isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            elif pd.isna(v):
                v = None
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(size=10)
            if isinstance(v, (int, float)):
                c.number_format = "#,##0.00" if isinstance(v, float) else "#,##0"
    ws.auto_filter.ref = (f"A{inicio}:"
                          f"{get_column_letter(len(df.columns))}{inicio + len(df)}")
    ws.freeze_panes = f"A{inicio + 1}"
    for j, col in enumerate(df.columns, start=1):
        largo = df[col].astype(str).str.len().max()
        largo = 10 if pd.isna(largo) or not largo else int(largo)
        ancho = max(11, min(46, largo + 3, len(str(col)) + 14))
        ws.column_dimensions[get_column_letter(j)].width = ancho
    for j, col in enumerate(df.columns, start=1):
        if "fecha" in str(col).lower():
            for i in range(inicio + 1, inicio + 1 + len(df)):
                ws.cell(row=i, column=j).number_format = "yyyy-mm-dd"


# --------------------------------------------------------------------------
# panel interactivo
# --------------------------------------------------------------------------

def construir_panel(ws, n_diario, n_apag, n_lineas, tipos_presentes,
                    fecha_min, fecha_max):
    """Todo aqui son formulas: al cambiar B4/B5 recalcula solo."""
    fd, fa = n_diario + 3, n_apag + 3          # ultima fila de cada hoja

    def rango(hoja, col, ultima):
        return f"{hoja}!${col}$4:${col}${ultima}"

    dia_f = rango("Diario", "A", fd)
    ap_f = rango("Apagones", "A", fa)
    ventana_d = f'{dia_f},">="&$B$4,{dia_f},"<="&$B$5'
    ventana_a = f'{ap_f},">="&$B$4,{ap_f},"<="&$B$5'

    titulo(ws, "A1", "Tablero de apagones — Sistema Interconectado Nacional", 16)
    nota(ws, "A2", f"Fuente: informes diarios del CND. Datos disponibles del "
                   f"{fecha_min:%d/%m/%Y} al {fecha_max:%d/%m/%Y}.")

    subtitulo(ws, "A4", "Desde")
    subtitulo(ws, "A5", "Hasta")
    for celda, valor in (("B4", max(fecha_min, fecha_max - timedelta(days=29))),
                         ("B5", fecha_max)):
        ws[celda] = valor
        ws[celda].number_format = "yyyy-mm-dd"
        ws[celda].font = Font(bold=True, size=12, color="FFFFFF")
        ws[celda].fill = PatternFill("solid", fgColor=AZUL)
        ws[celda].alignment = Alignment(horizontal="center")
        ws[celda].border = CAJA
    nota(ws, "C4", "◀ Cambia estas dos fechas: todo el panel y sus graficos "
                   "recalculan solos.")

    # precio de la energia no suministrada, editable
    subtitulo(ws, "A6", "Costo ENS (USD/MWh)")
    ws["B6"] = CENS_CREE
    ws["B6"].number_format = "#,##0"
    ws["B6"].font = Font(bold=True, size=12)
    ws["B6"].alignment = Alignment(horizontal="center")
    ws["B6"].border = CAJA
    nota(ws, "C6", f"Precio CREE (regulatorio Honduras). El costo CRIE usa "
                   f"sus escalones por profundidad del deficit: 508 / 1,110 / 1,570 / 2,445 (CRIE-44-2023).")

    # ---- KPIs ----
    subtitulo(ws, "A7", "Resumen del periodo seleccionado")
    kpis = [
        ("Dias con informe", f"=COUNTIFS({ventana_d})", "#,##0"),
        ("ENS total (MWh)", f"=SUMIFS({rango('Diario','C',fd)},{ventana_d})",
         "#,##0"),
        ("ENS por dia (MWh)", "=IFERROR($B$9/$A$9,0)", "#,##0"),
        ("Eventos de apagon", f"=COUNTIFS({ventana_a})", "#,##0"),
        ("Horas de interrupcion",
         f"=SUMIFS({rango('Apagones','F',fa)},{ventana_a})", "#,##0.0"),
        ("MW max. en un evento",
         f"=IFERROR(_xlfn.MAXIFS({rango('Apagones','G',fa)},{ventana_a}),0)", "#,##0.0"),
        ("Demanda pico max (MW)",
         f"=IFERROR(_xlfn.MAXIFS({rango('Diario','H',fd)},{ventana_d}),0)", "#,##0"),
        ("Margen reserva min (MW)",
         f"=IFERROR(_xlfn.MINIFS({rango('Diario','L',fd)},{ventana_d}),0)", "#,##0"),
        ("Costo ENS CREE (millones USD)", "=$B$9*$B$6/1000000", "#,##0.0"),
        ("Costo ENS CRIE escalonado (millones USD)",
         f"=SUMIFS({rango('Diario', COL_COSTO_CRIE, fd)},{ventana_d})/1000000", "#,##0.0"),
    ]
    for i, (etiqueta, formula, fmt) in enumerate(kpis):
        col = get_column_letter(1 + i)
        e = ws[f"{col}8"]
        e.value = etiqueta
        e.font = Font(size=9, color=TINTA2)
        e.alignment = Alignment(horizontal="center", wrap_text=True)
        v = ws[f"{col}9"]
        v.value = formula
        v.number_format = fmt
        v.font = Font(bold=True, size=15, color=TINTA)
        v.alignment = Alignment(horizontal="center")
        v.border = CAJA
    ws.conditional_formatting.add("H9", CellIsRule(
        operator="lessThan", formula=["0"],
        font=Font(bold=True, size=15, color=CRITICO)))

    # ---- alerta: causa dominante ----
    subtitulo(ws, "A11", "ALERTA — causa dominante del periodo")
    ws.merge_cells("A12:H12")
    ws["A12"] = (
        '=IF($B$9=0,"No hay datos en la ventana seleccionada.",'
        '"La causa dominante es "&INDEX($A$16:$A$18,MATCH(MAX($B$16:$B$18),'
        '$B$16:$B$18,0))&": "&TEXT(MAX($B$16:$B$18),"#,##0")&" MWh, el "&'
        'TEXT(MAX($B$16:$B$18)/MAX(1,SUM($B$16:$B$18)),"0.0%")&'
        '" de la energia no suministrada del periodo ("&TEXT($B$9,"#,##0")&'
        '" MWh en "&TEXT($A$9,"#,##0")&" dias). El evento mayor desconecto "&'
        'TEXT($F$9,"#,##0.0")&" MW.")')
    ws["A12"].font = Font(bold=True, size=11, color=TINTA)
    ws["A12"].fill = PatternFill("solid", fgColor="FFF4D6")
    ws["A12"].alignment = Alignment(vertical="center", wrap_text=True)
    ws["A12"].border = CAJA
    ws.row_dimensions[12].height = 34

    # ---- tabla por causa (ENS de pagina 1) ----
    subtitulo(ws, "A14", "Energia no suministrada por causa (MWh)")
    encabezado_tabla(ws, 15, 1, ["Causa", "MWh", "% del total"])
    for i, (etiqueta, columna) in enumerate(CAUSAS_ENS):
        fila = 16 + i
        letra = {"ens_fallas_td_mwh": "F", "ens_criterios_calidad_mwh": "E",
                 "ens_deficit_generacion_mwh": "D"}[columna]
        ws.cell(row=fila, column=1, value=etiqueta).font = Font(size=10)
        c = ws.cell(row=fila, column=2,
                    value=f"=SUMIFS({rango('Diario',letra,fd)},{ventana_d})")
        c.number_format = "#,##0"
        c.font = Font(size=10)
        p = ws.cell(row=fila, column=3, value=f"=IFERROR(B{fila}/$B$9,0)")
        p.number_format = "0.0%"
        p.font = Font(size=10)
        for col in (1, 2, 3):
            ws.cell(row=fila, column=col).border = CAJA

    # ---- tabla por tipo de evento ----
    subtitulo(ws, "A20", "Eventos de apagon por tipo")
    encabezado_tabla(ws, 21, 1, ["Tipo de evento", "Eventos",
                                 "MW de carga", "Horas"])
    tipo_col = rango("Apagones", "B", fa)
    for i, tipo in enumerate(tipos_presentes):
        fila = 22 + i
        ws.cell(row=fila, column=1, value=tipo).font = Font(size=10)
        ws.cell(row=fila, column=2,
                value=f'=COUNTIFS({tipo_col},$A{fila},{ventana_a})'
                ).number_format = "#,##0"
        ws.cell(row=fila, column=3,
                value=f'=SUMIFS({rango("Apagones","G",fa)},{tipo_col},'
                      f'$A{fila},{ventana_a})').number_format = "#,##0.0"
        ws.cell(row=fila, column=4,
                value=f'=SUMIFS({rango("Apagones","F",fa)},{tipo_col},'
                      f'$A{fila},{ventana_a})').number_format = "#,##0.0"
        for col in range(1, 5):
            ws.cell(row=fila, column=col).border = CAJA
            ws.cell(row=fila, column=col).font = Font(size=10)
    fin_tipos = 21 + len(tipos_presentes)

    # ---- top 10 lineas y subestaciones (rankeadas con LARGE sobre Aux) ----
    def bloque_top(fila_titulo, texto, cols_aux, n_aux, encabezados):
        subtitulo(ws, f"A{fila_titulo}", texto)
        encabezado_tabla(ws, fila_titulo + 1, 1, encabezados)
        a, b, c, d, e = cols_aux
        rank = f"Aux!${e}$2:${e}${n_aux + 1}"
        for k in range(10):
            fila = fila_titulo + 2 + k
            grande = f"LARGE({rank},{k + 1})"
            pos = f"MATCH({grande},{rank},0)"
            ws.cell(row=fila, column=1, value=(
                f'=IFERROR(IF({grande}<=0,"",INDEX(Aux!${a}$2:${a}${n_aux + 1},'
                f'{pos})),"")')).font = Font(size=10)
            for j, col_aux in enumerate((b, c, d), start=2):
                cc = ws.cell(row=fila, column=j, value=(
                    f'=IFERROR(IF({grande}<=0,"",INDEX(Aux!${col_aux}$2:'
                    f'${col_aux}${n_aux + 1},{pos})),"")'))
                cc.number_format = "#,##0" if j == 2 else "#,##0.0"
                cc.font = Font(size=10)
            for col in range(1, 5):
                ws.cell(row=fila, column=col).border = CAJA
        return fila_titulo + 12

    return fin_tipos, bloque_top


def agregar_grafico_barras(ws, ancla, titulo_txt, ref_datos, ref_cats,
                           color, alto=7.5, ancho=15):
    ch = BarChart()
    ch.type = "bar"
    ch.style = None
    ch.title = titulo_txt
    ch.legend = None
    ch.height, ch.width = alto, ancho
    ch.add_data(ref_datos, titles_from_data=True)
    ch.set_categories(ref_cats)
    ch.dLbls = None
    s = ch.series[0]
    s.graphicalProperties.solidFill = color
    s.graphicalProperties.line.noFill = True
    ch.gapWidth = 60
    ws.add_chart(ch, ancla)


# --------------------------------------------------------------------------
# armado del libro
# --------------------------------------------------------------------------

COLS_DIARIO = [
    ("fecha", "Fecha"), ("mes", "Mes"),
    ("ens_total_mwh", "ENS total (MWh)"),
    ("ens_deficit_generacion_mwh", "Deficit de generacion (MWh)"),
    ("ens_criterios_calidad_mwh", "Criterios de calidad (MWh)"),
    ("ens_fallas_td_mwh", "Fallas Transmision y Distribucion (MWh)"),
    ("demanda_pico_manana_mw", "Demanda pico manana (MW)"),
    ("demanda_pico_noche_mw", "Demanda pico noche (MW)"),
    ("carga_no_suplida_manana_mw", "Carga no suplida manana (MW)"),
    ("carga_no_suplida_noche_mw", "Carga no suplida noche (MW)"),
    ("margen_reserva_manana_mw", "Margen reserva manana (MW)"),
    ("margen_reserva_noche_mw", "Margen reserva noche (MW)"),
    ("margen_reserva_noche_pct", "Margen reserva noche (%)"),
    ("hora_pico_manana", "Hora pico manana"),
    ("hora_pico_noche", "Hora pico noche"),
    ("demanda_energia_mwh", "Demanda de energia (MWh)"),
    ("profundidad_deficit_pct", "ENS / demanda (%)"),
    ("costo_ens_usd_crie", "Costo ENS CRIE escalonado (USD)"),
    ("archivo", "Archivo"),
]

COL_COSTO_CRIE = get_column_letter(
    [c for c, _ in COLS_DIARIO].index("costo_ens_usd_crie") + 1)

COLS_EVENTOS = [
    ("fecha", "Fecha"), ("tipo_evento", "Tipo de evento"),
    ("hora_inicio", "Hora inicio"), ("hora_fin", "Hora fin"),
    ("duracion_min", "Duracion (min)"), ("horas", "Horas"),
    ("mw_carga", "MW de carga"), ("mwh_carga", "MWh de carga"),
    ("mw_generacion", "MW de generacion"), ("tension_kv", "Tension (kV)"),
    ("linea", "Linea"), ("subestacion_norm", "Subestacion"),
    ("zona_norm", "Zona"), ("radial", "Radial"),
    ("hora_reposicion", "Hora de reposicion"), ("archivo", "Archivo"),
    ("texto", "Descripcion"),
]

COLS_LINEAS = [
    ("fecha", "Fecha"), ("linea", "Linea"), ("tipo_evento", "Tipo de evento"),
    ("mw_carga", "MW de carga"), ("horas", "Horas"),
    ("subestacion", "Subestacion"), ("zona", "Zona"),
]


def recortar(df, cols):
    d = df.reindex(columns=[c for c, _ in cols]).copy()
    d.columns = [n for _, n in cols]
    return d


def main():
    if not ENTRADA.exists():
        print(f"No encuentro {ENTRADA}. Corre antes extraer_ens_cnd.py.")
        return

    diario, apagones, otros, lineas, mensual, indisp = preparar()
    fecha_min = diario["fecha"].min().date()
    fecha_max = diario["fecha"].max().date()

    d_out = recortar(diario, COLS_DIARIO)
    a_out = recortar(apagones, COLS_EVENTOS)
    o_out = recortar(otros, COLS_EVENTOS)
    l_out = (recortar(lineas, COLS_LINEAS) if not lineas.empty
             else pd.DataFrame(columns=[n for _, n in COLS_LINEAS]))

    mensual.columns = ["Mes", "Dias", "ENS total (MWh)",
                       "Fallas Transmision y Distribucion",
                       "Criterios de calidad y seguridad",
                       "Deficit de generacion",
                       "Demanda pico max (MW)", "Margen reserva min (MW)",
                       "Eventos de apagon", "ENS por dia (MWh)"]
    mensual = mensual[["Mes", "Dias", "ENS total (MWh)", "ENS por dia (MWh)",
                       "Fallas Transmision y Distribucion",
                       "Criterios de calidad y seguridad",
                       "Deficit de generacion", "Eventos de apagon",
                       "Demanda pico max (MW)", "Margen reserva min (MW)"]]

    tipos_presentes = [t for t in TIPOS_APAGON
                       if (apagones["tipo_evento"] == t).any()]
    lineas_unicas = (sorted(lineas["linea"].dropna().unique())
                     if not lineas.empty else [])
    se_unicas = sorted(apagones["subestacion_norm"].dropna().unique())

    libro = Workbook()
    libro.remove(libro.active)
    panel = libro.create_sheet("Panel")
    resumen = libro.create_sheet("Resumen_Mensual")
    h_apag = libro.create_sheet("Apagones")
    h_lin = libro.create_sheet("Lineas")
    h_dia = libro.create_sheet("Diario")
    h_otros = libro.create_sheet("Otros_Avisos")
    h_ind = libro.create_sheet("Indisponibilidades")
    aux = libro.create_sheet("Aux")

    volcar_tabla(h_dia, d_out, "Resumen diario del CND")
    volcar_tabla(h_apag, a_out, "Eventos de apagon (detalle)")
    volcar_tabla(h_otros, o_out,
                 "Otros avisos de Observaciones (no son apagones)")
    volcar_tabla(h_lin, l_out, "Eventos por linea (una fila por linea)")
    if not indisp.empty:
        volcar_tabla(h_ind, indisp, "Indisponibilidades de generacion")
    volcar_tabla(resumen, mensual, "Resumen mensual")

    # ---- Aux: conteos por linea y por subestacion en la ventana ----
    nl, na = len(l_out) + 3, len(a_out) + 3
    vent = 'Panel!$B$4,{c}$4:{c}${n},"<="&Panel!$B$5'
    for col, tit in zip("ABCDE", ["Linea", "Eventos", "MW de carga",
                                  "Horas", "orden"]):
        aux[f"{col}1"] = tit
    for i, ln in enumerate(lineas_unicas, start=2):
        aux[f"A{i}"] = ln
        f_ini = f'Lineas!$A$4:$A${nl},">="&Panel!$B$4,Lineas!$A$4:$A${nl},"<="&Panel!$B$5'
        aux[f"B{i}"] = (f'=COUNTIFS(Lineas!$B$4:$B${nl},$A{i},{f_ini})')
        aux[f"C{i}"] = (f'=SUMIFS(Lineas!$D$4:$D${nl},'
                        f'Lineas!$B$4:$B${nl},$A{i},{f_ini})')
        aux[f"D{i}"] = (f'=SUMIFS(Lineas!$E$4:$E${nl},'
                        f'Lineas!$B$4:$B${nl},$A{i},{f_ini})')
        aux[f"E{i}"] = f'=IF($B{i}=0,0,$B{i}+ROW()/1000000)'
    for col, tit in zip("GHIJK", ["Subestacion", "Eventos", "MW de carga",
                                  "Horas", "orden"]):
        aux[f"{col}1"] = tit
    for i, se in enumerate(se_unicas, start=2):
        aux[f"G{i}"] = se
        f_ini = f'Apagones!$A$4:$A${na},">="&Panel!$B$4,Apagones!$A$4:$A${na},"<="&Panel!$B$5'
        aux[f"H{i}"] = f'=COUNTIFS(Apagones!$L$4:$L${na},$G{i},{f_ini})'
        aux[f"I{i}"] = (f'=SUMIFS(Apagones!$G$4:$G${na},'
                        f'Apagones!$L$4:$L${na},$G{i},{f_ini})')
        aux[f"J{i}"] = (f'=SUMIFS(Apagones!$F$4:$F${na},'
                        f'Apagones!$L$4:$L${na},$G{i},{f_ini})')
        aux[f"K{i}"] = f'=IF($H{i}=0,0,$H{i}+ROW()/1000000)'
    aux.sheet_state = "hidden"

    # ---- panel ----
    fin_tipos, bloque_top = construir_panel(
        panel, len(d_out), len(a_out), len(l_out), tipos_presentes,
        fecha_min, fecha_max)
    sig = bloque_top(fin_tipos + 3,
                     "Top 10 lineas con mas fallas en el periodo",
                     "ABCDE", max(1, len(lineas_unicas)),
                     ["Linea", "Eventos", "MW de carga", "Horas"])
    bloque_top(sig + 2,
               "Top 10 subestaciones mas afectadas en el periodo",
               "GHIJK", max(1, len(se_unicas)),
               ["Subestacion", "Eventos", "MW de carga", "Horas"])

    panel.column_dimensions["A"].width = 44
    for col in "BCD":
        panel.column_dimensions[col].width = 15
    panel.column_dimensions["E"].width = 3
    panel.sheet_view.showGridLines = False

    agregar_grafico_barras(
        panel, "F14", "Energia no suministrada por causa (MWh)",
        Reference(panel, min_col=2, min_row=15, max_row=18),
        Reference(panel, min_col=1, min_row=16, max_row=18), AZUL, 6.5)
    agregar_grafico_barras(
        panel, "F31", "Eventos de apagon por tipo",
        Reference(panel, min_col=2, min_row=21, max_row=fin_tipos),
        Reference(panel, min_col=1, min_row=22, max_row=fin_tipos),
        AZUL, 9.5)

    # ---- graficos del resumen mensual ----
    n = len(mensual) + 3
    apilado = BarChart()
    apilado.type, apilado.grouping, apilado.overlap = "col", "stacked", 100
    apilado.title = "Energia no suministrada por mes y causa (MWh)"
    apilado.height, apilado.width = 8.5, 20
    apilado.add_data(Reference(resumen, min_col=5, max_col=7,
                               min_row=3, max_row=n), titles_from_data=True)
    apilado.set_categories(Reference(resumen, min_col=1, min_row=4,
                                     max_row=n))
    for s, color in zip(apilado.series, (AZUL, NARANJA, AQUA)):
        s.graphicalProperties.solidFill = color
        s.graphicalProperties.line.noFill = True
    apilado.gapWidth = 60
    resumen.add_chart(apilado, "L3")

    for col_idx, titulo_g, ancla, color in (
            (8, "Eventos de apagon por mes", "L22", AZUL),
            (10, "Margen de reserva minimo en hora pico nocturna (MW)",
             "L41", NARANJA)):
        ln = LineChart()
        ln.title = titulo_g
        ln.legend = None
        ln.height, ln.width = 8, 20
        ln.add_data(Reference(resumen, min_col=col_idx, min_row=3,
                              max_row=n), titles_from_data=True)
        ln.set_categories(Reference(resumen, min_col=1, min_row=4,
                                    max_row=n))
        ln.series[0].graphicalProperties.line.solidFill = color
        ln.series[0].graphicalProperties.line.width = 25000
        ln.series[0].smooth = False
        resumen.add_chart(ln, ancla)

    # margen negativo en rojo
    resumen.conditional_formatting.add(
        f"J4:J{n}", CellIsRule(operator="lessThan", formula=["0"],
                               font=Font(bold=True, color=CRITICO)))

    libro.save(SALIDA)

    print(f"Tablero generado: {SALIDA}")
    print(f"  {len(d_out)} dias | {len(a_out)} eventos de apagon | "
          f"{len(o_out)} avisos no-apagon | {len(l_out)} filas linea-evento")
    print(f"  {len(lineas_unicas)} lineas y {len(se_unicas)} subestaciones "
          f"en los rankings")
    print("  Abre la hoja 'Panel' y cambia las fechas en B4 y B5.")


if __name__ == "__main__":
    main()
