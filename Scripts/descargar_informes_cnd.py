"""
Descargador de informes diarios del CND — v6 (incremental)
===========================================================
Fuente: https://cnd.enee.hn/informe-diario/  (tabla APEX con columna Download)

Cambios vs v5:
  1. Antes de descargar, lee las fechas que ya estan en OUT_DIR y descarta
     esas filas SIN hacer la peticion HTTP (v5 descargaba el PDF completo y
     recien despues verificaba si el archivo existia).
  2. Se detiene despues de 2 paginas seguidas sin fechas nuevas. Como la tabla
     viene ordenada de mas reciente a mas antiguo, eso ocurre apenas entra al
     rango ya descargado.
  3. FECHA_DESDE opcional para acotar aun mas la corrida.

Uso:
    python3 descargar_informes_cnd.py
"""

import asyncio
import re
import sys
import unicodedata
from datetime import date
from pathlib import Path
from urllib.parse import unquote

from playwright.async_api import async_playwright

PAGINA = "https://cnd.enee.hn/informe-diario/"

# Estructura del proyecto (las rutas se resuelven desde la ubicacion de este
# archivo, asi que la carpeta completa se puede mover o renombrar sin tocar
# el codigo):
#   Informes_diarios_CND/
#       PDFs/     <- aqui caen los informes descargados
#       Scripts/  <- este archivo
#       Salidas/  <- ENS_CND.xlsx
BASE_DIR = Path(__file__).resolve().parent.parent
OUT_DIR = BASE_DIR / "PDFs"

# Registro de lo ya descargado. En GitHub Actions la carpeta PDFs/ empieza
# vacia en cada corrida (los PDF no se versionan), asi que este CSV, que si se
# versiona, es lo que le dice al descargador que fechas ya tiene.
REGISTRO = BASE_DIR / "Salidas" / "descargados.csv"

# Opcional: ignorar cualquier informe anterior a esta fecha. None = sin limite.
FECHA_DESDE = None  # ej. date(2026, 7, 1)

# Con --todo se recorre la tabla completa en vez de parar a las 2 paginas sin
# nada nuevo. Sirve para recuperar informes viejos que faltan o quedaron
# dañados, porque la tabla viene de mas reciente a mas antiguo y la parada
# temprana nunca llega hasta ellos.
RECORRER_TODO = "--todo" in sys.argv

MESES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}


def sin_tildes(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s or "")
                   if unicodedata.category(c) != "Mn")


def fecha_desde_pdf(ruta: Path):
    """Lee la fecha del encabezado del propio PDF.

    Respaldo para cuando la tabla del CND trae la etiqueta vacia: sin esto el
    archivo se guarda como 'informe_20467.pdf' y no se puede saber de que dia
    es sin abrirlo.
    """
    try:
        import pdfplumber
    except ImportError:
        return None
    try:
        with pdfplumber.open(ruta) as pdf:
            texto = pdf.pages[0].extract_text() or ""
    except Exception:
        return None
    m = re.search(r"INFORME INDICATIVO DEL[^,]*,\s*(\d{1,2})\s+DE\s+"
                  r"([A-Za-z\u00c0-\u017f]+)\s+DE\s+(\d{4})", texto, re.IGNORECASE)
    if not m:
        return None
    mes = MESES.get(sin_tildes(m.group(2)).lower())
    if not mes:
        return None
    try:
        return date(int(m.group(3)), mes, int(m.group(1)))
    except ValueError:
        return None

JS_CLICK_SIGUIENTE = """
() => {
    const cands = Array.from(document.querySelectorAll('button, a'));
    const esNext = (el) => {
        const t = ((el.title || '') + ' ' +
                   (el.getAttribute('aria-label') || '') + ' ' +
                   (el.className || '')).toLowerCase();
        if (t.includes('next') || t.includes('siguiente')) return true;
        return !!el.querySelector(
            '.icon-right-arrow, .fa-chevron-right, .fa-angle-right, ' +
            '.icon-irr-right-arrow, .a-Icon--right, [class*="right-arrow"]'
        );
    };
    const next = cands.find(el => esNext(el) && !el.disabled &&
                            el.offsetParent !== null);
    if (next) { next.click(); return true; }
    return false;
}
"""


def fecha_de_texto(s: str):
    """Fecha desde 'Informe Diario 06/07/2026' o desde 'INFORME DIARIO 060726.pdf'."""
    if not s:
        return None
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s)
    if m:
        d, mes, anio = (int(x) for x in m.groups())
        try:
            return date(anio, mes, d)
        except ValueError:
            return None
    m = re.search(r"(\d{2})(\d{2})(\d{2})(?!\d)", s)
    if m:
        d, mes, aa = (int(x) for x in m.groups())
        try:
            return date(2000 + aa, mes, d)
        except ValueError:
            return None
    return None


def archivo_valido(p: Path) -> bool:
    """True si el archivo esta completo. Un PDF truncado se considera invalido
    para que la proxima corrida lo vuelva a bajar."""
    try:
        if p.stat().st_size < 10_000:
            return False
        if p.suffix.lower() != ".pdf":
            return True
        with p.open("rb") as fh:
            if fh.read(5) != b"%PDF-":
                return False
            fh.seek(max(0, p.stat().st_size - 2048))
            return b"%%EOF" in fh.read()
    except OSError:
        return False


def leer_registro() -> dict:
    """{fecha: archivo} de Salidas/descargados.csv (vacio si no existe)."""
    reg = {}
    if REGISTRO.exists():
        for linea in REGISTRO.read_text(encoding="utf-8").splitlines()[1:]:
            fch, _, archivo = linea.partition(",")
            try:
                reg[date.fromisoformat(fch.strip())] = archivo.strip()
            except ValueError:
                continue
    return reg


def guardar_registro(reg: dict) -> None:
    REGISTRO.parent.mkdir(parents=True, exist_ok=True)
    filas = ["fecha,archivo"] + [f"{f.isoformat()},{a}" for f, a in sorted(reg.items())]
    REGISTRO.write_text("\n".join(filas) + "\n", encoding="utf-8")


def fechas_en_disco(reg: dict) -> set:
    """Fechas de los informes ya descargados: los completos en PDFs/ mas los
    anotados en el registro. Los del disco se anotan en el registro."""
    fechas, dañados = set(reg), []
    for p in sorted(OUT_DIR.glob("INFORME DIARIO*")):
        f = fecha_de_texto(p.name)
        if not f:
            continue
        if archivo_valido(p):
            fechas.add(f)
            reg.setdefault(f, p.name)
        else:
            dañados.append(p.name)
    if dañados:
        print(f"AVISO: {len(dañados)} archivo(s) incompleto(s), se volveran a bajar: "
              + ", ".join(dañados[:5]) + ("..." if len(dañados) > 5 else ""))
    return fechas


def nombre_desde_headers(headers: dict, alterno: str) -> str:
    """Nombre final del archivo.

    Se conserva SIEMPRE el esquema 'INFORME DIARIO DDMMYY' del nombre alterno,
    pero con la extension real que manda el servidor. Algunos dias el CND
    publica un .xlsx en vez del PDF; antes se guardaba como 'Datos_240326.xlsx.pdf'
    y quedaba ilegible.
    """
    cd = headers.get("content-disposition", "")
    m = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)"?', cd, re.IGNORECASE)
    ext = ".pdf"
    if m:
        nombre = unquote(m.group(1)).strip()
        sufijo = Path(nombre).suffix.lower()
        if sufijo in (".pdf", ".xlsx", ".xls", ".csv", ".zip"):
            ext = sufijo
    return str(Path(alterno).with_suffix(ext))


def nombre_alterno(etiqueta: str, k1: str) -> str:
    """'Informe Diario 06/07/2026' -> 'INFORME DIARIO 060726.pdf'"""
    f = fecha_de_texto(etiqueta)
    if f:
        return f"INFORME DIARIO {f.day:02d}{f.month:02d}{f.year % 100:02d}.pdf"
    return f"informe_{k1}.pdf"


async def encontrar_frame(page):
    """Devuelve el frame de la app APEX (appcnd.enee.hn), o la pagina misma."""
    for _ in range(30):
        for f in page.frames:
            if "appcnd.enee.hn" in f.url:
                return f
        await page.wait_for_timeout(1_000)
    return page.main_frame


async def filas_del_reporte(frame) -> list[dict]:
    """Extrae de cada fila visible: etiqueta del informe y URL de descarga."""
    return await frame.evaluate(
        """() => {
            const filas = [];
            document.querySelectorAll("a[href*='get_blob']").forEach(a => {
                const tr = a.closest('tr');
                let etiqueta = '';
                if (tr) {
                    const celda = tr.querySelector('td');
                    if (celda) etiqueta = celda.textContent.trim();
                }
                filas.push({url: a.href, etiqueta: etiqueta});
            });
            return filas;
        }"""
    )


async def click_siguiente(frame, page) -> bool:
    """Clic en 'siguiente' via JavaScript y espera a que la tabla cambie."""
    antes = await filas_del_reporte(frame)
    primera_antes = antes[0]["url"] if antes else ""

    try:
        hubo_clic = await frame.evaluate(JS_CLICK_SIGUIENTE)
    except Exception:
        return False
    if not hubo_clic:
        return False

    for _ in range(20):
        await page.wait_for_timeout(1_000)
        try:
            ahora = await filas_del_reporte(frame)
        except Exception:
            continue
        if ahora and ahora[0]["url"] != primera_antes:
            return True
    return False


async def descargar_fila(context, fila, contadores, ya_tengo, reg):
    url, etiqueta = fila["url"], fila["etiqueta"]
    k1 = re.search(r"k1=(\d+)", url)
    k1 = k1.group(1) if k1 else "x"
    alterno = nombre_alterno(etiqueta, k1)
    try:
        resp = await context.request.get(url, timeout=60_000)
        if resp.status != 200:
            contadores["errores"] += 1
            print(f"    ERROR {etiqueta or k1}: HTTP {resp.status}")
            return
        nombre = nombre_desde_headers(resp.headers, alterno)
        destino = OUT_DIR / nombre
        if destino.exists() and archivo_valido(destino):
            contadores["saltados"] += 1
            return
        cuerpo = await resp.body()
        if destino.suffix.lower() == ".pdf" and not (
                cuerpo.startswith(b"%PDF-") and b"%%EOF" in cuerpo[-2048:]):
            contadores["errores"] += 1
            print(f"    ERROR {etiqueta or k1}: descarga incompleta o no es PDF "
                  f"({len(cuerpo)/1024:.0f} KB), no se guarda.")
            return
        destino.write_bytes(cuerpo)
        if destino.name.startswith("informe_") and destino.suffix.lower() == ".pdf":
            real = fecha_desde_pdf(destino)
            if real:
                mejor = OUT_DIR / (f"INFORME DIARIO {real.day:02d}"
                                   f"{real.month:02d}{real.year % 100:02d}.pdf")
                if not mejor.exists():
                    destino.rename(mejor)
                    destino, nombre = mejor, mejor.name
        contadores["nuevos"] += 1
        f = fecha_de_texto(etiqueta) or fecha_de_texto(nombre)
        if f:
            ya_tengo.add(f)
            reg[f] = nombre
        print(f"    [{contadores['nuevos']}] {nombre} ({len(cuerpo)/1024:.0f} KB)")
        await asyncio.sleep(1)
    except Exception as exc:
        contadores["errores"] += 1
        print(f"    ERROR {etiqueta or k1}: {exc}")


async def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    contadores = {"nuevos": 0, "saltados": 0, "errores": 0}

    if RECORRER_TODO:
        print("Modo --todo: se recorre la tabla completa.")
    reg = leer_registro()
    ya_tengo = fechas_en_disco(reg)
    if ya_tengo:
        print(f"Ya hay {len(ya_tengo)} informes descargados "
              f"({min(ya_tengo)} a {max(ya_tengo)}). Solo se bajaran los nuevos.")
    else:
        print("Folder vacio: se descargara todo el historico.")

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        context = await browser.new_context(ignore_https_errors=True)
        page = await context.new_page()

        print(f"Cargando {PAGINA} ...")
        await page.goto(PAGINA, wait_until="networkidle", timeout=90_000)
        frame = await encontrar_frame(page)
        print(f"Reporte encontrado en: {frame.url[:80]}")
        await page.wait_for_timeout(2_000)

        vistos: set[str] = set()
        pagina, paginas_sin_nuevos = 1, 0
        while True:
            filas, en_pagina = [], 0
            for f in await filas_del_reporte(frame):
                if f["url"] in vistos:
                    continue
                vistos.add(f["url"])
                en_pagina += 1
                fch = fecha_de_texto(f["etiqueta"])
                if fch and fch in ya_tengo:
                    contadores["saltados"] += 1
                    continue
                if fch and FECHA_DESDE and fch < FECHA_DESDE:
                    contadores["saltados"] += 1
                    continue
                filas.append(f)

            print(f"\nPagina {pagina}: {en_pagina} filas, {len(filas)} por descargar")
            for f in filas:
                await descargar_fila(context, f, contadores, ya_tengo, reg)

            # Parada: dos paginas seguidas sin nada nuevo que bajar
            paginas_sin_nuevos = 0 if filas else paginas_sin_nuevos + 1
            if paginas_sin_nuevos >= 2 and not RECORRER_TODO:
                print("\nDos paginas seguidas sin informes nuevos. Fin.")
                break
            if not await click_siguiente(frame, page):
                print("\nNo hay mas paginas.")
                break
            pagina += 1
            if pagina > 1000:
                break

        await browser.close()

    guardar_registro(reg)

    print(f"\nListo: {contadores['nuevos']} descargados, "
          f"{contadores['saltados']} ya existian, {contadores['errores']} errores.")
    print(f"Folder: {OUT_DIR}")


if __name__ == "__main__":
    asyncio.run(main())