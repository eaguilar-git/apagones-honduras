"""
Exporta ENS_CND.xlsx a CSV
==========================
Deja en Salidas/csv/ una copia en texto plano de cada hoja, para que los datos
se puedan usar sin Excel y para que git muestre diferencias legibles entre
corridas.

Uso:
    python3 exportar_csv.py
"""

from pathlib import Path

import pandas as pd

from costo_ens import CENS_CREE, costo_crie_escalonado, demanda_diaria

BASE_DIR = Path(__file__).resolve().parent.parent
ENTRADA = BASE_DIR / "Salidas" / "ENS_CND.xlsx"
DESTINO = BASE_DIR / "Salidas" / "csv"

HOJAS = {
    "Diario": "diario",
    "Eventos": "eventos",
    "Indisponibilidades": "indisponibilidades",
    "Semanal": "semanal",
    "Mensual": "mensual",
    "Anual": "anual",
}


def main():
    if not ENTRADA.exists():
        print(f"No encuentro {ENTRADA}. Corre antes extraer_ens_cnd.py.")
        return
    DESTINO.mkdir(parents=True, exist_ok=True)
    x = pd.ExcelFile(ENTRADA)

    # costo CRIE escalonado por dia, que luego se suma por periodo
    diario = pd.read_excel(x, "Diario")
    demanda, estimada = demanda_diaria(diario)
    diario["demanda_energia_mwh"] = demanda.round(2)
    diario["demanda_estimada"] = estimada
    diario["profundidad_deficit_pct"] = (100 * diario["ens_total_mwh"] / demanda).round(3)
    diario["costo_ens_usd_crie"] = [round(costo_crie_escalonado(e, m))
                                    for e, m in zip(diario["ens_total_mwh"], demanda)]
    fechas = pd.to_datetime(diario["fecha"])
    claves = {"semanal": fechas.dt.strftime("%G-S%V"),
              "mensual": fechas.dt.strftime("%Y-%m"),
              "anual": fechas.dt.strftime("%Y")}
    for hoja, nombre in HOJAS.items():
        if hoja not in x.sheet_names:
            continue
        df = diario.copy() if hoja == "Diario" else pd.read_excel(x, hoja)
        # costo para los usuarios de la energia que no se sirvio (USD)
        if "ens_total_mwh" in df.columns:
            df["costo_ens_usd_cree"] = (df["ens_total_mwh"] * CENS_CREE).round(0)
        if nombre in claves:
            suma = diario.groupby(claves[nombre])["costo_ens_usd_crie"].sum()
            df["costo_ens_usd_crie"] = df["periodo"].astype(str).map(suma)
        salida = DESTINO / f"{nombre}.csv"
        # utf-8-sig para que Excel abra las tildes bien de doble clic
        df.to_csv(salida, index=False, encoding="utf-8-sig")
        print(f"  {salida.name}: {len(df)} filas")
    print(f"CSV en {DESTINO}")


if __name__ == "__main__":
    main()
