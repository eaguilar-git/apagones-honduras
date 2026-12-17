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

from costo_ens import CENS_CREE, CENS_CRIE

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
    for hoja, nombre in HOJAS.items():
        if hoja not in x.sheet_names:
            continue
        df = pd.read_excel(x, hoja)
        # costo para los usuarios de la energia que no se sirvio (USD)
        if "ens_total_mwh" in df.columns:
            df["costo_ens_usd_cree"] = (df["ens_total_mwh"] * CENS_CREE).round(0)
            df["costo_ens_usd_crie"] = (df["ens_total_mwh"] * CENS_CRIE).round(0)
        salida = DESTINO / f"{nombre}.csv"
        # utf-8-sig para que Excel abra las tildes bien de doble clic
        df.to_csv(salida, index=False, encoding="utf-8-sig")
        print(f"  {salida.name}: {len(df)} filas")
    print(f"CSV en {DESTINO}")


if __name__ == "__main__":
    main()
