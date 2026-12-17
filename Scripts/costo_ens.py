"""
Costo de la energia no suministrada (CENS)
==========================================
Valores oficiales para ponerle precio a los MWh que el sistema no sirvio.
Se usan en el tablero web, el tablero de Excel y los CSV.

CENS_CREE  USD 325/MWh. Valor regulatorio de Honduras: la CREE lo fijo en el
           Reglamento de Tarifas (2019) para el primer calculo tarifario y lo
           sigue citando en sus informes, p. ej. el Informe del Plan Quinquenal
           de Negocios 2026-2030 de la ENEE (CREE, agosto 2026), p. 21.
CENS_CRIE  USD 466/MWh. Valor regional del Mercado Electrico Regional para
           estudios de planificacion, Resolucion CRIE-34-2018, escalon 1
           (deficit de 0 % a 5 % de la demanda). Los escalones siguientes son
           870 (5-10 %), 1,216 (10-30 %) y 2,056 (mas de 30 %). Citado en el
           Informe de Planeamiento Operativo de America Central 2023-2024 del
           EOR, tabla 5.

Ninguno de los dos es lo que pierde la ENEE: es una estimacion del costo que
sufren los usuarios por cada MWh que no recibieron.
"""

CENS_CREE = 325.0
CENS_CRIE = 466.0
CRIE_ESCALONES = [(0.05, 466.0), (0.10, 870.0), (0.30, 1216.0), (1.00, 2056.0)]

FUENTE_CREE = ("https://www.cree.gob.hn/wp-content/uploads/2026/08/"
               "Informe-De-Plan-Quinquenal-de-Negocios-2026-2030.pdf")
FUENTE_CRIE = ("https://www.enteoperador.org/archivos/download/"
               "Informe_Planeamiento_Operativo_2023-2024-Actualizacion_enero-2023.pdf")


# --------------------------------------------------------------------------
# Costo escalonado CRIE
# --------------------------------------------------------------------------
# La CRIE no pone un solo precio: la energia que falta se reparte en tramos
# segun que tan hondo es el deficit respecto de la demanda. Igual que en los
# modelos de planificacion, cada tramo se cobra a su precio: si un dia falta
# el 7 % de la demanda, el primer 5 % se paga a 466 y el 2 % restante a 870.

def costo_crie_escalonado(ens_mwh, demanda_mwh):
    """USD de un dia. demanda_mwh = energia servida + ENS."""
    if not ens_mwh or ens_mwh <= 0 or not demanda_mwh or demanda_mwh <= 0:
        return 0.0
    costo, piso = 0.0, 0.0
    for tope, precio in CRIE_ESCALONES:
        tramo = min(ens_mwh, tope * demanda_mwh) - piso * demanda_mwh
        if tramo <= 0:
            break
        costo += tramo * precio
        piso = tope
    return costo


def demanda_diaria(df):
    """Serie con la demanda de energia de cada dia (MWh) = producida + ENS.

    La energia producida sale de la pagina 2 del informe. Cuando falta, o es
    un valor que no cuadra con la demanda pico (algunos informes traen el
    total mal escrito), se estima con la demanda pico nocturna y el factor de
    carga tipico del resto de los dias. Devuelve tambien que dias se estimaron.
    """
    import pandas as pd
    pico = df[["demanda_pico_manana_mw", "demanda_pico_noche_mw"]].max(axis=1)
    energia = df.get("energia_producida_mwh", pd.Series(index=df.index, dtype=float))
    factor = energia / (pico * 24)
    valido = factor.between(0.6, 1.05)
    tipico = factor[valido].median() if valido.any() else 0.85
    estimada = ~valido
    energia = energia.where(valido, pico * 24 * tipico)
    return energia + df["ens_total_mwh"].fillna(0), estimada
