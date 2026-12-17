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
