# Apagones del Sistema Interconectado Nacional de Honduras

Reconstrucción, informe por informe, de qué está dejando a Honduras sin luz.

Este repositorio baja los **informes diarios del Centro Nacional de Despacho
(CND / ENEE)**, extrae de cada PDF lo que normalmente se queda enterrado en el
texto, y publica los datos en Excel, CSV y un tablero web.

📊 **[Ver el tablero](https://eaguilar-git.github.io/apagones-honduras/)** ·
📁 [Datos en CSV](Salidas/csv) · [Excel](Salidas)

**Se actualiza solo todos los días** con GitHub Actions (ver
[Automatización](#automatización)). La cobertura al día está en la hoja
`Diario` de `Salidas/ENS_CND.xlsx`; al 17 de diciembre de 2026 eran 407
informes, del 2 de noviembre de 2025 al 16 de diciembre de 2026.

---

## Por qué existe

El CND publica un PDF todos los días. Cada uno trae, en la página 1, una tabla
llamada *"Desconexiones y Carga No Suplida"* con la energía que el sistema no
alcanzó a servir, repartida en tres causas. Esa tabla es lo que suele citarse.

Pero la causa **concreta** de cada apagón —qué línea se abrió, a qué hora, qué
subestaciones quedaron en cero voltaje, cuántos MW se perdieron y cuándo
volvió— está en la página 4, en un bloque de prosa llamado *"Observaciones"*
que nadie tabula. Y en la página 3 hay una tabla de qué unidades de generación
están fuera y desde cuándo.

Este pipeline convierte esas tres páginas en datos consultables:

| Página del informe | Contenido | Salida |
|---|---|---|
| 1 | Demanda máxima, disponibilidad, embalses, ENS por causa | hoja `Diario` |
| 2 | Producción bruta por tipo de generación | *no se extrae* |
| 3 | Indisponibilidades relevantes: unidad, MW, causa, fecha | hoja `Indisponibilidades` |
| 4 | Observaciones: narrativa de cada evento | hoja `Eventos` |

## ⚠️ Cómo leer el dato principal (importante)

El 90.4 % de toda la energía no suministrada cae en la categoría que el CND
llama **"Mantenimiento y/o fallas Transmisión y Distribución"**. Es fácil leer
eso como "el 90 % de los apagones son averías de la red". **No lo es.**

En los mismos 307 informes el CND describe apenas 122 fallas de transmisión,
casi todas de decenas de MW y minutos de duración: no alcanzan ni de lejos para
explicar esos 82 811 MWh. Esa categoría absorbe también **la carga que
desconecta la distribuidora**, y los propios informes lo dicen:

> *"El gráfico de curva de demanda en color gris muestra la proyección de carga
> desconectada en el SIN… Datos brindados por la empresa distribuidora."*

> *"…aquí no se considera la carga desconectada mediante Distribución (UTCD) a
> nivel de restauradores."*

Dicho de otro modo: esa barra es en buena medida **racionamiento**, no avería.
El nombre de la categoría lo oculta. Cualquier análisis que use estos datos
debería decirlo.

## Lo que muestran los datos

- **La energía no suministrada se triplicó**: de 4 828 MWh en noviembre de 2025
  a 17 041 MWh en junio de 2026.
- **Reparto de las causas del CND**: fallas de transmisión y distribución
  90.4 % · criterios de calidad y seguridad 5.9 % · déficit de generación 3.6 %.
- **El déficit de generación era cero y aparece de golpe.** Prácticamente 0 de
  noviembre a abril; 401 MWh en mayo, 911 en agosto y **2 005 MWh en apenas los
  primeros siete días de septiembre de 2026** — más del doble de todo agosto, en
  una cuarta parte del tiempo.
- **El margen de reserva en la punta nocturna cruzó a negativo en mayo de
  2026**, con mínimo de −107 MW en junio: días en que la demanda superó a la
  disponibilidad.
- **Reincidencia concentrada.** Líneas: L441 (18 fallas), L442 (14), L429 (12).
  Subestaciones: Danlí (32), Pavana (32), Santa Lucía (29).

## Estructura

```
.
├── Scripts/
│   ├── descargar_informes_cnd.py   # baja los PDF del portal del CND
│   ├── extraer_ens_cnd.py          # PDF  -> Salidas/ENS_CND.xlsx
│   ├── exportar_csv.py             # xlsx -> Salidas/csv/*.csv
│   ├── ubicar_subestaciones.py     # eventos + circuitos -> ubicaciones.csv
│   ├── costo_ens.py                # USD/MWh oficiales (CREE y CRIE)
│   ├── tablero_apagones.py         # xlsx -> Tablero_Apagones.xlsx
│   └── tablero_web.py              # xlsx -> tablero HTML + docs/index.html
├── Referencias/
│   ├── circuitos.xlsx              # circuitos de distribución con coordenadas
│   ├── honduras_departamentos.json # contornos para el mapa (geoBoundaries/OSM, ODbL)
│   ├── red_transmision.json        # lineas del PERT 2026-2035 y subestaciones ubicadas
│   └── logo_potencia_blanco.png
├── PDFs/                           # informes descargados (no versionados)
├── Salidas/
│   ├── ENS_CND.xlsx                # datos crudos extraídos
│   ├── descargados.csv             # registro de informes ya bajados
│   ├── ubicaciones.csv             # subestación -> coordenadas
│   ├── Tablero_Apagones.xlsx       # panel con ventana de fechas viva
│   ├── Tablero_Apagones.html       # tablero web autocontenido
│   └── csv/                        # una hoja por archivo, UTF-8
└── docs/index.html                 # lo que sirve GitHub Pages
```

Los PDF **no** están versionados: pasan de 500 MB. `PDFs/` queda vacía en el
clon. El descargador consulta `Salidas/descargados.csv` para saber qué fechas
ya tiene, así que solo baja los informes nuevos. Para reconstruir el archivo
completo de PDF en una máquina propia, borrá ese CSV y corré el descargador
con `--todo`.

## Cómo correrlo

```bash
pip install -r requirements.txt
python -m playwright install chromium

cd Scripts
python descargar_informes_cnd.py     # --todo para recorrer el histórico completo
python extraer_ens_cnd.py            # --rehacer para reprocesar todo (requiere todos los PDF)
python exportar_csv.py
python ubicar_subestaciones.py
python tablero_apagones.py
python tablero_web.py
```

Las rutas se resuelven desde la ubicación de cada script
(`BASE_DIR = Path(__file__).resolve().parent.parent`), así que el proyecto se
puede mover o renombrar sin tocar el código.

El descargador y el extractor son **incrementales**: solo tocan lo que falta.
La primera corrida completa toma unos 20 minutos; las siguientes, segundos.

## Cuánto cuesta la energía que no se sirvió

El tablero le pone precio a cada MWh no suministrado con dos valores oficiales:

| Valor | USD/MWh | Fuente |
|---|---|---|
| Regulatorio de Honduras | **325** | CREE, Reglamento de Tarifas (2019), primer cálculo tarifario; citado en el [Informe del Plan Quinquenal de Negocios 2026-2030](https://www.cree.gob.hn/wp-content/uploads/2026/08/Informe-De-Plan-Quinquenal-de-Negocios-2026-2030.pdf), p. 21 |
| Regional (MER), escalonado | **508 a 2,445** | CRIE, [Resolución CRIE-44-2023](https://apps.grupoice.com/CenceWeb/documentos/1/1007/98/RESOL-CRIE-44-2023_ESTABLECER_EFECTOS_PLANIFICAC_GENERAC_Y_TRANSMIS_REGIONAL_VALORES_COSTO_ENERGA_NO_SUMINISTRADA.pdf) (diciembre 2023), escalones según la profundidad del déficit. Reemplaza la CRIE-34-2018 (466 a 2,056). La misma resolución calcula para Honduras 485 / 1,117 / 1,574 / 2,143 |
| Corte imprevisto (Honduras) | **2,143** | Cuarto bloque de la misma CRIE-44-2023 para Honduras, el que la resolución describe como un corte de suministro imprevisto. Se muestra como escenario alto, porque casi todos los eventos del CND son fallas no programadas |
| Antiguo valor regional del EOR | 1,500 | Valor único anterior a 2018, citado en el Reglamento para el Cálculo de Tarifas Provisionales (2016). Ya no está vigente; no se usa |

El costo CRIE se calcula por tramos para cada día: la ENS se compara con la
demanda de energía del día (producción bruta de la página 2 del informe más la
ENS) y se cobra hasta el 5 % de la demanda a 508 USD/MWh, del 5 % al 10 % a
1,110, del 10 % al 30 % a 1,570 y más allá a 2,445. Cuando la producción del
informe falta o no cuadra con la demanda pico, se estima con la demanda pico y
el factor de carga típico. Al usar el día completo y no la hora, el cálculo
tiende a quedarse corto en las horas pico. Es el costo estimado que sufren los usuarios por quedarse sin
luz, no una pérdida contable de la ENEE. Los valores están en
`Scripts/costo_ens.py`; en el Excel el precio es la celda `B6` de la hoja
`Panel` y se puede cambiar. Los CSV traen `costo_ens_usd_cree` y
`costo_ens_usd_crie`.

## Qué muestra el tablero web

- Energía no suministrada por causa, costo CRIE escalonado y CREE.
- Mapa de incidentes por subestación (tamaño por eventos o por MW).
- **Red de transmisión:** las 99 líneas existentes del Anexo Tabla 1 del PERT
  2026-2035, dibujadas rectas entre subestaciones ubicadas a nivel de
  localidad, más gruesas y rojas cuanto más fallan. Clic en una línea filtra
  todo el tablero. Bijao, Merendón y Las Vegas se ubicaron por la longitud de
  sus líneas; 17 tramos cortos o con nodos sin ubicar no se dibujan.
  27 subestaciones usan su punto exacto de OpenStreetMap y 34 tramos siguen su
  trazado real de OSM (cuando el recorrido coincide con la longitud del PERT);
  ver `tools/osm_subs.py` y `tools/osm_lineas.py`. Datos de OSM © colaboradores
  de OpenStreetMap, ODbL.
- Mapa de calor de la hora de inicio de los eventos por día de la semana.
- Tiempo de restablecimiento (mediana) por zona o por tipo.
- Generación indisponible (página 3 del informe) contra la ENS por déficit de
  generación, y las 10 unidades con más MW fuera en el rango.
- Causas físicas que menciona el texto del CND (vegetación, incendio, lluvia,
  daño en equipo, animal, vandalismo).
- Líneas crónicas: fallas, cada cuántos días fallan y la última falla.
- Filtros por fecha, causa, zona, tensión, duración, días entre semana o fin
  de semana, días con déficit de generación y causa física. El enlace guarda
  los filtros (botón **Copiar enlace**) y la tabla de eventos se descarga en CSV.

## Visibilidad

El tablero lleva etiquetas `noindex` para que Google y otros buscadores no lo
muestren en sus resultados. Quien tenga el link lo puede abrir igual. El
repositorio en sí es público.

## Automatización

El workflow [`.github/workflows/actualizar.yml`](.github/workflows/actualizar.yml)
corre todos los días a las 8:00 a. m. hora de Honduras (14:00 UTC). Instala
las dependencias, baja los informes nuevos del CND, corre los seis pasos del
pipeline y, si algo cambió, hace commit de `Salidas/` y `docs/`. GitHub Pages
publica `docs/index.html`, así que el tablero en línea se actualiza solo.

También se puede correr a mano desde la pestaña **Actions → Actualizar
apagones → Run workflow**.

## Diccionario de datos

### `Salidas/csv/diario.csv` — una fila por informe

| Columna | Qué es |
|---|---|
| `fecha` | día del informe |
| `ens_total_mwh` | energía no suministrada del día |
| `ens_deficit_generacion_mwh` | ENS por falta de generación |
| `ens_criterios_calidad_mwh` | ENS por criterios de calidad, seguridad y desempeño |
| `ens_fallas_td_mwh` | ENS por mantenimiento y/o fallas de transmisión y distribución (ver la advertencia arriba) |
| `demanda_pico_manana_mw` / `_noche_mw` | demanda máxima registrada en cada punta |
| `disponibilidad_total_*_mw` | capacidad disponible en esa hora |
| `carga_no_suplida_*_mw` | carga no servida en la hora pico |
| `margen_reserva_*_mw` / `_pct` | disponibilidad menos demanda; negativo = déficit |

### `Salidas/csv/eventos.csv` — una fila por evento descrito en Observaciones

| Columna | Qué es |
|---|---|
| `tipo_evento` | clasificación (ver abajo) |
| `hora_inicio` / `hora_fin` / `duracion_min` | cuándo y cuánto |
| `mw_carga` / `mwh_carga` | carga desconectada, en la unidad que reporte el CND |
| `mw_generacion` | generación perdida |
| `tension_kv` | 69, 138 o 230 kV |
| `linea` | línea o líneas afectadas (L442, L367…) |
| `subestaciones` / `circuitos` / `zona` | dónde |
| `radial` | si la línea es radial (sin respaldo: la subestación queda a cero) |
| `hora_reposicion` | cuándo se reenergizó |
| `texto` | el párrafo íntegro del CND, para poder auditar cada fila |

**Valores de `tipo_evento`:** desconexión automática por baja frecuencia
(EDACBF) · falla en interconexión regional · desconexión por criterios de
calidad y seguridad · falla en transformador · falla en transmisión ·
desconexión por falla · desconexión / racionamiento de carga · pérdida de
generación · mantenimiento programado · nota de embalse · dato de producción no
reportado · otra observación.

Los tableros cuentan como apagón los primeros nueve. Las notas de embalse y los
avisos de "dato de producción no reportado" **no** son apagones y se separan.

### `Salidas/csv/indisponibilidades.csv` — unidades de generación fuera de servicio

Unidad, MW indisponibles, causa en las palabras del CND, fecha de
restablecimiento, y campos derivados: `tipo_causa`, `indisponible_desde`,
`sin_fecha_de_entrega`, `ya_restablecida`. La columna `revisar` marca las pocas
filas donde el PDF solapa dos renglones y conviene mirar el original.

## Limitaciones conocidas

- **No todo evento trae cifra.** El CND a veces describe un apagón sin decir
  cuántos MW. En esos casos `mw_carga` y `mwh_carga` quedan vacíos: 101 de los
  470 eventos. No se imputan valores.
- **Tres días sin informe** en el rango: 27 y 29 de diciembre de 2025, y 24 de
  marzo de 2026. Los días 27/12 y 24/03 el CND publicó un `.xlsx` en vez del
  PDF; el 29/12 el archivo del portal está truncado.
- **Las zonas vienen del texto libre** y se normalizan a seis (Oriente,
  Occidente, Norte, Sur, Centro, Litoral Atlántico). Algunos eventos no
  mencionan zona.
- **La clasificación de `tipo_evento` es nuestra**, no del CND: se deduce de la
  redacción. El párrafo original queda en la columna `texto` para que cualquiera
  pueda verificarla o reclasificarla.
- Las coordenadas de la tabla de la página 3 cambian entre informes, así que los
  bordes de columna se deducen por página; fijarlos a mano devolvía cero filas
  en algunos días **sin dar error**.

## Fuente

Informes diarios del Centro Nacional de Despacho, ENEE:
<https://cnd.enee.hn/informe-diario/>

## Licencia

Código bajo [MIT](LICENSE). Los informes del CND son documentos públicos; los
archivos derivados en `Salidas/` se ofrecen bajo CC BY 4.0 — usalos citando la
fuente.

---

<details>
<summary><b>English summary</b></summary>

Honduras' National Dispatch Center (CND) publishes a daily PDF on the national
grid. Page 1 carries the headline figure — energy not served, split into three
causes — but the actual cause of each blackout (which line tripped, when, which
substations went dark, how many MW were lost) sits in a prose block on page 4
that nobody tabulates, and page 3 lists which generating units are out and since
when.

This pipeline downloads those reports, parses all three pages, and publishes the
result as Excel, CSV and an interactive dashboard. Coverage: 307 daily reports,
2 Nov 2025 – 7 Sep 2026.

**Read the headline number carefully.** 90.4% of unserved energy falls under
"maintenance and/or transmission and distribution failures", but that bucket
also absorbs load shed by the distribution utility — the reports say so
themselves. It is largely rationing, not equipment failure. See the warning
section above.

</details>
