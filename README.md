# Monitor de Siniestros con alertas automáticas

Proyecto de portafolio de punta a punta para el sector seguros: **Power Automate + Excel + Power BI**.
Automatiza el registro y la asignación de siniestros, alerta cuando un caso supera su SLA, escala los montos altos a aprobación y convierte los datos en un dashboard para decidir.

> Todos los datos son **simulados** (3,600 siniestros, 6,000 pólizas, ene-2025 a dic-2026). No representan a ninguna aseguradora real.

## Vista previa

**Dashboard Power BI: resumen ejecutivo**

![Dashboard, resumen ejecutivo](docs/img/dashboard_resumen.png)

**Dashboard Power BI: operación y SLA**

![Dashboard, operación y SLA](docs/img/dashboard_operacion.png)

**Flujo de alerta SLA (Power Automate para escritorio)**

![Flujo de alerta SLA](docs/img/flujo_alerta_sla.png)

![Reporte HTML de alerta SLA](docs/img/reporte_alerta_sla.png)

**Flujo de registro de siniestro (Power Automate para escritorio)**

![Flujo de registro de siniestro](docs/img/flujo_registro.png)


## Problema → solución → impacto

| Problema típico | Solución | Indicador de impacto |
|---|---|---|
| Los siniestros llegan por varios canales y se registran a mano | Formulario + flujo que registra y asigna por turno rotativo | 0 registros manuales; asignación en segundos |
| Nadie se entera de que un caso venció hasta que el cliente reclama | Alerta diaria con los casos fuera de SLA | 20 casos detectados al corte, ordenados por días de exceso |
| Los montos altos avanzan sin control | Aprobación automática si el monto supera S/ 8,000 | Todo caso > S/ 8,000 queda con aprobación y comentario registrados |
| Reportes armados a mano cada semana | Dashboard Power BI sobre el mismo Excel | Siniestralidad, SLA y backlog en tiempo real |

## Resultados del dataset (corte 15/12/2026)

| KPI | Valor |
|---|---|
| Siniestros reportados | 3,600 |
| Backlog (abiertos) | 101 |
| Abiertos fuera de SLA | 20 |
| % cerrados dentro de SLA | 72.7% |
| Tiempo promedio de atención | 8.1 días hábiles |
| Siniestralidad (pagado / prima devengada) | 61.3% |

**Hallazgos para contar en la entrevista:**
- **Vida** (45% vs meta 42%) y **Vehicular** (62% vs 60%) superan su meta de siniestralidad. Salud y Hogar están dentro de meta.
- Una analista de Vehicular concentra el **18%** de los casos fuera de SLA, frente al ~10% que le correspondería: la carga se le acumuló desde octubre-2026. El tablero lo hace visible y el flujo diario lo alerta.
- El volumen mensual crece ~25% en dos años, con picos estacionales en Salud (invierno) y Vehicular (fiestas y verano).

## Estructura

```
01_Datos/                 CSV simulados (siniestros, pólizas, primas, analistas, feriados, SLA)
02_Excel/                 Monitor_Siniestros.xlsx (tablas, fórmulas, dinámicas, alertas)
03_PowerBI/modelo/        Power Query (M) y DAX del modelo semántico
03_PowerBI/*.pbip         Proyecto Power BI (modelo TMDL + reporte PBIR)
04_PowerAutomate/         Guías de los flujos: en la nube (3 flujos) y en escritorio (2 flujos)
_brief/report-spec.md     Especificación del dashboard (páginas, visuales, layout)
scripts/                  Generador de datos y constructor del Excel (Python)
```

## Excel: qué demuestra

Hoja **Siniestros** (tabla `tSiniestros`) con **columnas calculadas** que se extienden solas cuando Power Automate agrega una fila:

| Columna | Fórmula |
|---|---|
| Analista | `=IFERROR(INDEX(tAnalistas[Nombre],MATCH([@[ID_Analista]],tAnalistas[ID_Analista],0)),"Sin asignar")` |
| SLA_Dias | `=INDEX(tParametrosSLA[SLA_Dias_Habiles],MATCH([@Ramo],tParametrosSLA[Ramo],0))` |
| Dias_Habiles | `=NETWORKDAYS([@[Fecha_Reporte]],IF([@[Fecha_Cierre]]="",FechaCorte,[@[Fecha_Cierre]]),tFeriados[Fecha])-1` |
| Estado_SLA | `=IF([@[Dias_Habiles]]<=[@[SLA_Dias]],"Dentro de SLA","Fuera de SLA")` |
| Riesgo | `=IFS([@[Monto_Reclamado]]>=UmbralAlto,"Alto",[@[Monto_Reclamado]]>=UmbralMedio,"Medio",TRUE,"Bajo")` |
| Requiere_Aprobacion | `=IF([@[Monto_Reclamado]]>UmbralAprobacion,"Sí","No")` |

**Equivalente con XLOOKUP** (Excel 365 / Excel Online). El libro usa `INDEX/MATCH` para que funcione también en Excel 2019:
```
=XLOOKUP([@[ID_Analista]], tAnalistas[ID_Analista], tAnalistas[Nombre], "Sin asignar")
=XLOOKUP([@Ramo], tParametrosSLA[Ramo], tParametrosSLA[SLA_Dias_Habiles])
```

Otras hojas:
- **Resumen**: KPIs con `COUNTIFS`, `SUMIFS` y `AVERAGEIFS`, más una tabla por ramo con semáforo de siniestralidad vs meta (`IFS` + formato condicional).
- **Dinamicas**: 4 tablas dinámicas (ramo × estado, montos, % SLA por analista y tendencia mensual), un gráfico dinámico y una segmentación por Ramo conectada a todas.
- **Alertas_SLA**: tabla dinámica filtrada con los casos abiertos fuera de SLA, ordenada por días.
- **Parametros**: fecha de corte, umbrales (nombres definidos), SLA por ramo y feriados de Perú 2025–2026.

## Power BI: qué demuestra

- Modelo estrella: `fSiniestros`, `fPrimas`, `dCalendario`, `dRamo`, `dAnalista`, `dFeriados` y `Parametros`.
- Una relación **inactiva** por fecha de cierre (se activa con `USERELATIONSHIP`).
- DAX: `CALCULATE`, `DIVIDE`, `DATEADD` (MoM), `TOTALYTD`, `RANKX`, `NETWORKDAYS` con feriados, y una meta ponderada por prima con `SUMX`.
- 2 páginas: **Resumen ejecutivo** (KPIs con variación, tendencia, siniestralidad vs meta) y **Operación y SLA** (ranking de analistas, backlog por estado y la cola de casos a atender).
- **Alerta de datos** en Power BI Service sobre *Abiertos Fuera SLA*, conectada a Power Automate (ver la guía, sección 4).

## Power Automate: qué demuestra

Ver [04_PowerAutomate/GUIA_FLUJOS.md](04_PowerAutomate/GUIA_FLUJOS.md):
1. **Forms → Excel**: registro, ID correlativo, asignación por turno rotativo y aviso al analista.
2. **Alerta diaria de SLA**: *Filter array*, *Select* y *Create HTML table*, con correo al jefe en días hábiles.
3. **Escalamiento**: *Start and wait for an approval* cuando el monto supera el umbral, y actualización del estado en Excel.

**Versión implementada en Power Automate para escritorio** (sin cuenta de trabajo), ver [04_PowerAutomate/GUIA_PA_ESCRITORIO.md](04_PowerAutomate/GUIA_PA_ESCRITORIO.md):
- **Flujo A, alerta SLA:** lee `tSiniestros`, filtra los abiertos fuera de SLA (20 casos) y genera un reporte HTML (opcionalmente lo envía por Outlook).
- **Flujo B, registro:** captura un siniestro, lo asigna por turno a un analista del ramo, pide aprobación si supera S/ 8,000 y lo escribe en la tabla.

Los dos flujos de escritorio están listos para pegar: `04_PowerAutomate/pad/01_alerta_sla.txt` y `04_PowerAutomate/pad/02_registrar_siniestro.txt`. Para crearlos, copia el contenido del `.txt` y pégalo con **Ctrl+V** en el diseñador de Power Automate para escritorio (modo **Secuencia**, **Power Fx apagado**, retardo de ejecución **0**).

## Cómo reproducirlo

```powershell
pip install pandas numpy pywin32
python scripts/generar_datos.py      # regenera 01_Datos/*.csv (semilla fija)
python scripts/construir_excel.py    # reconstruye 02_Excel/Monitor_Siniestros.xlsx (requiere Excel en Windows)
python scripts/generar_modelo_tmdl.py   # modelo semántico en TMDL (con Power BI Desktop cerrado)
node scripts/generar_reporte_pbir.js    # páginas y visuales PBIR desde _brief/report-spec.md
powerbi-report-author validate 03_PowerBI/MonitorSiniestros.Report
```
Después abre `03_PowerBI/MonitorSiniestros.pbip` en Power BI Desktop y usa **Inicio → Actualizar**.

## Cómo presentarlo (guion de 60 segundos)

> "Simulé la operación de siniestros de una aseguradora. Con Power Automate eliminé el registro manual: un formulario crea el caso, lo asigna por turno rotativo y avisa al analista, y si el monto supera S/ 8,000 pide aprobación. Cada mañana otro flujo envía los casos que vencieron su SLA. En Power BI medí la siniestralidad contra la meta por ramo y el cumplimiento de SLA por analista. Así detecté que Vida y Vehicular están sobre la meta y que una analista concentra casi el doble de casos vencidos que el promedio, con lo que se puede redistribuir la carga antes de que el cliente reclame."
