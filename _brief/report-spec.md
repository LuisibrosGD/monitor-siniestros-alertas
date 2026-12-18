# Report Spec: Monitor de Siniestros

## Report identity
- Report name: MonitorSiniestros
- Semantic model: MonitorSiniestros.SemanticModel (Import desde `02_Excel/Monitor_Siniestros.xlsx`)
- Audience: jefatura de siniestros y equipo de operaciones (ejecutivo + operador)
- Primary purpose: monitorear volumen, SLA, backlog y siniestralidad para anticipar cuellos de botella y accionar
- Delivery target: PBIP local primero; publicar en Power BI Service más adelante (manual, para la alerta de datos)

## Semantic model binding
- Entry mode:          Local Model (se crea en esta sesión con powerbi-modeling-mcp sobre Power BI Desktop)
- Model name:          MonitorSiniestros
- connectionString:    byPath ../MonitorSiniestros.SemanticModel

## User decisions and constraints
- Scope: 2 páginas (Resumen ejecutivo + Operación y SLA)
- Page count: 2
- Interactivity: navegador de páginas; slicers Año y Ramo sincronizados en ambas páginas; cross-filter por defecto
- Design direction: sobria, corporativa, azul marino + verde azulado; sin logos ni marca de terceros
- Publishing: no en esta fase
- Tooling: powerbi-modeling-mcp (modelo + DAX), powerbi-report-author (PBIR, validación, preview Desktop)
- Model edit permissions: total (modelo nuevo)
- Accessibility: contraste WCAG AA, alt text en cada visual
- Data caveats: datos simulados; diciembre 2026 es mes parcial (corte 15/12/2026)

## Narrative
- Core story: el volumen de siniestros crece ~25% en dos años; la siniestralidad global está en ~61% pero Vida y Vehicular superan su meta; el backlog fuera de SLA se concentra en pocos analistas.
- Audience promise: en 10 segundos saber si estamos dentro de meta y SLA; en 1 minuto saber qué casos y qué analistas atender.
- Key questions answered: ¿cuántos siniestros y cómo vienen vs el mes anterior? ¿qué ramos superan su meta de siniestralidad? ¿qué analistas incumplen SLA? ¿qué casos abiertos están fuera de SLA?

## Design identity
- Tone: Corporate Clarity (sobrio, alta legibilidad, densidad media)
- Signature: franja KPI con variación vs mes anterior + color semántico rojo solo para incumplimientos

## Page plan
1. Resumen ejecutivo
   - Archetype: Executive Summary, variant A (inline slicers)
   - Purpose: estado general de volumen, servicio y siniestralidad
   - Visuals: 5 KPI cards; línea de tendencia mensual; barras siniestralidad vs meta por ramo; barras por canal; barras por región
   - Slicers: Año, Ramo
2. Operación y SLA
   - Archetype: Operational Monitor
   - Purpose: dónde está el backlog y quién/qué hay que atender hoy
   - Visuals: 4 KPI cards; ranking de analistas por % dentro de SLA; backlog por estado y ramo; tabla de casos abiertos fuera de SLA
   - Slicers: Año, Ramo

## Design system summary
- Theme: base.json adaptado; fondo #F4F6F8, superficie blanca, texto #1F2933
- Color semantics: Siniestros #0B3C5D; Monto/Siniestralidad #1B998B; Meta #8A99A6; Incumplimiento #C0392B; Backlog #E0A100
- Typography: Segoe UI Semibold (títulos) + Segoe UI (cuerpo)
- Layout: grilla 12x12, FHD 1920x1080, margen 32, gutter 24
- Accessibility: contraste AA; rojo nunca como único codificador (siempre con texto)

## Model requirements
- Tables: fSiniestros, fPrimas, dCalendario (DAX), dRamo, dAnalista, dFeriados, Parametros
- New calculated columns (fSiniestros): Abierto, Dias_Habiles (NETWORKDAYS con feriados), SLA_Dias, Estado_SLA, Riesgo, Requiere_Aprobacion
- New measures: ver `03_PowerBI/modelo/medidas.dax`
- Relationships: fSiniestros[Fecha_Reporte]→dCalendario[Fecha] (activa); fSiniestros[Fecha_Cierre]→dCalendario[Fecha] (inactiva); fPrimas[Mes]→dCalendario[Fecha]; fSiniestros[Ramo]→dRamo[Ramo]; fPrimas[Ramo]→dRamo[Ramo]; fSiniestros[ID_Analista]→dAnalista[ID_Analista]
- Sort: dCalendario[Mes] ordenado por dCalendario[MesInicio]

## Canonical design contract

```yaml
Design Brief:
  generated_by: powerbi-report-cli
  contract_version: 1
  mode: greenfield
  design_identity:
    tone: "Corporate Clarity: navy + teal on light gray, medium density, generous whitespace"
    signature: "KPI strip where every card shows its MoM or target delta; red reserved for SLA breaches"
  archetype: Executive Summary
  navigation_model: page_navigator
  color_map:
    - measure: _Medidas[Siniestros]
      color: "#0B3C5D"
      tint: "#DCE7F0"
    - measure: _Medidas[Siniestralidad]
      color: "#1B998B"
      tint: "#D7F0EC"
    - measure: _Medidas[Siniestralidad Meta]
      color: "#8A99A6"
      tint: "#E6EAED"
    - measure: _Medidas[% Dentro SLA]
      color: "#1B998B"
      tint: "#D7F0EC"
    - measure: _Medidas[Backlog]
      color: "#E0A100"
      tint: "#FBF0CF"
    - measure: _Medidas[Abiertos Fuera SLA]
      color: "#C0392B"
      tint: "#F7DAD7"
  pages:
    - name: Resumen ejecutivo
      role: landing
      archetype: Executive
      layout_variant: A
      variant_rationale: "Two slicers fit inline; the page combines a time trend with a target comparison by line of business."
      navigation:
        - element: page_navigator
          action: PageNavigation
          target: Operación y SLA
          label: "Operación y SLA"
      page_background: "#F4F6F8"
      layout_summary: "Title + slicers, KPI strip, trend left, loss ratio vs target right, channel and region bars at the bottom."
      layout_contract:
        canvas: { width: 1920, height: 1080, margin: 32, gutter: 24, snap: 8 }
        grid:
          columns: 12
          rows: 12
          regions:
            header:  [1, 1, 9, 2]
            filters: [9, 1, 13, 2]
            kpis:    [1, 2, 13, 4]
            trend:   [1, 4, 7, 9]
            hero:    [7, 4, 13, 9]
            detail:  [1, 9, 13, 13]
        placements:
          - id: page_title
            region: header
            kind: textbox
            text: "Siniestros crecen y Vida y Vehicular superan su meta de siniestralidad"
            purpose: "State the page insight before any chart."
          - id: anio_slicer
            region: filters
            kind: slicer
            field_bindings: dCalendario[Año]
            slicer_type: dropdown
            slot: 1
            of: 2
          - id: ramo_slicer
            region: filters
            kind: slicer
            field_bindings: dRamo[Ramo]
            slicer_type: dropdown
            slot: 2
            of: 2
          - id: kpi_siniestros
            region: kpis
            kind: cardVisual
            purpose: "¿Cuántos siniestros se reportaron y cómo vamos vs el mes anterior?"
            field_bindings: _Medidas[Siniestros]
            insight_basis: "_Medidas[Siniestros MoM %] as reference label"
            color_strategy: measure_match
            slot: 1
            of: 5
          - id: kpi_sla
            region: kpis
            kind: cardVisual
            purpose: "¿Qué porcentaje de casos cerrados cumplió el SLA?"
            field_bindings: _Medidas[% Dentro SLA]
            color_strategy: measure_match
            slot: 2
            of: 5
          - id: kpi_tiempo
            region: kpis
            kind: cardVisual
            purpose: "¿Cuántos días hábiles toma atender un siniestro?"
            field_bindings: _Medidas[Tiempo Promedio Atencion]
            color_strategy: none
            slot: 3
            of: 5
          - id: kpi_backlog
            region: kpis
            kind: cardVisual
            purpose: "¿Cuántos casos siguen abiertos?"
            field_bindings: _Medidas[Backlog]
            color_strategy: measure_match
            slot: 4
            of: 5
          - id: kpi_siniestralidad
            region: kpis
            kind: cardVisual
            purpose: "¿Cuál es la siniestralidad y su brecha contra la meta?"
            field_bindings: _Medidas[Siniestralidad]
            insight_basis: "_Medidas[Brecha vs Meta] as reference label"
            color_strategy: measure_match
            slot: 5
            of: 5
          - id: tendencia_mensual
            region: trend
            kind: lineChart
            purpose: "¿Cómo evoluciona el volumen mensual de siniestros?"
            field_bindings: { Category: dCalendario[Mes], Y: _Medidas[Siniestros] }
            sort_policy: natural_order
            color_strategy: measure_match
          - id: siniestralidad_ramo
            region: hero
            kind: clusteredBarChart
            purpose: "¿Qué ramos superan su meta de siniestralidad?"
            field_bindings: { Category: dRamo[Ramo], Y: [_Medidas[Siniestralidad], _Medidas[Siniestralidad Meta]] }
            comparison_basis: "meta por ramo (dRamo[Siniestralidad_Meta])"
            sort_policy: value_desc
            color_strategy: measure_match
          - id: siniestros_canal
            region: detail
            kind: clusteredBarChart
            purpose: "¿Por qué canal se reportan más siniestros?"
            field_bindings: { Category: fSiniestros[Canal_Reporte], Y: _Medidas[Siniestros] }
            sort_policy: value_desc
            color_strategy: measure_match
            slot: 1
            of: 2
          - id: monto_region
            region: detail
            kind: clusteredBarChart
            purpose: "¿Qué regiones concentran el monto pagado?"
            field_bindings: { Category: fSiniestros[Region], Y: _Medidas[Monto Pagado] }
            sort_policy: value_desc
            color_strategy: gradient
            slot: 2
            of: 2
        space_audit:
          content_cell_count: 132
          placed_cell_count: 132
          empty_cell_pct: 0
          unplaced_regions: []
          largest_region: { name: detail, pct_of_content: 36 }
          balance_rationale: "KPI strip, two balanced analysis panels and a two-chart breakdown row fill the content area; detail holds two charts so neither exceeds 18%."
    - name: Operación y SLA
      role: detail
      archetype: Operational
      layout_variant: A
      variant_rationale: "Operators need an exception queue; the open-cases table earns the largest region."
      navigation:
        - element: page_navigator
          action: PageNavigation
          target: Resumen ejecutivo
          label: "Resumen ejecutivo"
      page_background: "#F4F6F8"
      layout_summary: "Title + slicers, KPI strip, analyst ranking left, backlog by status right, exception table at the bottom."
      layout_contract:
        canvas: { width: 1920, height: 1080, margin: 32, gutter: 24, snap: 8 }
        grid:
          columns: 12
          rows: 12
          regions:
            header:  [1, 1, 9, 2]
            filters: [9, 1, 13, 2]
            kpis:    [1, 2, 13, 4]
            ranking: [1, 4, 7, 8]
            backlog: [7, 4, 13, 8]
            detail:  [1, 8, 13, 13]
        placements:
          - id: page_title
            region: header
            kind: textbox
            text: "El backlog fuera de SLA se concentra en pocos analistas"
            purpose: "State the page insight before any chart."
          - id: anio_slicer
            region: filters
            kind: slicer
            field_bindings: dCalendario[Año]
            slicer_type: dropdown
            slot: 1
            of: 2
          - id: ramo_slicer
            region: filters
            kind: slicer
            field_bindings: dRamo[Ramo]
            slicer_type: dropdown
            slot: 2
            of: 2
          - id: kpi_backlog
            region: kpis
            kind: cardVisual
            purpose: "¿Cuántos casos siguen abiertos?"
            field_bindings: _Medidas[Backlog]
            color_strategy: measure_match
            slot: 1
            of: 4
          - id: kpi_fuera_sla
            region: kpis
            kind: cardVisual
            purpose: "¿Cuántos abiertos ya superaron su SLA?"
            field_bindings: _Medidas[Abiertos Fuera SLA]
            color_strategy: semantic
            slot: 2
            of: 4
          - id: kpi_aprobacion
            region: kpis
            kind: cardVisual
            purpose: "¿Cuántos casos abiertos requieren aprobación por monto?"
            field_bindings: _Medidas[Pendientes Aprobacion]
            color_strategy: none
            slot: 3
            of: 4
          - id: kpi_rechazo
            region: kpis
            kind: cardVisual
            purpose: "¿Qué porcentaje de casos cerrados se rechaza?"
            field_bindings: _Medidas[Tasa Rechazo]
            color_strategy: none
            slot: 4
            of: 4
          - id: ranking_analistas
            region: ranking
            kind: clusteredBarChart
            purpose: "¿Qué analistas cumplen menos el SLA?"
            field_bindings: { Category: dAnalista[Nombre], Y: _Medidas[% Dentro SLA] }
            sort_policy: value_asc
            color_strategy: measure_match
          - id: backlog_estado
            region: backlog
            kind: barChart
            purpose: "¿En qué estado y ramo está detenido el backlog?"
            field_bindings: { Category: fSiniestros[Estado], Series: dRamo[Ramo], Y: _Medidas[Backlog] }
            sort_policy: value_desc
            color_strategy: unique
          - id: tabla_alertas
            region: detail
            kind: tableEx
            purpose: "¿Qué casos abiertos fuera de SLA hay que atender primero?"
            field_bindings: [fSiniestros[ID_Siniestro], dRamo[Ramo], dAnalista[Nombre], fSiniestros[Estado], fSiniestros[Fecha_Reporte], fSiniestros[Dias_Habiles], fSiniestros[SLA_Dias], fSiniestros[Monto_Reclamado], fSiniestros[Riesgo]]
            insight_basis: "visual-level filter Abierto = TRUE and Estado_SLA = 'Fuera de SLA', sorted by Dias_Habiles desc"
            sort_policy: value_desc
        space_audit:
          content_cell_count: 132
          placed_cell_count: 132
          empty_cell_pct: 0
          unplaced_regions: []
          largest_region: { name: detail, pct_of_content: 45 }
          balance_rationale: "The exception table is the operator's action queue, so it gets the largest region; ranking and backlog charts keep 6x4 cells each and stay readable."
  interaction_pattern:
    drill_targets: []
    cross_filter_rules: "Filter between all charts; slicers synced across both pages"
  accessibility:
    alt_text_strategy: headline+trend
    contrast_notes: "Red #C0392B only on white with label text; teal and navy pass AA on #F4F6F8"
  theme:
    base: references/design/assets/base.json adapted
    user_overrides: "none"
```

## Implementation notes
- Model changes: crear consultas Power Query (`03_PowerBI/modelo/power_query.m`), tabla calendario, relaciones, columnas y medidas (`03_PowerBI/modelo/medidas.dax`) vía powerbi-modeling-mcp; validar con consultas DAX contra los totales del Excel (3,600 siniestros, siniestralidad 61.3%, 20 abiertos fuera de SLA).
- PBIR/report authoring: powerbi-report-author; tema adaptado de base.json.
- Validation: `powerbi-report-author validate` por lote.
- Desktop screenshot verification: `powerbi-report-author preview --host desktop` y revisión de capturas de ambas páginas.
- Publishing boundary: sin publicar; la alerta de datos se configura manualmente en Service.
- Risks: NETWORKDAYS en DAX requiere Desktop reciente (2.160 lo soporta); ruta absoluta del Excel en el parámetro RutaExcel.
