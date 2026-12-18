/*
 * Genera las páginas PBIR del reporte MonitorSiniestros a partir del spec aprobado
 * (_brief/report-spec.md). Reescribe definition/pages/ por completo.
 * Uso: node scripts/generar_reporte_pbir.js
 */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.resolve(__dirname, '..');
const DEF = path.join(ROOT, '03_PowerBI', 'MonitorSiniestros.Report', 'definition');
const PAGES = path.join(DEF, 'pages');

const SCHEMA_PAGE = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json';
const SCHEMA_VISUAL = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json';
const SCHEMA_PAGES = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json';

// ---------------------------------------------------------------- paleta (color_map del spec)
const C = {
  navy: '#0B3C5D', teal: '#1B998B', meta: '#8A99A6', red: '#C0392B', amber: '#E0A100',
  bg: '#F4F6F8', text: '#1F2933', muted: '#52606D', white: '#FFFFFF', border: '#D9E2EC',
};

// ---------------------------------------------------------------- utilidades
const hid = (seed) => crypto.createHash('sha1').update(seed).digest('hex').slice(0, 20);
const fid = (seed) => 'Filter' + crypto.createHash('sha1').update('f' + seed).digest('hex').slice(0, 24);
const lit = (v) => ({ expr: { Literal: { Value: v } } });
const str = (s) => lit(`'${s.replace(/'/g, "''")}'`);
const num = (n) => lit(`${n}D`);
const bool = (b) => lit(b ? 'true' : 'false');
const color = (hex) => ({ solid: { color: str(hex) } });

const colRef = (t, c) => ({ Column: { Expression: { SourceRef: { Entity: t } }, Property: c } });
const meaRef = (t, m) => ({ Measure: { Expression: { SourceRef: { Entity: t } }, Property: m } });
const parse = (ref) => { const m = ref.match(/^([^\[]+)\[(.+)\]$/); return [m[1], m[2]]; };
// "T[c]" -> columna ; "_Medidas[m]" -> medida
const field = (ref) => { const [t, c] = parse(ref); return t === '_Medidas' ? meaRef(t, c) : colRef(t, c); };
const proj = (spec) => {
  const [ref, display] = spec.split('|');
  const [t, c] = parse(ref);
  const p = { field: field(ref), queryRef: `${t}.${c}`, nativeQueryRef: c };
  if (display) p.displayName = display;
  return p;
};
const roles = (map) => {
  const qs = {};
  for (const [role, refs] of Object.entries(map)) qs[role] = { projections: [].concat(refs).map(proj) };
  return qs;
};

// ---------------------------------------------------------------- grilla 12x12 en FHD
const W = 1920, H = 1080, MARGIN = 32, GUT = 24, HEADER_H = 80;
const CW = (W - 2 * MARGIN - 11 * GUT) / 12;
const CONTENT_Y = MARGIN + HEADER_H + GUT;
const RH = (H - MARGIN - CONTENT_Y - 10 * GUT) / 11; // filas 2..12
const snap = (v) => Math.floor(v / 8) * 8;
function region([c0, r0, c1, r1]) {
  const x = MARGIN + (c0 - 1) * (CW + GUT);
  const w = (c1 - c0) * CW + (c1 - c0 - 1) * GUT;
  let y, h;
  if (r0 === 1) { y = MARGIN; h = HEADER_H; } else {
    y = CONTENT_Y + (r0 - 2) * (RH + GUT);
    h = (r1 - r0) * RH + (r1 - r0 - 1) * GUT;
  }
  return { x: snap(x), y: snap(y), w: snap(w), h: snap(h) };
}
function slot(rg, k, n) { // divide a lo largo del eje mayor
  if (rg.w >= rg.h) {
    const w = (rg.w - (n - 1) * GUT) / n;
    return { x: snap(rg.x + (k - 1) * (w + GUT)), y: rg.y, w: snap(w), h: rg.h };
  }
  const h = (rg.h - (n - 1) * GUT) / n;
  return { x: rg.x, y: snap(rg.y + (k - 1) * (h + GUT)), w: rg.w, h: snap(h) };
}

// ---------------------------------------------------------------- contenedor común
const card = () => ({
  background: [{ properties: { show: bool(true), color: color(C.white), transparency: num(0) } }],
  border: [{ properties: { show: bool(true), color: color(C.border), radius: num(8) } }],
  padding: [{ properties: { top: num(8), bottom: num(8), left: num(12), right: num(12) } }],
});
const titled = (text, sub) => ({
  ...card(),
  title: [{ properties: {
    show: bool(true), text: str(text), fontColor: color(C.text), fontSize: num(13), bold: bool(true),
  } }],
  subTitle: [{ properties: sub
    ? { show: bool(true), text: str(sub), fontColor: color(C.muted), fontSize: num(10) }
    : { show: bool(false) } }],
});
const sortBy = (ref, dir) => ({ sort: [{ field: field(ref), direction: dir }], isDefaultSort: false });

function visual(seed, pos, z, body, alt) {
  return {
    $schema: SCHEMA_VISUAL,
    name: hid(seed),
    position: { x: pos.x, y: pos.y, z, height: pos.h, width: pos.w, tabOrder: z },
    visual: alt ? { ...body, visualContainerObjects: { ...(body.visualContainerObjects || {}),
      general: [{ properties: { altText: str(alt) } }] } } : body,
  };
}

// ---------------------------------------------------------------- constructores de visuales
function textboxTitle(text, sub) {
  const paragraphs = [{ textRuns: [{ value: text, textStyle: { fontFamily: 'Segoe UI Semibold', fontSize: '24px', color: C.navy } }], horizontalTextAlignment: 'left' }];
  if (sub) paragraphs.push({ textRuns: [{ value: sub, textStyle: { fontFamily: 'Segoe UI', fontSize: '13px', color: C.muted } }], horizontalTextAlignment: 'left' });
  return {
    visualType: 'textbox',
    objects: { general: [{ properties: { paragraphs } }] },
    visualContainerObjects: {
      background: [{ properties: { show: bool(false) } }],
      border: [{ properties: { show: bool(false) } }],
      padding: [{ properties: { top: num(0), bottom: num(0), left: num(0), right: num(0) } }],
    },
  };
}

function slicer(ref, header) {
  return {
    visualType: 'slicer',
    query: { queryState: roles({ Values: ref }) },
    objects: {
      data: [{ properties: { mode: str('Dropdown') } }],
      header: [{ properties: { show: bool(true), text: str(header) } }],
    },
    visualContainerObjects: {
      background: [{ properties: { show: bool(false) } }],
      padding: [{ properties: { top: num(0), bottom: num(0), left: num(0), right: num(0) } }],
    },
  };
}

function kpiCard(ref, accent, labelText) {
  const id = { id: 'default' };
  return {
    visualType: 'cardVisual',
    query: { queryState: roles({ Data: ref }) },
    objects: {
      value: [{ properties: { fontSize: num(28), fontColor: color(C.text), labelDisplayUnits: lit("'1'") }, selector: id }],
      label: [{ properties: { fontSize: num(13), fontColor: color(C.muted), text: str(labelText) }, selector: id }],
      padding: [{ properties: { paddingUniform: num(8) }, selector: id }],
      layout: [{ properties: { paddingUniform: num(0) }, selector: id }],
      accentBar: [{ properties: { show: bool(true), position: str('Left'), color: color(accent), width: num(6) }, selector: id }],
    },
    visualContainerObjects: {
      ...card(),
      padding: [{ properties: { top: num(8), bottom: num(8), left: num(8), right: num(8) }, selector: id }],
      spacing: [{ properties: { customizeSpacing: bool(true), verticalSpacing: num(2) }, selector: id }],
    },
  };
}

function chart(type, title, qs, opts = {}) {
  const objects = {
    labels: [{ properties: { show: bool(opts.labels !== false), color: color(opts.labelColor || C.text), fontSize: num(10) } }],
    legend: [{ properties: { show: bool(!!opts.legend), position: str('Top') } }],
    categoryAxis: [{ properties: { fontSize: num(10), labelColor: color(C.text), showAxisTitle: bool(false) } }],
    valueAxis: [{ properties: { show: bool(opts.valueAxis !== false), showAxisTitle: bool(false), gridlineShow: bool(false) } }],
  };
  if (opts.defaultColor) objects.dataPoint = [{ properties: { defaultColor: color(opts.defaultColor) } }];
  if (opts.fills) objects.dataPoint = Object.entries(opts.fills).map(([ref, hex]) => {
    const [t, m] = parse(ref);
    return { properties: { fill: color(hex) }, selector: { metadata: `${t}.${m}` } };
  });
  if (opts.labelFormatPct) objects.labels[0].properties.labelDisplayUnits = num(0);
  const query = { queryState: roles(qs) };
  if (opts.sort) query.sortDefinition = sortBy(opts.sort[0], opts.sort[1]);
  return { visualType: type, query, objects, visualContainerObjects: titled(title, opts.subtitle) };
}

function tableAlertas(title) {
  const cols = ['fSiniestros[ID_Siniestro]|Siniestro', 'dRamo[Ramo]|Ramo', 'dAnalista[Nombre]|Analista',
    'fSiniestros[Estado]|Estado', 'fSiniestros[Fecha_Reporte]|Fecha de reporte',
    'fSiniestros[Dias_Habiles]|Días háb. abierto', 'fSiniestros[SLA_Dias]|SLA (días)',
    'fSiniestros[Monto_Reclamado]|Monto reclamado (S/)', 'fSiniestros[Riesgo]|Riesgo'];
  const qs = roles({ Values: cols });
  // la tabla debe mostrar filas a nivel de detalle: montos y días sin agregar
  return {
    visualType: 'tableEx',
    query: { queryState: qs, sortDefinition: sortBy('fSiniestros[Dias_Habiles]', 'Descending') },
    objects: {
      columnHeaders: [{ properties: {
        columnAdjustment: str('growToFit'), autoSizeColumnWidth: bool(true),
        fontColor: color(C.white), backColor: color(C.navy), bold: bool(true),
      } }],
      values: [{ properties: {
        backColorPrimary: color(C.white), backColorSecondary: color('#F7F9FB'),
        fontColorPrimary: color(C.text), fontColorSecondary: color(C.text),
      } }],
    },
    visualContainerObjects: { ...titled(title), stylePreset: [{ properties: { name: str('None') } }] },
  };
}

function filtroCategorico(seed, ref, literal) {
  const [t, c] = parse(ref);
  return {
    name: fid(seed),
    field: colRef(t, c),
    type: 'Categorical',
    filter: {
      Version: 2,
      From: [{ Name: 'f', Entity: t, Type: 0 }],
      Where: [{ Condition: { In: {
        Expressions: [{ Column: { Expression: { SourceRef: { Source: 'f' } }, Property: c } }],
        Values: [[{ Literal: { Value: literal } }]],
      } } }],
    },
    howCreated: 'User',
  };
}

// ---------------------------------------------------------------- páginas
const pages = [];

function page(seed, displayName, regionsDef, placements) {
  const name = hid('page-' + seed);
  const visuals = [];
  let z = 1000;
  for (const p of placements) {
    const rg = region(regionsDef[p.region]);
    const pos = p.slot ? slot(rg, p.slot[0], p.slot[1]) : rg;
    const v = visual(`${seed}-${p.id}`, pos, z, p.body, p.alt);
    if (p.filters) v.filterConfig = { filters: p.filters };
    visuals.push(v);
    z += 1000;
  }
  pages.push({
    name,
    page: {
      $schema: SCHEMA_PAGE, name, displayName, displayOption: 'FitToPage', height: H, width: W,
      objects: { background: [{ properties: { color: color(C.bg), transparency: num(0) } }] },
    },
    visuals,
  });
}

const REG1 = {
  header: [1, 1, 9, 2], filters: [9, 1, 13, 2], kpis: [1, 2, 13, 4],
  trend: [1, 4, 7, 9], hero: [7, 4, 13, 9], detail: [1, 9, 13, 13],
};
page('resumen', 'Resumen ejecutivo', REG1, [
  { id: 'page_title', region: 'header', body: textboxTitle(
    'Siniestros crecen y Vida y Vehicular superan su meta de siniestralidad',
    'Monitor de Siniestros · datos simulados · corte 15/12/2026') },
  { id: 'anio_slicer', region: 'filters', slot: [1, 2], body: slicer('dCalendario[Anio]', 'Año') },
  { id: 'ramo_slicer', region: 'filters', slot: [2, 2], body: slicer('dRamo[Ramo]', 'Ramo') },
  { id: 'kpi_siniestros', region: 'kpis', slot: [1, 5], body: kpiCard('_Medidas[Siniestros]', C.navy, 'Siniestros reportados'), alt: 'Total de siniestros reportados' },
  { id: 'kpi_sla', region: 'kpis', slot: [2, 5], body: kpiCard('_Medidas[% Dentro SLA]', C.teal, '% cerrados dentro de SLA'), alt: 'Porcentaje de casos cerrados dentro de SLA' },
  { id: 'kpi_tiempo', region: 'kpis', slot: [3, 5], body: kpiCard('_Medidas[Tiempo Promedio Atencion]', C.meta, 'Días hábiles promedio de atención'), alt: 'Días hábiles promedio de atención' },
  { id: 'kpi_backlog', region: 'kpis', slot: [4, 5], body: kpiCard('_Medidas[Backlog]', C.amber, 'Backlog (casos abiertos)'), alt: 'Siniestros abiertos' },
  { id: 'kpi_siniestralidad', region: 'kpis', slot: [5, 5], body: kpiCard('_Medidas[Siniestralidad]', C.teal, 'Siniestralidad (pagado / prima)'), alt: 'Siniestralidad: monto pagado entre prima devengada' },
  { id: 'tendencia_mensual', region: 'trend', alt: 'Línea de siniestros reportados por mes; tendencia creciente con picos estacionales',
    body: chart('lineChart', 'Siniestros reportados por mes',
      { Category: 'dCalendario[Mes]', Y: '_Medidas[Siniestros]', Tooltips: ['_Medidas[Siniestros MoM %]', '_Medidas[Backlog]'] },
      { defaultColor: C.navy, labels: false, subtitle: 'Dic-2026 es mes parcial (corte 15/12/2026)' }) },
  { id: 'siniestralidad_ramo', region: 'hero', alt: 'Barras de siniestralidad real contra meta por ramo',
    body: chart('clusteredBarChart', 'Siniestralidad vs meta por ramo',
      { Category: 'dRamo[Ramo]', Y: ['_Medidas[Siniestralidad]|Siniestralidad real', '_Medidas[Siniestralidad Meta]|Meta'], Tooltips: ['_Medidas[Brecha vs Meta]'] },
      { fills: { '_Medidas[Siniestralidad]': C.teal, '_Medidas[Siniestralidad Meta]': C.meta }, legend: true,
        valueAxis: false, subtitle: 'Vida y Vehicular sobre su meta; Salud y Hogar dentro', sort: ['_Medidas[Siniestralidad]', 'Descending'] }) },
  { id: 'siniestros_canal', region: 'detail', slot: [1, 2], alt: 'Siniestros por canal de reporte',
    body: chart('clusteredBarChart', 'Siniestros por canal de reporte',
      { Category: 'fSiniestros[Canal_Reporte]', Y: '_Medidas[Siniestros]' },
      { defaultColor: C.navy, valueAxis: false, sort: ['_Medidas[Siniestros]', 'Descending'] }) },
  { id: 'monto_region', region: 'detail', slot: [2, 2], alt: 'Monto pagado por región',
    body: chart('clusteredBarChart', 'Monto pagado por región (S/)',
      { Category: 'fSiniestros[Region]', Y: '_Medidas[Monto Pagado]' },
      { defaultColor: C.teal, valueAxis: false, sort: ['_Medidas[Monto Pagado]', 'Descending'] }) },
]);

const REG2 = {
  header: [1, 1, 9, 2], filters: [9, 1, 13, 2], kpis: [1, 2, 13, 4],
  ranking: [1, 4, 7, 8], backlog: [7, 4, 13, 8], detail: [1, 8, 13, 13],
};
page('operacion', 'Operación y SLA', REG2, [
  { id: 'page_title', region: 'header', body: textboxTitle(
    'El backlog fuera de SLA se concentra en pocos analistas',
    'Cola de casos abiertos que ya vencieron su SLA, ordenada por días hábiles') },
  { id: 'anio_slicer', region: 'filters', slot: [1, 2], body: slicer('dCalendario[Anio]', 'Año') },
  { id: 'ramo_slicer', region: 'filters', slot: [2, 2], body: slicer('dRamo[Ramo]', 'Ramo') },
  { id: 'kpi_backlog', region: 'kpis', slot: [1, 4], body: kpiCard('_Medidas[Backlog]', C.amber, 'Backlog (casos abiertos)'), alt: 'Siniestros abiertos' },
  { id: 'kpi_fuera_sla', region: 'kpis', slot: [2, 4], body: kpiCard('_Medidas[Abiertos Fuera SLA]', C.red, 'Abiertos fuera de SLA'), alt: 'Abiertos que superaron su SLA' },
  { id: 'kpi_aprobacion', region: 'kpis', slot: [3, 4], body: kpiCard('_Medidas[Pendientes Aprobacion]', C.navy, 'Pendientes de aprobación (> S/ 8,000)'), alt: 'Abiertos que requieren aprobación por monto' },
  { id: 'kpi_rechazo', region: 'kpis', slot: [4, 4], body: kpiCard('_Medidas[Tasa Rechazo]', C.meta, 'Tasa de rechazo'), alt: 'Porcentaje de casos cerrados rechazados' },
  { id: 'ranking_analistas', region: 'ranking', alt: 'Ranking de analistas por porcentaje de casos dentro de SLA, de menor a mayor',
    body: chart('clusteredBarChart', '% de casos cerrados dentro de SLA por analista',
      { Category: 'dAnalista[Nombre]', Y: '_Medidas[% Dentro SLA]', Tooltips: ['_Medidas[Abiertos Fuera SLA]', '_Medidas[Tiempo Promedio Atencion]'] },
      { defaultColor: C.teal, valueAxis: false, sort: ['_Medidas[% Dentro SLA]', 'Ascending'] }) },
  { id: 'backlog_estado', region: 'backlog', alt: 'Backlog por estado, apilado por ramo',
    body: chart('barChart', 'Backlog por estado y ramo',
      { Category: 'fSiniestros[Estado]', Series: 'dRamo[Ramo]', Y: '_Medidas[Backlog]' },
      { legend: true, valueAxis: false, labelColor: C.white, sort: ['_Medidas[Backlog]', 'Descending'] }) },
  { id: 'tabla_alertas', region: 'detail', alt: 'Tabla de siniestros abiertos fuera de SLA ordenada por días hábiles',
    body: tableAlertas('Casos abiertos fuera de SLA (atender primero los de arriba)'),
    filters: [
      filtroCategorico('alertas-abierto', 'fSiniestros[Abierto]', 'true'),
      filtroCategorico('alertas-sla', 'fSiniestros[Estado_SLA]', "'Fuera de SLA'"),
    ] },
]);

// ---------------------------------------------------------------- escritura
fs.rmSync(PAGES, { recursive: true, force: true });
fs.mkdirSync(PAGES, { recursive: true });
for (const p of pages) {
  const dir = path.join(PAGES, p.name);
  fs.mkdirSync(path.join(dir, 'visuals'), { recursive: true });
  fs.writeFileSync(path.join(dir, 'page.json'), JSON.stringify(p.page, null, 2));
  for (const v of p.visuals) {
    const vd = path.join(dir, 'visuals', v.name);
    fs.mkdirSync(vd, { recursive: true });
    fs.writeFileSync(path.join(vd, 'visual.json'), JSON.stringify(v, null, 2));
  }
}
fs.writeFileSync(path.join(PAGES, 'pages.json'), JSON.stringify({
  $schema: SCHEMA_PAGES, pageOrder: pages.map((p) => p.name), activePageName: pages[0].name,
}, null, 2));
console.log(`Páginas: ${pages.length}, visuales: ${pages.reduce((a, p) => a + p.visuals.length, 0)}`);
for (const p of pages) for (const v of p.visuals)
  console.log(` ${p.page.displayName.padEnd(18)} ${v.visual.visualType.padEnd(18)} x=${v.position.x} y=${v.position.y} w=${v.position.width} h=${v.position.height}`);
