"""
Construye 02_Excel/Monitor_Siniestros.xlsx desde los CSV de 01_Datos usando Excel (COM).

- Tablas de Excel (ListObjects) para que Power Automate y Power BI las lean por nombre.
- Columnas calculadas reales (INDEX/MATCH, NETWORKDAYS, IFS; compatibles con Excel 2019) que se extienden solas
  cuando Power Automate agrega una fila nueva.
- Hoja Resumen con COUNTIFS / SUMIFS / AVERAGEIFS, hoja Alertas con dinámica filtrada,
  tablas dinámicas con segmentación por Ramo.

Requiere Windows + Excel 365/2021 + pywin32.  Uso: python scripts/construir_excel.py
"""
from pathlib import Path

import pandas as pd
import pythoncom
import win32com.client as win32

ROOT = Path(__file__).resolve().parents[1]
DATOS = ROOT / "01_Datos"
SALIDA = ROOT / "02_Excel" / "Monitor_Siniestros.xlsx"
SALIDA.parent.mkdir(exist_ok=True)

FECHA_CORTE = "2026-12-15"
UMBRAL_APROBACION = 8000
UMBRAL_ALTO = 8000
UMBRAL_MEDIO = 2500

# constantes de Excel
xlSrcRange, xlYes = 1, 1
xlRowField, xlColumnField, xlPageField = 1, 2, 3
xlCount, xlSum, xlAverage = -4112, -4157, -4106
xlCellValue, xlEqual = 1, 3
xlDatabase = 1
xlLineMarkers = 65

AZUL = 0x7A3A00          # BGR -> #003A7A
AZUL_CLARO = 0xF7EBDD    # BGR -> #DDEBF7
ROJO_SUAVE = 0xCEC7FF    # BGR -> #FFC7CE
ROJO_TXT = 0x06009C      # BGR -> #9C0006


def serial(v):
    """Fecha -> número de serie de Excel (None si vacío)."""
    if pd.isna(v):
        return None
    return float((pd.Timestamp(v) - pd.Timestamp("1899-12-30")).days)


def cargar(nombre, fechas=()):
    df = pd.read_csv(DATOS / nombre, encoding="utf-8-sig")
    for c in fechas:
        df[c] = pd.to_datetime(df[c])
    return df


def escribir_tabla(ws, df, nombre, celda="A1", fechas=(), estilo="TableStyleMedium2", montos=()):
    """Escribe un DataFrame como tabla de Excel en bloque (rápido)."""
    filas = [list(df.columns)]
    for rec in df.itertuples(index=False):
        fila = []
        for col, v in zip(df.columns, rec):
            if col in fechas:
                fila.append(serial(v))
            elif isinstance(v, float) and pd.isna(v):
                fila.append(None)
            else:
                fila.append(v.item() if hasattr(v, "item") else v)
        filas.append(fila)
    ini = ws.Range(celda)
    r0, c0 = ini.Row, ini.Column
    rng = ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + len(filas) - 1, c0 + len(df.columns) - 1))
    rng.Value = filas
    lo = ws.ListObjects.Add(xlSrcRange, rng, None, xlYes)
    lo.Name = nombre
    lo.TableStyle = estilo
    for c in fechas:
        lo.ListColumns(c).DataBodyRange.NumberFormat = "dd/mm/yyyy"
    for c in montos:
        lo.ListColumns(c).DataBodyRange.NumberFormat = '"S/" #,##0.00'
    return lo


def columna_calculada(lo, nombre, formula, formato=None):
    col = lo.ListColumns.Add()
    col.Name = nombre
    col.DataBodyRange.Formula = formula
    if formato:
        col.DataBodyRange.NumberFormat = formato
    return col


# ------------------------------------------------------------------ datos
sin = cargar("siniestros.csv", ["Fecha_Ocurrencia", "Fecha_Reporte", "Fecha_Cierre"])
pol = cargar("polizas.csv", ["Fecha_Inicio", "Fecha_Fin"])
pri = cargar("primas_devengadas.csv", ["Mes"])
ana = cargar("analistas.csv")
fer = cargar("feriados.csv", ["Fecha"])
par = cargar("parametros_sla.csv")

excel = win32.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
excel.ScreenUpdating = False
wb = excel.Workbooks.Add()
try:
    while wb.Worksheets.Count < 8:
        wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    nombres = ["Resumen", "Alertas_SLA", "Dinamicas", "Siniestros", "Analistas",
               "Parametros", "Polizas", "Primas"]
    for i, n in enumerate(nombres, 1):
        wb.Worksheets(i).Name = n
    ws = {n: wb.Worksheets(n) for n in nombres}

    # ---------------------------------------------------------- Parametros
    p = ws["Parametros"]
    p.Range("A1").Value = "Parámetros del monitor"
    p.Range("A1").Font.Bold = True
    p.Range("A1").Font.Size = 14
    etiquetas = [
        ("Fecha de corte (hoy)", serial(FECHA_CORTE), "dd/mm/yyyy", "FechaCorte"),
        ("Umbral de aprobación (S/)", UMBRAL_APROBACION, '"S/" #,##0', "UmbralAprobacion"),
        ("Riesgo Alto desde (S/)", UMBRAL_ALTO, '"S/" #,##0', "UmbralAlto"),
        ("Riesgo Medio desde (S/)", UMBRAL_MEDIO, '"S/" #,##0', "UmbralMedio"),
    ]
    for i, (lab, val, fmt, nombre) in enumerate(etiquetas, start=3):
        p.Cells(i, 1).Value = lab
        p.Cells(i, 2).Value = val
        p.Cells(i, 2).NumberFormat = fmt
        p.Cells(i, 2).Interior.Color = AZUL_CLARO
        wb.Names.Add(nombre, f"=Parametros!$B${i}")
    p.Range("A8").Value = "SLA y meta de siniestralidad por ramo"
    p.Range("A8").Font.Bold = True
    lo_par = escribir_tabla(p, par, "tParametrosSLA", "A9")
    lo_par.ListColumns("Siniestralidad_Meta").DataBodyRange.NumberFormat = "0%"
    p.Range("E8").Value = "Feriados nacionales (Perú)"
    p.Range("E8").Font.Bold = True
    escribir_tabla(p, fer, "tFeriados", "E9", fechas=("Fecha",))
    p.Columns("A:F").AutoFit()

    # ---------------------------------------------------------- catálogos y hechos
    escribir_tabla(ws["Analistas"], ana, "tAnalistas")
    ws["Analistas"].Columns.AutoFit()
    escribir_tabla(ws["Polizas"], pol, "tPolizas", fechas=("Fecha_Inicio", "Fecha_Fin"),
                   montos=("Prima_Anual", "Suma_Asegurada"))
    ws["Polizas"].Columns.AutoFit()
    lo_pri = escribir_tabla(ws["Primas"], pri, "tPrimas", fechas=("Mes",), montos=("Prima_Devengada",))
    lo_pri.ListColumns("Mes").DataBodyRange.NumberFormat = "mmm-yyyy"
    ws["Primas"].Columns.AutoFit()

    s = ws["Siniestros"]
    lo = escribir_tabla(s, sin, "tSiniestros",
                        fechas=("Fecha_Ocurrencia", "Fecha_Reporte", "Fecha_Cierre"),
                        montos=("Monto_Reclamado", "Monto_Pagado"))
    columna_calculada(lo, "Analista",
                      '=IFERROR(INDEX(tAnalistas[Nombre],MATCH([@[ID_Analista]],tAnalistas[ID_Analista],0)),"Sin asignar")')
    columna_calculada(lo, "Mes_Reporte",
                      "=DATE(YEAR([@[Fecha_Reporte]]),MONTH([@[Fecha_Reporte]]),1)", "mmm-yyyy")
    columna_calculada(lo, "Abierto", '=IF([@[Fecha_Cierre]]="","Sí","No")')
    columna_calculada(lo, "SLA_Dias",
                      "=INDEX(tParametrosSLA[SLA_Dias_Habiles],MATCH([@Ramo],tParametrosSLA[Ramo],0))")
    columna_calculada(lo, "Dias_Habiles",
                      '=NETWORKDAYS([@[Fecha_Reporte]],IF([@[Fecha_Cierre]]="",FechaCorte,[@[Fecha_Cierre]]),'
                      "tFeriados[Fecha])-1", "0")
    columna_calculada(lo, "Estado_SLA",
                      '=IF([@[Dias_Habiles]]<=[@[SLA_Dias]],"Dentro de SLA","Fuera de SLA")')
    columna_calculada(lo, "Riesgo",
                      '=IFS([@[Monto_Reclamado]]>=UmbralAlto,"Alto",[@[Monto_Reclamado]]>=UmbralMedio,"Medio",'
                      'TRUE,"Bajo")')
    columna_calculada(lo, "Requiere_Aprobacion",
                      '=IF([@[Monto_Reclamado]]>UmbralAprobacion,"Sí","No")')
    fc = lo.ListColumns("Estado_SLA").DataBodyRange.FormatConditions.Add(xlCellValue, xlEqual, '="Fuera de SLA"')
    fc.Interior.Color = ROJO_SUAVE
    fc.Font.Color = ROJO_TXT
    s.Columns.AutoFit()
    s.Activate()
    excel.ActiveWindow.SplitRow = 1
    excel.ActiveWindow.FreezePanes = True

    # ---------------------------------------------------------- Resumen (fórmulas)
    r = ws["Resumen"]
    r.Range("A1").Value = "Monitor de Siniestros: resumen ejecutivo"
    r.Range("A1").Font.Size = 18
    r.Range("A1").Font.Bold = True
    r.Range("A1").Font.Color = AZUL
    r.Range("A2").Formula = '="Datos simulados · corte al "&TEXT(FechaCorte,"dd/mm/yyyy")'
    r.Range("A2").Font.Italic = True

    kpis = [
        ("Siniestros reportados", "=ROWS(tSiniestros[ID_Siniestro])", "#,##0"),
        ("Backlog (abiertos)", '=COUNTIFS(tSiniestros[Abierto],"Sí")', "#,##0"),
        ("Abiertos fuera de SLA", '=COUNTIFS(tSiniestros[Abierto],"Sí",tSiniestros[Estado_SLA],"Fuera de SLA")', "#,##0"),
        ("% cerrados dentro de SLA",
         '=COUNTIFS(tSiniestros[Abierto],"No",tSiniestros[Estado_SLA],"Dentro de SLA")/COUNTIFS(tSiniestros[Abierto],"No")',
         "0.0%"),
        ("Tiempo promedio de atención (días háb.)", '=AVERAGEIFS(tSiniestros[Dias_Habiles],tSiniestros[Abierto],"No")', "0.0"),
        ("Monto pagado", "=SUM(tSiniestros[Monto_Pagado])", '"S/" #,##0'),
        ("Prima devengada", "=SUM(tPrimas[Prima_Devengada])", '"S/" #,##0'),
        ("Siniestralidad (pagado / prima)", "=B10/B11", "0.0%"),
        ("Pendientes de aprobación (> umbral)",
         '=COUNTIFS(tSiniestros[Requiere_Aprobacion],"Sí",tSiniestros[Abierto],"Sí")', "#,##0"),
    ]
    r.Range("A4").Value = "Indicador"
    r.Range("B4").Value = "Valor"
    for i, (lab, f, fmt) in enumerate(kpis, start=5):
        r.Cells(i, 1).Value = lab
        r.Cells(i, 2).Formula = f
        r.Cells(i, 2).NumberFormat = fmt
    # KPIs por ramo
    r.Range("D4").Value = "Ramo"
    cab = ["Siniestros", "Backlog", "% en SLA", "Días prom.", "Pagado", "Prima", "Siniestralidad", "Meta", "Semáforo"]
    for j, c in enumerate(cab):
        r.Cells(4, 5 + j).Value = c
    for i in range(5, 9):
        r.Cells(i, 4).Formula = f"=INDEX(tParametrosSLA[Ramo],{i - 4})"
        d = f"$D{i}"
        r.Cells(i, 5).Formula = f"=COUNTIFS(tSiniestros[Ramo],{d})"
        r.Cells(i, 6).Formula = f'=COUNTIFS(tSiniestros[Ramo],{d},tSiniestros[Abierto],"Sí")'
        r.Cells(i, 7).Formula = (f'=COUNTIFS(tSiniestros[Ramo],{d},tSiniestros[Abierto],"No",tSiniestros[Estado_SLA],"Dentro de SLA")'
                                 f'/COUNTIFS(tSiniestros[Ramo],{d},tSiniestros[Abierto],"No")')
        r.Cells(i, 8).Formula = f'=AVERAGEIFS(tSiniestros[Dias_Habiles],tSiniestros[Ramo],{d},tSiniestros[Abierto],"No")'
        r.Cells(i, 9).Formula = f"=SUMIFS(tSiniestros[Monto_Pagado],tSiniestros[Ramo],{d})"
        r.Cells(i, 10).Formula = f"=SUMIFS(tPrimas[Prima_Devengada],tPrimas[Ramo],{d})"
        r.Cells(i, 11).Formula = f"=IFERROR(I{i}/J{i},0)"
        r.Cells(i, 12).Formula = f"=INDEX(tParametrosSLA[Siniestralidad_Meta],MATCH({d},tParametrosSLA[Ramo],0))"
        r.Cells(i, 13).Formula = f'=IFS(K{i}<=L{i},"OK",K{i}<=L{i}*1.05,"Vigilar",TRUE,"Alerta")'
    r.Range("E5:F8").NumberFormat = "#,##0"
    r.Range("G5:G8").NumberFormat = "0.0%"
    r.Range("H5:H8").NumberFormat = "0.0"
    r.Range("I5:J8").NumberFormat = '"S/" #,##0'
    r.Range("K5:L8").NumberFormat = "0.0%"
    for rng_txt in ("A4:B4", "D4:M4"):
        hdr = r.Range(rng_txt)
        hdr.Font.Bold = True
        hdr.Font.Color = 0xFFFFFF
        hdr.Interior.Color = AZUL
    for txt, color, font in (("OK", 0xCEEFC6, 0x006100), ("Vigilar", 0x9CEBFF, 0x005A9C), ("Alerta", ROJO_SUAVE, ROJO_TXT)):
        f = r.Range("M5:M8").FormatConditions.Add(xlCellValue, xlEqual, f'="{txt}"')
        f.Interior.Color = color
        f.Font.Color = font
    r.Columns("A:M").AutoFit()

    # ---------------------------------------------------------- Tablas dinámicas
    d = ws["Dinamicas"]
    d.Range("A1").Value = "Tablas dinámicas (fuente: tSiniestros)"
    d.Range("A1").Font.Size = 14
    d.Range("A1").Font.Bold = True
    cache = wb.PivotCaches().Create(xlDatabase, "tSiniestros")

    pt1 = cache.CreatePivotTable(d.Range("A4"), "ptRamoEstado")
    pt1.PivotFields("Ramo").Orientation = xlRowField
    pt1.PivotFields("Estado").Orientation = xlColumnField
    pt1.AddDataField(pt1.PivotFields("ID_Siniestro"), "N° de siniestros", xlCount)

    pt2 = cache.CreatePivotTable(d.Range("A14"), "ptMontosRamo")
    pt2.PivotFields("Ramo").Orientation = xlRowField
    f1 = pt2.AddDataField(pt2.PivotFields("Monto_Reclamado"), "Reclamado (S/)", xlSum)
    f1.NumberFormat = "#,##0"
    f2 = pt2.AddDataField(pt2.PivotFields("Monto_Pagado"), "Pagado (S/)", xlSum)
    f2.NumberFormat = "#,##0"
    f3 = pt2.AddDataField(pt2.PivotFields("Dias_Habiles"), "Días háb. promedio", xlAverage)
    f3.NumberFormat = "0.0"

    pt3 = cache.CreatePivotTable(d.Range("A24"), "ptAnalistaSLA")
    pt3.PivotFields("Analista").Orientation = xlRowField
    pt3.PivotFields("Estado_SLA").Orientation = xlColumnField
    f4 = pt3.AddDataField(pt3.PivotFields("ID_Siniestro"), "% del analista", xlCount)
    f4.Calculation = 6  # xlPercentOfRow
    f4.NumberFormat = "0.0%"

    pt4 = cache.CreatePivotTable(d.Range("J4"), "ptTendencia")
    pt4.PivotFields("Mes_Reporte").Orientation = xlRowField
    pt4.AddDataField(pt4.PivotFields("ID_Siniestro"), "Siniestros por mes", xlCount)
    pt4.PivotFields("Mes_Reporte").NumberFormat = "mmm-yyyy"

    # ---------------------------------------------------------- Alertas (dinámica filtrada)
    a = ws["Alertas_SLA"]
    a.Range("A1").Value = "Siniestros abiertos fuera de SLA (Datos > Actualizar todo)"
    a.Range("A1").Font.Size = 14
    a.Range("A1").Font.Bold = True
    a.Range("A2").Formula = '="Total: "&COUNTIFS(tSiniestros[Abierto],"Sí",tSiniestros[Estado_SLA],"Fuera de SLA")'
    pt5 = cache.CreatePivotTable(a.Range("A6"), "ptAlertasSLA")
    pt5.RowAxisLayout(1)  # xlTabularRow
    for campo in ("Abierto", "Estado_SLA"):
        pt5.PivotFields(campo).Orientation = xlPageField
    for pos, campo in enumerate(("ID_Siniestro", "Ramo", "Analista", "Riesgo"), start=1):
        pf = pt5.PivotFields(campo)
        pf.Orientation = xlRowField
        pf.Position = pos
        pf.Subtotals = (False,) * 12
    g1 = pt5.AddDataField(pt5.PivotFields("Dias_Habiles"), "Días háb. abiertos", xlSum)
    g1.NumberFormat = "0"
    pt5.AddDataField(pt5.PivotFields("SLA_Dias"), "SLA (días)", xlSum)
    g3 = pt5.AddDataField(pt5.PivotFields("Monto_Reclamado"), "Reclamado (S/)", xlSum)
    g3.NumberFormat = "#,##0.00"
    pt5.PivotFields("Abierto").CurrentPage = "Sí"
    pt5.PivotFields("Estado_SLA").CurrentPage = "Fuera de SLA"
    pt5.PivotFields("ID_Siniestro").AutoSort(2, "Días háb. abiertos")  # descendente
    pt5.TableStyle2 = "PivotStyleMedium3"
    a.Columns("A:G").AutoFit()

    for pt in (pt1, pt2, pt3, pt4):
        pt.TableStyle2 = "PivotStyleMedium2"
    # gráfico dinámico de tendencia
    sh = d.Shapes.AddChart2(-1, xlLineMarkers, d.Range("M4").Left, d.Range("M4").Top, 520, 260)
    sh.Chart.SetSourceData(pt4.TableRange1)
    sh.Chart.HasTitle = True
    sh.Chart.ChartTitle.Text = "Siniestros reportados por mes"
    # segmentación por Ramo conectada a todas las dinámicas
    try:
        sc = wb.SlicerCaches.Add2(pt1, "Ramo", "Segmentacion_Ramo")
        sc.Slicers.Add(d, pythoncom.Missing, "slRamo", "Ramo", d.Range("M22").Top, d.Range("M22").Left, 160, 170)
        for pt in (pt2, pt3, pt4):
            sc.PivotTables.AddPivotTable(pt)
    except Exception as e:  # la segmentación es opcional
        print("Aviso: no se pudo crear la segmentación:", e)

    # ---------------------------------------------------------- cierre
    ws["Resumen"].Activate()
    excel.ScreenUpdating = True
    excel.CalculateFull()
    if SALIDA.exists():
        SALIDA.unlink()
    wb.SaveAs(str(SALIDA), 51)  # xlOpenXMLWorkbook

    # verificación rápida
    print("Guardado:", SALIDA)
    for i in range(5, 14):
        print(f"  {r.Cells(i, 1).Value:<42} {r.Cells(i, 2).Text}")
    print("  Alertas:", a.Range("A2").Value)
    errores = 0
    for col in ("Analista", "SLA_Dias", "Dias_Habiles", "Estado_SLA", "Riesgo", "Requiere_Aprobacion"):
        vals = lo.ListColumns(col).DataBodyRange.Value
        errores += sum(1 for (v,) in vals if isinstance(v, int) and v < 0)
    print("  Celdas con error en columnas calculadas:", errores)
finally:
    wb.Close(False)
    excel.Quit()
