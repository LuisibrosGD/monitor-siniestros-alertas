"""
Escribe el modelo semántico MonitorSiniestros en TMDL (03_PowerBI/MonitorSiniestros.SemanticModel/definition).

Alternativa al MCP de modelado: genera tablas (Power Query sobre el Excel), tabla calendario,
columnas calculadas, medidas y relaciones. Ejecutar con Power BI Desktop CERRADO.
Uso: python scripts/generar_modelo_tmdl.py
"""
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DEF = ROOT / "03_PowerBI" / "MonitorSiniestros.SemanticModel" / "definition"
RUTA_EXCEL = str(ROOT / "02_Excel" / "Monitor_Siniestros.xlsx")
T = "\t"


def q(name: str) -> str:
    """Nombre TMDL: comillas simples si no es identificador simple."""
    return name if name.replace("_", "").isalnum() and name.isascii() and not name[0].isdigit() else f"'{name}'"


def block(expr: str, indent: int) -> str:
    """Expresión multilínea con la sangría pedida."""
    lines = [l.rstrip() for l in expr.strip("\n").splitlines()]
    return "\n".join((T * indent + l) if l.strip() else "" for l in lines)


def col(name, dtype, source=None, fmt=None, summarize="none", hidden=False, sort_by=None,
        key=False, inferred=False, expr=None, category=None):
    head = f"{T}column {q(name)}"
    if expr is not None:
        if "\n" in expr.strip():
            head += " =\n" + block(expr, 3)
        else:
            head += f" = {expr.strip()}"
    out = [head, f"{T*2}dataType: {dtype}"]
    if key:
        out.append(f"{T*2}isKey")
    if fmt:
        out.append(f"{T*2}formatString: {fmt}")
    if hidden:
        out.append(f"{T*2}isHidden")
    if category:
        out.append(f"{T*2}dataCategory: {category}")
    out.append(f"{T*2}lineageTag: {uuid.uuid4()}")
    out.append(f"{T*2}summarizeBy: {summarize}")
    if inferred:
        out.append(f"{T*2}isNameInferred")
    if source:
        out.append(f"{T*2}sourceColumn: {source}")
    if sort_by:
        out.append(f"{T*2}sortByColumn: {q(sort_by)}")
    out.append("")
    out.append(f"{T*2}annotation SummarizationSetBy = Automatic")
    if dtype == "dateTime" and fmt == FMT_FECHA:
        out += ["", f"{T*2}annotation UnderlyingDateTimeDataType = Date"]
    return "\n".join(out) + "\n"


def measure(name, expr, fmt=None, folder=None):
    head = f"{T}measure {q(name)}"
    if "\n" in expr.strip():
        head += " =\n" + block(expr, 3)
    else:
        head += f" = {expr.strip()}"
    out = [head]
    if fmt:
        out.append(f"{T*2}formatString: {fmt}")
    if folder:
        out.append(f"{T*2}displayFolder: {folder}")
    out.append(f"{T*2}lineageTag: {uuid.uuid4()}")
    return "\n".join(out) + "\n"


def m_partition(table, m_expr):
    return (f"{T}partition {q(table)} = m\n{T*2}mode: import\n{T*2}source =\n"
            + block(m_expr, 4) + "\n")


def table(name, body_parts, partition, hidden=False, extra=None):
    lines = [f"table {q(name)}"]
    if hidden:
        lines.append(f"{T}isHidden")
    if extra:
        lines += [f"{T}{e}" for e in extra]
    lines.append(f"{T}lineageTag: {uuid.uuid4()}")
    txt = "\n".join(lines) + "\n\n" + "\n".join(body_parts) + "\n" + partition
    txt += f"\n{T}annotation PBI_ResultType = Table\n"
    return txt


FMT_FECHA = "Short Date"
FMT_MONTO = "#,0.00"
FMT_PCT = "0.0%;-0.0%;0.0%"
FMT_ENT = "#,0"

tablas = {}

# ---------------------------------------------------------------- fSiniestros
sin_cols = [
    col("ID_Siniestro", "string", "ID_Siniestro"),
    col("ID_Poliza", "string", "ID_Poliza"),
    col("Ramo", "string", "Ramo", hidden=True),
    col("Fecha_Ocurrencia", "dateTime", "Fecha_Ocurrencia", FMT_FECHA),
    col("Fecha_Reporte", "dateTime", "Fecha_Reporte", FMT_FECHA),
    col("Fecha_Cierre", "dateTime", "Fecha_Cierre", FMT_FECHA),
    col("Estado", "string", "Estado"),
    col("Canal_Reporte", "string", "Canal_Reporte"),
    col("Region", "string", "Region"),
    col("ID_Analista", "string", "ID_Analista", hidden=True),
    col("Monto_Reclamado", "double", "Monto_Reclamado", FMT_MONTO, summarize="sum"),
    col("Monto_Pagado", "double", "Monto_Pagado", FMT_MONTO, summarize="sum"),
    col("Abierto", "boolean", expr="ISBLANK ( fSiniestros[Fecha_Cierre] )"),
    col("Dias_Habiles", "int64", fmt="0", expr="""
VAR _corte = MAX ( Parametros[FechaCorte] )
VAR _fin = COALESCE ( fSiniestros[Fecha_Cierre], _corte )
RETURN
    NETWORKDAYS ( fSiniestros[Fecha_Reporte], _fin, 1, dFeriados ) - 1
"""),
    col("SLA_Dias", "int64", fmt="0", expr="RELATED ( dRamo[SLA_Dias_Habiles] )"),
    col("Estado_SLA", "string", expr="""
IF ( fSiniestros[Dias_Habiles] <= fSiniestros[SLA_Dias], "Dentro de SLA", "Fuera de SLA" )
"""),
    col("Riesgo", "string", expr="""
VAR _m = fSiniestros[Monto_Reclamado]
RETURN
    SWITCH (
        TRUE (),
        _m >= MAX ( Parametros[UmbralAlto] ), "Alto",
        _m >= MAX ( Parametros[UmbralMedio] ), "Medio",
        "Bajo"
    )
"""),
    col("Requiere_Aprobacion", "boolean",
        expr="fSiniestros[Monto_Reclamado] > MAX ( Parametros[UmbralAprobacion] )"),
]
sin_m = """let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Tabla = Origen{[Item = "tSiniestros", Kind = "Table"]}[Data],
    Columnas = Table.SelectColumns(Tabla, {"ID_Siniestro", "ID_Poliza", "Ramo", "Fecha_Ocurrencia", "Fecha_Reporte", "Fecha_Cierre", "Estado", "Canal_Reporte", "Region", "ID_Analista", "Monto_Reclamado", "Monto_Pagado"}),
    Tipos = Table.TransformColumnTypes(Columnas, {{"ID_Siniestro", type text}, {"ID_Poliza", type text}, {"Ramo", type text}, {"Fecha_Ocurrencia", type date}, {"Fecha_Reporte", type date}, {"Fecha_Cierre", type date}, {"Estado", type text}, {"Canal_Reporte", type text}, {"Region", type text}, {"ID_Analista", type text}, {"Monto_Reclamado", type number}, {"Monto_Pagado", type number}}),
    SinVacias = Table.SelectRows(Tipos, each [ID_Siniestro] <> null and [ID_Siniestro] <> "")
in
    SinVacias"""
tablas["fSiniestros"] = table("fSiniestros", sin_cols, m_partition("fSiniestros", sin_m))

# ---------------------------------------------------------------- fPrimas
tablas["fPrimas"] = table("fPrimas", [
    col("Mes", "dateTime", "Mes", "mmm yyyy"),
    col("Ramo", "string", "Ramo", hidden=True),
    col("Prima_Devengada", "double", "Prima_Devengada", FMT_MONTO, summarize="sum"),
], m_partition("fPrimas", """let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Tabla = Origen{[Item = "tPrimas", Kind = "Table"]}[Data],
    Tipos = Table.TransformColumnTypes(Tabla, {{"Mes", type date}, {"Ramo", type text}, {"Prima_Devengada", type number}})
in
    Tipos"""))

# ---------------------------------------------------------------- dRamo
tablas["dRamo"] = table("dRamo", [
    col("Ramo", "string", "Ramo"),
    col("SLA_Dias_Habiles", "int64", "SLA_Dias_Habiles", "0"),
    col("Siniestralidad_Meta", "double", "Siniestralidad_Meta", "0%"),
], m_partition("dRamo", """let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Tabla = Origen{[Item = "tParametrosSLA", Kind = "Table"]}[Data],
    Tipos = Table.TransformColumnTypes(Tabla, {{"Ramo", type text}, {"SLA_Dias_Habiles", Int64.Type}, {"Siniestralidad_Meta", type number}})
in
    Tipos"""))

# ---------------------------------------------------------------- dAnalista
tablas["dAnalista"] = table("dAnalista", [
    col("ID_Analista", "string", "ID_Analista", hidden=True),
    col("Nombre", "string", "Nombre"),
    col("Ramo_Especialidad", "string", "Ramo_Especialidad"),
    col("Email", "string", "Email"),
    col("Activo", "string", "Activo"),
], m_partition("dAnalista", """let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Tabla = Origen{[Item = "tAnalistas", Kind = "Table"]}[Data],
    Tipos = Table.TransformColumnTypes(Tabla, {{"ID_Analista", type text}, {"Nombre", type text}, {"Ramo_Especialidad", type text}, {"Email", type text}, {"Activo", type text}})
in
    Tipos"""))

# ---------------------------------------------------------------- dFeriados
tablas["dFeriados"] = table("dFeriados", [
    col("Fecha", "dateTime", "Fecha", FMT_FECHA),
], m_partition("dFeriados", """let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Tabla = Origen{[Item = "tFeriados", Kind = "Table"]}[Data],
    Tipos = Table.TransformColumnTypes(Tabla, {{"Fecha", type date}})
in
    Tipos"""), hidden=True)

# ---------------------------------------------------------------- Parametros
tablas["Parametros"] = table("Parametros", [
    col("FechaCorte", "dateTime", "FechaCorte", FMT_FECHA),
    col("UmbralAprobacion", "double", "UmbralAprobacion", FMT_ENT),
    col("UmbralAlto", "double", "UmbralAlto", FMT_ENT),
    col("UmbralMedio", "double", "UmbralMedio", FMT_ENT),
], m_partition("Parametros", """let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Valor = (nombre as text) => Origen{[Item = nombre, Kind = "DefinedName"]}[Data]{0}[Column1],
    Resultado = #table(type table [FechaCorte = date, UmbralAprobacion = number, UmbralAlto = number, UmbralMedio = number], {{Date.From(Valor("FechaCorte")), Valor("UmbralAprobacion"), Valor("UmbralAlto"), Valor("UmbralMedio")}})
in
    Resultado"""), hidden=True)

# ---------------------------------------------------------------- dCalendario (tabla calculada)
cal_dax = """
ADDCOLUMNS (
    SELECTCOLUMNS ( CALENDAR ( DATE ( 2025, 1, 1 ), DATE ( 2026, 12, 31 ) ), "Fecha", [Date] ),
    "Anio", YEAR ( [Fecha] ),
    "MesNum", MONTH ( [Fecha] ),
    "MesInicio", DATE ( YEAR ( [Fecha] ), MONTH ( [Fecha] ), 1 ),
    "Mes", FORMAT ( [Fecha], "mmm yyyy", "es-PE" ),
    "Trimestre", "T" & QUARTER ( [Fecha] )
)
"""
tablas["dCalendario"] = table("dCalendario", [
    col("Fecha", "dateTime", "[Fecha]", FMT_FECHA, key=True, inferred=True),
    col("Anio", "int64", "[Anio]", "0", inferred=True),
    col("MesNum", "int64", "[MesNum]", "0", inferred=True, hidden=True),
    col("MesInicio", "dateTime", "[MesInicio]", "mmm yyyy", inferred=True, hidden=True),
    col("Mes", "string", "[Mes]", inferred=True, sort_by="MesInicio"),
    col("Trimestre", "string", "[Trimestre]", inferred=True),
], f"{T}partition dCalendario = calculated\n{T*2}mode: import\n{T*2}source =\n" + block(cal_dax, 4) + "\n",
    extra=["dataCategory: Time"])

# ---------------------------------------------------------------- _Medidas
M = []
add = lambda *a, **k: M.append(measure(*a, **k))
add("Siniestros", "COUNTROWS ( fSiniestros )", FMT_ENT, "Volumen")
add("Siniestros Cerrados", "CALCULATE ( [Siniestros], fSiniestros[Abierto] = FALSE () )", FMT_ENT, "Volumen")
add("Siniestros Mes Ref", """
VAR _ref = MIN ( MAX ( dCalendario[Fecha] ), EOMONTH ( MAX ( Parametros[FechaCorte] ), -1 ) )
VAR _ini = DATE ( YEAR ( _ref ), MONTH ( _ref ), 1 )
RETURN
    CALCULATE ( [Siniestros], DATESBETWEEN ( dCalendario[Fecha], _ini, _ref ) )
""", FMT_ENT, "Volumen")
add("Siniestros Mes Previo", """
VAR _ref = MIN ( MAX ( dCalendario[Fecha] ), EOMONTH ( MAX ( Parametros[FechaCorte] ), -1 ) )
VAR _ini = DATE ( YEAR ( _ref ), MONTH ( _ref ), 1 )
RETURN
    CALCULATE ( [Siniestros], DATESBETWEEN ( dCalendario[Fecha], EDATE ( _ini, -1 ), _ini - 1 ) )
""", FMT_ENT, "Volumen")
add("Siniestros MoM %", "DIVIDE ( [Siniestros Mes Ref] - [Siniestros Mes Previo], [Siniestros Mes Previo] )",
    "+0.0%;-0.0%;0.0%", "Volumen")
add("Siniestros YTD", "TOTALYTD ( [Siniestros], dCalendario[Fecha] )", FMT_ENT, "Volumen")
add("Backlog", "CALCULATE ( [Siniestros], fSiniestros[Abierto] = TRUE () )", FMT_ENT, "Servicio")
add("Abiertos Fuera SLA", """
CALCULATE (
    [Siniestros],
    fSiniestros[Abierto] = TRUE (),
    fSiniestros[Estado_SLA] = "Fuera de SLA"
)
""", FMT_ENT, "Servicio")
add("% Dentro SLA", """
DIVIDE (
    CALCULATE ( [Siniestros Cerrados], fSiniestros[Estado_SLA] = "Dentro de SLA" ),
    [Siniestros Cerrados]
)
""", FMT_PCT, "Servicio")
add("% Abiertos Fuera SLA", "DIVIDE ( [Abiertos Fuera SLA], [Backlog] )", FMT_PCT, "Servicio")
add("Tiempo Promedio Atencion", "CALCULATE ( AVERAGE ( fSiniestros[Dias_Habiles] ), fSiniestros[Abierto] = FALSE () )",
    "0.0", "Servicio")
add("Pendientes Aprobacion", """
CALCULATE (
    [Siniestros],
    fSiniestros[Abierto] = TRUE (),
    fSiniestros[Requiere_Aprobacion] = TRUE ()
)
""", FMT_ENT, "Servicio")
add("Tasa Rechazo", """
DIVIDE (
    CALCULATE ( [Siniestros], fSiniestros[Estado] = "Rechazado" ),
    [Siniestros Cerrados]
)
""", FMT_PCT, "Servicio")
add("Monto Reclamado", "SUM ( fSiniestros[Monto_Reclamado] )", FMT_ENT, "Montos")
add("Monto Pagado", "SUM ( fSiniestros[Monto_Pagado] )", FMT_ENT, "Montos")
add("Monto Pagado YTD", "TOTALYTD ( [Monto Pagado], dCalendario[Fecha] )", FMT_ENT, "Montos")
add("Prima Devengada", "SUM ( fPrimas[Prima_Devengada] )", FMT_ENT, "Montos")
add("Siniestralidad", "DIVIDE ( [Monto Pagado], [Prima Devengada] )", FMT_PCT, "Siniestralidad")
add("Siniestralidad Meta", """
DIVIDE (
    SUMX ( VALUES ( dRamo[Ramo] ), [Prima Devengada] * CALCULATE ( MAX ( dRamo[Siniestralidad_Meta] ) ) ),
    [Prima Devengada]
)
""", FMT_PCT, "Siniestralidad")
add("Brecha vs Meta", "[Siniestralidad] - [Siniestralidad Meta]", "+0.0%;-0.0%;0.0%", "Siniestralidad")
add("Ranking Analista SLA", """
IF (
    HASONEVALUE ( dAnalista[Nombre] ),
    RANKX ( ALLSELECTED ( dAnalista[Nombre] ), [% Dentro SLA], , DESC, DENSE )
)
""", "0", "Servicio")
add("Etiqueta MoM", """
VAR _v = [Siniestros MoM %]
VAR _ref = MIN ( MAX ( dCalendario[Fecha] ), EOMONTH ( MAX ( Parametros[FechaCorte] ), -1 ) )
RETURN
    IF (
        ISBLANK ( _v ),
        "Sin mes previo",
        FORMAT ( _ref, "mmm yyyy", "es-PE" ) & ": " & FORMAT ( _v, "+0.0%;-0.0%" ) & " vs mes anterior"
    )
""", None, "Etiquetas")
add("Etiqueta Brecha", """
FORMAT ( [Brecha vs Meta] * 100, "+0.0;-0.0" ) & " pp vs meta " & FORMAT ( [Siniestralidad Meta], "0%" )
""", None, "Etiquetas")

med_txt = (f"table _Medidas\n{T}lineageTag: {uuid.uuid4()}\n\n" + "\n".join(M) + "\n"
           + col("Columna", "string", "Columna", hidden=True) + "\n"
           + m_partition("_Medidas", 'let\n    Origen = #table(type table [Columna = text], {})\nin\n    Origen')
           + f"\n{T}annotation PBI_ResultType = Table\n")
tablas["_Medidas"] = med_txt

# ---------------------------------------------------------------- relaciones
rels = [
    ("fSiniestros.Fecha_Reporte", "dCalendario.Fecha", True),
    ("fSiniestros.Fecha_Cierre", "dCalendario.Fecha", False),
    ("fPrimas.Mes", "dCalendario.Fecha", True),
    ("fSiniestros.Ramo", "dRamo.Ramo", True),
    ("fPrimas.Ramo", "dRamo.Ramo", True),
    ("fSiniestros.ID_Analista", "dAnalista.ID_Analista", True),
]
rel_txt = ""
for f, t, active in rels:
    rel_txt += f"relationship {uuid.uuid4()}\n"
    if not active:
        rel_txt += f"{T}isActive: false\n"
    rel_txt += f"{T}fromColumn: {f}\n{T}toColumn: {t}\n\n"

# ---------------------------------------------------------------- escribir
(DEF / "tables").mkdir(exist_ok=True)
for name, txt in tablas.items():
    (DEF / "tables" / f"{name}.tmdl").write_text(txt, encoding="utf-8")
(DEF / "relationships.tmdl").write_text(rel_txt, encoding="utf-8")
ruta_m = RUTA_EXCEL.replace('"', '""')
(DEF / "expressions.tmdl").write_text(
    f'expression RutaExcel = "{ruta_m}" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]\n'
    f"{T}lineageTag: {uuid.uuid4()}\n\n{T}annotation PBI_ResultType = Text\n", encoding="utf-8")

model = (DEF / "model.tmdl").read_text(encoding="utf-8")
model = model.replace("annotation __PBI_TimeIntelligenceEnabled = 1", "annotation __PBI_TimeIntelligenceEnabled = 0")
orden = ["_Medidas", "fSiniestros", "fPrimas", "dCalendario", "dRamo", "dAnalista", "dFeriados", "Parametros"]
if "ref table" not in model:
    model = model.rstrip("\n") + "\n\n" + "\n".join(f"ref table {q(n)}" for n in orden) + "\n"
(DEF / "model.tmdl").write_text(model, encoding="utf-8")
print("TMDL escrito en", DEF)
for p in sorted(DEF.rglob("*.tmdl")):
    print(" ", p.relative_to(DEF))
