// =====================================================================
// Power Query (M): consultas del modelo MonitorSiniestros
// Fuente única: las tablas del libro 02_Excel/Monitor_Siniestros.xlsx
// Cambia RutaExcel si mueves la carpeta (o si el libro vive en OneDrive/SharePoint).
// =====================================================================

// ---- Parámetro: RutaExcel (tipo Texto, obligatorio)
"C:\CHAMBA\Proyectos\monitor-siniestros\02_Excel\Monitor_Siniestros.xlsx" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]

// ---- fSiniestros
let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Tabla = Origen{[Item = "tSiniestros", Kind = "Table"]}[Data],
    // solo columnas de origen: las derivadas se recalculan en DAX
    Columnas = Table.SelectColumns(Tabla, {
        "ID_Siniestro", "ID_Poliza", "Ramo", "Fecha_Ocurrencia", "Fecha_Reporte", "Fecha_Cierre",
        "Estado", "Canal_Reporte", "Region", "ID_Analista", "Monto_Reclamado", "Monto_Pagado"}),
    Tipos = Table.TransformColumnTypes(Columnas, {
        {"ID_Siniestro", type text}, {"ID_Poliza", type text}, {"Ramo", type text},
        {"Fecha_Ocurrencia", type date}, {"Fecha_Reporte", type date}, {"Fecha_Cierre", type date},
        {"Estado", type text}, {"Canal_Reporte", type text}, {"Region", type text},
        {"ID_Analista", type text}, {"Monto_Reclamado", Currency.Type}, {"Monto_Pagado", Currency.Type}}),
    SinFilasVacias = Table.SelectRows(Tipos, each [ID_Siniestro] <> null and [ID_Siniestro] <> "")
in
    SinFilasVacias

// ---- fPrimas
let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Tabla = Origen{[Item = "tPrimas", Kind = "Table"]}[Data],
    Tipos = Table.TransformColumnTypes(Tabla, {
        {"Mes", type date}, {"Ramo", type text}, {"Prima_Devengada", Currency.Type}})
in
    Tipos

// ---- dRamo
let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Tabla = Origen{[Item = "tParametrosSLA", Kind = "Table"]}[Data],
    Tipos = Table.TransformColumnTypes(Tabla, {
        {"Ramo", type text}, {"SLA_Dias_Habiles", Int64.Type}, {"Siniestralidad_Meta", Percentage.Type}})
in
    Tipos

// ---- dAnalista
let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Tabla = Origen{[Item = "tAnalistas", Kind = "Table"]}[Data],
    Tipos = Table.TransformColumnTypes(Tabla, {
        {"ID_Analista", type text}, {"Nombre", type text}, {"Ramo_Especialidad", type text},
        {"Email", type text}, {"Activo", type text}})
in
    Tipos

// ---- dFeriados
let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Tabla = Origen{[Item = "tFeriados", Kind = "Table"]}[Data],
    Tipos = Table.TransformColumnTypes(Tabla, {{"Fecha", type date}})
in
    Tipos

// ---- Parametros (nombres definidos del libro: FechaCorte, UmbralAprobacion, UmbralAlto, UmbralMedio)
let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Valor = (nombre as text) => Origen{[Item = nombre, Kind = "DefinedName"]}[Data]{0}[Column1],
    Resultado = #table(
        type table [FechaCorte = date, UmbralAprobacion = number, UmbralAlto = number, UmbralMedio = number],
        {{ Date.From(Valor("FechaCorte")), Valor("UmbralAprobacion"), Valor("UmbralAlto"), Valor("UmbralMedio") }})
in
    Resultado
