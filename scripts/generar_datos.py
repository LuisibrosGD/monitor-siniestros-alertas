"""
Genera el dataset simulado del Monitor de Siniestros.

Salida (carpeta 01_Datos/):
  polizas.csv, primas_devengadas.csv, siniestros.csv, analistas.csv,
  feriados.csv, parametros_sla.csv

Todos los datos son FICTICIOS. Uso: python scripts/generar_datos.py
"""
from pathlib import Path

import numpy as np
import pandas as pd

SEED = 42
FECHA_INICIO = pd.Timestamp("2025-01-01")
FECHA_CORTE = pd.Timestamp("2026-12-15")  # "hoy" del dataset
N_POLIZAS = 6000
N_SINIESTROS = 3600

OUT = Path(__file__).resolve().parents[1] / "01_Datos"
OUT.mkdir(exist_ok=True)
rng = np.random.default_rng(SEED)

# ---------------------------------------------------------------- catálogos
RAMOS = {
    #            peso póliza, prima media, sigma, SLA días háb., siniestralidad objetivo, peso siniestro
    "Vehicular": (0.35, 2600, 0.35, 10, 0.62, 0.42),
    "Salud":     (0.25, 3200, 0.30, 7, 0.70, 0.33),
    "Hogar":     (0.20, 650, 0.40, 12, 0.35, 0.15),
    "Vida":      (0.20, 1300, 0.35, 15, 0.45, 0.10),
}
CANAL_VENTA = {"Broker": 0.40, "Bancaseguros": 0.25, "Agencia": 0.20, "Web": 0.15}
CANAL_REPORTE = {"Call Center": 0.30, "App": 0.25, "Web": 0.20, "Broker": 0.15, "Agencia": 0.10}
REGIONES = {"Lima": 0.58, "Arequipa": 0.10, "La Libertad": 0.08, "Piura": 0.07,
            "Lambayeque": 0.06, "Cusco": 0.06, "Junín": 0.05}

ANALISTAS = [
    # id, nombre, ramo, factor de velocidad (>1 = más lento)
    ("AN01", "Lucía Paredes", "Vehicular", 0.85),
    ("AN02", "Diego Huamán", "Vehicular", 1.00),
    ("AN03", "Valeria Quispe", "Vehicular", 1.35),
    ("AN04", "Jorge Salazar", "Vehicular", 0.95),
    ("AN05", "Camila Rojas", "Salud", 0.90),
    ("AN06", "Renato Flores", "Salud", 1.25),
    ("AN07", "Andrea Mendoza", "Salud", 1.00),
    ("AN08", "Martín Chávez", "Hogar", 1.10),
    ("AN09", "Sofía Vargas", "Vida", 0.95),
    ("AN10", "Gabriel Torres", "Vida", 1.15),
]

FERIADOS = [
    # 2025
    "2025-01-01", "2025-04-17", "2025-04-18", "2025-05-01", "2025-06-07", "2025-06-29",
    "2025-07-23", "2025-07-28", "2025-07-29", "2025-08-06", "2025-08-30", "2025-10-08",
    "2025-11-01", "2025-12-08", "2025-12-09", "2025-12-25",
    # 2026
    "2026-01-01", "2026-04-02", "2026-04-03", "2026-05-01", "2026-06-07", "2026-06-29",
    "2026-07-23", "2026-07-28", "2026-07-29", "2026-08-06", "2026-08-30", "2026-10-08",
    "2026-11-01", "2026-12-08", "2026-12-09", "2026-12-25",
]
FERIADOS_NP = np.array(FERIADOS, dtype="datetime64[D]")


def pick(d: dict, n: int) -> np.ndarray:
    keys = list(d.keys())
    p = np.array([d[k] if not isinstance(d[k], tuple) else d[k][0] for k in keys], dtype=float)
    return rng.choice(keys, size=n, p=p / p.sum())


# ---------------------------------------------------------------- pólizas
pol = pd.DataFrame({
    "ID_Poliza": [f"POL-{i:06d}" for i in range(1, N_POLIZAS + 1)],
    "Ramo": pick(RAMOS, N_POLIZAS),
    "Canal_Venta": pick(CANAL_VENTA, N_POLIZAS),
    "Region": pick(REGIONES, N_POLIZAS),
})
dias_rango = (pd.Timestamp("2026-11-30") - pd.Timestamp("2024-01-01")).days
pol["Fecha_Inicio"] = pd.Timestamp("2024-01-01") + pd.to_timedelta(rng.integers(0, dias_rango, N_POLIZAS), "D")
pol["Fecha_Fin"] = pol["Fecha_Inicio"] + pd.DateOffset(years=1) - pd.Timedelta(days=1)
media = pol["Ramo"].map({k: v[1] for k, v in RAMOS.items()})
sigma = pol["Ramo"].map({k: v[2] for k, v in RAMOS.items()})
pol["Prima_Anual"] = (media * np.exp(rng.normal(0, sigma) - sigma**2 / 2)).round(2)
pol["Suma_Asegurada"] = (pol["Prima_Anual"] * pol["Ramo"].map(
    {"Vehicular": 22, "Salud": 60, "Hogar": 250, "Vida": 120}) * rng.uniform(0.8, 1.2, N_POLIZAS)).round(-2)

# ---------------------------------------------------------------- primas devengadas (mensual)
meses = pd.date_range(FECHA_INICIO, "2026-12-01", freq="MS")
filas = []
for m in meses:
    fin_mes = m + pd.offsets.MonthEnd(0)
    activas = pol[(pol["Fecha_Inicio"] <= fin_mes) & (pol["Fecha_Fin"] >= m)]
    agg = activas.groupby("Ramo")["Prima_Anual"].sum() / 12
    if m == pd.Timestamp("2026-12-01"):  # mes en curso: devengado hasta la fecha de corte
        agg = agg * FECHA_CORTE.day / fin_mes.day
    for ramo, v in agg.items():
        filas.append({"Mes": m, "Ramo": ramo, "Prima_Devengada": round(v, 2)})
primas = pd.DataFrame(filas)

# ---------------------------------------------------------------- siniestros
dias_tot = (FECHA_CORTE - FECHA_INICIO).days + 1
# tendencia creciente + estacionalidad por ramo
dias = np.arange(dias_tot)
fechas_base = FECHA_INICIO + pd.to_timedelta(dias, "D")
peso_dia = 1 + 0.25 * dias / dias_tot

ramos_s = pick({k: v[5] for k, v in RAMOS.items()}, N_SINIESTROS)
fecha_ocu = []
for r in ramos_s:
    w = peso_dia.copy()
    mes = fechas_base.month.values
    if r == "Salud":
        w = w * np.where(np.isin(mes, [6, 7, 8]), 1.45, 1.0)  # invierno
    if r == "Vehicular":
        w = w * np.where(np.isin(mes, [12, 1, 2]), 1.30, 1.0)  # fiestas / verano
    fecha_ocu.append(fechas_base[rng.choice(dias_tot, p=w / w.sum())])
sin = pd.DataFrame({"Ramo": ramos_s, "Fecha_Ocurrencia": pd.to_datetime(fecha_ocu)})
sin["Fecha_Reporte"] = sin["Fecha_Ocurrencia"] + pd.to_timedelta(rng.geometric(0.45, N_SINIESTROS) - 1, "D")
sin.loc[sin["Fecha_Reporte"] > FECHA_CORTE, "Fecha_Reporte"] = FECHA_CORTE
sin = sin.sort_values("Fecha_Reporte").reset_index(drop=True)
sin.insert(0, "ID_Siniestro", [f"SIN-{i:06d}" for i in range(1, N_SINIESTROS + 1)])

# póliza vigente del mismo ramo en la fecha de ocurrencia
pol_por_ramo = {r: g for r, g in pol.groupby("Ramo")}
ids_pol, regiones = [], []
for r, f in zip(sin["Ramo"], sin["Fecha_Ocurrencia"]):
    g = pol_por_ramo[r]
    vig = g[(g["Fecha_Inicio"] <= f) & (g["Fecha_Fin"] >= f)]
    row = vig.iloc[rng.integers(len(vig))] if len(vig) else g.iloc[rng.integers(len(g))]
    ids_pol.append(row["ID_Poliza"])
    regiones.append(row["Region"])
sin["ID_Poliza"] = ids_pol
sin["Region"] = regiones
sin["Canal_Reporte"] = pick(CANAL_REPORTE, N_SINIESTROS)

# asignación por turno rotativo dentro de cada ramo (como lo haría el flujo de Power Automate)
an_df = pd.DataFrame(ANALISTAS, columns=["ID_Analista", "Nombre", "Ramo_Especialidad", "_vel"])
sin["ID_Analista"] = ""
for r, idx in sin.groupby("Ramo").groups.items():
    equipo = an_df.loc[an_df["Ramo_Especialidad"] == r, "ID_Analista"].tolist()
    sin.loc[idx, "ID_Analista"] = [equipo[i % len(equipo)] for i in range(len(idx))]

# montos reclamados (lognormal por ramo, con cola pesada)
base_monto = {"Vehicular": 6500, "Salud": 4200, "Hogar": 3800, "Vida": 30000}
sig_monto = {"Vehicular": 0.9, "Salud": 1.0, "Hogar": 1.0, "Vida": 0.6}
sin["Monto_Reclamado"] = [
    base_monto[r] * np.exp(rng.normal(0, sig_monto[r]) - sig_monto[r] ** 2 / 2) for r in sin["Ramo"]
]

# tiempo de resolución en días hábiles
sla = {k: v[3] for k, v in RAMOS.items()}
vel = dict(zip(an_df["ID_Analista"], an_df["_vel"]))
dur = np.array([
    max(1, round(rng.gamma(2.2, sla[r] * 0.36) * vel[a] * (1.25 if m > 30000 else 1.0)))
    for r, a, m in zip(sin["Ramo"], sin["ID_Analista"], sin["Monto_Reclamado"])
])
# carga extra reciente en un analista (genera backlog para las alertas)
recientes = (sin["Fecha_Reporte"] >= "2026-10-15") & (sin["ID_Analista"] == "AN03")
dur[recientes.values] = (dur[recientes.values] * 1.8).round().astype(int)

rep_np = sin["Fecha_Reporte"].values.astype("datetime64[D]")
cierre = np.busday_offset(rep_np, dur, roll="forward", holidays=FERIADOS_NP)
cerrado = cierre <= np.datetime64(FECHA_CORTE.date())
sin["Fecha_Cierre"] = pd.to_datetime(np.where(cerrado, cierre, np.datetime64("NaT")))

# estados
estado = np.empty(N_SINIESTROS, dtype=object)
u = rng.random(N_SINIESTROS)
estado[cerrado] = np.where(u[cerrado] < 0.84, "Pagado", "Rechazado")
abiertos = ~cerrado
dias_abierto = np.busday_count(rep_np, np.datetime64(FECHA_CORTE.date()), holidays=FERIADOS_NP)
estado[abiertos] = np.select(
    [dias_abierto[abiertos] <= 2, u[abiertos] < 0.25],
    ["Reportado", "Observado"],
    default="En evaluación",
)
sin["Estado"] = estado

# monto pagado (deducible / coaseguro)
ratio_pago = {"Vehicular": (0.70, 0.95), "Salud": (0.75, 0.95), "Hogar": (0.60, 0.90), "Vida": (1.0, 1.0)}
sin["Monto_Pagado"] = [
    m * rng.uniform(*ratio_pago[r]) if e == "Pagado" else 0.0
    for r, m, e in zip(sin["Ramo"], sin["Monto_Reclamado"], sin["Estado"])
]

# calibrar montos para que la siniestralidad por ramo quede cerca del objetivo
prima_ramo = primas.groupby("Ramo")["Prima_Devengada"].sum()
for r, v in RAMOS.items():
    msk = sin["Ramo"] == r
    pagado = sin.loc[msk, "Monto_Pagado"].sum()
    k = v[4] * prima_ramo[r] / pagado
    sin.loc[msk, ["Monto_Reclamado", "Monto_Pagado"]] *= k
sin["Monto_Reclamado"] = sin["Monto_Reclamado"].round(2)
sin["Monto_Pagado"] = sin["Monto_Pagado"].round(2)

sin = sin[["ID_Siniestro", "ID_Poliza", "Ramo", "Fecha_Ocurrencia", "Fecha_Reporte", "Fecha_Cierre",
           "Estado", "Canal_Reporte", "Region", "ID_Analista", "Monto_Reclamado", "Monto_Pagado"]]

# ---------------------------------------------------------------- otras tablas
analistas = an_df.drop(columns="_vel")
analistas["Email"] = analistas["Nombre"].str.lower().str.replace(" ", ".", regex=False) \
    .str.normalize("NFKD").str.encode("ascii", "ignore").str.decode("ascii") + "@ejemplo.com"
analistas["Activo"] = "Sí"
feriados = pd.DataFrame({"Fecha": pd.to_datetime(FERIADOS)})
params = pd.DataFrame({"Ramo": list(RAMOS), "SLA_Dias_Habiles": [v[3] for v in RAMOS.values()],
                       # metas del negocio (distintas del resultado simulado, para que el semáforo discrimine)
                       "Siniestralidad_Meta": [{"Vehicular": 0.60, "Salud": 0.72, "Hogar": 0.40, "Vida": 0.42}[r]
                                               for r in RAMOS]})

# ---------------------------------------------------------------- export
fmt = "%Y-%m-%d"
pol.to_csv(OUT / "polizas.csv", index=False, date_format=fmt, encoding="utf-8-sig")
primas.to_csv(OUT / "primas_devengadas.csv", index=False, date_format=fmt, encoding="utf-8-sig")
sin.to_csv(OUT / "siniestros.csv", index=False, date_format=fmt, encoding="utf-8-sig")
analistas.to_csv(OUT / "analistas.csv", index=False, encoding="utf-8-sig")
feriados.to_csv(OUT / "feriados.csv", index=False, date_format=fmt, encoding="utf-8-sig")
params.to_csv(OUT / "parametros_sla.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------- resumen de control
print(f"Pólizas: {len(pol):,}  Siniestros: {len(sin):,}")
print(sin["Estado"].value_counts().to_string())
pag = sin.groupby("Ramo")["Monto_Pagado"].sum()
print("\nSiniestralidad por ramo:")
print((pag / prima_ramo).round(3).to_string())
print(f"\nSiniestralidad total: {pag.sum() / prima_ramo.sum():.1%}")
print(f"Monto reclamado p50/p90/max: {sin['Monto_Reclamado'].quantile([.5, .9]).round(0).tolist()} "
      f"{sin['Monto_Reclamado'].max():,.0f}")
