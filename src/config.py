"""Supuestos del caso. Todo el proyecto lee de aquí, para que cambiar un supuesto sea cambiar una línea.

Los importes anuales están en miles de USD. Todos los supuestos son ilustrativos."""
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA_RAW = ROOT / "data" / "raw"
DATA_OUT = ROOT / "data" / "processed"
DB_PATH = ROOT / "data" / "fpa.db"
CHARTS = ROOT / "outputs" / "charts"
EXCEL = ROOT / "excel" / "modelo_financiero_fpa.xlsx"

SEED = 11
CLOSE_MONTH = 9                     # último mes con cifras reales: forecast 9+3
MONTHS = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic"]

# --- Presupuesto 2026 -------------------------------------------------------------------------------------
COUNTRIES = {"Perú": "PEN", "Chile": "CLP", "Panamá": "USD"}
LINES = ["Granel", "Tabletas", "Bombones"]
FX_BUDGET = {"Perú": 3.75, "Chile": 940.0, "Panamá": 1.0}          # moneda local por USD
FX_ACTUAL = {"Perú":   [3.73, 3.71, 3.70, 3.68, 3.66, 3.65, 3.62, 3.60, 3.58],
             "Chile":  [948, 955, 951, 962, 968, 975, 972, 981, 986],
             "Panamá": [1.0] * 9}

# (país, línea): kg al año, precio en moneda local por kg
SALES_BUDGET = {
    ("Perú", "Granel"): (900_000, 30.0), ("Perú", "Tabletas"): (160_000, 75.0), ("Perú", "Bombones"): (14_000, 170.0),
    ("Chile", "Granel"): (330_000, 8_100), ("Chile", "Tabletas"): (110_000, 21_600), ("Chile", "Bombones"): (10_000, 49_000),
    ("Panamá", "Granel"): (120_000, 9.0), ("Panamá", "Tabletas"): (60_000, 25.0), ("Panamá", "Bombones"): (8_000, 55.0),
}
UNIT_COST_PEN = {"Granel": 21.0, "Tabletas": 39.5, "Bombones": 90.0}       # toda la producción está en Perú
TRANSFER_USD = {"Granel": 6.4, "Tabletas": 13.0, "Bombones": 30.0}         # precio intercompañía por kg
SEASONALITY = {"Granel":   [.075, .075, .08, .08, .08, .08, .085, .09, .095, .095, .09, .075],
               "Tabletas": [.075, .085, .08, .075, .08, .075, .08, .08, .08, .09, .095, .105],
               "Bombones": [.04, .10, .05, .06, .13, .06, .07, .05, .06, .08, .12, .18]}

# Gastos del año en moneda local
OPEX_BUDGET = {
    "Perú":   {"Personal": 4_900_000, "Marketing": 1_500_000, "Logística": 1_900_000, "Administración y TI": 1_700_000},
    "Chile":  {"Personal": 520_000_000, "Marketing": 310_000_000, "Logística": 290_000_000, "Administración y TI": 170_000_000},
    "Panamá": {"Personal": 330_000, "Marketing": 170_000, "Logística": 190_000, "Administración y TI": 110_000},
}
# Desviaciones promedio con las que se simula lo real frente al presupuesto
DEV_VOLUME = {("Perú", "Granel"): .02, ("Perú", "Tabletas"): .04, ("Perú", "Bombones"): -.03,
              ("Chile", "Granel"): -.05, ("Chile", "Tabletas"): -.09, ("Chile", "Bombones"): -.06,
              ("Panamá", "Granel"): .06, ("Panamá", "Tabletas"): .11, ("Panamá", "Bombones"): .08}
DEV_PRICE = {"Granel": .015, "Tabletas": .025, "Bombones": 0.0}
DEV_COST = {"Granel": .055, "Tabletas": .03, "Bombones": .02}
DEV_OPEX = {("Perú", "Personal"): -.04, ("Perú", "Logística"): .07, ("Chile", "Marketing"): .16,
            ("Chile", "Logística"): .05, ("Panamá", "Logística"): .10, ("Perú", "Administración y TI"): .03}

# --- Modelo anual (miles de USD) --------------------------------------------------------------------------
YEARS = [2024, 2025, 2026, 2027, 2028, 2029, 2030, 2031]
PROJ = YEARS[3:]
HIST_PL = {  # ventas, costo, gastos operativos, depreciación
    2024: (16_900, 10_190, 4_390, 610), 2025: (18_450, 10_980, 4_700, 650)}
HIST = {"caja_2023": 1_200, "ppe_2023": 5_450, "deuda_2023": 5_200, "capital": 3_000,
        "capex": {2024: 700, 2025: 750}, "amort": {2024: 600, 2025: 600}, "dividendos": {2024: 300, 2025: 358}}

SCENARIOS = ["Base", "Optimista", "Adverso"]
DRIVERS = {  # 2027 a 2031
    "vol":   ("Crecimiento de volumen", {"Base": [.04, .04, .06, .05, .04], "Optimista": [.06, .07, .08, .06, .05],
                                         "Adverso": [.01, .01, .02, .02, .02]}),
    "precio": ("Variación de precio", {"Base": [.03, .03, .025, .025, .025], "Optimista": [.035, .035, .03, .025, .025],
                                       "Adverso": [.02, .02, .02, .02, .02]}),
    "costo": ("Variación del costo unitario", {"Base": [.025, .025, .025, .025, .025],
                                               "Optimista": [.015, .02, .025, .025, .025],
                                               "Adverso": [.045, .035, .025, .02, .02]}),
    "gasto": ("Inflación de gastos operativos", {"Base": [.03] * 5, "Optimista": [.03] * 5, "Adverso": [.035, .035, .03, .03, .03]}),
}
# Supuestos comunes a los escenarios, 2026 a 2031
COMMON = {
    "dso":    ("Días de cobro", "días", [53, 52, 51, 50, 50, 50]),
    "dio":    ("Días de inventario", "días", [80, 78, 76, 75, 75, 75]),
    "dpo":    ("Días de pago", "días", [46, 46, 46, 46, 46, 46]),
    "capex_m": ("Capex de mantenimiento", "miles USD", [800, 800, 825, 850, 875, 900]),
    "capex_e": ("Capex de expansión (línea de tabletas)", "miles USD", [0, 600, 1_800, 0, 0, 0]),
    "amort":  ("Amortización del préstamo", "miles USD", [600, 600, 700, 700, 700, 700]),
    "payout": ("Dividendos (% de la utilidad del año anterior)", "%", [.40, .40, .40, .40, .40, .40]),
}
PARAMS = {
    "var_gasto": ("Parte de los gastos que varía con el volumen", .40),
    "impuesto":  ("Tasa de impuesto a la renta del grupo", .295),
    "i_prestamo": ("Tasa del préstamo", .085),
    "i_linea":   ("Tasa de la línea revolvente", .095),
    "caja_min":  ("Caja mínima (miles USD)", 1_000),
    "vida_exist": ("Vida remanente de los activos existentes (años)", 8),
    "vida_nueva": ("Vida útil del capex nuevo (años)", 10),
}
DCF = {
    "rf": ("Tasa libre de riesgo", .0425), "beta": ("Beta desapalancada", .75), "erp": ("Prima de riesgo de mercado", .05),
    "pais": ("Prima por riesgo país", .018), "tamano": ("Prima por tamaño", .025), "kd": ("Costo de la deuda antes de impuestos", .085),
    "wd": ("Deuda / (deuda + patrimonio) objetivo", .25), "g": ("Crecimiento a perpetuidad", .025),
    "ronic": ("Retorno sobre la nueva inversión a perpetuidad", .14),
}
