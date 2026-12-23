"""Genera el Excel. Solo escribe inputs y fórmulas, no resultados."""
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

import config as cfg
import model

BLUE = "1F3864"
SELECTOR = PatternFill("solid", fgColor="FFFF99")
LINE = Side(style="thin", color="000000")
USD, K, PCT, X, DEC = '#,##0;(#,##0);"-"', '#,##0;(#,##0);"-"', '0.0%;(0.0%);"-"', '0.0"x"', '#,##0.00'
CATS = ["Personal", "Marketing", "Logística", "Administración y TI"]
PAISES = list(cfg.COUNTRIES)
CLOSE = "Supuestos!$C$5"


def font(**k):
    return Font(name="Arial", size=k.pop("size", 9), **k)


def title(ws, text, note):
    ws["A1"], ws["A2"] = text, note
    ws["A1"].font = font(bold=True, size=12)
    ws["A2"].font = font(color="7F7F7F")
    ws.sheet_view.showGridLines = False


def header(ws, row, labels, start=1):
    for col, label in enumerate(labels, start=start):
        c = ws.cell(row, col, label)
        c.font, c.border = font(bold=True), Border(bottom=LINE)
        c.alignment = Alignment(wrap_text=True, vertical="bottom", horizontal="left" if col == start else "right")
    if max(len(str(x)) for x in labels[1:]) > 13:
        ws.row_dimensions[row].height = 26


def put(ws, row, col, value, fmt=None, inp=False, total=False, bold=False):
    c = ws.cell(row, col, value)
    if total:
        c.border = Border(top=LINE)
    c.font = font(bold=bold or total, color="0000FF" if inp else "000000")
    if fmt:
        c.number_format = fmt
    return c


def text(ws, row, col, value, **k):
    c = ws.cell(row, col, value)
    c.font = font(**k)
    return c


def section(ws, row, label, ncol):
    text(ws, row, 1, label, bold=True, underline="single")


def widths(ws, values):
    for i, w in enumerate(values, start=1):
        ws.column_dimensions[L(i)].width = w


def nn(v):
    return None if pd.isna(v) else v


# --- Supuestos --------------------------------------------------------------------------------------------
YC = {y: L(3 + i) for i, y in enumerate(cfg.YEARS)}      # 2024 = C ... 2031 = J, igual en todas las hojas anuales


def sheet_assumptions(wb):
    ws = wb.create_sheet("Supuestos")
    title(ws, "Supuestos", "Azul = input")
    ref = {}
    text(ws, 4, 1, "Escenario activo (1 Base, 2 Optimista, 3 Adverso)", bold=True)
    put(ws, 4, 3, 1, "0", inp=True).fill = SELECTOR
    put(ws, 4, 4, '=CHOOSE(C4,"Base","Optimista","Adverso")', bold=True)
    text(ws, 5, 1, "Mes de cierre (último mes con reales)", bold=True)
    put(ws, 5, 3, cfg.CLOSE_MONTH, "0", inp=True).fill = SELECTOR
    put(ws, 5, 4, "=INDEX(TC!B5:B16,C5)", bold=True)
    for cell, hi in (("C4", 3), ("C5", cfg.CLOSE_MONTH)):
        dv = DataValidation(type="whole", operator="between", formula1="1", formula2=str(hi), showErrorMessage=True,
                            errorTitle="Valor no válido", error=f"Ingresa un número entre 1 y {hi}.")
        ws.add_data_validation(dv)
        dv.add(cell)
    header(ws, 7, ["Supuesto", "Unidad"] + [f"{y}{'A' if y < 2026 else 'E' if y == 2026 else 'P'}" for y in cfg.YEARS])
    r = 8
    section(ws, r, "Palancas por escenario", 10)
    r += 1
    for key, (label, cases) in cfg.DRIVERS.items():
        first = r
        for s in cfg.SCENARIOS:
            text(ws, r, 1, f"{label} · {s}")
            text(ws, r, 2, "% anual")
            for y, v in zip(cfg.PROJ, cases[s]):
                put(ws, r, 3 + cfg.YEARS.index(y), v, PCT, inp=True)
            ref[(key, s)] = r
            r += 1
        text(ws, r, 1, f"{label} · activo", bold=True)
        for y in cfg.PROJ:
            c = YC[y]
            put(ws, r, 3 + cfg.YEARS.index(y), f"=CHOOSE($C$4,{c}{first},{c}{first+1},{c}{first+2})", PCT, total=True)
        ref[key] = r
        r += 1
    section(ws, r, "Supuestos comunes a los escenarios", 10)
    r += 1
    for key, (label, unit, vals) in cfg.COMMON.items():
        text(ws, r, 1, label)
        text(ws, r, 2, unit)
        for y, v in zip(cfg.YEARS[2:], vals):
            put(ws, r, 3 + cfg.YEARS.index(y), v, PCT if unit == "%" else K, inp=True)
        ref[key] = r
        r += 1
    section(ws, r, "Parámetros", 10)
    r += 1
    for key, (label, v) in {**cfg.PARAMS, **cfg.DCF}.items():
        text(ws, r, 1, label)
        pct = v < 1 and key != "beta"
        put(ws, r, 3, v, ("0.00%" if pct else "0.00" if key == "beta" else K), inp=True)
        ref[key] = f"Supuestos!$C${r}"
        r += 1
    section(ws, r, "Precio de transferencia intercompañía (USD por kg)", 10)
    r += 1
    ref["transfer"] = (r, r + 2)
    for ln, v in cfg.TRANSFER_USD.items():
        text(ws, r, 1, ln)
        put(ws, r, 3, v, DEC, inp=True)
        r += 1
    text(ws, r + 1, 1, "Supuestos propios, no son datos de mercado.",
         italic=True, color="5F6773")
    ws.freeze_panes = "C8"
    widths(ws, [52, 12] + [11] * 8)
    return ref


def sheet_fx(wb, fx):
    ws = wb.create_sheet("TC")
    title(ws, "Tipo de cambio 2026",
          "ML por USD, promedio mensual")
    header(ws, 4, ["Mes", "", "Perú", "Chile", "Panamá", "Perú", "Chile", "Panamá", "Perú", "Chile", "Panamá"])
    for col, t in ((3, "Presupuesto"), (6, "Real"), (9, "Usado (real o último real)")):
        text(ws, 3, col, t, bold=True)
    p = fx.pivot(index="mes", columns="pais")
    for m in range(1, 13):
        r = 4 + m
        put(ws, r, 1, m, "0")
        put(ws, r, 2, cfg.MONTHS[m - 1])
        for j, c in enumerate(PAISES):
            put(ws, r, 3 + j, float(p["tc_ppto"][c][m]), DEC, inp=True)
            put(ws, r, 6 + j, nn(p["tc_real"][c][m]), DEC, inp=True)
            src = L(6 + j)
            put(ws, r, 9 + j, f"=IF($A{r}<={CLOSE},{src}{r},INDEX({src}$5:{src}$16,{CLOSE}))", DEC)
    widths(ws, [7, 7] + [11] * 9)


# --- Datos y forecast -------------------------------------------------------------------------------------
def sheet_sales(wb, sales, ref):
    ws = wb.create_sheet("Datos_ventas")
    title(ws, "Ventas y costo por mes, país y línea",
          "Costo unitario en PEN (producción en Perú)")
    header(ws, 4, ["Mes", "País", "Línea", "Kg ppto", "Precio ppto (ML/kg)", "Costo ppto (PEN/kg)", "Kg real",
                   "Precio real (ML/kg)", "Costo real (PEN/kg)", "TC ppto", "TC usado", "TC PEN ppto", "TC PEN usado",
                   "¿Real?", "Kg", "Precio (ML/kg)", "Costo (PEN/kg)", "Venta ppto USD", "Costo ppto USD", "Venta USD",
                   "Costo USD", "Efecto volumen y mezcla", "Efecto precio", "Efecto costo", "Efecto TC",
                   "Interco. ppto USD", "Interco. USD"])
    a, b = ref["transfer"]
    n = 4 + len(sales)
    for r, d in enumerate(sales.itertuples(index=False), start=5):
        put(ws, r, 1, d.mes, "0")
        put(ws, r, 2, d.pais)
        put(ws, r, 3, d.linea)
        for j, v in enumerate(d[3:9], start=4):
            put(ws, r, j, nn(v), USD if j in (4, 7) else DEC, inp=True)
        k = PAISES.index(d.pais)
        put(ws, r, 10, f"=INDEX(TC!${L(3+k)}$5:${L(3+k)}$16,$A{r})", DEC)
        put(ws, r, 11, f"=INDEX(TC!${L(9+k)}$5:${L(9+k)}$16,$A{r})", DEC)
        put(ws, r, 12, f"=INDEX(TC!$C$5:$C$16,$A{r})", DEC)
        put(ws, r, 13, f"=INDEX(TC!$I$5:$I$16,$A{r})", DEC)
        put(ws, r, 14, f"=IF(A{r}<={CLOSE},1,0)", "0")
        for col, bud, act, f in ((15, "D", "G", "F"), (16, "E", "H", "G"), (17, "F", "I", "H")):
            put(ws, r, col, f"=IF($N{r}=1,{act}{r},{bud}{r}*SUMIFS(Forecast!${f}$6:${f}$14,Forecast!$A$6:$A$14,$B{r},"
                            f"Forecast!$B$6:$B$14,$C{r}))", USD if col == 15 else DEC)
        put(ws, r, 18, f"=D{r}*E{r}/J{r}", USD)
        put(ws, r, 19, f"=D{r}*F{r}/L{r}", USD)
        put(ws, r, 20, f"=O{r}*P{r}/K{r}", USD)
        put(ws, r, 21, f"=O{r}*Q{r}/M{r}", USD)
        put(ws, r, 22, f"=N{r}*(O{r}-D{r})*(E{r}/J{r}-F{r}/L{r})", USD)
        put(ws, r, 23, f"=N{r}*O{r}*(P{r}-E{r})/J{r}", USD)
        put(ws, r, 24, f"=-N{r}*O{r}*(Q{r}-F{r})/L{r}", USD)
        put(ws, r, 25, f"=N{r}*(O{r}*P{r}*(1/K{r}-1/J{r})-O{r}*Q{r}*(1/M{r}-1/L{r}))", USD)
        tr = f'INDEX(Supuestos!$C${a}:$C${b},MATCH($C{r},Supuestos!$A${a}:$A${b},0))'
        put(ws, r, 26, f'=IF($B{r}="Perú",0,D{r}*{tr})', USD)
        put(ws, r, 27, f'=IF($B{r}="Perú",0,O{r}*{tr})', USD)
    ws.freeze_panes = "D5"
    ws.auto_filter.ref = f"A4:AA{n}"
    widths(ws, [6, 9, 10] + [12] * 24)


def sheet_opex(wb, opex):
    ws = wb.create_sheet("Datos_gastos")
    title(ws, "Gastos operativos por mes, país y categoría", "ML y USD")
    header(ws, 4, ["Mes", "País", "Categoría", "Ppto (ML)", "Real (ML)", "TC ppto", "TC usado", "¿Real?", "Gasto (ML)",
                   "Gasto ppto USD", "Gasto USD", "Efecto gasto", "Efecto TC"])
    for r, d in enumerate(opex.itertuples(index=False), start=5):
        k = PAISES.index(d.pais)
        put(ws, r, 1, d.mes, "0")
        put(ws, r, 2, d.pais)
        put(ws, r, 3, d.categoria)
        put(ws, r, 4, d.gasto_ppto_ml, USD, inp=True)
        put(ws, r, 5, nn(d.gasto_real_ml), USD, inp=True)
        put(ws, r, 6, f"=INDEX(TC!${L(3+k)}$5:${L(3+k)}$16,$A{r})", DEC)
        put(ws, r, 7, f"=INDEX(TC!${L(9+k)}$5:${L(9+k)}$16,$A{r})", DEC)
        put(ws, r, 8, f"=IF(A{r}<={CLOSE},1,0)", "0")
        put(ws, r, 9, f"=IF(H{r}=1,E{r},D{r}*SUMIFS(Forecast!$E$19:$E$30,Forecast!$A$19:$A$30,B{r},Forecast!$B$19:$B$30,C{r}))",
            USD)
        put(ws, r, 10, f"=D{r}/F{r}", USD)
        put(ws, r, 11, f"=I{r}/G{r}", USD)
        put(ws, r, 12, f"=-H{r}*(I{r}-D{r})/F{r}", USD)
        put(ws, r, 13, f"=-H{r}*I{r}*(1/G{r}-1/F{r})", USD)
    ws.freeze_panes = "D5"
    ws.auto_filter.ref = f"A4:M{4+len(opex)}"
    widths(ws, [6, 9, 22] + [15] * 10)



def S(c):
    return f"Datos_ventas!${c}$5:${c}$112"


def G(c):
    return f"Datos_gastos!${c}$5:${c}$148"


def sheet_forecast(wb):
    ws = wb.create_sheet("Forecast")
    title(ws, "Forecast: cumplimiento a la fecha",
          "Meses pendientes = ppto × cumplimiento")
    text(ws, 4, 1, "Ventas y costo", bold=True)
    header(ws, 5, ["País", "Línea", "Kg ppto a la fecha", "Kg real a la fecha", "Cumplimiento de venta USD", "Ritmo kg",
                   "Ritmo precio", "Ritmo costo unitario"])
    r = 6
    ytd = f'"<="&{CLOSE}'
    for c in PAISES:
        for ln in cfg.LINES:
            put(ws, r, 1, c)
            put(ws, r, 2, ln)
            crit = f'{S("B")},$A{r},{S("C")},$B{r},{S("A")},{ytd}'
            mask = f'({S("B")}=$A{r})*({S("C")}=$B{r})*({S("A")}<={CLOSE})'
            put(ws, r, 3, f'=SUMIFS({S("D")},{crit})', USD)
            put(ws, r, 4, f'=SUMIFS({S("G")},{crit})', USD)
            put(ws, r, 5, f'=SUMPRODUCT({mask}*{S("G")}*{S("H")}/{S("K")})/SUMPRODUCT({mask}*{S("R")})', PCT)
            put(ws, r, 6, f"=D{r}/C{r}", PCT)
            put(ws, r, 7, f'=SUMPRODUCT({mask}*{S("G")}*{S("H")})/SUMPRODUCT({mask}*{S("G")}*{S("E")})', PCT)
            put(ws, r, 8, f'=SUMPRODUCT({mask}*{S("G")}*{S("I")})/SUMPRODUCT({mask}*{S("G")}*{S("F")})', PCT)
            r += 1
    text(ws, 17, 1, "Gastos operativos (moneda local)", bold=True)
    header(ws, 18, ["País", "Categoría", "Ppto a la fecha", "Real a la fecha", "Ritmo"])
    r = 19
    for c in PAISES:
        for k in CATS:
            put(ws, r, 1, c)
            put(ws, r, 2, k)
            crit = f'{G("B")},$A{r},{G("C")},$B{r},{G("A")},{ytd}'
            put(ws, r, 3, f'=SUMIFS({G("D")},{crit})', USD)
            put(ws, r, 4, f'=SUMIFS({G("E")},{crit})', USD)
            put(ws, r, 5, f"=D{r}/C{r}", PCT)
            r += 1
    widths(ws, [12, 22] + [17] * 6)


def sheet_pl(wb):
    """Resultados 2026 mes a mes en USD: real hasta el cierre y forecast después."""
    ws = wb.create_sheet("PL_2026")
    title(ws, "P&L consolidado 2026", "USD")
    header(ws, 4, ["Concepto"] + cfg.MONTHS + ["Forecast 2026", "Presupuesto 2026", "Variación", "Variación %"])
    put(ws, 5, 1, "Tipo")
    for m in range(1, 13):
        put(ws, 5, 1 + m, f'=IF({m}<={CLOSE},"Real","Forecast")').alignment = Alignment(horizontal="center")
        ws.cell(3, 1 + m, m).font = font(color="A0A7B0", size=8)
    rows = {}
    r = 6
    plan = ([("v", c, f"Ventas {c}") for c in PAISES] + [("t", "ventas", "Ventas"), ("c", None, "Costo de ventas"),
            ("t", "mb", "Margen bruto"), ("p", "mbp", "Margen bruto %")] + [("g", k, k) for k in CATS]
            + [("t", "gastos", "Gastos operativos"), ("t", "ebitda", "EBITDA"), ("p", "ebp", "Margen EBITDA %")])
    for kind, key, label in plan:
        rows[key or "costo"] = r
        put(ws, r, 1, label, total=kind == "t")
        for j in list(range(2, 14)) + [14, 15]:
            c, tot, bud = L(j), j == 14, j == 15
            if kind == "v":
                f = (f"=SUM(B{r}:M{r})" if tot else f'=SUMIFS({S("R")},{S("B")},"{key}")' if bud else
                     f'=SUMIFS({S("T")},{S("A")},{c}$3,{S("B")},"{key}")')
            elif kind == "c":
                f = (f"=SUM(B{r}:M{r})" if tot else f'=SUM({S("S")})' if bud else f'=SUMIFS({S("U")},{S("A")},{c}$3)')
            elif kind == "g":
                f = (f"=SUM(B{r}:M{r})" if tot else f'=SUMIFS({G("J")},{G("C")},"{key}")' if bud else
                     f'=SUMIFS({G("K")},{G("A")},{c}$3,{G("C")},"{key}")')
            elif key == "ventas":
                f = f"=SUM({c}{r-3}:{c}{r-1})"
            elif key == "mb":
                f = f"={c}{rows['ventas']}-{c}{rows['costo']}"
            elif key == "gastos":
                f = f"=SUM({c}{r-4}:{c}{r-1})"
            elif key == "ebitda":
                f = f"={c}{rows['mb']}-{c}{rows['gastos']}"
            else:
                f = f"={c}{r-1}/{c}{rows['ventas']}"
            put(ws, r, j, f, PCT if kind == "p" else USD, total=kind == "t")
        put(ws, r, 16, f"=N{r}-O{r}", PCT if kind == "p" else USD, total=kind == "t")
        if kind != "p":
            put(ws, r, 17, f"=P{r}/O{r}", PCT, total=kind == "t")
        r += 1
    ws.conditional_formatting.add("B5:M5", FormulaRule(formula=['B5="Forecast"'], font=Font(color="7F7F7F", bold=True)))
    ws.freeze_panes = "B6"
    widths(ws, [24] + [11.5] * 12 + [14, 14, 13, 11])
    return rows


def sheet_consolidation(wb):
    ws = wb.create_sheet("Consolidacion")
    title(ws, "Consolidación por entidad, acumulado al cierre",
          "USD")
    labels = ["Ventas a terceros", "Ventas intercompañía", "Costo de producción", "Compras intercompañía", "Margen bruto",
              *CATS, "EBITDA"]
    ytd = f'"<="&{CLOSE}'
    for base, name, cv, ccost, cic, cg in ((4, "Real", "T", "U", "AA", "K"), (18, "Presupuesto", "R", "S", "Z", "J")):
        header(ws, base, [name] + PAISES + ["Suma", "Eliminaciones", "Consolidado"])
        for i, lab in enumerate(labels, start=1):
            r = base + i
            tot = lab in ("Margen bruto", "EBITDA")
            put(ws, r, 1, lab, total=tot)
            for j, c in enumerate(PAISES, start=2):
                col = L(j)
                own = f'{S("A")},{ytd},{S("B")},"{c}"'
                f = 0
                if i == 1:
                    f = f"=SUMIFS({S(cv)},{own})"
                elif i == 2 and c == "Perú":
                    f = f'=SUMIFS({S(cic)},{S("A")},{ytd})'
                elif i == 3 and c == "Perú":
                    f = f'=-SUMIFS({S(ccost)},{S("A")},{ytd})'
                elif i == 4 and c != "Perú":
                    f = f"=-SUMIFS({S(cic)},{own})"
                elif i == 5:
                    f = f"=SUM({col}{base+1}:{col}{base+4})"
                elif 6 <= i <= 9:
                    f = f'=-SUMIFS({G(cg)},{G("A")},{ytd},{G("B")},"{c}",{G("C")},$A{r})'
                elif i == 10:
                    f = f"=SUM({col}{base+5}:{col}{base+9})"
                put(ws, r, j, f, USD, total=tot)
            put(ws, r, 5, f"=SUM(B{r}:D{r})", USD, total=tot)
            elim = (f"=-E{r}" if i in (2, 4) else f"=SUM(F{base+1}:F{base+4})" if i == 5 else
                    f"=SUM(F{base+5}:F{base+9})" if i == 10 else 0)
            put(ws, r, 6, elim, USD, total=tot)
            put(ws, r, 7, f"=E{r}+F{r}", USD, total=tot, bold=True)
    text(ws, 31, 1, "Compra interco. reconocida al vender la filial (sin utilidad no realizada).",
         italic=True, color="5F6773")
    widths(ws, [26] + [15] * 6)


def sheet_variance(wb):
    ws = wb.create_sheet("Variaciones")
    title(ws, "Real vs. presupuesto, acumulado al cierre",
          "USD. (+) favorable / (-) desfavorable")
    header(ws, 4, ["Concepto", "Real", "Presupuesto", "Variación", "Variación %"])
    names = [("Ventas", 1), ("Costo de ventas", 3), ("Margen bruto", 5)] + [(c, 6 + i) for i, c in enumerate(CATS)] + [("EBITDA", 10)]
    for r, (lab, i) in enumerate(names, start=5):
        t = lab in ("Margen bruto", "EBITDA")
        put(ws, r, 1, lab, total=t)
        put(ws, r, 2, f"=Consolidacion!G{4+i}", USD, total=t)
        put(ws, r, 3, f"=Consolidacion!G{18+i}", USD, total=t)
        put(ws, r, 4, f"=B{r}-C{r}", USD, total=t)
        put(ws, r, 5, f"=D{r}/ABS(C{r})", PCT, total=t)
    text(ws, 15, 1, "Puente de EBITDA", bold=True)
    header(ws, 16, ["Efecto", "USD", "Base (gráfico)", "Sube", "Baja", "Total"])
    A = S("A")
    yt = f"({A}<={CLOSE})"
    vol = (f'(SUMPRODUCT({yt}*{S("O")})-SUMPRODUCT({yt}*{S("D")}))*SUMPRODUCT({yt}*({S("R")}-{S("S")}))/SUMPRODUCT({yt}*{S("D")})')
    items = [("Presupuesto", "=C12"), ("Volumen", "=" + vol), ("Mezcla", f'=SUM({S("V")})-B18'), ("Precio", f'=SUM({S("W")})'),
             ("Costo unitario", f'=SUM({S("X")})'), ("Gastos", f'=SUM({G("L")})'),
             ("Tipo de cambio", f'=SUM({S("Y")})+SUM({G("M")})'), ("Real", "=SUM(B17:B23)")]
    for r, (lab, f) in enumerate(items, start=17):
        t = lab in ("Presupuesto", "Real")
        put(ws, r, 1, lab, total=t)
        put(ws, r, 2, f, USD, total=t)
        if t:
            for j, v in ((3, 0), (4, 0), (5, 0), (6, f"=B{r}")):
                put(ws, r, j, v, USD)
        else:
            put(ws, r, 3, f"=MIN(SUM(B$17:B{r-1}),SUM(B$17:B{r}))", USD)
            put(ws, r, 4, f"=MAX(B{r},0)", USD)
            put(ws, r, 5, f"=MAX(-B{r},0)", USD)
            put(ws, r, 6, 0, USD)
    ch = BarChart()
    ch.type, ch.grouping, ch.overlap, ch.gapWidth = "col", "stacked", 100, 45
    ch.add_data(Reference(ws, min_col=3, max_col=6, min_row=16, max_row=24), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=17, max_row=24))
    for s, color in zip(ch.series, (None, "7F7F7F", "C00000", BLUE)):
        if color:
            s.graphicalProperties.solidFill = color
        else:
            s.graphicalProperties.noFill = True
        s.graphicalProperties.line.noFill = True
    style_chart(ch, "EBITDA ppto a real", legend=False)
    ws.add_chart(ch, "H4")
    text(ws, 27, 1, "Variación de gastos a TC ppto", bold=True)
    header(ws, 28, ["Categoría"] + PAISES + ["Total", "Ppto a la fecha", "Variación %", "Alerta"])
    text(ws, 34, 1, "Umbral de alerta: % sobre el presupuesto")
    put(ws, 34, 2, .03, PCT, inp=True)
    for r, k in enumerate(CATS, start=29):
        put(ws, r, 1, k)
        for j, c in enumerate(PAISES, start=2):
            put(ws, r, j, f'=SUMIFS({G("L")},{G("B")},"{c}",{G("C")},$A{r})', USD)
        put(ws, r, 5, f"=SUM(B{r}:D{r})", USD, bold=True)
        put(ws, r, 6, f'=SUMIFS({G("J")},{G("A")},"<="&{CLOSE},{G("C")},$A{r})', USD)
        put(ws, r, 7, f"=E{r}/F{r}", PCT)
        put(ws, r, 8, f'=IF(G{r}<-$B$34,"Revisar","")')
    put(ws, 33, 1, "Total", total=True)
    for j in range(2, 7):
        put(ws, 33, j, f"=SUM({L(j)}29:{L(j)}32)", USD, total=True)
    put(ws, 33, 7, "=E33/F33", PCT, total=True)
    red = Font(color="C00000", bold=True)
    for rng in ("D5:D12", "B18:B23", "B29:E33"):
        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], font=red))
    ws.conditional_formatting.add("H29:H32", CellIsRule(operator="equal", formula=['"Revisar"'], font=red))
    widths(ws, [38, 14, 15, 13, 13, 15, 12, 11])


def style_chart(ch, name, legend=True, w=17, h=8.5):
    ch.title, ch.width, ch.height, ch.roundedCorners = name, w, h, False
    ch.title.overlay = False
    ch.x_axis.delete = ch.y_axis.delete = False
    ch.y_axis.majorGridlines = None
    ch.y_axis.number_format = "#,##0"
    if legend:
        ch.legend.position, ch.legend.overlay = "b", False
    else:
        ch.legend = None


# --- Modelo anual -----------------------------------------------------------------------------------------
MODEL_ROWS = [
    ("#", "Estado de resultados"), ("ventas", "Ventas"), ("crec", "Crecimiento %"), ("costo", "Costo de ventas"),
    ("mb", "Margen bruto"), ("gastos", "Gastos operativos"), ("ebitda", "EBITDA"), ("ebitda_p", "Margen EBITDA %"),
    ("dep", "Depreciación"), ("ebit", "EBIT"), ("interes", "Gastos financieros"), ("ebt", "Utilidad antes de impuestos"),
    ("impuesto", "Impuesto a la renta"), ("neta", "Utilidad neta"),
    ("#", "Balance general"), ("caja", "Caja"), ("cxc", "Cuentas por cobrar"), ("inv", "Inventarios"),
    ("ppe", "Activo fijo neto"), ("activo", "Total activo"), ("cxp", "Cuentas por pagar"), ("linea", "Línea revolvente"),
    ("deuda", "Préstamo de largo plazo"), ("capital", "Capital"), ("resultados", "Resultados acumulados"),
    ("pasivo", "Total pasivo y patrimonio"), ("dif", "Control: activo − pasivo y patrimonio"),
    ("#", "Flujo de caja"), ("f_neta", "Utilidad neta"), ("f_dep", "+ Depreciación"), ("d_nwc", "− Aumento del capital de trabajo"),
    ("cfo", "Flujo operativo"), ("capex", "− Capex"), ("amort", "− Amortización del préstamo"),
    ("dividendos", "− Dividendos"), ("d_linea", "± Línea revolvente"), ("neto", "Flujo neto"), ("c_ini", "Caja inicial"),
    ("c_fin", "Caja final"), ("dif_c", "Control: caja del flujo − caja del balance"),
    ("#", "Caja antes de usar la línea"), ("pre", "Caja disponible si se cancela toda la línea"),
    ("#", "Indicadores"), ("nwc", "Capital de trabajo operativo"), ("dn", "Deuda neta"), ("dn_e", "Deuda neta / EBITDA"),
    ("cob", "EBITDA / gastos financieros"), ("roic", "ROIC (EBIT después de impuestos / capital invertido inicial)"),
    ("dso", "Días de cobro"), ("dio", "Días de inventario"), ("dpo", "Días de pago"),
]
TOTALS = {"mb", "ebitda", "ebit", "neta", "activo", "pasivo", "cfo", "neto", "c_fin"}


def sheet_assets(wb, ref, M):
    ws = wb.create_sheet("Activos")
    title(ws, "Activo fijo", "Miles de USD. Línea recta desde el año siguiente al capex")
    header(ws, 4, ["Concepto", "Capex"] + [str(y) for y in cfg.YEARS])
    for j, y in enumerate(cfg.YEARS, start=3):
        ws.cell(3, j, y).font = font(color="A0A7B0", size=8)
    put(ws, 5, 1, "Activos existentes al cierre de 2025")
    put(ws, 5, 2, f"=Modelo!D{M['ppe']}", K)
    for y in cfg.YEARS[2:]:
        c = YC[y]
        put(ws, 5, 3 + cfg.YEARS.index(y), f"=IF({c}$3-2025<={ref['vida_exist']},$B5/{ref['vida_exist']},0)", K)
    for i, v in enumerate(cfg.YEARS[2:]):
        r = 6 + i
        put(ws, r, 1, f"Capex {v}")
        put(ws, r, 2, f"=Supuestos!{YC[v]}{ref['capex_m']}+Supuestos!{YC[v]}{ref['capex_e']}", K)
        for y in cfg.YEARS[2:]:
            c = YC[y]
            put(ws, r, 3 + cfg.YEARS.index(y),
                f"=IF(AND({c}$3>{v},{c}$3<={v}+{ref['vida_nueva']}),$B{r}/{ref['vida_nueva']},0)", K)
    put(ws, 12, 1, "Depreciación total", total=True)
    for y in cfg.YEARS[2:]:
        put(ws, 12, 3 + cfg.YEARS.index(y), f"=SUM({YC[y]}5:{YC[y]}11)", K, total=True)
    widths(ws, [38, 12] + [11] * 8)


def sheet_model(wb, ref, pl):
    ws = wb.create_sheet("Modelo")
    title(ws, "EERR, balance y flujo de caja",
          "Miles de USD. Intereses sobre saldo inicial")
    header(ws, 4, ["Concepto", ""] + [f"{y}{'A' if y < 2026 else 'E' if y == 2026 else 'P'}" for y in cfg.YEARS])
    text(ws, 3, 1, '="Escenario activo: "&Supuestos!D4', bold=True)
    M, r = {}, 5
    for key, label in MODEL_ROWS:
        if key == "#":
            section(ws, r, label, 10)
        else:
            M[key] = r
        r += 1
    hist = model.history()
    fmt = {"crec": PCT, "ebitda_p": PCT, "roic": PCT, "dn_e": X, "cob": X}
    for key, label in MODEL_ROWS:
        if key == "#":
            continue
        put(ws, M[key], 1, label, total=key in TOTALS)
        put(ws, M[key], 2, None, total=key in TOTALS)
        for y in cfg.YEARS:
            c, a = YC[y], YC.get(y - 1)
            g = lambda k, col=c: f"{col}{M[k]}"                                     # noqa: E731
            s = lambda k: f"Supuestos!{c}{ref[k]}"                                  # noqa: E731
            h = hist.get(y, {})
            f, inp = None, False
            if key in h and key not in ("ebitda", "ebit"):
                f, inp = h[key], True
                if key in ("capex", "amort", "dividendos"):
                    f = -f
            if y == 2024 and key in ("capex", "amort", "dividendos"):
                f, inp = None, False                      # el flujo se muestra desde 2025
            formulas = {
                "mb": f"={g('ventas')}-{g('costo')}", "ebitda": f"={g('mb')}-{g('gastos')}",
                "ebitda_p": f"={g('ebitda')}/{g('ventas')}", "ebit": f"={g('ebitda')}-{g('dep')}",
                "ebt": f"={g('ebit')}-{g('interes')}", "neta": f"={g('ebt')}-{g('impuesto')}",
                "activo": f"=SUM({g('caja')}:{g('ppe')})", "pasivo": f"=SUM({g('cxp')}:{g('resultados')})",
                "dif": f"=ROUND({g('activo')}-{g('pasivo')},3)", "nwc": f"={g('cxc')}+{g('inv')}-{g('cxp')}",
                "dn": f"={g('deuda')}+{g('linea')}-{g('caja')}", "dn_e": f"={g('dn')}/{g('ebitda')}",
                "cob": f"=IF({g('interes')}=0,0,{g('ebitda')}/{g('interes')})",
                "dso": f"={g('cxc')}/{g('ventas')}*365", "dio": f"={g('inv')}/{g('costo')}*365",
                "dpo": f"={g('cxp')}/{g('costo')}*365",
            }
            if a:
                p = lambda k: g(k, a)                                               # noqa: E731
                formulas |= {
                    "crec": f"={g('ventas')}/{p('ventas')}-1", "f_neta": f"={g('neta')}", "f_dep": f"={g('dep')}",
                    "d_nwc": f"=-({g('nwc')}-{p('nwc')})", "cfo": f"=SUM({g('f_neta')}:{g('d_nwc')})",
                    "d_linea": f"={g('linea')}-{p('linea')}", "neto": f"=SUM({g('cfo')}:{g('d_linea')})",
                    "c_ini": f"={p('caja')}", "c_fin": f"={g('c_ini')}+{g('neto')}",
                    "dif_c": f"=ROUND({g('c_fin')}-{g('caja')},3)",
                    "roic": f"={g('ebit')}*(1-{ref['impuesto']})/({p('nwc')}+{p('ppe')})",
                }
            if y >= 2026:
                formulas |= {
                    "dep": f"=Activos!{c}12", "interes": f"={p('deuda')}*{ref['i_prestamo']}+{p('linea')}*{ref['i_linea']}",
                    "impuesto": f"=MAX(0,{g('ebt')}*{ref['impuesto']})", "cxc": f"={g('ventas')}*{s('dso')}/365",
                    "inv": f"={g('costo')}*{s('dio')}/365", "cxp": f"={g('costo')}*{s('dpo')}/365",
                    "ppe": f"={p('ppe')}-{g('capex')}-{g('dep')}",
                    "linea": f"=MAX(0,{ref['caja_min']}-{g('pre')})", "caja": f"={g('pre')}+{g('linea')}",
                    "deuda": f"={p('deuda')}+{g('amort')}", "capital": f"={p('capital')}",
                    "resultados": f"={p('resultados')}+{g('neta')}+{g('dividendos')}",
                    "capex": f"=-({s('capex_m')}+{s('capex_e')})", "amort": f"=-MIN({s('amort')},{p('deuda')})",
                    "dividendos": f"=-MAX(0,{p('neta')})*{s('payout')}",
                    "pre": f"={p('caja')}+{g('cfo')}+{g('capex')}+{g('amort')}+{g('dividendos')}-{p('linea')}",
                }
                if y == 2026:
                    formulas |= {k: f"=PL_2026!N{pl[k]}/1000" for k in ("ventas", "costo", "gastos")}
                else:
                    formulas |= {
                        "ventas": f"={p('ventas')}*(1+{s('vol')})*(1+{s('precio')})",
                        "costo": f"={p('costo')}*(1+{s('vol')})*(1+{s('costo')})",
                        "gastos": f"={p('gastos')}*(1+{ref['var_gasto']}*{s('vol')})*(1+{s('gasto')})"}
            if key in formulas and not inp or key == "neta":
                f, inp = formulas.get(key), False
            cell = put(ws, M[key], 3 + cfg.YEARS.index(y), f, fmt.get(key, K), inp=inp, total=key in TOTALS)
            if key in ("dif", "dif_c"):
                cell.font = font(color="7F7F7F")
    for k in ("dif", "dif_c"):
        ws.conditional_formatting.add(f"C{M[k]}:J{M[k]}", CellIsRule(operator="notEqual", formula=["0"],
                                                                    font=Font(color="FFFFFF"), fill=PatternFill("solid", bgColor="C00000")))
    ws.freeze_panes = "C5"
    widths(ws, [52, 3] + [11.5] * 8)
    return M


def sheet_dcf(wb, ref, M):
    ws = wb.create_sheet("DCF")
    title(ws, "DCF",
          "Miles de USD al 31/12/2026. Mid-year. Escenario activo")
    text(ws, 4, 1, "WACC", bold=True)
    w = [("Beta apalancada", f"={ref['beta']}*(1+(1-{ref['impuesto']})*{ref['wd']}/(1-{ref['wd']}))", "0.00"),
         ("Costo del patrimonio", f"={ref['rf']}+C5*{ref['erp']}+{ref['pais']}+{ref['tamano']}", "0.0%"),
         ("Costo de la deuda después de impuestos", f"={ref['kd']}*(1-{ref['impuesto']})", "0.0%"),
         ("WACC", f"=C6*(1-{ref['wd']})+C7*{ref['wd']}", "0.0%")]
    for r, (lab, f, fm) in enumerate(w, start=5):
        put(ws, r, 1, lab, total=lab == "WACC")
        put(ws, r, 3, f, fm, total=lab == "WACC")
    header(ws, 10, ["FCF"] + [None] * 4 + [f"{y}P" for y in cfg.PROJ])
    labs = ["EBIT", "Impuesto sobre el EBIT", "EBIT después de impuestos", "+ Depreciación", "− Capex",
            "− Aumento del capital de trabajo", "Flujo de caja libre", "Periodo (años)", "Factor de descuento", "Valor presente"]
    for i, lab in enumerate(labs, start=11):
        t = lab in ("Flujo de caja libre", "Valor presente")
        put(ws, i, 1, lab, total=t)
        for n, y in enumerate(cfg.PROJ):
            c = YC[y]
            f = [f"=Modelo!{c}{M['ebit']}", f"=-MAX(0,{c}11*{ref['impuesto']})", f"={c}11+{c}12", f"=Modelo!{c}{M['dep']}",
                 f"=Modelo!{c}{M['capex']}", f"=Modelo!{c}{M['d_nwc']}", f"=SUM({c}13:{c}16)", n + .5 if n == 0 else f"={YC[y-1]}18+1",
                 f"=1/(1+$C$8)^{c}18", f"={c}17*{c}19"][i - 11]
            put(ws, i, 3 + cfg.YEARS.index(y), f, ["0.0", "0.000"][i - 18] if i in (18, 19) else K, total=t)
    text(ws, 22, 1, "Valorización", bold=True)
    v = [("FCF normalizado 2032: NOPAT × (1+g) × (1 − g/RONIC)", f"=J13*(1+{ref['g']})*(1-{ref['g']}/{ref['ronic']})", K),
         ("Valor terminal a 2031", f"=C23/(C8-{ref['g']})", K), ("Valor presente de los flujos", "=SUM(F20:J20)", K),
         ("Valor presente del valor terminal", "=C24*J19", K), ("Valor de la empresa (EV)", "=C25+C26", K),
         ("− Deuda neta 2026E", f"=-Modelo!E{M['dn']}", K), ("Valor del patrimonio", "=C27+C28", K),
         ("EV / EBITDA 2026E", f"=C27/Modelo!E{M['ebitda']}", X), ("Peso del valor terminal en el EV", "=C26/C27", "0.0%")]
    for r, (lab, f, fm) in enumerate(v, start=23):
        t = lab.startswith("Valor de")
        put(ws, r, 1, lab, total=t)
        put(ws, r, 3, f, fm, total=t)
    text(ws, 34, 1, "EV: WACC vs. g", bold=True)
    put(ws, 35, 2, None)
    for j, d in enumerate((-.01, -.005, 0, .005, .01), start=3):
        put(ws, 35, j, f"={ref['g']}+{d}" if d else f"={ref['g']}", "0.0%", total=True)
    for i, d in enumerate((-.02, -.01, 0, .01, .02), start=36):
        put(ws, i, 2, f"=$C$8+{d}" if d else "=$C$8", "0.0%", total=True)
        for j in range(3, 8):
            c = L(j)
            put(ws, i, j, f"=SUMPRODUCT($F$17:$J$17,(1+$B{i})^(-$F$18:$J$18))+$J$13*(1+{c}$35)*(1-{c}$35/{ref['ronic']})"
                          f"/($B{i}-{c}$35)/(1+$B{i})^$J$18", K, bold=(i == 38 and j == 5))
    widths(ws, [66, 9] + [11.5] * 8)


def sheet_scenarios(wb, ref, M):
    """Los tres escenarios en paralelo, siempre vivos, sin importar cuál esté activo."""
    ws = wb.create_sheet("Escenarios")
    title(ws, "Escenarios",
          "Miles de USD")
    out, r = {}, 4
    s = ref
    for sc in cfg.SCENARIOS:
        header(ws, r, [sc, ""] + ["", "", "2026E"] + [f"{y}P" for y in cfg.PROJ])
        keys = ["Ventas", "Costo de ventas", "Gastos operativos", "EBITDA", "Margen EBITDA %", "Depreciación", "Capital de trabajo",
                "Flujo de caja libre"]
        R = {k: r + 1 + i for i, k in enumerate(keys)}
        for k, row in R.items():
            t = k in ("EBITDA", "Flujo de caja libre")
            put(ws, row, 1, k, total=t)
            for y in cfg.YEARS[2:]:
                c, a = YC[y], YC[y - 1]
                q = lambda key: f"Supuestos!{c}{s[(key, sc)]}"                      # noqa: E731
                e = y == 2026
                f = {
                    "Ventas": f"=Modelo!E{M['ventas']}" if e else f"={a}{row}*(1+{q('vol')})*(1+{q('precio')})",
                    "Costo de ventas": f"=Modelo!E{M['costo']}" if e else f"={a}{row}*(1+{q('vol')})*(1+{q('costo')})",
                    "Gastos operativos": f"=Modelo!E{M['gastos']}" if e else
                    f"={a}{row}*(1+{s['var_gasto']}*{q('vol')})*(1+{q('gasto')})",
                    "EBITDA": f"={c}{R['Ventas']}-{c}{R['Costo de ventas']}-{c}{R['Gastos operativos']}",
                    "Margen EBITDA %": f"={c}{R['EBITDA']}/{c}{R['Ventas']}", "Depreciación": f"=Activos!{c}12",
                    "Capital de trabajo": f"={c}{R['Ventas']}*Supuestos!{c}{s['dso']}/365+{c}{R['Costo de ventas']}"
                                          f"*(Supuestos!{c}{s['dio']}-Supuestos!{c}{s['dpo']})/365",
                    "Flujo de caja libre": None if e else
                    f"=({c}{R['EBITDA']}-{c}{R['Depreciación']})-MAX(0,({c}{R['EBITDA']}-{c}{R['Depreciación']})*{s['impuesto']})"
                    f"+{c}{R['Depreciación']}+Modelo!{c}{M['capex']}-({c}{R['Capital de trabajo']}-{a}{R['Capital de trabajo']})",
                }[k]
                put(ws, row, 3 + cfg.YEARS.index(y), f, PCT if "%" in k else K, total=t)
        out[sc] = R
        r += 10
    header(ws, r, ["Comparación", ""] + cfg.SCENARIOS)
    base = r
    for j, sc in enumerate(cfg.SCENARIOS, start=3):
        R, c = out[sc], L(j)
        eb = f"(J{R['EBITDA']}-J{R['Depreciación']})"
        rows = [("Ventas 2031P", f"=J{R['Ventas']}", K), ("Crecimiento anual de ventas 2026-2031", f"=(J{R['Ventas']}/E{R['Ventas']})^(1/5)-1", PCT),
                ("EBITDA 2031P", f"=J{R['EBITDA']}", K), ("Margen EBITDA 2031P", f"=J{R['Margen EBITDA %']}", PCT),
                ("Flujo libre acumulado 2027-2031", f"=SUM(F{R['Flujo de caja libre']}:J{R['Flujo de caja libre']})", K),
                ("Valor de la empresa (EV)", f"=SUMPRODUCT(F{R['Flujo de caja libre']}:J{R['Flujo de caja libre']},DCF!$F$19:$J$19)"
                 f"+({eb}-MAX(0,{eb}*{s['impuesto']}))*(1+{s['g']})*(1-{s['g']}/{s['ronic']})/(DCF!$C$8-{s['g']})*DCF!$J$19", K),
                ("Valor del patrimonio", f"={c}{base+6}-Modelo!$E${M['dn']}", K)]
        for i, (lab, f, fm) in enumerate(rows, start=1):
            t = lab.startswith("Valor")
            put(ws, base + i, 1, lab, total=t)
            put(ws, base + i, j, f, fm, total=t)
    widths(ws, [42, 3] + [12.5] * 8)
    return base


def sheet_checks(wb, ref, M, pl, base):
    ws = wb.create_sheet("Controles")
    title(ws, "Controles", "Diferencia = 0")
    header(ws, 4, ["Control", "Diferencia", "Estado"])
    items = [
        ("El balance cuadra en todos los años", f"=SUMPRODUCT(ABS(Modelo!C{M['dif']}:J{M['dif']}))"),
        ("La caja del flujo es la caja del balance", f"=SUMPRODUCT(ABS(Modelo!D{M['dif_c']}:J{M['dif_c']}))"),
        ("El consolidado por entidad es igual al EBITDA mensual acumulado",
         f"=Consolidacion!G14-SUM(PL_2026!B{pl['ebitda']}:INDEX(PL_2026!B{pl['ebitda']}:M{pl['ebitda']},{CLOSE}))"),
        ("Las eliminaciones intercompañía suman cero", "=Consolidacion!F14+Consolidacion!F28"),
        ("El puente de EBITDA llega al real", "=Variaciones!B24-Variaciones!B12"),
        ("La hoja Escenarios coincide con el DCF del escenario activo", f"=INDEX(Escenarios!C{base+6}:E{base+6},Supuestos!C4)-DCF!C27"),
        ("Hay reales en todos los meses hasta el cierre", f'=9*{CLOSE}-SUMPRODUCT(({S("A")}<={CLOSE})*({S("G")}>0))'),
        ("La caja nunca baja del mínimo", f"=MAX(0,{ref['caja_min']}-MIN(Modelo!E{M['caja']}:J{M['caja']}))"),
    ]
    for r, (lab, f) in enumerate(items, start=5):
        put(ws, r, 1, lab)
        put(ws, r, 2, f, '#,##0.00;(#,##0.00);"-"')
        put(ws, r, 3, f'=IF(ABS(B{r})<0.01,"OK","Revisar")')
    n = 5 + len(items)
    put(ws, n, 1, "Estado general", total=True)
    put(ws, n, 2, None, total=True)
    put(ws, n, 3, f'=IF(COUNTIF(C5:C{n-1},"OK")={len(items)},"OK","Revisar")', total=True)
    rng = f"C5:C{n}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"OK"'], font=Font(color="000000")))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Revisar"'], font=Font(color="C00000", bold=True)))
    widths(ws, [66, 14, 12])
    return n


def sheet_summary(ws, M, pl, base, chk):
    title(ws, "Modelo financiero 2024-2031",
          "Empresa ficticia, datos simulados. Miles de USD")
    text(ws, 4, 1, "Escenario activo", bold=True)
    put(ws, 4, 2, "=Supuestos!D4", bold=True)
    text(ws, 5, 1, "Mes de cierre", bold=True)
    put(ws, 5, 2, "=Supuestos!D5", bold=True)
    text(ws, 6, 1, "Controles", bold=True)
    put(ws, 6, 2, f"=Controles!C{chk}", bold=True)
    ws.conditional_formatting.add("B6", CellIsRule(operator="equal", formula=['"Revisar"'], font=Font(color="C00000", bold=True)))
    header(ws, 8, ["2026", "Forecast", "Presupuesto", "Variación", "Variación %"])
    for r, (lab, k) in enumerate((("Ventas", "ventas"), ("Margen bruto", "mb"), ("Gastos operativos", "gastos"), ("EBITDA", "ebitda")), start=9):
        put(ws, r, 1, lab)
        put(ws, r, 2, f"=PL_2026!N{pl[k]}/1000", K)
        put(ws, r, 3, f"=PL_2026!O{pl[k]}/1000", K)
        put(ws, r, 4, f"=B{r}-C{r}", K)
        put(ws, r, 5, f"=D{r}/C{r}", PCT)
    put(ws, 13, 1, "Margen EBITDA %")
    put(ws, 13, 2, "=B12/B9", PCT)
    put(ws, 13, 3, "=C12/C9", PCT)
    put(ws, 13, 4, "=B13-C13", PCT)
    header(ws, 15, ["Proyección"] + [f"{y}{'A' if y < 2026 else 'E' if y == 2026 else 'P'}" for y in cfg.YEARS])
    for r, (lab, k, fm) in enumerate((("Ventas", "ventas", K), ("EBITDA", "ebitda", K), ("Margen EBITDA %", "ebitda_p", PCT),
                                      ("Utilidad neta", "neta", K), ("Deuda neta", "dn", K), ("Deuda neta / EBITDA", "dn_e", X)), start=16):
        put(ws, r, 1, lab)
        for j, y in enumerate(cfg.YEARS, start=2):
            put(ws, r, j, f"=Modelo!{YC[y]}{M[k]}", fm)
    header(ws, 23, ["Valor por escenario"] + cfg.SCENARIOS)
    for r, (lab, i, fm) in enumerate((("EBITDA 2031P", 3, K), ("Valor de la empresa (EV)", 6, K), ("Valor del patrimonio", 7, K)), start=24):
        put(ws, r, 1, lab)
        for j in range(3):
            put(ws, r, 2 + j, f"=Escenarios!{L(3+j)}{base+i}", fm)
    bar = BarChart()
    bar.add_data(Reference(ws, min_col=1, max_col=9, min_row=16), from_rows=True, titles_from_data=True)
    bar.add_data(Reference(ws, min_col=1, max_col=9, min_row=17), from_rows=True, titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=2, max_col=9, min_row=15))
    for s, c in zip(bar.series, ("BFBFBF", BLUE)):
        s.graphicalProperties.solidFill = c
    bar.gapWidth, bar.overlap = 60, 0
    style_chart(bar, "Ventas y EBITDA (miles de USD)", w=16)
    ws.add_chart(bar, "A29")
    ln = LineChart()
    ln.add_data(Reference(ws, min_col=1, max_col=9, min_row=21), from_rows=True, titles_from_data=True)
    ln.set_categories(Reference(ws, min_col=2, max_col=9, min_row=15))
    ln.series[0].graphicalProperties.line.solidFill = BLUE
    ln.series[0].smooth = False
    style_chart(ln, "Deuda neta / EBITDA (veces)", legend=False, w=16)
    ln.y_axis.number_format = "0.0"
    ws.add_chart(ln, "F29")
    widths(ws, [36] + [12.5] * 8)


def main():
    raw = {n: pd.read_csv(cfg.DATA_RAW / f"{n}.csv") for n in ("ventas", "gastos", "tipo_cambio")}
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"
    ref = sheet_assumptions(wb)
    sheet_fx(wb, raw["tipo_cambio"])
    sheet_sales(wb, raw["ventas"], ref)
    sheet_opex(wb, raw["gastos"])
    sheet_forecast(wb)
    pl = sheet_pl(wb)
    sheet_consolidation(wb)
    sheet_variance(wb)
    rows, r = {}, 5
    for key, _ in MODEL_ROWS:
        rows[key] = r
        r += 1
    sheet_assets(wb, ref, rows)
    M = sheet_model(wb, ref, pl)
    sheet_dcf(wb, ref, M)
    base = sheet_scenarios(wb, ref, M)
    chk = sheet_checks(wb, ref, M, pl, base)
    sheet_summary(ws, M, pl, base, chk)
    for s in wb:
        s.page_setup.orientation, s.page_setup.fitToWidth, s.page_setup.fitToHeight = "landscape", 1, 0 if s.title.startswith("Datos") else 1
        s.sheet_properties.pageSetUpPr.fitToPage = True
    cfg.EXCEL.parent.mkdir(parents=True, exist_ok=True)
    wb.save(cfg.EXCEL)
    return M, base


if __name__ == "__main__":
    main()
