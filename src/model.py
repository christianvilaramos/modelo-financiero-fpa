"""El mismo modelo del Excel, escrito en Python. Sirve de control independiente y para las sensibilidades."""
import copy

import pandas as pd

import config as cfg


# --- 2026: forecast y variaciones -------------------------------------------------------------------------
def forecast(sales, opex, fx, close=cfg.CLOSE_MONTH):
    """Reales hasta el cierre; después, presupuesto por el ritmo de cumplimiento acumulado de cada fila."""
    rate = fx.copy()
    last = rate[rate.mes == close].set_index("pais")["tc_real"]
    rate["tc"] = rate.tc_real.where(rate.mes <= close, rate.pais.map(last))
    pen = rate[rate.pais == "Perú"].set_index("mes")
    s = sales.merge(rate[["mes", "pais", "tc_ppto", "tc"]], on=["mes", "pais"])
    s["pen_ppto"], s["pen"] = s.mes.map(pen.tc_ppto), s.mes.map(pen.tc)
    y = s[s.mes <= close].assign(pp=lambda d: d.kg_real * d.precio_ppto_ml, pr=lambda d: d.kg_real * d.precio_real_ml,
                                 cp=lambda d: d.kg_real * d.costo_ppto_pen, cr=lambda d: d.kg_real * d.costo_real_pen)
    a = y.groupby(["pais", "linea"])[["kg_ppto", "kg_real", "pp", "pr", "cp", "cr"]].sum()
    a = pd.DataFrame({"r_kg": a.kg_real / a.kg_ppto, "r_precio": a.pr / a.pp, "r_costo": a.cr / a.cp}).reset_index()
    s = s.merge(a, on=["pais", "linea"])
    real = s.mes <= close
    s["kg"] = s.kg_real.where(real, s.kg_ppto * s.r_kg)
    s["precio"] = s.precio_real_ml.where(real, s.precio_ppto_ml * s.r_precio)
    s["costo"] = s.costo_real_pen.where(real, s.costo_ppto_pen * s.r_costo)
    s["venta_ppto"], s["cv_ppto"] = s.kg_ppto * s.precio_ppto_ml / s.tc_ppto, s.kg_ppto * s.costo_ppto_pen / s.pen_ppto
    s["venta"], s["cv"] = s.kg * s.precio / s.tc, s.kg * s.costo / s.pen
    o = opex.merge(rate[["mes", "pais", "tc_ppto", "tc"]], on=["mes", "pais"])
    b = o[o.mes <= close].groupby(["pais", "categoria"])[["gasto_ppto_ml", "gasto_real_ml"]].sum()
    b = (b.gasto_real_ml / b.gasto_ppto_ml).rename("r").reset_index()
    o = o.merge(b, on=["pais", "categoria"])
    o["ml"] = o.gasto_real_ml.where(o.mes <= close, o.gasto_ppto_ml * o.r)
    o["gasto_ppto"], o["gasto"] = o.gasto_ppto_ml / o.tc_ppto, o.ml / o.tc
    return s, o


def bridge(s, o, close=cfg.CLOSE_MONTH):
    """Puente de EBITDA acumulado, presupuesto a real. Los efectos suman exactamente la diferencia."""
    s, o = s[s.mes <= close], o[o.mes <= close]
    margin = s.precio_ppto_ml / s.tc_ppto - s.costo_ppto_pen / s.pen_ppto
    vol_mix = ((s.kg - s.kg_ppto) * margin).sum()
    vol = (s.kg.sum() - s.kg_ppto.sum()) * (s.kg_ppto * margin).sum() / s.kg_ppto.sum()
    return {
        "Presupuesto": (s.venta_ppto - s.cv_ppto).sum() - o.gasto_ppto.sum(),
        "Volumen": vol, "Mezcla": vol_mix - vol,
        "Precio": (s.kg * (s.precio - s.precio_ppto_ml) / s.tc_ppto).sum(),
        "Costo unitario": -(s.kg * (s.costo - s.costo_ppto_pen) / s.pen_ppto).sum(),
        "Gastos": -((o.ml - o.gasto_ppto_ml) / o.tc_ppto).sum(),
        "Tipo de cambio": ((s.kg * s.precio * (1 / s.tc - 1 / s.tc_ppto)).sum()
                           - (s.kg * s.costo * (1 / s.pen - 1 / s.pen_ppto)).sum()
                           - (o.ml * (1 / o.tc - 1 / o.tc_ppto)).sum()),
        "Real": (s.venta - s.cv).sum() - o.gasto.sum(),
    }


# --- 2024-2031: tres estados y DCF ------------------------------------------------------------------------
def history():
    """Balances 2024 y 2025 a partir de los resultados históricos. La caja cierra el flujo."""
    h, d, r = cfg.HIST, cfg.COMMON, {}
    t, i = cfg.PARAMS["impuesto"][1], cfg.PARAMS["i_prestamo"][1]
    days = {2024: (55, 82, 45), 2025: (54, 81, 46)}
    s23, c23 = 15_600, 9_450
    nwc = s23 * 55 / 365 + c23 * 82 / 365 - c23 * 45 / 365
    cash, ppe, debt = h["caja_2023"], h["ppe_2023"], h["deuda_2023"]
    ret = round(cash + nwc + ppe - debt - h["capital"])
    nwc = round(nwc)
    for y in (2024, 2025):
        s, c, g, dep = cfg.HIST_PL[y]
        intr = round(debt * i)
        tax = round((s - c - g - dep - intr) * t)
        ni = s - c - g - dep - intr - tax
        ar, inv, ap = (round(s * days[y][0] / 365), round(c * days[y][1] / 365), round(c * days[y][2] / 365))
        new = ar + inv - ap
        cash += ni + dep - (new - nwc) - h["capex"][y] - h["amort"][y] - h["dividendos"][y]
        ppe += h["capex"][y] - dep
        debt -= h["amort"][y]
        ret += ni - h["dividendos"][y]
        nwc = new
        r[y] = dict(ventas=s, costo=c, gastos=g, dep=dep, interes=intr, impuesto=tax, neta=ni, cxc=ar, inv=inv, cxp=ap,
                    caja=cash, ppe=ppe, deuda=debt, linea=0, capital=h["capital"], resultados=ret,
                    capex=h["capex"][y], amort=h["amort"][y], dividendos=h["dividendos"][y])
    # el redondeo de la apertura se absorbe en resultados acumulados
    for y in (2024, 2025):
        b = r[y]
        gap = b["caja"] + b["cxc"] + b["inv"] + b["ppe"] - b["cxp"] - b["deuda"] - b["capital"] - b["resultados"]
        assert abs(gap) <= 1
        b["resultados"] += gap
    return r


def defaults(scenario="Base"):
    p = {k: v[1] for k, v in cfg.PARAMS.items()} | {k: v[1] for k, v in cfg.DCF.items()}
    p |= {k: dict(zip(cfg.PROJ, v[1][scenario])) for k, v in cfg.DRIVERS.items()}
    p |= {k: dict(zip(cfg.YEARS[2:], v[2])) for k, v in cfg.COMMON.items()}
    return copy.deepcopy(p)


def three_statements(base26, p):
    """base26: ventas, costo y gastos 2026 en miles de USD (salen del forecast)."""
    r = history()
    ppe25, capexs = r[2025]["ppe"], {}
    for y in cfg.YEARS[2:]:
        a = r[y - 1]
        x = {}
        if y == 2026:
            x["ventas"], x["costo"], x["gastos"] = base26
        else:
            x["ventas"] = a["ventas"] * (1 + p["vol"][y]) * (1 + p["precio"][y])
            x["costo"] = a["costo"] * (1 + p["vol"][y]) * (1 + p["costo"][y])
            x["gastos"] = a["gastos"] * (1 + p["var_gasto"] * p["vol"][y]) * (1 + p["gasto"][y])
        x["capex"] = p["capex_m"][y] + p["capex_e"][y]
        x["dep"] = ((ppe25 / p["vida_exist"]) if y - 2025 <= p["vida_exist"] else 0) + sum(
            c / p["vida_nueva"] for v, c in capexs.items() if v < y <= v + p["vida_nueva"])
        capexs[y] = x["capex"]
        x["ebitda"] = x["ventas"] - x["costo"] - x["gastos"]
        x["ebit"] = x["ebitda"] - x["dep"]
        x["interes"] = a["deuda"] * p["i_prestamo"] + a["linea"] * p["i_linea"]
        x["impuesto"] = max(0, (x["ebit"] - x["interes"]) * p["impuesto"])
        x["neta"] = x["ebit"] - x["interes"] - x["impuesto"]
        x["cxc"], x["inv"] = x["ventas"] * p["dso"][y] / 365, x["costo"] * p["dio"][y] / 365
        x["cxp"] = x["costo"] * p["dpo"][y] / 365
        x["d_nwc"] = (x["cxc"] + x["inv"] - x["cxp"]) - (a["cxc"] + a["inv"] - a["cxp"])
        x["amort"] = min(p["amort"][y], a["deuda"])
        x["dividendos"] = max(0, a["neta"]) * p["payout"][y]
        pre = (a["caja"] + x["neta"] + x["dep"] - x["d_nwc"] - x["capex"] - x["amort"] - x["dividendos"] - a["linea"])
        x["linea"] = max(0, p["caja_min"] - pre)
        x["caja"] = pre + x["linea"]
        x["ppe"] = a["ppe"] + x["capex"] - x["dep"]
        x["deuda"] = a["deuda"] - x["amort"]
        x["capital"], x["resultados"] = a["capital"], a["resultados"] + x["neta"] - x["dividendos"]
        x["fcf"] = x["ebit"] - max(0, x["ebit"] * p["impuesto"]) + x["dep"] - x["capex"] - x["d_nwc"]
        r[y] = x
    return r


def wacc(p):
    beta = p["beta"] * (1 + (1 - p["impuesto"]) * p["wd"] / (1 - p["wd"]))
    ke = p["rf"] + beta * p["erp"] + p["pais"] + p["tamano"]
    return ke * (1 - p["wd"]) + p["kd"] * (1 - p["impuesto"]) * p["wd"]


def dcf(r, p, w=None):
    """Valor al 31/12/2026, con flujos a mitad de año."""
    w = wacc(p) if w is None else w
    pv = sum(r[y]["fcf"] / (1 + w) ** (y - 2026 - .5) for y in cfg.PROJ)
    e = r[2031]["ebit"]
    fcf_n = (e - max(0, e * p["impuesto"])) * (1 + p["g"]) * (1 - p["g"] / p["ronic"])
    tv = fcf_n / (w - p["g"]) / (1 + w) ** 4.5
    net = r[2026]["deuda"] + r[2026]["linea"] - r[2026]["caja"]
    return {"wacc": w, "vp_flujos": pv, "vp_terminal": tv, "ev": pv + tv, "deuda_neta": net, "equity": pv + tv - net}


def run(base26, scenario="Base", **shift):
    """shift: suma puntos a un parámetro o a todos los años de una serie. Ej.: run(b, precio=-0.01)."""
    p = defaults(scenario)
    for k, d in shift.items():
        p[k] = {y: v + d for y, v in p[k].items()} if isinstance(p[k], dict) else p[k] + d
    r = three_statements(base26, p)
    return r, dcf(r, p)
