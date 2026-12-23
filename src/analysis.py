"""Análisis que acompañan al modelo: prueba retrospectiva del forecast y sensibilidad del valor."""
import pandas as pd

import config as cfg
import model


def load_raw():
    return tuple(pd.read_csv(cfg.DATA_RAW / f"{n}.csv") for n in ("ventas", "gastos", "tipo_cambio"))


def base_2026(s, o):
    return s.venta.sum() / 1e3, s.cv.sum() / 1e3, o.gasto.sum() / 1e3


def ebitda(s, o, months):
    s, o = s[s.mes.isin(months)], o[o.mes.isin(months)]
    return (s.venta - s.cv).sum() - o.gasto.sum()


def backtest(sales, opex, fx):
    """Con lo que se sabía en cada cierre, ¿qué tan bien se habría proyectado el EBITDA de los meses que faltaban
    hasta setiembre? Compara el método de ritmo con asumir que se vuelve al presupuesto."""
    last = cfg.CLOSE_MONTH
    s9, o9 = model.forecast(sales, opex, fx, last)
    out = []
    for close in range(2, last):
        rest = range(close + 1, last + 1)
        s, o = model.forecast(sales, opex, fx, close)
        real, pace = ebitda(s9, o9, rest), ebitda(s, o, rest)
        sb, ob = s9[s9.mes.isin(rest)], o9[o9.mes.isin(rest)]
        bud = (sb.venta_ppto - sb.cv_ppto).sum() - ob.gasto_ppto.sum()
        out.append({"cierre": close, "meses_proyectados": last - close, "ebitda_real_usd": real, "ebitda_ritmo_usd": pace,
                    "ebitda_ppto_usd": bud, "error_ritmo_pct": pace / real - 1, "error_ppto_pct": bud / real - 1})
    return pd.DataFrame(out)


SHOCKS = [("precio", "Precio: ±1 punto por año", .01), ("costo", "Costo unitario: ±1 punto por año", .01),
          ("wacc", "WACC: ±1 punto", .01), ("vol", "Volumen: ±1 punto por año", .01),
          ("gasto", "Inflación de gastos: ±1 punto por año", .01), ("g", "Crecimiento a perpetuidad: ±0.5 puntos", .005),
          ("dio", "Inventario: ±10 días", 10)]


def tornado(b26):
    """Cambio en el EV base al mover un supuesto a la vez, en miles de USD."""
    r0, d0 = model.run(b26)
    out = []
    for key, label, step in SHOCKS:
        ev = []
        for sign in (-1, 1):
            if key == "wacc":
                ev.append(model.dcf(r0, model.defaults(), d0["wacc"] + sign * step)["ev"])
            elif key == "dio":           # solo los años proyectados; 2026 queda igual
                p = model.defaults()
                p["dio"] = {y: v + (sign * step if y > 2026 else 0) for y, v in p["dio"].items()}
                ev.append(model.dcf(model.three_statements(b26, p), p)["ev"])
            else:
                ev.append(model.run(b26, **{key: sign * step})[1]["ev"])
        out.append({"supuesto": label, "baja": ev[0] - d0["ev"], "sube": ev[1] - d0["ev"]})
    t = pd.DataFrame(out)
    t["rango"] = (t.sube - t.baja).abs()
    return t.sort_values("rango", ascending=False).reset_index(drop=True)


def scenario_table(b26):
    rows = []
    for sc in cfg.SCENARIOS:
        r, d = model.run(b26, sc)
        rows.append({"escenario": sc, "ventas_2031": r[2031]["ventas"], "ebitda_2031": r[2031]["ebitda"],
                     "margen_2031": r[2031]["ebitda"] / r[2031]["ventas"], "fcf_acumulado": sum(r[y]["fcf"] for y in cfg.PROJ),
                     "linea_maxima": max(r[y]["linea"] for y in cfg.PROJ),
                     "deuda_neta_ebitda_max": max((r[y]["deuda"] + r[y]["linea"] - r[y]["caja"]) / r[y]["ebitda"] for y in cfg.PROJ),
                     "ev": d["ev"], "equity": d["equity"]})
    return pd.DataFrame(rows)
