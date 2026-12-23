"""Gráficos del caso para el README."""
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

import analysis
import config as cfg
import model

GRAY, BLUE, ORANGE, RED, GREEN = "#a6a6a6", "#1f3864", "#000000", "#c00000", "#7f7f7f"
INK, MUTED = "#2b2f36", "#5f6773"
plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 10, "axes.spines.top": False, "axes.spines.right": False,
    "axes.titleweight": "normal", "axes.titlesize": 11, "axes.titlelocation": "left", "figure.dpi": 150,
    "axes.edgecolor": "#c9ced6", "xtick.color": MUTED, "ytick.color": MUTED,
})


def save(fig, name):
    cfg.CHARTS.mkdir(parents=True, exist_ok=True)
    fig.tight_layout()
    fig.savefig(cfg.CHARTS / name, bbox_inches="tight")
    plt.close(fig)


def bridge(b):
    fig, ax = plt.subplots(figsize=(8.5, 4.3))
    run = 0
    for i, (k, v) in enumerate(b.items()):
        v = v / 1e3
        total = k in ("Presupuesto", "Real")
        low = 0 if total else min(run, run + v)
        ax.bar(i, abs(v), bottom=low, color=BLUE if total else GREEN if v > 0 else RED, width=.62)
        ax.text(i, low + abs(v) + 25, f"{v:,.0f}" if total else f"{v:+,.0f}", ha="center", fontsize=9, color=INK)
        run = v if total else run + v
    ax.set_xticks(range(len(b)), [k.replace(" ", "\n") for k in b])
    ax.set_ylabel("Miles de USD")
    ax.set_ylim(0, 2_850)
    ax.set_title("EBITDA enero-setiembre 2026: presupuesto a real")
    save(fig, "01_puente_ebitda.png")


def monthly(s, o):
    m = range(1, 13)
    e = [analysis.ebitda(s, o, [i]) / 1e3 for i in m]
    b = [((s[s.mes == i].venta_ppto - s[s.mes == i].cv_ppto).sum() - o[o.mes == i].gasto_ppto.sum()) / 1e3 for i in m]
    fig, ax = plt.subplots(figsize=(8.5, 4))
    ax.bar([i for i in m if i <= cfg.CLOSE_MONTH], e[:cfg.CLOSE_MONTH], color=BLUE, width=.6, label="Real")
    ax.bar([i for i in m if i > cfg.CLOSE_MONTH], e[cfg.CLOSE_MONTH:], color="#b4bfd1", width=.6, label="Forecast")
    ax.plot(m, b, color=ORANGE, marker="o", ms=4, lw=1.6, label="Presupuesto")
    ax.set_xticks(list(m), cfg.MONTHS)
    ax.set_ylabel("EBITDA, miles de USD")
    ax.set_ylim(0, max(b) * 1.25)
    ax.legend(frameon=False, ncol=3, loc="upper left")
    ax.set_title("EBITDA mensual 2026")
    save(fig, "02_forecast_mensual.png")


def scenarios(b26):
    fig, axes = plt.subplots(1, 2, figsize=(9.5, 4))
    for sc, c in zip(cfg.SCENARIOS, (BLUE, GREEN, RED)):
        r, _ = model.run(b26, sc)
        ys = cfg.YEARS[2:]
        axes[0].plot(ys, [r[y]["ebitda"] / 1e3 for y in ys], color=c, marker="o", ms=4)
        axes[0].text(2031.1, r[2031]["ebitda"] / 1e3, sc, color=c, va="center", fontsize=9)
        axes[1].plot(ys, [r[y]["linea"] / 1e3 for y in ys], color=c, marker="o", ms=4)
        axes[1].text(2031.1, r[2031]["linea"] / 1e3 + (.12 if sc != "Adverso" else 0), sc, color=c, va="center", fontsize=9)
    for ax, t in zip(axes, ("EBITDA", "Uso de la línea revolvente")):
        ax.set_title(t)
        ax.set_ylabel("Millones de USD")
        ax.set_xlim(2025.8, 2032.4)
        ax.set_ylim(bottom=0)
        ax.set_xticks(cfg.YEARS[2:])
        ax.grid(axis="y", color="#eceef1", lw=.8)
    save(fig, "03_escenarios.png")


def tornado(t):
    d = t.iloc[::-1]
    fig, ax = plt.subplots(figsize=(8.5, 4))
    y = range(len(d))
    for col, c, lab in (("baja", GRAY, "Si el supuesto baja"), ("sube", BLUE, "Si el supuesto sube")):
        v = d[col] / 1e3
        ax.barh(list(y), v, color=c, height=.55, label=lab)
        for i, x in enumerate(v):
            ax.text(x + (.08 if x > 0 else -.08), i, f"{x:+.1f}", va="center", ha="left" if x > 0 else "right", fontsize=8, color=INK)
    lim = d[["baja", "sube"]].abs().max().max() / 1e3 * 1.18
    ax.set_xlim(-lim, lim)
    ax.axvline(0, color=INK, lw=.8)
    ax.set_yticks(list(y), d.supuesto, fontsize=9)
    ax.set_xlabel("Cambio en el valor de la empresa, millones de USD")
    ax.legend(frameon=False, loc="lower right", fontsize=8)
    ax.set_title("Sensibilidad del EV, escenario base")
    save(fig, "04_sensibilidad.png")


def main(s, o, b26):
    bridge(model.bridge(s, o))
    monthly(s, o)
    scenarios(b26)
    tornado(analysis.tornado(b26))
