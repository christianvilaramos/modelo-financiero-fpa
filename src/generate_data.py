"""Genera el presupuesto 2026, los reales hasta el mes de cierre y los tipos de cambio. Datos simulados."""
import numpy as np
import pandas as pd

from config import (CLOSE_MONTH, COUNTRIES, DATA_RAW, DEV_COST, DEV_OPEX, DEV_PRICE, DEV_VOLUME, FX_ACTUAL, FX_BUDGET,
                    LINES, OPEX_BUDGET, SALES_BUDGET, SEASONALITY, SEED, TRANSFER_USD, UNIT_COST_PEN)


def main() -> None:
    rng = np.random.default_rng(SEED)
    sales, opex, fx = [], [], []
    for m in range(1, 13):
        real = m <= CLOSE_MONTH
        for c, cur in COUNTRIES.items():
            fx.append((m, c, cur, FX_BUDGET[c], FX_ACTUAL[c][m - 1] if real else None))
            dec = 0 if cur == "CLP" else 2
            for ln in LINES:
                kg, price = SALES_BUDGET[(c, ln)]
                kg_b = round(kg * SEASONALITY[ln][m - 1], -1)
                cost = UNIT_COST_PEN[ln]
                row = [m, c, ln, kg_b, price, cost, None, None, None]
                if real:
                    row[6] = round(kg_b * (1 + DEV_VOLUME[(c, ln)] + rng.normal(0, .035)), -1)
                    row[7] = round(price * (1 + DEV_PRICE[ln] + rng.normal(0, .008)), dec)
                    # el costo del cacao sube a lo largo del año
                    row[8] = round(cost * (1 + DEV_COST[ln] * (0.5 + m / 9) + rng.normal(0, .006)), 2)
                sales.append(row)
            for cat, amount in OPEX_BUDGET[c].items():
                # marketing se concentra en campañas; el resto es parejo
                w = ([.07, .09, .07, .07, .10, .07, .08, .07, .07, .09, .10, .12] if cat == "Marketing" else [1 / 12] * 12)
                b = round(amount * w[m - 1])
                r = round(b * (1 + DEV_OPEX.get((c, cat), 0) + rng.normal(0, .02))) if real else None
                opex.append((m, c, cat, b, r))
    DATA_RAW.mkdir(parents=True, exist_ok=True)
    pd.DataFrame(sales, columns=["mes", "pais", "linea", "kg_ppto", "precio_ppto_ml", "costo_ppto_pen", "kg_real",
                                 "precio_real_ml", "costo_real_pen"]).to_csv(DATA_RAW / "ventas.csv", index=False)
    pd.DataFrame(opex, columns=["mes", "pais", "categoria", "gasto_ppto_ml", "gasto_real_ml"]).to_csv(
        DATA_RAW / "gastos.csv", index=False)
    pd.DataFrame(fx, columns=["mes", "pais", "moneda", "tc_ppto", "tc_real"]).to_csv(
        DATA_RAW / "tipo_cambio.csv", index=False)
    pd.DataFrame(TRANSFER_USD.items(), columns=["linea", "precio_transferencia_usd"]).to_csv(
        DATA_RAW / "precio_transferencia.csv", index=False)


if __name__ == "__main__":
    main()
