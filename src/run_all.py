"""Corre el caso completo: datos -> SQL -> forecast y puente -> tres estados y DCF -> gráficos -> Excel.

El Excel queda con fórmulas sin calcular: ábrelo y guárdalo una vez, o usa LibreOffice si está instalado."""
import shutil
import subprocess
import tempfile
from pathlib import Path

import numpy as np
import pandas as pd

import analysis
import build_excel
import charts
import config as cfg
import database
import generate_data
import model


def recalculate(path) -> bool:
    """Calcula las fórmulas con LibreOffice y comprueba el resultado sin tocar el archivo entregado."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        return False
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([exe, "--headless", "--convert-to", "xlsx", "--outdir", tmp, str(path)], check=True, capture_output=True)
        r = pd.read_excel(Path(tmp) / path.name, sheet_name="Controles", header=3)
    print(r.to_string(index=False))
    return True


def main() -> None:
    generate_data.main()
    database.load()
    s, o = model.forecast(*analysis.load_raw())
    b = model.bridge(s, o)
    sql = database.query("02_puente_ebitda.sql").set_index("efecto").usd
    assert np.allclose(list(b.values()), sql.loc[list(b)]), "SQL y pandas no coinciden"
    print("SQL y pandas coinciden en el puente de EBITDA.")
    b26 = analysis.base_2026(s, o)

    cfg.DATA_OUT.mkdir(parents=True, exist_ok=True)
    detail = pd.concat([pd.DataFrame(model.run(b26, sc)[0]).T.assign(escenario=sc) for sc in cfg.SCENARIOS])
    out = {"consolidacion": database.query("01_consolidacion.sql"), "puente_ebitda": sql.reset_index(),
           "gastos_acumulados": database.query("03_gastos_acumulados.sql"),
           "forecast_ventas": s[["mes", "pais", "linea", "venta_ppto", "cv_ppto", "venta", "cv"]].round(2),
           "forecast_gastos": o[["mes", "pais", "categoria", "gasto_ppto", "gasto"]].round(2),
           "prueba_forecast": analysis.backtest(*analysis.load_raw()), "sensibilidad": analysis.tornado(b26),
           "escenarios": analysis.scenario_table(b26), "proyeccion": detail.rename_axis("anio").reset_index()}
    for name, df in out.items():
        df.to_csv(cfg.DATA_OUT / f"{name}.csv", index=False)
    for k in ("puente_ebitda", "prueba_forecast", "sensibilidad", "escenarios"):
        print(f"\n{k}\n", out[k].round(3).to_string(index=False))
    charts.main(s, o, b26)
    build_excel.main()
    print()
    if not recalculate(cfg.EXCEL):
        print("Abre el Excel y guárdalo una vez para calcular las fórmulas.")


if __name__ == "__main__":
    main()
