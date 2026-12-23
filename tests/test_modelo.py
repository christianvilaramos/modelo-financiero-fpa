"""Pruebas de las reglas que el modelo nunca debe romper."""
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import analysis  # noqa: E402
import config as cfg  # noqa: E402
import database  # noqa: E402
import model  # noqa: E402


@pytest.fixture(scope="module")
def fc():
    if not (cfg.DATA_RAW / "ventas.csv").exists():
        pytest.skip("Corre primero src/run_all.py")
    return model.forecast(*analysis.load_raw())


@pytest.mark.parametrize("scenario", cfg.SCENARIOS)
def test_el_balance_cuadra(fc, scenario):
    r, _ = model.run(analysis.base_2026(*fc), scenario)
    for y in cfg.YEARS:
        x = r[y]
        assets = x["caja"] + x["cxc"] + x["inv"] + x["ppe"]
        claims = x["cxp"] + x["deuda"] + x["linea"] + x["capital"] + x["resultados"]
        assert assets == pytest.approx(claims, abs=1e-6)


@pytest.mark.parametrize("scenario", cfg.SCENARIOS)
def test_la_caja_no_baja_del_minimo(fc, scenario):
    r, _ = model.run(analysis.base_2026(*fc), scenario)
    assert min(r[y]["caja"] for y in cfg.YEARS[2:]) >= cfg.PARAMS["caja_min"][1] - 1e-9


@pytest.mark.parametrize("close", range(1, cfg.CLOSE_MONTH + 1))
def test_el_puente_explica_toda_la_variacion(close):
    s, o = model.forecast(*analysis.load_raw(), close=close)
    b = model.bridge(s, o, close)
    assert sum(v for k, v in b.items() if k != "Real") == pytest.approx(b["Real"])


def test_las_eliminaciones_no_cambian_el_ebitda():
    database.load()
    e = database.query("01_consolidacion.sql").set_index("entidad").ebitda
    assert e["Eliminaciones"] == pytest.approx(0)
    assert e["Consolidado"] == pytest.approx(e[["Perú", "Chile", "Panamá"]].sum())


def test_sql_y_pandas_coinciden(fc):
    database.load()
    sql = database.query("02_puente_ebitda.sql").set_index("efecto").usd
    for k, v in model.bridge(*fc).items():
        assert sql[k] == pytest.approx(v)


def test_el_excel_coincide_con_python(fc):
    """Compara los valores guardados en el Excel (escenario Base, cierre setiembre) con el modelo en Python."""
    if not cfg.EXCEL.exists():
        pytest.skip("Corre primero src/run_all.py")
    wb = load_workbook(cfg.EXCEL, data_only=True)
    if wb["Controles"]["C5"].value is None:
        pytest.skip("El Excel todavía no tiene valores calculados")
    if (wb["Supuestos"]["C4"].value, wb["Supuestos"]["C5"].value) != (1, cfg.CLOSE_MONTH):
        pytest.skip("El Excel tiene activo otro escenario o mes de cierre")
    r, d = model.run(analysis.base_2026(*fc))
    rows = {c[0].value: c for c in wb["Modelo"].iter_rows(min_row=5, max_row=32)}
    names = {"ventas": "Ventas", "neta": "Utilidad neta", "caja": "Caja", "ppe": "Activo fijo neto", "linea": "Línea revolvente",
             "resultados": "Resultados acumulados"}
    for j, y in enumerate(cfg.YEARS):
        for k, label in names.items():
            assert rows[label][2 + j].value == pytest.approx(r[y][k], abs=1e-6), (label, y)
    assert wb["DCF"]["C27"].value == pytest.approx(d["ev"])
    assert wb["Controles"]["C13"].value == "OK"
