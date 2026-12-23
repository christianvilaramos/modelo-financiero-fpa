"""Carga los datos en SQLite y corre las consultas de la carpeta sql/."""
import sqlite3

import pandas as pd

from config import CLOSE_MONTH, DATA_RAW, DB_PATH, ROOT

TABLES = ["ventas", "gastos", "tipo_cambio", "precio_transferencia"]


def load() -> None:
    with sqlite3.connect(DB_PATH) as con:
        for t in TABLES:
            pd.read_csv(DATA_RAW / f"{t}.csv").to_sql(t, con, index=False, if_exists="replace")


def query(name: str, close: int = CLOSE_MONTH) -> pd.DataFrame:
    with sqlite3.connect(DB_PATH) as con:
        return pd.read_sql((ROOT / "sql" / name).read_text(encoding="utf-8"), con, params={"cierre": close})
