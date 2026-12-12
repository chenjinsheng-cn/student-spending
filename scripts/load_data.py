# -*- coding: utf-8 -*-
"""把 raw CSV 导入数据库。

用法：
    set DATABASE_URL=sqlite:///./data/ssp.db
    python scripts/load_data.py

    set DATABASE_URL=postgresql+psycopg2://ssp:ssp@localhost:5432/ssp
    python scripts/load_data.py
"""
import os
import sys
import time
from pathlib import Path

import pandas as pd
from sqlalchemy import text

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from app.db import engine, metadata, students, transactions  # noqa: E402

RAW = ROOT / "data" / "raw"


def main():
    t0 = time.time()
    print(f"engine: {engine.url}")

    metadata.drop_all(engine)
    metadata.create_all(engine)
    print("schema created")

    s = pd.read_csv(RAW / "students.csv")
    s.to_sql("students", engine, if_exists="append", index=False)
    print(f"students loaded: {len(s):,}  ({time.time() - t0:.1f}s)")

    tx = pd.read_csv(RAW / "transactions.csv")
    tx["ts"] = pd.to_datetime(tx["ts"])
    tx.to_sql("transactions", engine, if_exists="append", index=False, chunksize=200_000)
    print(f"transactions loaded: {len(tx):,}  ({time.time() - t0:.1f}s)")

    with engine.connect() as conn:
        n = conn.execute(text("SELECT COUNT(*) FROM transactions")).scalar()
        total = conn.execute(text("SELECT SUM(amount) FROM transactions")).scalar()
    print(f"verify: rows={n:,}  amount={total:,.2f}")
    print(f"done in {time.time() - t0:.1f}s")


if __name__ == "__main__":
    main()
