#!/bin/sh
set -e

echo "[entrypoint] waiting for database..."
python - <<'PY'
import os, sys, time
from sqlalchemy import create_engine, text

url = os.getenv("DATABASE_URL", "sqlite:///./data/ssp.db")
for i in range(60):
    try:
        eng = create_engine(url, pool_pre_ping=True)
        with eng.connect() as c:
            c.execute(text("SELECT 1"))
        print(f"[entrypoint] database ready ({i+1}s)")
        break
    except Exception as e:
        print(f"[entrypoint] not ready: {type(e).__name__}")
        time.sleep(1)
else:
    print("[entrypoint] database unreachable, abort")
    sys.exit(1)
PY

echo "[entrypoint] checking dataset..."
NEED_LOAD=$(python - <<'PY'
import os
from sqlalchemy import create_engine, text, inspect
url = os.getenv("DATABASE_URL")
eng = create_engine(url, pool_pre_ping=True)
try:
    insp = inspect(eng)
    if "transactions" not in insp.get_table_names():
        print("1"); raise SystemExit
    with eng.connect() as c:
        n = c.execute(text("SELECT COUNT(*) FROM transactions")).scalar()
    print("1" if not n else "0")
except SystemExit:
    pass
except Exception:
    print("1")
PY
)

if [ "$NEED_LOAD" = "1" ]; then
    echo "[entrypoint] loading raw CSV into database (first run only)..."
    python scripts/load_data.py
else
    echo "[entrypoint] dataset already present, skip loading"
fi

echo "[entrypoint] starting api server..."
exec uvicorn app.main:app --host 0.0.0.0 --port 8000 --workers 2
