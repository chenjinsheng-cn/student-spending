# -*- coding: utf-8 -*-
"""分析查询层。

约定：
  - 时间字段统一 CAST(ts AS TEXT) 后按位截取（'YYYY-MM' / 'HH'），
    这样同一段 SQL 在 SQLite 与 PostgreSQL 上行为一致；
  - 聚合在数据库完成（145 万行不回传），仅异常检测这类需要统计量的
    计算放到 Python，避免依赖各库不同的 STDDEV 实现；
  - 数值精度统一在 Python 侧 round，规避两种库里 ROUND(double, int) 的差异。
"""
from typing import Any

from sqlalchemy import text

from .db import engine


def _rows(sql: str, **params) -> list[dict[str, Any]]:
    with engine.connect() as conn:
        return [dict(r._mapping) for r in conn.execute(text(sql), params)]


def overview() -> dict:
    sql = """
        SELECT COUNT(*)              AS tx_count,
               SUM(amount)           AS total_amount,
               AVG(amount)           AS avg_amount,
               COUNT(DISTINCT student_id) AS student_count,
               MIN(ts)               AS first_ts,
               MAX(ts)               AS last_ts
        FROM transactions
    """
    r = _rows(sql)[0]
    stu = _rows("SELECT COUNT(*) AS n FROM students")[0]["n"]
    months = _rows(
        "SELECT COUNT(DISTINCT substr(CAST(ts AS TEXT),1,7)) AS n FROM transactions"
    )[0]["n"]
    return {
        "tx_count": int(r["tx_count"]),
        "total_amount": round(float(r["total_amount"] or 0), 2),
        "avg_amount": round(float(r["avg_amount"] or 0), 2),
        "student_count": int(r["student_count"]),
        "student_total": int(stu),
        "months": int(months),
        "per_student_month": round(float(r["total_amount"] or 0) / max(int(stu), 1) / max(int(months), 1), 2),
        "first_ts": str(r["first_ts"]),
        "last_ts": str(r["last_ts"]),
    }


def trend() -> list[dict]:
    sql = """
        SELECT substr(CAST(ts AS TEXT),1,7) AS ym,
               COUNT(*)                     AS cnt,
               SUM(amount)                  AS amt
        FROM transactions
        GROUP BY ym
        ORDER BY ym
    """
    return [
        {"ym": r["ym"], "cnt": int(r["cnt"]), "amt": round(float(r["amt"]), 2)}
        for r in _rows(sql)
    ]


def category() -> list[dict]:
    sql = """
        SELECT category,
               COUNT(*)    AS cnt,
               SUM(amount) AS amt
        FROM transactions
        GROUP BY category
        ORDER BY amt DESC
    """
    rows = _rows(sql)
    total = sum(float(r["amt"]) for r in rows) or 1.0
    return [
        {
            "category": r["category"],
            "cnt": int(r["cnt"]),
            "amt": round(float(r["amt"]), 2),
            "pct": round(float(r["amt"]) / total * 100, 1),
        }
        for r in rows
    ]


def hourly() -> list[dict]:
    sql = """
        SELECT CAST(substr(CAST(ts AS TEXT),12,2) AS INTEGER) AS h,
               COUNT(*)    AS cnt,
               SUM(amount) AS amt
        FROM transactions
        GROUP BY h
        ORDER BY h
    """
    return [
        {"hour": int(r["h"]), "cnt": int(r["cnt"]), "amt": round(float(r["amt"]), 2)}
        for r in _rows(sql)
    ]


def dept() -> list[dict]:
    sql = """
        SELECT s.dept                        AS dept,
               COUNT(DISTINCT s.student_id)  AS students,
               SUM(t.amount)                 AS amt,
               COUNT(*)                      AS cnt
        FROM transactions t
        JOIN students s ON s.student_id = t.student_id
        GROUP BY s.dept
        ORDER BY amt DESC
    """
    return [
        {
            "dept": r["dept"],
            "students": int(r["students"]),
            "amt": round(float(r["amt"]), 2),
            "per_student": round(float(r["amt"]) / max(int(r["students"]), 1), 2),
            "cnt": int(r["cnt"]),
        }
        for r in _rows(sql)
    ]


def merchant(top: int = 10) -> list[dict]:
    sql = """
        SELECT merchant,
               COUNT(*)    AS cnt,
               SUM(amount) AS amt
        FROM transactions
        GROUP BY merchant
        ORDER BY amt DESC
    """
    return [
        {"merchant": r["merchant"], "cnt": int(r["cnt"]), "amt": round(float(r["amt"]), 2)}
        for r in _rows(sql)[:top]
    ]


def payment() -> list[dict]:
    sql = """
        SELECT payment_method AS method,
               COUNT(*)       AS cnt,
               SUM(amount)    AS amt
        FROM transactions
        GROUP BY payment_method
        ORDER BY cnt DESC
    """
    rows = _rows(sql)
    total = sum(int(r["cnt"]) for r in rows) or 1
    return [
        {
            "method": r["method"],
            "cnt": int(r["cnt"]),
            "amt": round(float(r["amt"]), 2),
            "pct": round(int(r["cnt"]) / total * 100, 1),
        }
        for r in rows
    ]


def anomaly(z_threshold: float = 3.0, limit: int = 15) -> dict:
    """学生-月度消费的 z-score 异常检测。

    统计量在 Python 计算：不同数据库的 STDDEV 实现与 NULL 处理不一致，
    放在应用层可保证 SQLite / PostgreSQL 结果完全一致。
    """
    sql = """
        SELECT student_id,
               substr(CAST(ts AS TEXT),1,7) AS ym,
               SUM(amount)                  AS amt,
               COUNT(*)                     AS cnt
        FROM transactions
        GROUP BY student_id, ym
    """
    rows = _rows(sql)
    if not rows:
        return {"threshold": z_threshold, "mean": 0, "std": 0, "items": []}

    import statistics

    amts = [float(r["amt"]) for r in rows]
    mu = statistics.fmean(amts)
    sd = statistics.pstdev(amts) or 1.0

    items = []
    for r in rows:
        z = (float(r["amt"]) - mu) / sd
        if z >= z_threshold:
            items.append({
                "student_id": r["student_id"],
                "ym": r["ym"],
                "amt": round(float(r["amt"]), 2),
                "cnt": int(r["cnt"]),
                "z": round(z, 2),
            })
    items.sort(key=lambda x: -x["z"])
    return {
        "threshold": z_threshold,
        "mean": round(mu, 2),
        "std": round(sd, 2),
        "total_pairs": len(rows),
        "hits": len(items),
        "items": items[:limit],
    }
