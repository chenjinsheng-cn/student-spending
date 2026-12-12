# -*- coding: utf-8 -*-
"""数据库连接与表定义。

同时支持 SQLite（本地开发）与 PostgreSQL（Docker / 云服务器），
通过环境变量 DATABASE_URL 切换，业务代码不做任何改动。
"""
import os

from sqlalchemy import (
    Column, DateTime, Float, Index, MetaData, String, Table, create_engine
)

DATABASE_URL = os.getenv("DATABASE_URL", "sqlite:///./data/ssp.db")

metadata = MetaData()

students = Table(
    "students", metadata,
    Column("student_id", String(20), primary_key=True),
    Column("dept", String(40), nullable=False),
    Column("grade", String(10), nullable=False),
    Column("gender", String(4)),
    Column("dorm", String(10)),
    Column("propensity", Float),
)

transactions = Table(
    "transactions", metadata,
    Column("transaction_id", String(16), primary_key=True),
    Column("student_id", String(20), nullable=False),
    Column("ts", DateTime, nullable=False),
    Column("semester", String(16)),
    Column("category", String(10)),
    Column("sub_category", String(20)),
    Column("amount", Float, nullable=False),
    Column("merchant", String(40)),
    Column("payment_method", String(10)),
)

Index("ix_tx_ts", transactions.c.ts)
Index("ix_tx_student", transactions.c.student_id)
Index("ix_tx_category", transactions.c.category)
Index("ix_tx_semester", transactions.c.semester)


def make_engine(url: str = None):
    url = url or DATABASE_URL
    kwargs = {"pool_pre_ping": True, "future": True}
    if url.startswith("sqlite"):
        kwargs["connect_args"] = {"check_same_thread": False}
    return create_engine(url, **kwargs)


engine = make_engine()
