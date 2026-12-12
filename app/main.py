# -*- coding: utf-8 -*-
"""FastAPI 应用入口。

启动：
    uvicorn app.main:app --host 0.0.0.0 --port 8000
"""
import os
import time
from pathlib import Path

from fastapi import FastAPI, Query
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

from . import queries

ROOT = Path(__file__).resolve().parent.parent
WEB = ROOT / "web"
START = time.time()

app = FastAPI(
    title="学生消费数据分析平台",
    description="基于云计算部署的校园一卡通消费数据分析与可视化服务",
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

app.mount("/static", StaticFiles(directory=str(WEB / "assets")), name="static")


@app.get("/", include_in_schema=False)
def index():
    return FileResponse(str(WEB / "index.html"))


@app.get("/health", tags=["运维"])
def health():
    """健康检查，供容器编排与负载均衡探活使用。"""
    return {
        "status": "ok",
        "uptime_sec": round(time.time() - START, 1),
        "database": os.getenv("DATABASE_URL", "sqlite:///./data/ssp.db").split("@")[-1],
    }


@app.get("/api/overview", tags=["分析"])
def api_overview():
    return queries.overview()


@app.get("/api/trend", tags=["分析"])
def api_trend():
    return queries.trend()


@app.get("/api/category", tags=["分析"])
def api_category():
    return queries.category()


@app.get("/api/hourly", tags=["分析"])
def api_hourly():
    return queries.hourly()


@app.get("/api/dept", tags=["分析"])
def api_dept():
    return queries.dept()


@app.get("/api/merchant", tags=["分析"])
def api_merchant(top: int = Query(10, ge=1, le=50)):
    return queries.merchant(top)


@app.get("/api/payment", tags=["分析"])
def api_payment():
    return queries.payment()


@app.get("/api/anomaly", tags=["分析"])
def api_anomaly(
    z: float = Query(3.0, ge=1.0, le=10.0, description="z-score 阈值"),
    limit: int = Query(15, ge=1, le=100),
):
    return queries.anomaly(z, limit)
