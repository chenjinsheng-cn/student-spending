# 校园一卡通消费数据分析平台

《云计算与大数据》课程项目 · 基于云服务器容器化部署的学生消费数据分析与可视化系统。

---

## 1. 项目简介

面向高校后勤与学工部门，把校园一卡通消费流水这类**只能在校园内网产生、体量大、时效性强**的数据，
做成一条「采集 → 入库 → 分析 → 可视化」的完整链路，并以容器化方式部署在云服务器上，供管理人员按需查看。

解决三个现实问题：

| 问题 | 现状 | 本项目的做法 |
|---|---|---|
| 数据分散 | 消费流水存在一卡通系统，只能导出 Excel | 统一入库，建立结构化表与索引，提供查询接口 |
| 人工统计慢 | 每月人工汇总、做透视表，耗时且易错 | 聚合下推到数据库，145 万行 1–2 秒出结果 |
| 缺乏预警 | 异常高消费、消费骤降靠人眼发现 | z-score 自动识别学生-月度异常样本 |

---

## 2. 技术架构

```
                    ┌──────────────────────────────┐
   浏览器 / 大屏  ──► │  Nginx（可选，静态与反代）      │
                    └──────────────┬───────────────┘
                                   │ HTTP :8000
                    ┌──────────────▼───────────────┐
                    │  app 容器：FastAPI + Uvicorn   │
                    │  ├─ /api/*        分析接口     │
                    │  ├─ /static/*     ECharts 资源 │
                    │  └─ /             可视化大屏    │
                    └──────────────┬───────────────┘
                                   │ SQLAlchemy
                    ┌──────────────▼───────────────┐
                    │  db 容器：PostgreSQL 16        │
                    │  students / transactions      │
                    └──────────────────────────────┘
                                   ▲
                    ┌──────────────┴───────────────┐
                    │  data/generate.py 生成模拟数据  │
                    │  scripts/load_data.py 批量入库  │
                    └──────────────────────────────┘
```

| 环节 | 选型 | 版本 | 用途 |
|---|---|---|---|
| 开发语言 | Python | 3.12 | 全部后端代码 |
| Web 框架 | FastAPI | 0.166.0 | 异步 API、自动生成 OpenAPI 文档 |
| ORM / 连接 | SQLAlchemy | 2.1.10 | 表定义与连接池，方言无关 |
| 数据库（生产） | PostgreSQL | 16-alpine | 容器化部署，支持并发与分析查询 |
| 数据库（本地） | SQLite | 内置 | 免安装快速验证，与 PG 共用同一套 SQL |
| 可视化 | ECharts | 5.5.1 | 7 类图表，本地静态资源，无外网依赖 |
| 容器 | Docker + Compose | 24+ / v2 | 双容器编排、健康检查、数据卷持久化 |

**为什么同时支持 SQLite 与 PostgreSQL**：本地开发不必跑容器，`DATABASE_URL` 一个环境变量即可切换，
业务代码零改动。分析 SQL 全部写成两种方言都能执行的形态（见 `app/queries.py` 顶部说明）。

---

## 3. 目录结构

```
student-spending/
├── app/
│   ├── db.py            # 表定义、引擎工厂、方言适配
│   ├── queries.py       # 8 个分析查询（聚合下推 + z-score）
│   └── main.py          # FastAPI 路由、健康检查、静态资源
├── data/
│   ├── generate.py      # 模拟数据生成器（固定种子，可复现）
│   └── raw/             # students.csv / transactions.csv
├── scripts/
│   ├── load_data.py     # CSV → 数据库，建表建索引
│   └── entrypoint.sh    # 容器启动：等库 → 判断是否需入库 → 起服务
├── web/
│   ├── index.html       # 可视化大屏（原生 JS + ECharts）
│   └── assets/
│       └── echarts.min.js
├── docs/                # 运行截图等证据材料
├── Dockerfile
├── docker-compose.yml
├── requirements.txt
└── README.md
```

---

## 4. 快速开始

### 4.1 本地开发（SQLite，无需 Docker）

```bash
python -m venv .venv
.venv\Scripts\activate          # Windows
pip install -r requirements.txt

# 1) 生成模拟数据（约 40 秒，145 万条）
python data/generate.py

# 2) 入库
set DATABASE_URL=sqlite:///./data/ssp.db
python scripts/load_data.py

# 3) 启动
uvicorn app.main:app --host 127.0.0.1 --port 8000
```

浏览器打开 <http://127.0.0.1:8000/> ，接口文档在 <http://127.0.0.1:8000/docs> 。

### 4.2 Docker 部署（PostgreSQL）

```bash
docker compose up -d --build
docker compose ps
docker compose logs -f app
```

首次启动时 `entrypoint.sh` 会等待数据库就绪、检测 `transactions` 是否为空，
为空则自动执行一次全量入库，随后启动 2 个 Uvicorn worker。第二次启动会跳过入库。

停止与清理：

```bash
docker compose down            # 保留数据卷
docker compose down -v         # 连数据卷一起删
```

---

## 5. API 一览

| 方法 | 路径 | 说明 |
|---|---|---|
| GET | `/health` | 健康检查，返回运行时长与数据库信息 |
| GET | `/api/overview` | 总览：总金额、笔数、学生数、人均月消费 |
| GET | `/api/trend` | 月度消费趋势（金额 + 笔数） |
| GET | `/api/category` | 消费类别构成与占比 |
| GET | `/api/hourly` | 24 小时消费分布 |
| GET | `/api/dept` | 院系消费对比（总量 / 人均） |
| GET | `/api/merchant?top=N` | 商户消费排行 |
| GET | `/api/payment` | 支付方式占比 |
| GET | `/api/anomaly?z=3&limit=15` | z-score 异常消费样本 |

所有接口均为只读，无写操作，不接收用户输入拼接进 SQL。

---

## 6. 数据集说明

`data/generate.py` 生成，非真实数据，用于教学演示。

| 项目 | 规模 |
|---|---|
| 学生 | 1,500 人，6 个院系，4 个年级 |
| 时间跨度 | 2024-09-01 ~ 2026-06-30，4 个学期 |
| 消费流水 | 约 145 万条 |
| 总金额 | 约 2,355 万元 |
| 类别 | 餐饮 / 超市 / 生活 / 学习 / 医疗 |
| 字段 | 交易号、学号、时间、学期、类别、子类、金额、商户、支付方式 |

生成模型刻画的规律：

- **学期周期**：开学前两周消费抬升 25%，期末下降 12%
- **周末效应**：在校消费下降 18%
- **时段分布**：早餐 7–8 点、午餐 11–13 点、晚餐 17–19 点为高峰
- **院系差异**：经管类人均消费高于外语类（乘子 1.10 vs 0.92）
- **双十一**：11 月超市类金额上浮 20%–90%
- **异常样本**：随机 18 名学生，随机月份消费放大 3–6 倍，用于验证检测算法

固定随机种子 `20241116`，任何人重跑都能得到完全一致的数据。

---

## 7. 部署到云服务器

以阿里云 ECS（Ubuntu 22.04）为例：

```bash
# 1) 安装 Docker
curl -fsSL https://get.docker.com | sh
sudo usermod -aG docker $USER && newgrp docker

# 2) 上传项目（或用 git clone）
scp -r student-spending root@<公网IP>:/opt/

# 3) 启动
cd /opt/student-spending
docker compose up -d --build

# 4) 安全组放行 8000 端口，浏览器访问
http://<公网IP>:8000/
```

生产环境建议再加一层 Nginx 反向代理并配置 HTTPS，同时把 PostgreSQL 端口保持在容器网络内、不对外暴露。

---

## 8. 常见问题

**Q：`docker compose up` 后 app 一直重启？**
先看 `docker compose logs app`。最常见是数据库未就绪，`entrypoint.sh` 会重试 60 秒；超时说明 `db` 容器没起来。

**Q：本地 SQLite 和容器 PostgreSQL 结果不一致？**
两边走的都是同一份 SQL，差异通常来自浮点求和顺序。金额统一保留两位小数，聚合值允许末位差异。

**Q：数据量能撑多大？**
当前 145 万行、SQLite 335 MB，主要分析接口 1–2 秒。再上一个量级需要给 `transactions` 加分区表或改用列存（如 ClickHouse）。
## 部署前配置数据库口令

数据库口令通过环境变量注入，不写入版本库：

```bash
cp .env.example .env
# 编辑 .env，把 POSTGRES_PASSWORD 改成你自己的口令
docker compose up -d
```

`.env` 已在 `.gitignore` 中排除。