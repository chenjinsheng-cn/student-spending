# -*- coding: utf-8 -*-
"""生成模拟的校园一卡通消费数据集。

设计目标：
  1. 数据形态贴近真实校园一卡通流水（学生、终端、时段、类别、支付方式）
  2. 埋入可分析的结构：学期内周期性、开学/期末峰值、院系差异、双十一异常
  3. 埋入少量真实异常样本（个别学生某月消费突增），供异常检测模块使用
  4. 固定随机种子，结果可复现

输出：
  data/raw/students.csv       学生基础信息
  data/raw/transactions.csv   消费流水
"""
import numpy as np
import pandas as pd
from pathlib import Path
from datetime import date, timedelta

SEED = 20241116
N_STUDENTS = 1500
OUT = Path(__file__).resolve().parent / "raw"
OUT.mkdir(parents=True, exist_ok=True)

rng = np.random.default_rng(SEED)

# ---------------- 学期定义（4 个学期，2024-2025 与 2025-2026 学年） ----------------
SEMESTERS = [
    ("2024-2025-1", date(2024, 9, 1), date(2025, 1, 15)),
    ("2024-2025-2", date(2025, 2, 24), date(2025, 7, 4)),
    ("2025-2026-1", date(2025, 9, 1), date(2026, 1, 16)),
    ("2025-2026-2", date(2026, 2, 23), date(2026, 6, 30)),
]

# ---------------- 学生基础信息 ----------------
DEPTS = [
    ("计算机科学与技术", 0.20, 1.05),
    ("软件工程",         0.18, 1.00),
    ("信息管理",         0.12, 0.95),
    ("国际经济与贸易",   0.18, 1.10),
    ("会计学",           0.17, 1.08),
    ("英语",             0.15, 0.92),
]
DEPT_NAMES = [d[0] for d in DEPTS]
DEPT_PROB = np.array([d[1] for d in DEPTS])
DEPT_PROB = DEPT_PROB / DEPT_PROB.sum()
DEPT_FACTOR = {d[0]: d[2] for d in DEPTS}

GRADES = ["2021级", "2022级", "2023级", "2024级"]

students = pd.DataFrame({
    "student_id": [f"2021{i:06d}" for i in range(N_STUDENTS)],
    "dept": rng.choice(DEPT_NAMES, size=N_STUDENTS, p=DEPT_PROB),
    "grade": rng.choice(GRADES, size=N_STUDENTS, p=[0.25, 0.25, 0.25, 0.25]),
    "gender": rng.choice(["男", "女"], size=N_STUDENTS, p=[0.48, 0.52]),
    "dorm": rng.choice([f"{b}栋" for b in range(1, 13)], size=N_STUDENTS),
})
# 每个学生的消费倾向（对数正态，右侧长尾 = 少量高消费学生）
students["propensity"] = rng.lognormal(mean=0.0, sigma=0.35, size=N_STUDENTS)
students["propensity"] *= students["dept"].map(DEPT_FACTOR).to_numpy()
students.to_csv(OUT / "students.csv", index=False, encoding="utf-8-sig")
print(f"students: {len(students)}")

# ---------------- 消费类别定义 ----------------
# (类别, 子类, 概率, 金额下界, 金额上界, 发生时段)
CATS = [
    ("餐饮", "早餐",     0.18, 3.0,  12.0),
    ("餐饮", "午餐",     0.26, 8.0,  26.0),
    ("餐饮", "晚餐",     0.24, 8.0,  28.0),
    ("餐饮", "夜宵",     0.06, 5.0,  18.0),
    ("超市", "日用品",   0.09, 5.0,  85.0),
    ("生活", "水电充值", 0.03, 20.0, 120.0),
    ("生活", "洗衣",     0.03, 3.0,   8.0),
    ("生活", "快递代收", 0.04, 0.5,   3.0),
    ("学习", "打印复印", 0.04, 1.0,  22.0),
    ("学习", "图书超期", 0.005, 0.5,   6.0),
    ("医疗", "校医院",   0.004, 8.0, 180.0),
]
CAT_KEYS = [(c[0], c[1]) for c in CATS]
CAT_PROB = np.array([c[2] for c in CATS]); CAT_PROB = CAT_PROB / CAT_PROB.sum()
CAT_LO = np.array([c[3] for c in CATS])
CAT_HI = np.array([c[4] for c in CATS])

# 消费时段偏好（小时 -> 权重），用于让流水时间分布贴近真实
HOUR_WEIGHT = np.array([
    0.2, 0.1, 0.05, 0.05, 0.1, 0.3,   # 0-5
    1.5, 6.0, 5.0, 1.2, 1.0, 5.5,     # 6-11
    9.0, 3.0, 1.2, 1.0, 1.5, 4.5,     # 12-17
    7.5, 4.0, 3.0, 2.5, 2.0, 1.2,     # 18-23
], dtype=float)
HOUR_WEIGHT = HOUR_WEIGHT / HOUR_WEIGHT.sum()
MERCHANTS = {
    "餐饮": [("第一食堂", 0.32), ("第二食堂", 0.25), ("第三食堂", 0.18), ("教工餐厅", 0.06), ("西区食堂", 0.19)],
    "超市": [("校园超市A", 0.45), ("校园超市B", 0.33), ("便利店C", 0.22)],
    "生活": [("后勤服务大厅", 0.42), ("洗衣房", 0.34), ("快递驿站", 0.24)],
    "学习": [("图书馆打印中心", 0.58), ("教学楼自助打印", 0.42)],
    "医疗": [("校医院", 1.0)],
}

# ---------------- 逐学期逐日生成 ----------------
rows = []
abnormal_boost = {}   # 埋点：student_id -> (月份 key, 倍数)
picked = rng.choice(N_STUDENTS, size=18, replace=False)
for idx in picked:
    m = rng.integers(0, 4)
    abnormal_boost[students.loc[idx, "student_id"]] = (m, float(rng.uniform(3.0, 6.0)))

for sem_name, d0, d1 in SEMESTERS:
    days = (d1 - d0).days + 1
    day_list = [d0 + timedelta(days=i) for i in range(days)]
    for i, day in enumerate(day_list):
        is_weekend = day.weekday() >= 5
        # 学期内节奏：开学前两周与考试周消费抬升/下降
        progress = i / max(days - 1, 1)
        if progress < 0.07:
            season = 1.25      # 开学采购
        elif progress > 0.88:
            season = 0.88      # 期末离校
        else:
            season = 1.0
        if is_weekend:
            season *= 0.82     # 周末在校消费下降

        # 当日有多少学生产生消费（约 88% 学生每天至少一笔）
        active = rng.random(N_STUDENTS) < (0.88 * season)
        idxs = np.flatnonzero(active)
        if idxs.size == 0:
            continue
        # 每人生成 0-5 笔（泊松，均值随 propensity 与季节）
        lam = 2.1 * season * students["propensity"].to_numpy()[idxs]
        n_tx = rng.poisson(lam)
        n_tx = np.clip(n_tx, 0, 6)
        total = int(n_tx.sum())
        if total == 0:
            continue
        sid_rep = np.repeat(idxs, n_tx)
        sid = students["student_id"].to_numpy()[sid_rep]

        cat_idx = rng.choice(len(CATS), size=total, p=CAT_PROB)
        # 金额：区间内三角分布，偏向中低值
        lo = CAT_LO[cat_idx]; hi = CAT_HI[cat_idx]
        amount = lo + (hi - lo) * rng.beta(1.6, 2.4, size=total)
        # 11 月双十一超市峰值
        if day.month == 11:
            mask = np.array([CAT_KEYS[c][0] == "超市" for c in cat_idx])
            if mask.any():
                amount[mask] *= rng.uniform(1.2, 1.9, size=mask.sum())

        hour = rng.choice(24, size=total, p=HOUR_WEIGHT)
        minute = rng.integers(0, 60, size=total)
        second = rng.integers(0, 60, size=total)
        ts = [
            f"{day.isoformat()} {int(h):02d}:{int(m):02d}:{int(s):02d}"
            for h, m, s in zip(hour, minute, second)
        ]

        # 商户按类别批量抽样（每类内部有权重，使各食堂/超市之间出现真实差异）
        cat_names = np.array([CAT_KEYS[c][0] for c in cat_idx])
        merchant_arr = np.empty(total, dtype=object)
        for c1 in np.unique(cat_names):
            sel = np.flatnonzero(cat_names == c1)
            names = [m[0] for m in MERCHANTS[c1]]
            w = np.array([m[1] for m in MERCHANTS[c1]]); w = w / w.sum()
            merchant_arr[sel] = rng.choice(names, size=sel.size, p=w)

        for k in range(total):
            c1, c2 = CAT_KEYS[cat_idx[k]]
            rows.append((
                sem_name, sid[k], ts[k], c1, c2,
                round(float(amount[k]), 2),
                merchant_arr[k],
                rng.choice(["校园卡", "微信", "支付宝"], p=[0.62, 0.23, 0.15]),
            ))

tx = pd.DataFrame(rows, columns=[
    "semester", "student_id", "ts", "category", "sub_category",
    "amount", "merchant", "payment_method",
])
tx["ts"] = pd.to_datetime(tx["ts"])
tx = tx.sort_values("ts").reset_index(drop=True)
tx.insert(0, "transaction_id", [f"T{i:09d}" for i in range(1, len(tx) + 1)])

# ---------------- 应用异常埋点 ----------------
if abnormal_boost:
    key = tx["student_id"] + "|" + tx["ts"].dt.to_period("M").astype(str)
    month_keys = [f"{m}" for m in tx["ts"].dt.to_period("M").unique()]
    for sid, (mi, mult) in abnormal_boost.items():
        target_month = month_keys[mi % len(month_keys)]
        mask = (tx["student_id"] == sid) & (tx["ts"].dt.to_period("M").astype(str) == target_month)
        if mask.any():
            tx.loc[mask, "amount"] = (tx.loc[mask, "amount"] * mult).round(2)

tx.to_csv(OUT / "transactions.csv", index=False, encoding="utf-8-sig")

# ---------------- 摘要 ----------------
print(f"transactions: {len(tx):,}")
print(f"时间范围: {tx['ts'].min()} ~ {tx['ts'].max()}")
print(f"总金额: {tx['amount'].sum():,.2f} 元")
print(f"人均学期消费: {tx['amount'].sum() / (N_STUDENTS * 4):,.2f} 元")
print()
print("类别分布：")
g = tx.groupby("category").agg(笔数=("transaction_id", "count"), 金额=("amount", "sum"))
g["金额占比%"] = (g["金额"] / g["金额"].sum() * 100).round(1)
print(g.to_string())
print()
print("月度金额（前 8 个月）：")
m = tx.set_index("ts").resample("ME")["amount"].sum()
print(m.head(8).to_string())
