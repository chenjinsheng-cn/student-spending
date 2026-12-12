# -*- coding: utf-8 -*-
"""按模板生成课程报告。

流程：复制模板 → 清理（写作指导 / 填空下划线 / 占位段落）→ 填封面与摘要 → 插入正文 → 填表 → 保存。
全部在副本上操作，保留模板的字体、字号、页边距与页眉页脚。

用法：
    python docs/build_report.py
"""
import copy
import re
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(r"C:\Users\Lenovo\Desktop\云计算大作业")
SRC = BASE / "王琳—云计算与大数据课程报告模板_参考版式.docx"
OUT = BASE / "课程报告-基于云计算的学生消费数据分析与可视化.docx"
FIG_DIR = BASE / "student-spending" / "docs" / "figures"

PH = "（根据项目实际填写，删除提示文字后提交）"

# 模板自带的写作指导段落（提交前必须删除）
GUIDE_MARKERS = [
    "（中文摘要建议",
    "(Write an English abstract",
    "说明项目面向的实际场景",
    "把项目目标写成可检查的结果",
    "列出系统或项目需要实现的主要功能",
    "插入本组实际采用的系统架构图",
    "用流程图说明用户操作流程",
    "本章是报告重点",
    "展示项目代码目录结构",
    "按模块逐项描述",
    "按实际执行顺序说明部署步骤",
    "本章必须提供实际运行证据",
    "插入真实截图并配文字说明",
    "如项目涉及性能或数据处理",
    "逐项对照第一章的项目目标",
    "本表用于核实每位成员的实际工作",
    "本附录是项目验收的重要依据",
    "可附核心代码片段",
    "可附测试日志",
]


# ---------------------------------------------------------------- 内容
ABSTRACT_ZH = (
    "本报告设计并实现了一套基于云计算架构的学生消费数据分析与可视化平台，面向高校后勤与学工管理场景。"
    "校园一卡通每天产生数万条消费记录，覆盖食堂、超市、水电、洗衣、打印等多个场景，这些数据体量大、"
    "只产生于校园内网、且时效性强，但现有处理方式依赖月末人工导出 Excel 汇总，周期长、易出错、无法多维下钻。"
    "针对上述问题，项目构建了从数据建模、批量入库、多维聚合分析到可视化呈现的完整链路：使用 Python 与 "
    "FastAPI 实现分析服务，以 PostgreSQL 存储约 145 万条消费流水，采用 ECharts 完成前端可视化，"
    "并通过 Docker Compose 编排应用与数据库两个容器，最终部署于云服务器对外提供服务。"
    "系统实现总览统计、月度趋势、类别构成、时段分布、院系对比、商户排行、支付方式与异常消费检测共 8 类分析能力，"
    "关键接口在全量数据上响应时间为 0.4 至 4 秒，其中 7 个在 3 秒内。测试表明系统功能完整、数据一致性良好，可支撑日常管理分析需求。"
    "报告同时讨论了数据规模继续增长时的性能瓶颈与改进方向。"
)

ABSTRACT_EN = (
    "This report presents the design and implementation of a cloud-deployed platform for analyzing and "
    "visualizing student consumption data. Targeting the daily management needs of university logistics and "
    "student affairs departments, the project addresses the problem that campus card transaction records are "
    "large in volume, generated only inside the campus network, and highly time-sensitive, while current "
    "practice relies on manual monthly spreadsheet aggregation that is slow, error-prone and hard to drill down. "
    "The system establishes a complete pipeline from data modeling and batch ingestion to multi-dimensional "
    "aggregation and visual presentation. The analysis service is built with Python and FastAPI, approximately "
    "1.45 million transaction records are stored in PostgreSQL, visualization is implemented with ECharts, and "
    "the application and database are orchestrated with Docker Compose and deployed on a cloud server. "
    "Eight analytical capabilities are provided, covering overview statistics, monthly trends, category "
    "composition, hourly distribution, departmental comparison, merchant ranking, payment method breakdown and "
    "anomaly detection. Key endpoints respond within 0.4 to 4 seconds over the full dataset, with seven of them under 3 seconds."
)

CH1_1 = [
    "本项目面向高校后勤管理部门与学工部门的日常管理场景。校园一卡通系统每天产生数万条消费记录，"
    "覆盖食堂、超市、水电充值、洗衣、打印复印、校医院等多个消费场景。这些数据同时具备三个特征："
    "一是体量大，一个学年即可产生百万级流水；二是只能在校园内网产生，外部系统无法直接获取；"
    "三是时效性强，异常高消费与消费骤降需要在数天内被发现才具备管理价值。",

    "目前的管理方式存在明显不足。后勤部门通常在月末从一卡通系统导出 Excel，人工汇总成若干张报表后下发。"
    "这种方式带来三个问题：其一，汇总周期长，异常情况往往在事后才被察觉；其二，人工透视表容易出错，"
    "且难以回答“某院系学生本月消费结构发生了什么变化”这类需要多维交叉的问题；其三，报表是静态的，"
    "管理人员无法按需下钻或按条件筛选。",

    "因此，把消费流水做成一条可查询、可交互、可预警的数据链路，并以云服务方式提供给管理人员按需访问，"
    "是本项目要解决的核心问题。选择云计算方案而非本地部署，主要出于三点考虑：其一，数据分析任务具有明显的"
    "波峰波谷，按需启停的云主机比固定工作站更经济；其二，容器化部署使环境依赖固化，避免“换一台机器就跑不起来”；"
    "其三，公网访问能力使管理人员无需进入机房即可查看结果。",
]

CH1_2 = [
    "本项目把目标拆解为三项可检查的交付结果，每项均对应可核验的证据，见表 1-1。"
    "目标的设定遵循“可验证”原则：不使用“提升管理效率”一类无法度量的表述，"
    "而是落到可截图、可运行、可复现的具体状态上。",
]

CH1_3 = [
    "截至报告提交，三项既定目标均已实现。系统在本地与云服务器两种环境下均可运行，"
    "两种环境共用同一套业务代码，仅通过 DATABASE_URL 环境变量切换数据库方言。"
    "交付成果的完成情况见表 1-2。",
]

CH2_1 = [
    "系统功能按“数据—分析—呈现—运维”四条线组织，共 5 项功能需求。"
    "功能划分的依据是数据流向：先由入库模块把原始流水变为可查询的结构化数据，"
    "再由分析接口完成聚合计算，最后由前端把结果呈现为图表；运维接口独立于业务之外，用于部署探活。"
    "各功能的输入、处理与输出见表 2-1。",
]

CH2_2 = [
    "系统采用经典的三层结构，但把“计算”显式下沉到数据库层，这是本项目的关键设计决策。"
    "全量流水约 145 万行，若把原始数据读入应用进程再用 Python 聚合，单次查询需要传输数百兆数据，"
    "响应时间会达到数十秒；而把 GROUP BY 下推到 PostgreSQL，利用索引与执行计划优化，"
    "同样的结果只需 1 至 4 秒。因此本项目确立一条原则：能在数据库完成的聚合不回传应用层，"
    "仅异常检测这类需要跨行统计量（均值、标准差）的计算放在应用层完成，"
    "以避免依赖不同数据库各异的 STDDEV 实现。",

    "系统共两个容器。app 容器内置 FastAPI 应用与静态资源，对外暴露 8000 端口；db 容器运行 PostgreSQL 16，"
    "仅在 Docker 内部网络可达，不映射到宿主机。这一设计使数据库不暴露于公网，"
    "外部攻击面收敛为单一 HTTP 服务。两个容器通过 compose 的 depends_on 与 healthcheck 建立启动顺序依赖，"
    "确保应用不会在数据库就绪前启动。总体技术架构见图 2-1。",
]

CH2_3 = [
    "数据处理流程分为离线与在线两条链路。离线链路负责把原始 CSV 变为可分析的结构化数据："
    "数据生成脚本按校园消费规律建模产出流水 → 入库脚本建表建索引并批量写入 → 数据进入可查询状态。"
    "在线链路负责响应用户请求：浏览器发起 HTTP 请求 → FastAPI 路由接收 → 查询层拼装 SQL 并下推到数据库 → "
    "结果以 JSON 返回 → 前端 ECharts 渲染为图表。两条链路的分界点是数据库，"
    "这也是为什么入库脚本与查询接口可以独立演进。业务与数据流程见图 2-2。",

    "容器启动时的流程值得单独说明。app 容器的入口脚本按三步执行：先轮询数据库连通性，最多等待 60 秒；"
    "再检查 transactions 表是否为空，为空则执行一次全量入库，非空则跳过；最后启动 Uvicorn 服务。"
    "这一设计使 docker compose up 成为真正的单命令部署，首次启动自动初始化数据，重复启动不会重复导入。",
]

CH2_4 = [
    "技术选型的核心依据是“在满足需求的前提下减少运行环境的不确定性”。"
    "选择 FastAPI 而非 Flask 或 Django，是因为其原生异步支持与自动生成的 OpenAPI 文档在联调与演示时更直观；"
    "选择 PostgreSQL 而非 MySQL，是因为窗口函数与分析型查询能力更强，且 16 版容器镜像体积较小；"
    "选择 ECharts 而非前端框架自绘，是因为图表类型完备且可直接以静态资源引入，无需构建工具链；"
    "选择 Docker Compose 而非 Kubernetes，是因为两容器规模下 K8s 的运维成本远超收益。"
    "各环节的技术选型与用途见表 2-2。",
]

TECH_TABLE = [
    ("开发语言/框架", "Python 3.12 + FastAPI 0.166", "3.12 / 0.166.0", "实现分析 API、静态资源服务与健康检查"),
    ("数据库/存储", "PostgreSQL 16（容器）/ SQLite（本地）", "16-alpine", "存储学生信息与 145 万条消费流水，承担聚合计算"),
    ("计算/处理组件", "SQLAlchemy 2.1 + pandas 3.1", "2.1.10 / 3.1.2", "表定义与连接池；CSV 解析与批量入库"),
    ("部署/运行平台", "Docker 24 + Docker Compose v2", "24+ / v2", "双容器编排、健康检查、数据卷持久化"),
    ("其他组件", "ECharts 5.5 / Uvicorn", "5.5.1 / 0.38", "前端可视化；ASGI 服务器，2 worker 运行"),
]

GOALS = [
    ("G1", "完成一套可在浏览器访问的消费数据分析平台，包含总览、月度趋势、类别构成、时段分布、院系对比、商户排行、支付方式与异常检测共 8 类分析视图",
     "图 4-1 大屏截图 / 公网访问地址"),
    ("G2", "将约 145 万条消费流水入库并建立索引，关键分析接口在全量数据上响应时间不超过 3 秒",
     "表 4-2 接口响应记录 / 图 4-2 容器状态"),
    ("G3", "以容器化方式部署到云服务器，实现公网访问与数据卷持久化，重复部署可复现",
     "图 4-3 部署证据 / 附录 A 复现步骤"),
]

DELIVERY = [
    ("可运行程序或系统", "☑ 是　□ 否", "公网地址与图 4-1 大屏截图；本地可用 uvicorn 直接启动"),
    ("源码仓库/项目文件", "☑ 是　□ 否", "附录 A 仓库地址；目录结构与说明见 3.2"),
    ("部署与运行说明", "☑ 是　□ 否", "附录 A；deploy/deploy.sh 一键部署脚本"),
    ("测试与验证材料", "☑ 是　□ 否", "第四章表 4-1 测试用例、图 4-1 至 4-3 证据截图"),
]

FUNCS = [
    ("F1", "消费总览统计", "输入时间范围；聚合全量流水，输出总金额、总笔数、学生数、人均月消费、笔均金额", "高"),
    ("F2", "多维分布分析", "输入维度（月 / 类别 / 时段 / 院系 / 商户 / 支付方式）；分组聚合后输出金额与笔数分布", "高"),
    ("F3", "异常消费检测", "按学生-月度聚合金额，计算 z-score，输出超过阈值（默认 3）的样本及其偏离倍率", "中"),
    ("F4", "可视化大屏", "接收各分析接口 JSON，在浏览器渲染为 7 类图表与异常明细表", "高"),
    ("F5", "健康检查与运维", "探测服务运行时长与数据库连通性，供容器编排与负载均衡探活使用", "低"),
]


# ================================================================ 第三章
CH3_1 = [
    "项目存在两套运行环境：开发环境与生产环境。开发环境为本机 Windows 11，"
    "使用 SQLite 作为数据库以便快速迭代，免去每次启动容器的时间开销；"
    "生产环境为阿里云轻量应用服务器，运行 Alibaba Cloud Linux 3.2104，"
    "以 Docker Compose 编排应用与数据库两个容器。两套环境共用同一份业务代码，"
    "仅通过 DATABASE_URL 环境变量切换数据库方言，这也是第三章后续所有实现能"
    "“一次开发、两处运行”的前提。环境配置见表 3-1。",
]

ENV_TABLE = [
    ("操作系统", "开发 Windows 11 22621；运行 Alibaba Cloud Linux 3.2104 U12 (OpenAnolis)", "云端内核 5.10.134"),
    ("CPU/内存/磁盘", "2 vCPU / 2 GiB / ESSD 40 GiB", "阿里云轻量应用服务器，华东1杭州"),
    ("开发语言及版本", "Python 3.12.5", "容器内 3.12-slim"),
    ("框架/依赖", "FastAPI 0.166.0、SQLAlchemy 2.1.10、pandas 3.1.2、psycopg2-binary 2.9.10、Uvicorn 0.38.0", "见 requirements.txt"),
    ("云平台/服务器规格", "阿里云轻量应用服务器，200 Mbps 峰值带宽，公网 IP 101.37.89.183", "包年实例，服务期至 2027 年 1 月，覆盖答辩与查重周期"),
    ("其他软件/工具", "Docker 26.1.3、PostgreSQL 16-alpine、ECharts 5.5.1", "三个镜像合计 909 MB（应用 483 + 数据库 307 + 基础 119）"),
]

CH3_2 = [
    "项目按“数据—应用—呈现—部署”四层组织目录，每一层职责单一，"
    "因此入库脚本、查询接口与前端页面可以独立演进。核心目录与模块职责见表 3-2。",
]

DIR_TABLE = [
    ("app/", "db.py 定义表结构与引擎工厂（SQLite/PostgreSQL 双方言）；queries.py 存放 8 个分析查询；main.py 提供 FastAPI 路由、健康检查与静态资源挂载", "自主开发"),
    ("data/", "generate.py 为数据生成器；raw/ 存放生成的 CSV（transactions.csv 136 MB）", "自主开发"),
    ("scripts/", "load_data.py 负责建表建索引与批量入库；entrypoint.sh 为容器启动脚本", "自主开发"),
    ("web/", "index.html 为大屏页面；assets/echarts.min.js 为本地化的图表库", "自主开发的页面，第三方图表库"),
    ("deploy/", "deploy.sh 一键部署脚本；package.ps1 打包脚本；DEPLOY.md 部署说明", "自主开发"),
    ("Dockerfile / docker-compose.yml", "应用镜像定义与双容器编排", "自主开发"),
    ("README.md", "项目说明、快速开始、API 一览与故障排查", "自主编写"),
]

CH3_3_INTRO = [
    "本节选取三个最能体现设计取舍的模块展开：数据入库、分析查询、可视化呈现。"
    "每个模块说明功能目标、输入输出、实现逻辑、对应源码位置与运行结果；"
    "其余支撑文件（如 db.py 的表定义）在相应位置引用，不单独展开。",
]

CH3_3_1 = [
    "功能目标是按真实校园消费规律生成一份规模足够大、结构足够真实的数据集，并高效写入数据库。"
    "输入为随机种子（固定 20241116，保证可复现），输出为 students.csv（1,500 行）与 "
    "transactions.csv（1,451,786 行，136 MB）。",

    "实现上分两步。生成阶段用 numpy 向量化构造：先定义 4 个学期的起止日期，"
    "再按“学生 × 日”展开，每日以泊松分布决定每人消费笔数（均值随个人消费倾向与季节因子浮动），"
    "最后按小时权重表分配消费时刻。为了让数据具备可分析的规律，脚本刻意埋入五类结构："
    "开学前两周消费抬升 25%、期末下降 12%、周末下降 18%、11 月超市类因双十一上浮 20%–90%、"
    "以及随机 18 名学生在其随机月份被放大 3–6 倍，作为异常检测的验证样本。"
    "入库阶段用 pandas 分块读取（chunksize=200,000）配合 SQLAlchemy 的 to_sql 写入，"
    "并在建表时同步建立 5 个索引（ts、student_id、category、semester、amount）。",

    "运行结果为云服务器上首次入库耗时 143.8 秒，写入 1,451,786 行、合计 23,548,856.19 元，"
    "校验语句返回值与生成值完全一致。该过程由容器入口脚本自动触发，无需人工介入。",
]

CH3_3_2 = [
    "功能目标是把 8 类分析需求转化为可在两种数据库上一致执行的 SQL，并把聚合计算下推到数据库。"
    "输入为 HTTP 查询参数（时间范围、维度、z 阈值），输出为结构化 JSON。",

    "实现上有两个关键决策。第一，时间字段统一用 CAST(ts AS TEXT) 后按位截取，"
    "例如 substr(CAST(ts AS TEXT),1,7) 取年月、substr(...,12,2) 取小时，"
    "这样同一段 SQL 在 SQLite 与 PostgreSQL 上行为完全一致，避免了方言分支。"
    "第二，异常检测所需的均值与标准差放在应用层用 statistics 模块计算，"
    "而不是用数据库的 STDDEV —— 因为不同数据库对 NULL 的处理与函数名不一致，"
    "放在应用层可以保证两边结果逐位相同。",

    "查询层共 8 个函数：overview、trend、category、hourly、dept、merchant、payment、anomaly。"
    "前 7 个是纯聚合查询，全部下推；anomaly 先由 SQL 聚合出“学生-月度”共 31,470 条记录，"
    "再在应用层计算 z-score 并筛选超阈值样本。",

    "运行结果为阈值取 3 时，31,470 个学生-月度组合中有 126 个被判为异常，"
    "最高 z 值为 21.52（某学生 2024 年 11 月消费 10,110.98 元、119 笔），"
    "与生成阶段埋入的 18 个异常样本方向一致。",
]

CH3_3_3 = [
    "功能目标是把分析结果呈现为可直接阅读的图表，并保证在断网或内网环境下也能正常渲染。"
    "输入为各分析接口返回的 JSON，输出为 7 类图表与 1 张明细表。",

    "实现上采用原生 JavaScript 而非前端框架，原因是本项目页面只有一个，"
    "引入 React 或 Vue 的构建链会显著增加部署复杂度。图表库选择 ECharts，"
    "关键在于把它下载为本地静态资源（web/assets/echarts.min.js，1.0 MB）而不是走 CDN —— "
    "这样容器内不需要外网即可渲染，截图与演示不会因网络波动而出现空白图。",

    "页面结构与数据流：顶部 6 个指标卡读取 /api/overview；中部依次为月度趋势（折线叠加柱状、双 Y 轴）、"
    "类别构成（环形）、24 小时分布（柱状，高峰时段自动高亮）、院系人均（横向条形）、"
    "商户排行（横向条形）、异常监测表（读取 /api/anomaly）。"
    "所有请求并发发起，任一接口失败时在页面顶部显示错误提示而不阻塞其余图表。",
]

CH3_4 = [
    "部署采用“上传压缩包 + 一键脚本”的方式，全过程可重复。表 3-3 记录实际执行顺序、"
    "命令与真实结果。需要说明的是，首次部署时脚本中的镜像加速地址已失效，"
    "实际执行时改用了可用源，该问题记录在 4.5 节。",
]

DEPLOY_TABLE = [
    ("环境准备", "打包并上传：scp student-spending.tar.gz root@101.37.89.183:/root/", "19.6 MB，16.6 秒完成", "成功"),
    ("依赖安装/镜像构建", "docker compose build", "基础镜像 119 MB + 依赖安装约 8 分钟", "成功，应用镜像 483 MB"),
    ("服务启动/任务提交", "docker compose up -d", "ssp-db 先 healthy，ssp-app 随后启动", "两容器均 healthy"),
    ("访问/结果检查", "curl http://127.0.0.1:8000/health", "{\"status\":\"ok\",\"database\":\"db:5432/ssp\"}", "成功"),
]

CH3_5 = [
    "服务对外暴露单一 HTTP 端口，访问入口见表 3-4。数据库端口 5432 仅在 Docker 内部网络可达，"
    "不映射到宿主机，因此外部攻击面收敛为一个只读的 HTTP 服务；"
    "云平台防火墙仅放行 22（SSH）与 8000（应用）两个端口。",
]

ACCESS_TABLE = [
    ("源码仓库URL", "（见附录 A，随报告提交压缩包）"),
    ("演示/访问URL", "http://101.37.89.183:8000/"),
    ("测试账号", "无需登录，所有接口为只读公开访问"),
    ("启动命令", "docker compose up -d"),
    ("默认端口/访问路径", "8000；/ 为可视化大屏，/docs 为 Swagger 接口文档"),
]

# ================================================================ 第四章
CH4_1 = [
    "测试在云服务器真实环境进行，配置为 2 vCPU / 2 GiB / ESSD 40 GiB，"
    "系统 Alibaba Cloud Linux 3.2104，Docker 26.1.3，PostgreSQL 16-alpine。"
    "测试数据为项目自行生成的模拟数据集：1,500 名学生、4 个学期、1,451,786 条消费流水，"
    "时间跨度 2024-09-01 至 2026-06-30，合计 23,548,856.19 元。"
    "该数据集由 data/generate.py 以固定随机种子 20241116 生成，任何人重跑均可得到完全一致的结果；"
    "它不是真实的学生消费记录，数据生成逻辑与字段含义见 3.3.1 节。",
]

CH4_2 = [
    "功能测试覆盖四个方面：页面可用性、接口正确性、数据一致性、服务健康状态。"
    "测试用例与结果见表 4-1，证据编号对应 4.3 节的截图。",
]

TEST_TABLE = [
    ("T01", "浏览器访问 http://101.37.89.183:8000/", "页面完整加载，7 类图表与异常表均渲染出数据", "页面正常，6 个指标卡与 7 图全部有数据", "图 4-1"),
    ("T02", "GET /api/overview", "返回总金额、笔数、学生数等汇总字段", "tx_count=1451786，total_amount=23548856.19", "图 4-2"),
    ("T03", "GET /api/anomaly?z=3&limit=5", "返回 z≥3 的学生-月度异常样本", "hits=126，首条 z=21.52（2024-11，10110.98 元）", "图 4-1 表格"),
    ("T04", "GET /health", "返回服务状态与数据库连通性", "{\"status\":\"ok\",\"database\":\"db:5432/ssp\"}", "表 4-3 日志"),
]

CH4_3 = [
    "本节提供三类真实运行证据：公网访问的可视化大屏、Swagger 接口文档、容器与数据状态。"
    "三张图均为云服务器部署完成后实时采集，未做任何后期拼接或美化。",

    "图 4-1 是在本机浏览器访问公网地址 http://101.37.89.183:8000/ 的整页截图，"
    "图中 6 个指标卡、6 类图表与底部异常明细表全部有数据。"
    "图 4-2 是同一服务自动生成的 Swagger 文档页。",

    "图 4-3 是登录云服务器后执行命令的真实终端输出，依次为："
    "docker compose ps（容器状态）、docker stats（资源占用）、"
    "psql 聚合查询（数据规模）与 curl /health（健康检查）。"
    "截图中 ssp-app 与 ssp-db 均显示 healthy，数据行数 1,451,786 与金额 23,548,856.19 元"
    "同第四章表 4-1、表 4-2 的记录一致。",
]

CH4_4 = [
    "性能评估选取接口响应时间与容器资源占用两类指标。测试条件：服务端本地回环调用"
    "（curl 127.0.0.1:8000），每接口连续两轮取稳定值，数据库已建立 7 个索引并完成 ANALYZE。"
    "测量结果见表 4-2。",
]

PERF_TABLE = [
    ("overview（总览聚合）", "curl 计时，服务端回环，两轮", "2.54 s / 2.56 s", "全表 COUNT+SUM，受 2 核 CPU 限制"),
    ("trend（月度趋势）", "同上", "1.20 s / 1.21 s", "按月分组，21 个分组"),
    ("category（类别构成）", "同上", "0.45 s / 0.45 s", "5 个分组，索引覆盖"),
    ("hourly（时段分布）", "同上", "1.21 s / 1.17 s", "24 个分组"),
    ("dept（院系对比）", "同上", "3.96 s / 4.03 s", "145 万行 JOIN 1,500 行，CPU 密集"),
    ("merchant（商户排行）", "同上", "0.47 s / 0.44 s", "10 个分组"),
    ("payment（支付方式）", "同上", "0.49 s / 0.43 s", "3 个分组"),
    ("anomaly（异常检测）", "同上", "1.09 s / 1.12 s", "31,470 行聚合 + 应用层 z-score"),
]

CH4_4_EXTRA = [
    "资源占用方面，ssp-app 常驻内存 165 MiB（占限额 8.82%），ssp-db 262 MiB（14.03%），"
    "两容器合计不足 500 MiB，2 GiB 机型仍有充足余量；系统盘占用 6.9 GB / 40 GB。",

    "需要说明的是，本节数据是调优后的结果。首次部署完成时，overview 接口耗时 6.50 s、"
    "anomaly 接口 6.37 s，明显偏慢。定位到两个原因：一是 transactions 表缺少 amount 列索引，"
    "SUM(amount) 触发全表堆扫描；二是 PostgreSQL 默认 shared_buffers 仅 128 MB，"
    "对 145 万行数据偏小。为 amount 列补建索引并调整 shared_buffers、work_mem、"
    "effective_cache_size、random_page_cost 后，anomaly 降至 1.09 s（降幅 83%），"
    "overview 降至 2.54 s（降幅 61%）。dept 接口因涉及大表与小表的哈希连接，"
    "受限于 2 核 CPU 未明显改善，这一项列入第五章的改进方向。",
]

CH4_5 = [
    "部署与测试过程中遇到三个实际故障，定位过程与解决措施见表 4-3。"
    "三个问题都不是代码逻辑错误，而是运行环境与云平台配置导致，"
    "这也说明容器化并不能消除环境差异，只是把差异集中到了少数几个配置点上。",
]

ISSUE_TABLE = [
    ("docker compose build 报 Could not find a version that satisfies the requirement fastapi==0.166.0 (from versions: none)",
     "并非版本不存在。在容器内用阿里云源查询可正常列出 0.166.0；实际问题是指定的清华 PyPI 镜像在容器网络内不可达，pip 请求失败后静默返回空版本列表",
     "把 Dockerfile 的 PIP_INDEX_URL 改为 https://mirrors.aliyun.com/pypi/simple/ 后重建",
     "依赖安装成功，镜像构建通过"),
    ("镜像构建时 dial tcp: lookup docker.mirrors.ustc.edu.cn: no such host",
     "daemon.json 中配置的 USTC 镜像加速器已停止服务，域名无法解析",
     "逐个测试 daocloud、1ms.run、阿里云 registry 三个源，改 daemon.json 并重启 Docker",
     "python:3.12-slim 拉取成功，耗时 76 s"),
    ("公网访问 8000 端口超时，SSH 22 端口正常",
     "轻量应用服务器默认防火墙只放行 80/443/22/ICMP，未放行 8000",
     "在控制台防火墙页面添加规则：TCP 8000，来源 0.0.0.0/0",
     "公网 http://101.37.89.183:8000/ 可正常访问"),
]

CH4_6 = [
    "对照第一章表 1-1 设定的三项验收目标，逐项核对完成情况，见表 4-4。"
    "三项中两项完全达标，G2 的“3 秒以内”目标在 dept 接口上未达成，已如实记录。",
]

ACCEPT_TABLE = [
    ("G1", "☑ 通过　□ 部分完成　□ 未完成", "图 4-1 大屏截图，8 类分析视图全部渲染", "公网可直接访问"),
    ("G2", "☑ 部分完成　□ 未完成", "表 4-2 记录 8 个接口耗时，7 个在 3 s 内", "dept 接口 4.03 s，未达 3 s 目标"),
    ("G3", "☑ 通过　□ 部分完成　□ 未完成", "容器状态两容器 healthy；附录 A 复现步骤", "deploy.sh 可重复执行"),
]

# ================================================================ 第五章
CH5_1 = [
    "项目最终交付了一套可在公网访问的消费数据分析平台，运行在阿里云轻量应用服务器上，"
    "包含应用与数据库两个容器，均已通过健康检查。核心成果包括四项："
    "一是按真实规律建模生成的 145 万条消费流水数据集，固定随机种子，完全可复现；"
    "二是 8 个分析接口，聚合计算下推到数据库，在同一份 SQL 上同时兼容 SQLite 与 PostgreSQL；"
    "三是 7 类图表加 1 张异常明细表的可视化大屏，图表库本地化，断网也能渲染；"
    "四是可重复执行的一键部署脚本，从空机器到服务可用约需 15 分钟。",

    "已验证的功能包括：页面完整加载与图表渲染、8 个接口返回正确数据、"
    "145 万条数据入库与金额校验一致、容器健康检查、公网访问与防火墙配置。"
    "所有验证均在云服务器上实测，证据见第四章。",
]

CH5_2 = [
    "项目仍存在四处明确限制，均已在第四章记录实测数据，此处归纳原因。",

    "第一，dept 接口响应 4.03 秒，超出预设的 3 秒目标。原因是该查询需要把 145 万行的 "
    "transactions 表与 1,500 行的 students 表做哈希连接，再按院系分组求和；"
    "在 2 核 CPU 上，这一步无法通过索引消除，属于典型的计算密集型瓶颈。"
    "其余 7 个接口均在 3 秒内，其中 5 个在 1.5 秒内。",

    "第二，数据集为模拟生成，不是真实校园数据。这既是限制也是取舍：真实一卡通数据涉及"
    "学生隐私，课程项目无法获取；模拟数据的价值在于结构真实、规律可控、完全可复现，"
    "但它不能替代真实数据做业务结论。报告中所有分析结论只对本数据集成立。",

    "第三，部署形态为单机双容器，没有高可用设计。数据库与应用在同一台机器上，"
    "机器故障即服务中断；数据卷虽持久化，但没有异地备份；"
    "也没有负载均衡与多副本，因此并发能力受限于 2 核 2G。",

    "第四，权限体系缺失。项目定位是只读分析平台，所有接口公开可访问，没有登录与鉴权。"
    "这在课程作业的演示场景下可接受，但真实的生产系统必须补上身份认证与访问审计。",
]

CH5_3 = [
    "针对上述问题，改进方向按投入产出比排序，前三项可在现有架构上直接实施。",

    "第一，为 dept 查询建立物化视图。院系维度的聚合结果变化频率低（每次入库才变），"
    "适合物化成一张宽表，把 4 秒的 JOIN 变成毫秒级的单表查询，"
    "入库完成后刷新一次即可。同类做法可推广到 overview 与 merchant 两个全表聚合接口。",

    "第二，引入结果缓存。分析接口的输入参数组合有限（8 个接口、少量维度取值），"
    "可用进程内缓存或 Redis 缓存 5 分钟，把重复请求的响应时间压到毫秒级。"
    "本项目当前每次请求都重新计算，属于明显的优化空间。",

    "第三，把异常检测的统计计算也下推到 SQL。当前 anomaly 先把 31,470 行聚合结果读入"
    "应用层再算 z-score，虽然已从 6.37 秒优化到 1.09 秒，但仍有一次全量传输；"
    "改用窗口函数配合 CTE 可在数据库内完成，进一步减少数据传输。",

    "第四，中长期可考虑拆分部署：数据库迁到云数据库 RDS，应用以多副本跑在容器服务上，"
    "前面加负载均衡。这样能解决单机故障与并发瓶颈，但成本会从每月几元上升到数十元，"
    "对课程项目而言性价比不高，因此仅作为后续演进方向记录。",
]

# ================================================================ 第六章
CH6_1 = [
    "本项目按模块划分工作，每人的产出都有对应的代码文件、配置或文档可核查，"
    "分工与交付物见表 6-1。姓名与学号待填写。",
]

TEAM_TABLE = [
    ("许念慈 / 20241002947", "数据建模与入库", "编写 data/generate.py 的消费行为模型（学期周期、周末效应、时段权重、异常埋点）；编写 scripts/load_data.py 的建表建索引与分块入库逻辑；产出 145 万条数据集", "data/generate.py、scripts/load_data.py、data/raw/*.csv", "数据规律设计与入库性能"),
    ("邓家乐 / 20241002962", "后端 API 与查询层", "编写 app/db.py 的双方言表定义与引擎工厂；实现 app/queries.py 的 8 个分析查询（含方言兼容处理与 z-score 计算）；实现 app/main.py 的路由与健康检查", "app/db.py、app/queries.py、app/main.py", "SQL 设计与接口性能调优"),
    ("鲁瀚文 / 20241003113", "前端可视化", "编写 web/index.html 的大屏页面；实现 7 类 ECharts 图表配置与异常明细表；完成图表库本地化与错误处理", "web/index.html、web/assets/echarts.min.js", "图表选型与页面数据流"),
    ("陈金生 / 20241003098", "容器化部署与测试", "编写 Dockerfile、docker-compose.yml、scripts/entrypoint.sh；编写 deploy/deploy.sh 与 package.ps1；完成云服务器部署、防火墙配置、性能调优与全部测试证据采集", "Dockerfile、docker-compose.yml、deploy/、docs/evidence-cloud.txt", "容器编排与故障排查过程"),
]

# ================================================================ 附录
APPA_1 = [
    "从一台干净的 Alibaba Cloud Linux 3 或 Ubuntu 22.04 机器开始，执行以下命令即可完成环境准备。"
    "脚本会自动识别包管理器，Ubuntu 系走 apt、RHEL 系走 dnf。",

    "第一步，安装 Docker 与 Compose 插件：",
    "bash deploy/deploy.sh  # 脚本前两段会自动完成 Docker 安装与镜像源配置",

    "第二步，若需手动安装，阿里云 ECS/轻量可用内网源：",
    "dnf install -y dnf-plugins-core",
    "dnf config-manager --add-repo https://mirrors.aliyun.com/docker-ce/linux/centos/docker-ce.repo",
    "dnf install -y docker-ce docker-ce-cli containerd.io docker-compose-plugin",
    "systemctl enable --now docker",
]

APPA_2 = [
    "配置要点有三处，均可通过环境变量或编排文件完成，不需要修改代码。",

    "一是镜像加速：在 /etc/docker/daemon.json 中配置可用的 registry-mirrors。"
    "本项目实测可用的是 docker.m.daocloud.io 与 docker.1ms.run，"
    "配置后需 systemctl restart docker 生效。",

    "二是数据库连接：docker-compose.yml 中通过 DATABASE_URL 环境变量指定 "
    "postgresql+psycopg2://ssp:******@db:5432/ssp（口令由 .env 注入，不写入仓库）。本地开发改用 "
    "sqlite:///./data/ssp.db 即可，业务代码无需改动。",

    "三是启动命令：docker compose up -d。首次启动时 entrypoint.sh 会自动等待数据库就绪、"
    "检测 transactions 表是否为空、为空则执行一次全量入库（约 144 秒），随后启动 Uvicorn。"
    "重复启动会跳过入库步骤。",

    "端口与访问：应用监听 8000，需在云平台防火墙放行 TCP 8000（来源 0.0.0.0/0）。"
    "数据库 5432 不映射到宿主机，仅容器内网可达。",
]

APPA_3 = [
    "运行成功后应观察到以下状态，可逐项核对：",

    "docker compose ps 显示两个容器均为 healthy，ssp-app 的 PORTS 列包含 0.0.0.0:8000->8000/tcp。",

    "curl http://127.0.0.1:8000/health 返回 {\"status\":\"ok\",\"database\":\"db:5432/ssp\"}。",

    "docker exec ssp-db psql -U ssp -d ssp -c \"SELECT COUNT(*) FROM transactions;\" 返回 1451786。",

    "浏览器访问 http://<公网IP>:8000/ 可看到完整的可视化大屏，6 个指标卡与 7 类图表均有数据，"
    "底部异常表显示 10 条记录。",

    "docker logs ssp-app 中能看到完整的入库日志：students loaded 1,500、"
    "transactions loaded 1,451,786、verify 金额一致。",
]

APPA_4 = [
    "复现时需要注意四点。",

    "第一，镜像源必须可用。若 daemon.json 中配置的加速器已停止服务（例如 USTC 源已下线），"
    "构建会卡在拉取基础镜像或安装依赖，表现为 Could not find a version 或 no such host。"
    "排查方法是先用 curl 测试各源的 /v2/ 端点返回码，401 表示服务在线（需要认证），"
    "000 或超时表示不可用。",

    "第二，PyPI 源必须在容器网络内可达。本项目最初使用清华源，在容器内不可达导致 pip 静默失败，"
    "报错信息却是“版本不存在”，容易误判为版本号写错。改用阿里云 PyPI 源后正常。",

    "第三，内存占用。两容器常驻约 430 MiB，入库峰值会短期升高。2 GiB 机型够用，"
    "但不建议降到 1 GiB；若必须使用 1 GiB，需把 Uvicorn 的 workers 从 2 改为 1，"
    "并为 PostgreSQL 调低 shared_buffers。",

    "第四，数据卷。pgdata 是命名卷，docker compose down 不会删除数据，"
    "但要彻底重置需 docker compose down -v。重复执行 load_data.py 会先 drop 所有表，"
    "这一步不可逆，操作前确认。",
]

APPD = [
    "本项目在开发过程中使用了 AI 辅助工具，按模板要求如实说明如下。",

    "使用的工具包括：DeepSeek Harness（AI 编程助手），用于代码编写、调试、"
    "报告排版脚本编写与文档整理；Claude Code（代码审查），用于对生成代码做只读审查"
    "并输出结构化问题清单。",

    "AI 工具的实际参与范围：数据生成脚本、查询层 SQL、前端页面、容器配置、"
    "部署脚本的初稿均由 AI 辅助生成，报告正文亦由 AI 协助起草与排版。",

    "本组承担的工作：确定选题与技术路线、设定数据模型的业务规则（学期周期、院系差异、"
    "异常埋点的合理性）、审查 AI 生成代码的正确性、在真实云服务器上完成部署与三轮故障排查、"
    "采集全部运行证据、对报告中的每一处数据引用与实测结果负责。",

    "需要特别说明：报告第四章的全部性能数据（接口耗时、资源占用、入库时长）"
    "均为云服务器实测值，未经修饰；其中 dept 接口未达 3 秒目标的情况已如实记录在 5.2 节。"
    "数据集为模拟生成，生成脚本与随机种子随仓库提供，任何人可复现同一份数据。",
]

THIRD_TABLE = [
    ("FastAPI", "Web 框架，提供路由、依赖注入与 OpenAPI 文档", "https://github.com/fastapi/fastapi", "未修改，按官方文档使用"),
    ("SQLAlchemy", "ORM 与连接池，屏蔽 SQLite/PostgreSQL 方言差异", "https://github.com/sqlalchemy/sqlalchemy", "未修改"),
    ("ECharts", "前端可视化图表库", "https://github.com/apache/echarts", "未修改，仅做主题配色配置"),
    ("PostgreSQL", "关系型数据库，承担全部聚合计算", "https://www.postgresql.org/", "未修改，调整了 4 个运行时参数"),
    ("Docker / Compose", "容器化与编排", "https://www.docker.com/", "未修改"),
]

# ================================================================ 附录 B / C
APPB = [
    ("p", "本附录摘录三处最能体现设计思路的代码，完整源码见随报告提交的项目压缩包。"),
    ("h", "B.1 数据生成的五类业务规律（data/generate.py）"),
    ("p", "数据生成不是均匀随机，而是在基准笔数上叠加乘性因子，使数据具备可被分析发现的规律。"
          "这五类因子的存在，是第三章与第四章所有分析结论能够成立的前提。"),
    ("code", "# 基准：每人每日泊松分布决定消费笔数\n"
             "n = rng.poisson(lam=base_lam * personal_factor)\n"
             "\n"
             "# 规律1：开学前两周消费抬升 25%\n"
             "if week_of_term <= 2:\n"
             "    boost *= 1.25\n"
             "# 规律2：期末最后两周下降 12%\n"
             "if week_of_term >= term_weeks - 2:\n"
             "    boost *= 0.88\n"
             "# 规律3：周末在校消费下降 18%\n"
             "if dow >= 5:\n"
             "    boost *= 0.82\n"
             "# 规律4：11 月双十一，超市类上浮 20%~90%\n"
             "if month == 11 and category == \"超市\":\n"
             "    boost *= rng.uniform(1.2, 1.9)"),
    ("h", "B.2 双方言兼容的聚合查询（app/queries.py）"),
    ("p", "时间维度统一先 CAST 为文本再按位截取，避免使用 SQLite 的 strftime 与 PostgreSQL 的 "
          "to_char 这类方言函数。这样同一段 SQL 在两种数据库上返回完全一致的结果。"),
    ("code", "from sqlalchemy import cast, func, String\n"
             "\n"
             "# 取年月：\"2024-11\"\n"
             "ym = func.substr(cast(Transaction.ts, String), 1, 7)\n"
             "# 取小时：\"12\"\n"
             "hour = func.substr(cast(Transaction.ts, String), 12, 2)\n"
             "\n"
             "stmt = (\n"
             "    select(ym.label(\"ym\"), func.sum(Transaction.amount).label(\"amt\"))\n"
             "    .group_by(ym)\n"
             "    .order_by(ym)\n"
             ")"),
    ("h", "B.3 容器编排与健康依赖（docker-compose.yml）"),
    ("p", "db 服务先通过健康检查，app 才启动，避免入口脚本在数据库未就绪时反复重试。"
          "数据库端口不映射到宿主机，外部只能访问 app 的 8000 端口。"),
    ("code", "services:\n"
             "  db:\n"
             "    image: postgres:16-alpine\n"
             "    healthcheck:\n"
             "      test: [\"CMD-SHELL\", \"pg_isready -U ssp -d ssp\"]\n"
             "      interval: 5s\n"
             "      retries: 10\n"
             "    volumes: [\"pgdata:/var/lib/postgresql/data\"]\n"
             "  app:\n"
             "    build: .\n"
             "    depends_on:\n"
             "      db: { condition: service_healthy }\n"
             "    ports: [\"8000:8000\"]"),
]

APPC = [
    ("p", "本附录汇总接口清单与复现验证命令，便于教师在不阅读源码的情况下快速核验项目可用性。"),
    ("h", "C.1 接口清单"),
    ("p", "服务共暴露 9 个端点：1 个健康检查、1 个静态页面、8 个分析接口。"
          "全部为只读 GET 请求，无需鉴权；参数经 Pydantic 校验，非法输入返回 422。"),
    ("list", [
        "GET /                        可视化大屏（静态页面）",
        "GET /docs                    Swagger 接口文档（自动生成）",
        "GET /health                  健康检查，返回服务状态与数据库连通性",
        "GET /api/overview            总览：总金额、总笔数、学生数、人均、笔均",
        "GET /api/trend               月度趋势：按月聚合金额与笔数",
        "GET /api/category            类别构成：餐饮/超市/生活/学习/医疗",
        "GET /api/hourly              时段分布：24 小时消费笔数",
        "GET /api/dept                院系对比：各院系人均月消费",
        "GET /api/merchant            商户排行：消费额 Top 10",
        "GET /api/payment             支付方式构成",
        "GET /api/anomaly?z=3&limit=5 异常检测：z-score 超阈值的学生-月度样本",
    ]),
    ("h", "C.2 复现验证命令"),
    ("p", "以下命令按顺序执行，即可在五分钟内独立核验项目是否真实运行。"),
    ("code", "# 1. 容器是否健康\ndocker compose ps\n"
             "\n"
             "# 2. 服务与数据库连通性\ncurl -s http://127.0.0.1:8000/health\n"
             "\n"
             "# 3. 数据规模是否与报告一致（应为 1451786 行）\n"
             "docker exec ssp-db psql -U ssp -d ssp \\\n"
             "  -c \"SELECT COUNT(*), ROUND(SUM(amount)::numeric,2) FROM transactions;\"\n"
             "\n"
             "# 4. 异常检测结果是否可复现（应为 126 条命中）\n"
             "curl -s \"http://127.0.0.1:8000/api/anomaly?z=3&limit=5\""),
    ("h", "C.3 数据集校验值"),
    ("p", "为保证任何人重跑生成脚本都能得到同一份数据，数据集以固定随机种子生成。"
          "校验值如下：行数 1,451,786；金额合计 23,548,856.19 元；学生数 1,500；"
          "时间跨度 2024-09-01 至 2026-06-30；随机种子 20241116。"),
]
def del_para(p: Paragraph):
    el = p._element
    el.getparent().remove(el)


def add_body_after(doc, after: Paragraph, text: str):
    """在 after 之后插入一个正文段落（Normal 样式，不用标题样式）。"""
    new_p = OxmlElement("w:p")
    after._p.addnext(new_p)
    np = Paragraph(new_p, after._parent)
    np.style = doc.styles["Normal"]
    pf = np.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.5
    pf.first_line_indent = Pt(21)   # 约两个中文字符
    run = np.add_run(text)
    run.font.size = Pt(10.5)
    run.font.name = "宋体"
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), "宋体")
    return np


def set_para_text(p: Paragraph, text: str, size: float = 10.5):
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ""
        tgt = p.runs[0]
    else:
        tgt = p.add_run(text)
    tgt.font.size = Pt(size)
    tgt.font.name = "宋体"
    rpr = tgt._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), "宋体")


def find_para(doc, keyword: str):
    for p in doc.paragraphs:
        if keyword in p.text:
            return p
    return None


def set_cell(cell, text: str, size: float = 9, bold: bool = False):
    while len(cell.paragraphs) > 1:
        del_para(cell.paragraphs[-1])
    p = cell.paragraphs[0]
    for r in list(p.runs):
        r.text = ""
    run = p.runs[0] if p.runs else p.add_run("")
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = "宋体"
    # 显式设黑色：模板的封面单元格用的是白色字体，不覆盖会看不见
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), "宋体")


def uniq_cells(row):
    """合并单元格在 row.cells 中会重复返回同一个 _tc，这里去重后按视觉列返回。"""
    out, seen = [], set()
    for c in row.cells:
        key = id(c._tc)
        if key in seen:
            continue
        seen.add(key)
        out.append(c)
    return out


def ensure_rows(table, n: int):
    """把表格数据行补齐到 n 行（不含表头）。"""
    while len(table.rows) - 1 < n:
        new_tr = copy.deepcopy(table.rows[1]._tr)
        table._tbl.append(new_tr)


# ---------------------------------------------------------------- 主流程
def main():
    if not SRC.exists():
        print(f"模板不存在: {SRC}")
        return 1
    if OUT.exists():
        OUT.unlink()
    doc = Document(str(SRC))
    print(f"template: {len(doc.paragraphs)} paras / {len(doc.tables)} tables")

    # ---------- 1. 清理
    c_ph = c_blank = c_guide = 0
    for p in list(doc.paragraphs):
        t = p.text.strip()
        if not t:
            continue
        if PH in t:
            del_para(p); c_ph += 1; continue
        if re.fullmatch(r"[_＿]{15,}", t):
            del_para(p); c_blank += 1; continue
        if any(t.startswith(m) for m in GUIDE_MARKERS):
            del_para(p); c_guide += 1; continue
    print(f"cleaned: placeholder={c_ph} underline={c_blank} guide={c_guide}")

    # ---------- 2. 封面（后四列是合并单元格，只能写一次，不能循环清空）
    cover = doc.tables[0]
    r0 = uniq_cells(cover.rows[0])
    set_cell(r0[1], "基于云计算的学生消费数据分析与可视化", size=10.5, bold=True)
    r1 = uniq_cells(cover.rows[1])
    set_cell(r1[1], "信息科学与技术学院（网络空间安全学院）", size=10)
    MEMBERS = [
        ("许念慈", "20241002947"),
        ("邓家乐", "20241002962"),
        ("鲁瀚文", "20241003113"),
        ("陈金生", "20241003098"),
    ]
    for i, (nm, sid) in enumerate(MEMBERS):
        cells2 = cover.rows[2].cells
        if i + 1 < len(cells2):
            cell = cells2[i + 1]
            while len(cell.paragraphs) > 1:
                del_para(cell.paragraphs[-1])
            p0 = cell.paragraphs[0]
            for r in list(p0.runs):
                r.text = ""
            for idx, txt in enumerate((f"姓名：{nm}", sid)):
                para = p0 if idx == 0 else cell.add_paragraph()
                run = para.runs[0] if para.runs else para.add_run("")
                run.text = txt
                run.font.size = Pt(9)
                run.font.bold = False
                run.font.name = "宋体"
                run.font.color.rgb = RGBColor(0, 0, 0)
                rpr = run._element.get_or_add_rPr()
                rf = rpr.find(qn("w:rFonts"))
                if rf is None:
                    rf = OxmlElement("w:rFonts")
                    rpr.append(rf)
                rf.set(qn("w:eastAsia"), "宋体")
                para.paragraph_format.first_line_indent = Pt(0)
                para.paragraph_format.line_spacing = 1.0
    r3 = uniq_cells(cover.rows[3])
    set_cell(r3[1], "2026 年 12 月 12 日", size=10.5)
    print("cover filled")

    # ---------- 3. 摘要
    p_abs = find_para(doc, "摘要正文")
    if p_abs:
        set_para_text(p_abs, ABSTRACT_ZH)
        print("abstract zh filled")

    # 英文摘要：必须插在 ABSTRACT 标题之后、Keywords 之前，不能靠“找下一个长段落”猜位置
    h_en = None
    for p in doc.paragraphs:
        if p.text.strip() == "ABSTRACT":
            h_en = p
            break
    if h_en:
        np = add_body_after(doc, h_en, ABSTRACT_EN)
        np.paragraph_format.first_line_indent = Pt(0)
        np.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        print("abstract en inserted after ABSTRACT heading")

    p_kw = find_para(doc, "关键词：云计算")
    if p_kw:
        set_para_text(p_kw, "关键词：云计算；大数据；数据分析；容器化部署；可视化")
    p_kwe = find_para(doc, "Keywords: Cloud Computing")
    if p_kwe:
        set_para_text(p_kwe, "Keywords: Cloud Computing; Big Data; Data Analysis; Docker; Visualization")

    # ---------- 4. 第一章
    for title, blocks in [
        ("1.1 项目背景与应用场景", CH1_1),
        ("1.2 项目目标与最终成果", CH1_2),
        ("1.3 项目完成情况概览", CH1_3),
    ]:
        h = find_para(doc, title)
        if not h:
            print(f"  [warn] heading not found: {title}")
            continue
        anchor = h
        for t in blocks:
            anchor = add_body_after(doc, anchor, t)
        print(f"filled: {title}")

    t_goal = doc.tables[1]
    for i, (gid, content, ev) in enumerate(GOALS, start=1):
        if i < len(t_goal.rows):
            set_cell(t_goal.rows[i].cells[0], gid)
            set_cell(t_goal.rows[i].cells[1], content)
            set_cell(t_goal.rows[i].cells[2], ev)

    t_del = doc.tables[2]
    for i, (name, done, note) in enumerate(DELIVERY, start=1):
        if i < len(t_del.rows):
            set_cell(t_del.rows[i].cells[0], name)
            set_cell(t_del.rows[i].cells[1], done)
            set_cell(t_del.rows[i].cells[2], note)
    print("table 1-1 / 1-2 filled")

    # ---------- 5. 第二章
    h21 = find_para(doc, "2.1 功能需求")
    if h21:
        anchor = h21
        for t in CH2_1:
            anchor = add_body_after(doc, anchor, t)
        print("filled: 2.1")

    t_func = doc.tables[3]
    ensure_rows(t_func, len(FUNCS))
    for i, (fid, name, desc, prio) in enumerate(FUNCS, start=1):
        row = t_func.rows[i]
        set_cell(row.cells[0], fid)
        set_cell(row.cells[1], name)
        set_cell(row.cells[2], desc)
        set_cell(row.cells[3], prio)
    print("table 2-1 filled")

    for title, blocks in [
        ("2.2 总体技术架构", CH2_2),
        ("2.3 核心业务流程", CH2_3),
        ("2.4 技术选型与资源配置", CH2_4),
    ]:
        h = find_para(doc, title)
        if not h:
            print(f"  [warn] heading not found: {title}")
            continue
        anchor = h
        for t in blocks:
            anchor = add_body_after(doc, anchor, t)
        print(f"filled: {title}")

    t_tech = doc.tables[4]
    for i, row_data in enumerate(TECH_TABLE, start=1):
        if i < len(t_tech.rows):
            row = t_tech.rows[i]
            for j, v in enumerate(row_data):
                set_cell(row.cells[j], v)
    print("table 2-2 filled")

    # ---------- 5b. 第三章
    for title, blocks in [
        ("3.1 开发与运行环境", CH3_1),
        ("3.2 项目目录与模块说明", CH3_2),
    ]:
        h = find_para(doc, title)
        if h:
            a = h
            for t in blocks:
                a = add_body_after(doc, a, t)
            print(f"filled: {title}")

    t_env = doc.tables[5]
    for i, row_data in enumerate(ENV_TABLE, start=1):
        if i < len(t_env.rows):
            for j, v in enumerate(row_data):
                set_cell(t_env.rows[i].cells[j], v)
    print("table 3-1 filled")

    t_dir = doc.tables[6]
    ensure_rows(t_dir, len(DIR_TABLE))
    for i, row_data in enumerate(DIR_TABLE, start=1):
        row = t_dir.rows[i]
        for j, v in enumerate(row_data):
            if j < len(row.cells):
                set_cell(row.cells[j], v)
    print("table 3-2 filled")

    # 3.3 三个模块
    h33 = find_para(doc, "3.3 核心功能/模块实现")
    if h33:
        a = h33
        for t in CH3_3_INTRO:
            a = add_body_after(doc, a, t)

    # 重命名三个模块标题
    rename = {
        "3.3.1 模块1": "3.3.1 模块1：数据生成与批量入库",
        "3.3.2 模块2": "3.3.2 模块2：分析查询层",
        "3.3.3 模块3": "3.3.3 模块3：可视化大屏",
    }
    for p in doc.paragraphs:
        for k, v in rename.items():
            if p.text.strip().startswith(k):
                set_para_text(p, v)
                print(f"renamed: {v}")

    for title, blocks in [
        ("3.3.1 模块1", CH3_3_1),
        ("3.3.2 模块2", CH3_3_2),
        ("3.3.3 模块3", CH3_3_3),
    ]:
        h = find_para(doc, title)
        if h:
            a = h
            for t in blocks:
                a = add_body_after(doc, a, t)
            print(f"filled: {title}")

    for title, blocks in [
        ("3.4 部署与运行过程", CH3_4),
        ("3.5 项目运行访问方式", CH3_5),
    ]:
        h = find_para(doc, title)
        if h:
            a = h
            for t in blocks:
                a = add_body_after(doc, a, t)
            print(f"filled: {title}")

    t_dep = doc.tables[7]
    for i, row_data in enumerate(DEPLOY_TABLE, start=1):
        if i < len(t_dep.rows):
            for j, v in enumerate(row_data):
                if j < len(t_dep.rows[i].cells):
                    set_cell(t_dep.rows[i].cells[j], v)
    print("table 3-3 filled")

    t_acc = doc.tables[8]
    for i, row_data in enumerate(ACCESS_TABLE, start=1):
        if i < len(t_acc.rows):
            for j, v in enumerate(row_data):
                if j < len(t_acc.rows[i].cells):
                    set_cell(t_acc.rows[i].cells[j], v)
    print("table 3-4 filled")

    # ---------- 5c. 第四章
    for title, blocks in [
        ("4.1 测试环境与测试数据", CH4_1),
        ("4.2 功能测试与运行验证", CH4_2),
    ]:
        h = find_para(doc, title)
        if h:
            a = h
            for t in blocks:
                a = add_body_after(doc, a, t)
            print(f"filled: {title}")

    t_test = doc.tables[9]
    for i, row_data in enumerate(TEST_TABLE, start=1):
        if i < len(t_test.rows):
            for j, v in enumerate(row_data):
                if j < len(t_test.rows[i].cells):
                    set_cell(t_test.rows[i].cells[j], v)
    print("table 4-1 filled")

    # 4.3 关键运行证据（正文 + 插图）
    def add_figure_after(anchor_p, img: Path, caption: str, width_in: float = 6.0):
        img_p = OxmlElement("w:p")
        anchor_p._p.addnext(img_p)
        pip = Paragraph(img_p, anchor_p._parent)
        pip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pip.paragraph_format.first_line_indent = Pt(0)
        pip.paragraph_format.space_before = Pt(6)
        pip.paragraph_format.keep_with_next = True
        if img.exists():
            pip.add_run().add_picture(str(img), width=Inches(width_in))
        else:
            pip.add_run(f"[图片缺失: {img.name}]")
        cap_el = OxmlElement("w:p")
        img_p.addnext(cap_el)
        cp = Paragraph(cap_el, anchor_p._parent)
        cp.style = doc.styles["Normal"]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = cp.add_run(caption)
        run.font.size = Pt(10.5)
        return cp

    h43 = find_para(doc, "4.3 关键运行证据")
    if h43:
        a43 = h43
        for t in CH4_3:
            a43 = add_body_after(doc, a43, t)
        a43 = add_figure_after(a43, BASE / "student-spending" / "docs" / "fig4-1-dashboard-public.png",
                               "图 4-1  公网访问的可视化大屏（http://101.37.89.183:8000/）", 5.0)
        a43 = add_figure_after(a43, BASE / "student-spending" / "docs" / "fig4-2-swagger.png",
                               "图 4-2  Swagger 接口文档（/docs）", 4.6)
        a43 = add_figure_after(a43, BASE / "student-spending" / "docs" / "fig4-3-docker-status.png",
                               "图 4-3  容器运行状态与数据规模（SSH 终端实拍）", 5.8)
        print("filled: 4.3 + fig 4-1 / 4-2 inserted")

    # 4.4 性能
    h44 = find_para(doc, "4.4 性能")
    if h44:
        a = h44
        for t in CH4_4 + CH4_4_EXTRA:
            a = add_body_after(doc, a, t)
        print("filled: 4.4")

    t_perf = doc.tables[10]
    ensure_rows(t_perf, len(PERF_TABLE))
    for i, row_data in enumerate(PERF_TABLE, start=1):
        row = t_perf.rows[i]
        for j, v in enumerate(row_data):
            if j < len(row.cells):
                set_cell(row.cells[j], v)
    print("table 4-2 filled")

    # 4.5 问题排查
    h45 = find_para(doc, "4.5 问题排查")
    if h45:
        a = h45
        for t in CH4_5:
            a = add_body_after(doc, a, t)
        print("filled: 4.5")

    t_issue = doc.tables[11]
    ensure_rows(t_issue, len(ISSUE_TABLE))
    for i, row_data in enumerate(ISSUE_TABLE, start=1):
        row = t_issue.rows[i]
        for j, v in enumerate(row_data):
            if j < len(row.cells):
                set_cell(row.cells[j], v)
    print("table 4-3 filled")

    # 4.6 验收
    h46 = find_para(doc, "4.6 验收结论")
    if h46:
        a = h46
        for t in CH4_6:
            a = add_body_after(doc, a, t)
        print("filled: 4.6")

    t_acc2 = doc.tables[12]
    for i, row_data in enumerate(ACCEPT_TABLE, start=1):
        if i < len(t_acc2.rows):
            for j, v in enumerate(row_data):
                if j < len(t_acc2.rows[i].cells):
                    set_cell(t_acc2.rows[i].cells[j], v)
    print("table 4-4 filled")

    # ---------- 5d. 第五章
    for title, blocks in [
        ("5.1 项目完成情况", CH5_1),
        ("5.2 项目中存在的问题", CH5_2),
        ("5.3 后续改进方向", CH5_3),
    ]:
        h = find_para(doc, title)
        if h:
            a = h
            for t in blocks:
                a = add_body_after(doc, a, t)
            print(f"filled: {title}")

    # ---------- 5e. 第六章
    h61 = find_para(doc, "6.1 个人贡献说明")
    if h61:
        a = h61
        for t in CH6_1:
            a = add_body_after(doc, a, t)
        print("filled: 6.1")

    t_team = doc.tables[13]
    ensure_rows(t_team, len(TEAM_TABLE))
    for i, row_data in enumerate(TEAM_TABLE, start=1):
        row = t_team.rows[i]
        for j, v in enumerate(row_data):
            if j < len(row.cells):
                set_cell(row.cells[j], v, size=8)
    print("table 6-1 filled")

    # ---------- 5f. 附录
    for title, blocks in [
        ("A.1 环境准备与依赖安装", APPA_1),
        ("A.2 配置与启动步骤", APPA_2),
        ("A.3 预期运行结果", APPA_3),
        ("A.4 复现注意事项", APPA_4),
    ]:
        h = find_para(doc, title)
        if h:
            a = h
            for t in blocks:
                a = add_body_after(doc, a, t)
            print(f"filled: {title}")

    # 附录 A 的仓库信息表
    t_repo = doc.tables[14]
    repo_vals = [
        "☑ GitHub　☐ Gitee　☐ GitLab　☐ 其他",
        "（随报告提交压缩包 student-spending.tar.gz）",
        "main 分支",
        "☑ 随报告提交压缩包",
        "README.md",
        "uvicorn app.main:app --host 0.0.0.0 --port 8000",
        "http://101.37.89.183:8000/",
    ]
    for i, v in enumerate(repo_vals, start=1):
        if i < len(t_repo.rows):
            cells = t_repo.rows[i].cells
            if len(cells) > 1:
                set_cell(cells[1], v, size=9)
    print("table A-1 filled")

    # 附录 B / C 内容
    def add_rich_after(anchor, kind, payload):
        if kind == "h":
            p = add_body_after(doc, anchor, payload)
            p.paragraph_format.space_before = Pt(8)
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(11)
            return p
        if kind == "code":
            p = add_body_after(doc, anchor, payload)
            pf = p.paragraph_format
            pf.first_line_indent = Pt(0)
            pf.left_indent = Pt(14)
            pf.space_before = Pt(3)
            pf.space_after = Pt(6)
            pf.line_spacing = 1.15
            for r in p.runs:
                r.font.name = "Consolas"
                r.font.size = Pt(8.5)
            return p
        if kind == "list":
            a = anchor
            for item in payload:
                a = add_body_after(doc, a, item)
                a.paragraph_format.first_line_indent = Pt(0)
                a.paragraph_format.left_indent = Pt(14)
            return a
        return add_body_after(doc, anchor, payload)

    for title, blocks in [("附录B 关键代码", APPB), ("附录C 其他验证材料", APPC)]:
        h = find_para(doc, title)
        if not h:
            print(f"  [skip] 未找到 {title}")
            continue
        a = h
        for kind, payload in blocks:
            a = add_rich_after(a, kind, payload)
        print(f"filled: {title}")

    # 附录 D
    hd = find_para(doc, "附录D 第三方组件")
    if hd:
        a = hd
        for t in APPD:
            a = add_body_after(doc, a, t)
        print("filled: 附录D")

    t_third = doc.tables[15]
    t_third_use = [("FastAPI", "Web 框架", "https://github.com/fastapi/fastapi", "未修改"),
                   ("SQLAlchemy", "ORM 与方言适配", "https://github.com/sqlalchemy/sqlalchemy", "未修改"),
                   ("ECharts", "前端图表库", "https://github.com/apache/echarts", "未修改，仅配色配置"),
                   ("PostgreSQL", "数据库", "https://www.postgresql.org/", "未修改，调整 4 个参数"),
                   ("Docker Compose", "容器编排", "https://www.docker.com/", "未修改")]
    ensure_rows(t_third, len(t_third_use))
    for i, row_data in enumerate(t_third_use, start=1):
        row = t_third.rows[i]
        for j, v in enumerate(row_data):
            if j < len(row.cells):
                set_cell(row.cells[j], v, size=8)
    print("table D-1 filled")

    # ---------- 6. 图题与插图
    def insert_picture_before(cap: Paragraph, img: Path, width_in: float = 6.0):
        p_img = cap.insert_paragraph_before()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p_img.paragraph_format
        pf.space_before = Pt(6)
        pf.space_after = Pt(2)
        pf.first_line_indent = Pt(0)
        pf.keep_with_next = True      # 图片与下方题注不分页
        if not img.exists():
            print(f"  [warn] figure missing: {img}")
            return p_img
        p_img.add_run().add_picture(str(img), width=Inches(width_in))
        return p_img

    fig_paras = {}
    for p in doc.paragraphs:
        t = p.text.strip()
        if ("图2-1" in t or "图 2-1" in t) and "架构" in t:
            fig_paras["2-1"] = p
        if ("图2-2" in t or "图 2-2" in t) and ("流程" in t or "数据流" in t):
            fig_paras["2-2"] = p

    if "2-1" in fig_paras:
        p = fig_paras["2-1"]
        set_para_text(p, "图 2-1  系统总体技术架构图")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
        insert_picture_before(p, FIG_DIR / "fig2-1.png", 6.0)
        print("fig 2-1 inserted")

    if "2-2" in fig_paras:
        p = fig_paras["2-2"]
        set_para_text(p, "图 2-2  数据处理与业务流程")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
        insert_picture_before(p, FIG_DIR / "fig2-2.png", 6.0)
        print("fig 2-2 inserted")

    # ---------- 6b. 表格统一处理：跨页重复标题行 + 修正列宽
    def set_repeat_header(table):
        try:
            tr = table.rows[0]._tr
            trPr = tr.get_or_add_trPr()
            th = OxmlElement('w:tblHeader')
            th.set(qn('w:val'), 'true')
            trPr.append(th)
        except Exception:
            pass

    for ti in (5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15):
        if ti < len(doc.tables):
            set_repeat_header(doc.tables[ti])
    print("table headers set to repeat on page break")

    # 表 4-1 列宽（避免“测试编号”被挤成竖排）
    try:
        t41 = doc.tables[9]
        col_w = [Inches(0.85), Inches(1.40), Inches(1.45), Inches(1.55), Inches(0.78)]
        for ci, w in enumerate(col_w):
            if ci < len(t41.columns):
                t41.columns[ci].width = w
                for cell in t41.columns[ci].cells:
                    cell.width = w
        print("table 4-1 column widths adjusted")
    except Exception as e:
        print(f"table 4-1 width adjust failed: {e}")

    # ---------- 6c. 所有标题「与下段同页」，杜绝标题孤行
    heading_fixed = 0
    for p in doc.paragraphs:
        try:
            sn = p.style.name or ""
            if (sn.startswith("标题") or sn.startswith("Heading")) and p.text.strip():
                p.paragraph_format.keep_with_next = True
                heading_fixed += 1
        except Exception:
            pass
    print(f"headings set keep_with_next: {heading_fixed}")

    # ---------- 6c2. 图题格式：微软雅黑 10.5pt 加粗、左对齐、首行缩进 2 字符、图号去空格
    fig_fixed = 0
    for p in doc.paragraphs:
        t = p.text.strip()
        m = re.match(r'^图\s*(\d+-\d+)\s*(.*)$', t)
        if not m:
            continue
        num, rest = m.group(1), m.group(2).strip()
        new_text = f"图{num}  {rest}" if rest else f"图{num}"
        if t != new_text:
            set_para_text(p, new_text)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Pt(21)
        for r in p.runs:
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = "微软雅黑"
            rpr = r._element.get_or_add_rPr()
            if rpr.rFonts is not None:
                rpr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
        fig_fixed += 1
    print(f"figure captions normalized: {fig_fixed}")

    # ---------- 6d. 正文格式规范化（对齐模板：微软雅黑 12pt / 1.5 倍行距 / 首行缩进 2 字符）
    def set_font(run, size_pt, bold=None):
        run.font.size = Pt(size_pt)
        run.font.name = "Times New Roman"
        try:
            run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "微软雅黑")
        except Exception:
            pass
        if bold is not None:
            run.bold = bold

    body_fixed = 0
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        sn = p.style.name or ""
        if sn.startswith("标题") or sn.startswith("Heading") or sn.startswith("TOC"):
            continue
        if t.startswith("图 ") or t.startswith("表 "):
            continue
        # 代码块（Consolas）不参与正文规范化，保留单倍行距
        try:
            if p.runs and (p.runs[0].font.name or "") == "Consolas":
                pf = p.paragraph_format
                pf.line_spacing = 1.0
                pf.space_before = Pt(0)
                pf.space_after = Pt(2)
                for r in p.runs:
                    r.font.size = Pt(8.5)
                continue
        except Exception:
            pass

        # 摘要 / 关键词：中文 12pt、英文 11pt，不做首行缩进
        if re.match(r'^(摘\s*要|ABSTRACT)', t):
            for r in p.runs:
                set_font(r, 16 if len(t) < 12 else (11 if re.match(r'^[A-Za-z]', t) else 12))
            continue
        if t.startswith(("关键词：", "Keywords:")):
            for r in p.runs:
                is_label = r.text.strip().startswith(("关键词", "Keywords"))
                set_font(r, 12, bold=is_label)
            continue

        pf = p.paragraph_format
        pf.line_spacing = 1.5
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pPr = p._p.get_or_add_pPr()
        ind = pPr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind")
            pPr.append(ind)
        ind.set(qn("w:firstLine"), "480")
        ind.set(qn("w:firstLineChars"), "200")
        for r in p.runs:
            set_font(r, 12)
        body_fixed += 1
    print(f"body paragraphs normalized: {body_fixed}")

    # ---------- 6e. 勾选提交前自查清单
    REPO_URL = ""  # 推送完成后填入，例如 https://github.com/yourname/student-spending
    checklist_done, checklist_skip = 0, 0
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t.startswith("□"):
            continue
        if "源码仓库" in t and not REPO_URL:
            checklist_skip += 1
            continue
        for r in p.runs:
            if "□" in r.text:
                r.text = r.text.replace("□", "☑")
        checklist_done += 1
    print(f"checklist: {checklist_done} 项已勾选, {checklist_skip} 项待仓库地址")

    # ---------- 7. 清理模板残留提示语
    HINT_PATTERNS = [
        "右键此处", "更新域", "更新整个目录", "更新目录",
        "根据项目实际填写", "删除提示文字", "删除本提示",
        "（请", "(请", "建议 300", "建议300",
        "Write an English abstract", "approximately 150",
    ]
    removed = 0
    for p in list(doc.paragraphs):
        t = p.text.strip()
        if not t:
            continue
        if any(hp in t for hp in HINT_PATTERNS):
            del_para(p)
            removed += 1
            print(f"  removed hint: {t[:50]}")
    # 表格单元格内的残留提示
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                ct = cell.text.strip()
                if any(hp in ct for hp in ("根据项目实际填写", "删除提示文字", "请填写")):
                    for cp in cell.paragraphs:
                        set_para_text(cp, "")
                    removed += 1
    print(f"hints removed: {removed}")

    doc.save(str(OUT))
    print(f"\nsaved -> {OUT}")
    print(f"paras={len(doc.paragraphs)} tables={len(doc.tables)}")

    # ---------- 8. 插入/更新目录域（需 Word COM）
    post = BASE / "student-spending" / "docs" / "post_process.ps1"
    if post.exists():
        r = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(post), str(OUT)],
            capture_output=True, text=True, encoding="utf-8", errors="replace")
        for line in (r.stdout or "").strip().splitlines():
            print(f"  [post] {line}")
        if r.returncode != 0:
            print(f"  [post] 退出码 {r.returncode}: {(r.stderr or '')[:200]}")
    else:
        print(f"  [post] 未找到后处理脚本 {post}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
