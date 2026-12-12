# 云服务器部署指南

本文件记录从购买到公网可访问的完整过程，可直接用于报告第 3.4 节「部署与运行过程」。

---

## 一、购买配置

| 项 | 选择 | 说明 |
|---|---|---|
| 产品 | 阿里云 轻量应用服务器（Simple Application Server） | 比 ECS 便宜，自带防火墙图形界面 |
| 地域 | 华南1（广州）或 华东1（杭州） | 就近，延迟低 |
| 配置 | **2 核 2G / 40G ESSD** | 够跑 Postgres + FastAPI；145 万行数据 |
| 带宽 | 200M 峰值（不限流量） | 轻量默认套餐 |
| 镜像 | **Ubuntu 22.04**（纯净系统） | 不要选应用镜像，Docker 由脚本安装 |
| 时长 | 1 个月或 1 年 | 课程演示用 1 个月足够 |
| 附加项 | **全部不勾** | 快照/备份/云盘扩容均额外计费 |

购买后记录：**公网 IP、root 密码（或密钥）、地域**。

---

## 二、安全组 / 防火墙配置

轻量应用服务器在「防火墙」页面添加规则：

| 应用类型 | 协议 | 端口 | 说明 |
|---|---|---|---|
| 自定义 | TCP | 8000 | 应用对外访问 |
| SSH | TCP | 22 | 默认已开 |

> 不需要开放 5432（PostgreSQL）。数据库只在 Docker 内部网络可达，不暴露到公网，这是一个刻意的安全设计。

---

## 三、上传项目

在**本机** PowerShell 执行（先打包）：

```powershell
cd C:\Users\Lenovo\Desktop\云计算大作业
powershell -File student-spending\deploy\package.ps1
```

会生成 `student-spending.tar.gz`（约 130 MB，含原始 CSV）。

然后上传：

```powershell
scp .\student-spending.tar.gz root@<公网IP>:/root/
```

（首次连接会提示确认指纹，输入 yes；密码为服务器 root 密码）

---

## 四、执行部署

SSH 登录服务器：

```powershell
ssh root@<公网IP>
```

一键部署：

```bash
cd /root
tar -xzf student-spending.tar.gz -C /opt/
cd /opt/student-spending
bash deploy/deploy.sh
```

脚本依次完成：

1. 更新系统、安装 ca-certificates / curl / unzip
2. 安装 Docker（优先阿里云内网镜像源，失败回退清华源）
3. 写 `daemon.json`（镜像加速 + 日志轮转 20MB×3）
4. `docker compose build` 构建应用镜像
5. `docker compose up -d` 启动双容器
6. 轮询 `/health`，最多等 5 分钟

首次启动时 `entrypoint.sh` 会自动把 CSV 灌进 PostgreSQL，约 2–4 分钟。

---

## 五、验证

```bash
docker compose ps
docker compose logs --tail=50 app
curl http://127.0.0.1:8000/health
```

浏览器访问：

- 大屏：`http://<公网IP>:8000/`
- 接口文档：`http://<公网IP>:8000/docs`

---

## 六、报告可用的证据清单

部署完成后，建议按顺序截图（对应报告 4.3 节）：

| 编号 | 截图内容 | 对应章节 |
|---|---|---|
| 图4-1 | 浏览器打开 `http://<公网IP>:8000/` 的完整大屏 | 4.3 关键运行证据 |
| 图4-2 | 终端执行 `docker compose ps`，两容器 Up (healthy) | 4.3 / 3.4 |
| 图4-3 | 终端执行 `docker stats --no-stream`，显示资源占用 | 4.4 性能评估 |
| 图4-4 | 浏览器打开 `/docs`，Swagger 接口列表 | 4.2 功能测试 |
| 图4-5 | `docker compose logs app` 里 entrypoint 入库日志 | 3.4 部署过程 |
| 图4-6 | 云控制台的实例详情页（配置、IP、地域） | 3.1 运行环境 |

---

## 七、常见问题

**Q：`docker compose build` 卡在 pip install**
换源已在 Dockerfile 里指定 `PIP_INDEX_URL` 为清华源。如果仍慢，说明服务器到清华源也不通，改用阿里云 PyPI 镜像：
`PIP_INDEX_URL=https://mirrors.aliyun.com/pypi/simple/`

**Q：app 容器反复重启**
`docker compose logs app` 看日志。常见原因：
- 数据库未就绪 → entrypoint 会自动重试 60 秒，超时说明 db 容器没起来
- 内存不足 → 2G 机型请把 uvicorn workers 从 2 改成 1

**Q：访问公网 IP 超时**
90% 是安全组没放行 8000。在轻量控制台「防火墙」添加规则。

**Q：想换端口**
改 `docker-compose.yml` 里 `ports: "8000:8000"` 的前一个数字，同时安全组放行新端口。

**Q：演示完想省钱**
`docker compose down` 停容器；实例可以「关机」但继续计费，彻底停用需释放实例。
