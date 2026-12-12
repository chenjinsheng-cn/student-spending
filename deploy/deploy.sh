#!/bin/bash
# ============================================================
# 校园一卡通消费数据分析平台 —— 云服务器一键部署
# 兼容：Alibaba Cloud Linux 3 / CentOS / RHEL / Rocky（dnf|yum）
#       Ubuntu / Debian（apt）
# 用法：bash deploy.sh
# ============================================================
set -e

APP_DIR="/opt/student-spending"

log() { echo -e "\033[36m==> $*\033[0m"; }
die() { echo -e "\033[31m[错误] $*\033[0m" >&2; exit 1; }

# ---------- 0. 识别发行版 ----------
if command -v apt-get >/dev/null 2>&1; then
    FAMILY="debian"
elif command -v dnf >/dev/null 2>&1; then
    FAMILY="rhel"
    PKG="dnf"
elif command -v yum >/dev/null 2>&1; then
    FAMILY="rhel"
    PKG="yum"
else
    die "无法识别的包管理器"
fi
log "detected family: $FAMILY"

# ---------- 1. 基础工具 ----------
log "[1/6] 安装基础工具"
if [ "$FAMILY" = "debian" ]; then
    export DEBIAN_FRONTEND=noninteractive
    apt-get update -qq
    apt-get install -y -qq ca-certificates curl gnupg lsb-release tar
else
    $PKG install -y -q ca-certificates curl tar
fi

# ---------- 2. 安装 Docker ----------
log "[2/6] 安装 Docker"
if command -v docker >/dev/null 2>&1; then
    log "already installed: $(docker --version)"
else
    if [ "$FAMILY" = "debian" ]; then
        MIRROR="https://mirrors.aliyun.com/docker-ce"
        curl -fsSL --max-time 20 "${MIRROR}/linux/ubuntu/gpg" -o /tmp/docker.gpg 2>/dev/null \
          || { MIRROR="https://mirrors.tuna.tsinghua.edu.cn/docker-ce"; curl -fsSL --max-time 20 "${MIRROR}/linux/ubuntu/gpg" -o /tmp/docker.gpg; }
        install -m 0755 -d /etc/apt/keyrings
        gpg --dearmor -o /etc/apt/keyrings/docker.gpg < /tmp/docker.gpg
        chmod a+r /etc/apt/keyrings/docker.gpg
        CODENAME=$(lsb_release -cs)
        echo "deb [arch=$(dpkg --print-architecture) signed-by=/etc/apt/keyrings/docker.gpg] ${MIRROR}/linux/ubuntu ${CODENAME} stable" \
            > /etc/apt/sources.list.d/docker.list
        apt-get update -qq
        apt-get install -y -qq docker-ce docker-ce-cli containerd.io docker-buildx-plugin docker-compose-plugin
    else
        # RHEL 系：优先阿里云 docker-ce 镜像
        $PKG install -y -q dnf-plugins-core 2>/dev/null || $PKG install -y -q yum-utils
        REPO="https://mirrors.aliyun.com/docker-ce/linux/centos/docker-ce.repo"
        if command -v dnf >/dev/null 2>&1; then
            dnf config-manager --add-repo "$REPO" || true
            dnf install -y docker-ce docker-ce-cli containerd.io docker-buildx-plugin docker-compose-plugin \
              || dnf install -y --nobest docker-ce docker-ce-cli containerd.io docker-buildx-plugin docker-compose-plugin
        else
            yum-config-manager --add-repo "$REPO" || true
            yum install -y docker-ce docker-ce-cli containerd.io docker-buildx-plugin docker-compose-plugin
        fi
    fi
fi

# ---------- 3. 配置 Docker ----------
log "[3/6] 配置镜像加速与日志轮转"
mkdir -p /etc/docker
cat > /etc/docker/daemon.json <<'JSON'
{
  "registry-mirrors": [
    "https://docker.m.daocloud.io",
    "https://docker.1ms.run"
  ],
  "log-driver": "json-file",
  "log-opts": { "max-size": "20m", "max-file": "3" }
}
JSON

if command -v systemctl >/dev/null 2>&1; then
    systemctl enable docker >/dev/null 2>&1 || true
    systemctl restart docker
else
    service docker restart || true
fi
sleep 4
docker info --format 'Docker {{.ServerVersion}} / {{.OperatingSystem}}' || die "Docker 启动失败"

# ---------- 4. 准备项目 ----------
log "[4/6] 准备项目目录"
if [ ! -d "$APP_DIR" ]; then
    if [ -f /root/student-spending.tar.gz ]; then
        mkdir -p /opt
        tar -xzf /root/student-spending.tar.gz -C /opt
        log "extracted to $APP_DIR"
    else
        die "未找到 /root/student-spending.tar.gz，请先上传"
    fi
fi
cd "$APP_DIR"
[ -f docker-compose.yml ] || die "当前目录没有 docker-compose.yml"

# ---------- 5. 构建 ----------
log "[5/6] 构建镜像（首次约 3-8 分钟）"
docker compose build || die "镜像构建失败，查看上方日志"

# ---------- 6. 启动 ----------
log "[6/6] 启动服务"
docker compose up -d
log "等待数据库就绪与首次入库（约 2-4 分钟）..."
READY=0
for i in $(seq 1 72); do
    if curl -fsS --max-time 3 http://127.0.0.1:8000/health >/dev/null 2>&1; then
        READY=1
        log "服务已就绪（等待 $((i*5)) 秒）"
        break
    fi
    sleep 5
done

echo
echo "================ 部署结果 ================"
docker compose ps
echo
echo "--- 健康检查 ---"
curl -s http://127.0.0.1:8000/health || echo "(未就绪)"
echo
echo "--- 数据量 ---"
docker compose exec -T db psql -U ssp -d ssp -c "SELECT COUNT(*) AS tx_rows, ROUND(SUM(amount)::numeric,2) AS total FROM transactions;" 2>/dev/null || echo "(查询失败，稍后用日志确认)"
echo
PUBLIC_IP=$(curl -s --max-time 5 ifconfig.me 2>/dev/null || echo "101.37.89.183")
echo "访问地址: http://${PUBLIC_IP}:8000/"
echo "接口文档: http://${PUBLIC_IP}:8000/docs"
echo
if [ "$READY" = "0" ]; then
    echo "[警告] 健康检查未通过，请执行：docker compose logs --tail=80 app"
fi
echo "=========================================="
