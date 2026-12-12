FROM python:3.12-slim

LABEL maintainer="student-spending" \
      description="校园一卡通消费数据分析平台"

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    PIP_INDEX_URL=https://mirrors.aliyun.com/pypi/simple/ \
    TZ=Asia/Shanghai

WORKDIR /app

# 依赖单独一层，代码变更时可复用缓存
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# 应用代码
COPY app ./app
COPY web ./web
COPY scripts ./scripts

# 原始数据随镜像分发，容器首次启动时自动入库
COPY data/raw ./data/raw

RUN chmod +x scripts/entrypoint.sh && mkdir -p data

EXPOSE 8000

HEALTHCHECK --interval=30s --timeout=5s --start-period=40s --retries=3 \
    CMD python -c "import urllib.request,sys; sys.exit(0 if urllib.request.urlopen('http://127.0.0.1:8000/health',timeout=3).status==200 else 1)"

ENTRYPOINT ["./scripts/entrypoint.sh"]
