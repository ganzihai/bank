FROM python:3.12-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    TZ=Asia/Shanghai

WORKDIR /app

COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

COPY main.py web.py ./
COPY templates ./templates

RUN mkdir -p /data/input /data/output /data/work
VOLUME ["/data/input", "/data/output"]

EXPOSE 8080

# 网页方式（默认）：浏览器上传账单、下载工作簿
CMD ["gunicorn", "-b", "0.0.0.0:8080", "-w", "1", "--threads", "4", "--timeout", "300", "web:app"]

# 命令行方式：
#   docker run --rm -v $PWD/input:/data/input:ro -v $PWD/output:/data/output \
#     ghcr.io/ganzihai/bank:latest python main.py --input /data/input --output /data/output
