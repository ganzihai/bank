FROM python:3.12-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    TZ=Asia/Shanghai

WORKDIR /app

COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

COPY main.py ./

RUN mkdir -p /data/input /data/output
VOLUME ["/data/input", "/data/output"]

ENTRYPOINT ["python", "/app/main.py"]
CMD ["--input", "/data/input", "--output", "/data/output"]
