FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PAD_STORAGE_DIR=/data/storage

RUN apt-get update && apt-get install -y --no-install-recommends \
    fonts-dejavu-core \
    icc-profiles-free \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py .
COPY pcp_anac.py .
COPY templates/ ./templates/

RUN mkdir -p /data/storage
EXPOSE 8000

CMD ["sh", "-c", "uvicorn app:app --host 0.0.0.0 --port ${PORT:-8000} --proxy-headers --forwarded-allow-ips='*'"]