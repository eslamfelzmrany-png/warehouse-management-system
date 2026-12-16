FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PORT=8080 \
    DATABASE_PATH=/data/warehouse.db

WORKDIR /tmp/build
COPY warehouse-management-system-ready.zip /tmp/build/source.zip
RUN apt-get update \
    && apt-get install -y --no-install-recommends unzip \
    && unzip -q source.zip \
    && mkdir -p /app /data \
    && cp -a warehouse_web/. /app/ \
    && rm -rf /var/lib/apt/lists/* /tmp/build

WORKDIR /app
RUN pip install --no-cache-dir -r requirements.txt

EXPOSE 8080
CMD ["sh", "-c", "gunicorn --bind 0.0.0.0:${PORT:-8080} --workers 2 --timeout 120 app:app"]
