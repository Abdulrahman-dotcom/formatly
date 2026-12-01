FROM python:3.12-slim

ENV DEBIAN_FRONTEND=noninteractive \
    PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    SOFFICE_PATH=/usr/bin/soffice \
    MAX_CONCURRENT_JOBS=1 \
    MAX_UPLOAD_MB=10 \
    HOME=/home/formatly

RUN apt-get update \
    && apt-get install -y --no-install-recommends \
       libreoffice-writer libreoffice-core fonts-liberation fonts-dejavu-core \
    && rm -rf /var/lib/apt/lists/* \
    && useradd --create-home --home-dir /home/formatly --shell /usr/sbin/nologin formatly \
    && mkdir -p /app/storage/uploads /app/storage/outputs /app/storage/jobs \
    && chown -R formatly:formatly /app/storage /home/formatly

WORKDIR /app
COPY requirements.txt ./requirements.txt
RUN pip install --no-cache-dir -r requirements.txt

COPY app/ ./app/
COPY templates/ ./templates/
COPY frontend/ ./frontend/

RUN chown -R formatly:formatly /app
USER formatly

EXPOSE 8000
CMD ["sh", "-c", "uvicorn app.main:app --host 0.0.0.0 --port ${PORT:-8000} --workers 1"]
