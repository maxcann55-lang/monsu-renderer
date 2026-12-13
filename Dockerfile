# ---------------------------------------------------------------------------
# Monsu renderer container
#
# Runs the existing Python + LibreOffice + PyMuPDF pipeline as a private,
# HMAC-authenticated HTTP service so the Vercel app can render statements
# without the PC being online.
#
# Build:  docker build -t monsu-renderer .
# Run:    docker run -p 8080:8080 \
#           -e MONSU_SERVICE_SECRET=<shared-secret> \
#           -e MONSU_SERVICE_ID=monsu-web \
#           monsu-renderer
# Health: GET /health  ->  {"status":"ok"}
# ---------------------------------------------------------------------------
FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    MONSU_ROOT=/app \
    MONSU_DATA=/app/Data \
    MONSU_TEMPLATES=/app/Templates \
    MONSU_OUT=/app/Statements

# LibreOffice (Writer + Calc) is required by pdf_export.py. The Debian package
# names matter: libreoffice-headless does not exist in bookworm.
RUN apt-get update \
    && apt-get install -y --no-install-recommends \
        libreoffice-core \
        libreoffice-writer \
        libreoffice-calc \
        default-jre-headless \
        fonts-dejavu \
        fonts-liberation \
        fontconfig \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r /app/requirements.txt

# Application source (root-level pipeline modules imported by backend_api)
COPY backend_api/ /app/backend_api/
COPY pdf_export.py render_statements.py generate_transactions.py bankspec.py \
     paths.py /app/

# Read-only document assets
COPY Templates/ /app/Templates/
COPY Data/ /app/Data/

# Writable output tree (jobs.sqlite3 and rendered files live here)
RUN mkdir -p /app/Statements \
    && useradd -m monsu \
    && chown -R monsu:monsu /app
USER monsu

EXPOSE 8080

HEALTHCHECK --interval=30s --timeout=5s --start-period=20s --retries=3 \
    CMD python -c "import urllib.request,sys; sys.exit(0 if urllib.request.urlopen('http://127.0.0.1:8080/health', timeout=4).status == 200 else 1)"

# The service is HMAC-authenticated on every /internal/* route.
CMD ["uvicorn", "backend_api.app:app", "--host", "0.0.0.0", "--port", "8080", "--proxy-headers"]
