# Imagen de producción para la versión web
# PyMuPDF >= 1.21 incluye MuPDF compilado y no necesita libmupdf-dev.
FROM python:3.12-slim-bookworm

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1

WORKDIR /app

# Instalar solo lo que realmente necesita PyMuPDF en slim:
# gcc y libglib2 son necesarios en algunas builds de PyMuPDF sobre ARM/amd64 slim.
RUN apt-get update && apt-get install -y --no-install-recommends \
        libglib2.0-0 \
    && rm -rf /var/lib/apt/lists/*

# Instalar dependencias Python (sin PySide6)
COPY web/requirements.txt web/requirements.txt
RUN pip install --no-cache-dir -r web/requirements.txt

# Script de arranque con exec para propagar senales correctamente.
COPY scripts/start-web.sh /usr/local/bin/start-web
RUN chmod +x /usr/local/bin/start-web

# Copiar solo el motor y la capa web (no app/ ni assets de escritorio)
COPY core/ core/
COPY web/ web/

EXPOSE 8000

# Healthcheck: llama al endpoint /health cada 30s
HEALTHCHECK --interval=30s --timeout=10s --start-period=20s --retries=3 \
    CMD python -c "import urllib.request, sys, os; \
        port=os.environ.get('PORT','8000'); \
        r=urllib.request.urlopen(f'http://localhost:{port}/health',timeout=8); \
        sys.exit(0 if r.status==200 else 1)"

CMD ["start-web"]
