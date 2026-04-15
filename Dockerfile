# Imagen de producción para la versión web
# PyMuPDF >= 1.21 incluye MuPDF compilado — NO necesita libmupdf-dev del sistema.
FROM python:3.12-slim

WORKDIR /app

# Instalar solo lo que realmente necesita PyMuPDF en slim:
# gcc y libglib2 son necesarios en algunas builds de PyMuPDF sobre ARM/amd64 slim.
RUN apt-get update && apt-get install -y --no-install-recommends \
        libglib2.0-0 \
    && rm -rf /var/lib/apt/lists/*

# Instalar dependencias Python (sin PySide6)
COPY web/requirements.txt web/requirements.txt
RUN pip install --no-cache-dir -r web/requirements.txt

# Copiar solo el motor y la capa web (no app/ ni assets de escritorio)
COPY core/ core/
COPY web/ web/

EXPOSE 8000

# Healthcheck: llama al endpoint /health cada 30s
HEALTHCHECK --interval=30s --timeout=10s --start-period=20s --retries=3 \
    CMD python -c "import urllib.request, sys; \
        r=urllib.request.urlopen('http://localhost:8000/health',timeout=8); \
        sys.exit(0 if r.status==200 else 1)"

# Un solo worker uvicorn (Railway asigna contenedores, no procesos)
# --log-level info para logs útiles en producción
CMD ["uvicorn", "web.main:app", \
     "--host", "0.0.0.0", \
     "--port", "8000", \
     "--workers", "1", \
     "--log-level", "info", \
     "--timeout-keep-alive", "75"]
