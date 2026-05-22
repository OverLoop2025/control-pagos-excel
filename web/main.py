"""
web/main.py — Backend FastAPI para Control de Pagos → Excel

Diseñado para producción:
  - Límite de tamaño de subida (MAX_UPLOAD_MB, default 50 MB)
  - Semáforo de concurrencia (MAX_CONCURRENT, default 3 conversiones simultáneas)
  - Validación de cabecera PDF antes de procesar
  - Limpieza robusta de archivos temporales (siempre en finally)
  - Endpoint /health para healthcheck
  - Logging estructurado
  - Mensajes de error claros para el usuario
  - Encabezado X-Process-Time para monitoreo

Variables de entorno:
  MAX_UPLOAD_MB       Tamaño máximo del PDF en MB        (default: 50)
  MAX_CONCURRENT      Conversiones simultáneas máximas   (default: 3)
  PORT                Puerto del servidor                 (default: 8000)
"""

from __future__ import annotations

import asyncio
import logging
import os
import shutil
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor
from contextlib import asynccontextmanager
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles

import sys
sys.path.insert(0, str(Path(__file__).parent.parent))
from core.converter import convert_pdf_to_excel  # noqa: E402

# ── Configuración desde entorno ──────────────────────────────────────────────
MAX_UPLOAD_BYTES: int = int(os.getenv("MAX_UPLOAD_MB", "50")) * 1024 * 1024
MAX_CONCURRENT: int   = int(os.getenv("MAX_CONCURRENT", "3"))

# ── Logging ──────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s — %(message)s",
    datefmt="%Y-%m-%dT%H:%M:%S",
)
log = logging.getLogger("cpagos")

# ── Aplicación ───────────────────────────────────────────────────────────────
_STATIC_DIR = Path(__file__).parent / "static"
_INDEX_HTML = _STATIC_DIR / "index.html"


@asynccontextmanager
async def lifespan(_: FastAPI):
    log.info(
        "Startup | port=%s | max_upload_mb=%s | max_concurrent=%s | static_index=%s",
        os.getenv("PORT", "8000"),
        MAX_UPLOAD_BYTES // (1024 * 1024),
        MAX_CONCURRENT,
        _INDEX_HTML.exists(),
    )
    yield
    log.info("Shutdown")


app = FastAPI(
    title="Control de Pagos → Excel",
    docs_url=None,
    redoc_url=None,
    lifespan=lifespan,
)
app.mount("/static", StaticFiles(directory=str(_STATIC_DIR)), name="static")

# Pool de hilos para la conversión (operación CPU/IO intensiva)
_executor = ThreadPoolExecutor(max_workers=MAX_CONCURRENT + 2)

# Semáforo: máximo MAX_CONCURRENT conversiones corriendo en paralelo
_sem = asyncio.Semaphore(MAX_CONCURRENT)


# ── Middleware de timing ─────────────────────────────────────────────────────
@app.middleware("http")
async def add_process_time_header(request: Request, call_next):
    t0 = time.perf_counter()
    response = await call_next(request)
    elapsed = time.perf_counter() - t0
    response.headers["X-Process-Time"] = f"{elapsed:.3f}s"
    return response


# ── Rutas ────────────────────────────────────────────────────────────────────

@app.get("/health")
async def health() -> JSONResponse:
    """Healthcheck para Railway / Docker. Devuelve 200 solo si la app esta lista."""
    static_ok = _INDEX_HTML.exists()
    payload = {
        "status": "ok" if static_ok else "degraded",
        "service": "control-pagos-excel",
        "checks": {"static_index": static_ok},
        "limits": {
            "max_upload_mb": MAX_UPLOAD_BYTES // (1024 * 1024),
            "max_concurrent": MAX_CONCURRENT,
        },
    }
    return JSONResponse(payload, status_code=200 if static_ok else 503)


@app.get("/healthz")
async def healthz() -> JSONResponse:
    """Alias comun para probes externas."""
    return await health()


@app.get("/", response_class=HTMLResponse)
async def index() -> HTMLResponse:
    html = _INDEX_HTML.read_text(encoding="utf-8")
    return HTMLResponse(content=html)


@app.post("/convert")
async def convert(pdf: UploadFile = File(...)) -> Response:
    """
    Recibe un PDF de Control de Pagos y devuelve el Excel generado.

    Validaciones realizadas:
      1. Extensión del archivo (.pdf)
      2. Tamaño máximo (MAX_UPLOAD_MB)
      3. Cabecera mágica del PDF (%PDF-)
      4. PDF no corrupto / no vacío / no protegido con contraseña
      5. Semáforo de concurrencia (rechaza si hay MAX_CONCURRENT en curso)
    """
    filename = (pdf.filename or "").strip()

    # 1) Validar extensión
    if not filename.lower().endswith(".pdf"):
        raise HTTPException(
            status_code=400,
            detail="Solo se aceptan archivos PDF (.pdf). Verifica el archivo seleccionado.",
        )

    # 2) Leer en memoria con límite de tamaño
    try:
        raw = await pdf.read()
    except Exception as exc:
        log.warning("Error leyendo upload: %s", exc)
        raise HTTPException(status_code=400, detail=f"No se pudo leer el archivo: {exc}")

    if len(raw) > MAX_UPLOAD_BYTES:
        size_mb = len(raw) / (1024 * 1024)
        limit_mb = MAX_UPLOAD_BYTES // (1024 * 1024)
        raise HTTPException(
            status_code=413,
            detail=(
                f"El archivo pesa {size_mb:.1f} MB y supera el límite permitido de {limit_mb} MB. "
                "Divide el PDF o contacta al administrador."
            ),
        )

    if len(raw) == 0:
        raise HTTPException(status_code=400, detail="El archivo está vacío.")

    # 3) Validar cabecera mágica del PDF
    if not raw[:5] == b"%PDF-":
        raise HTTPException(
            status_code=422,
            detail=(
                "El archivo no es un PDF válido (cabecera incorrecta). "
                "Asegúrate de subir un archivo .pdf real, no uno renombrado."
            ),
        )

    # 4) Verificar concurrencia disponible (sin bloquear indefinidamente)
    if _sem.locked() and _sem._value == 0:  # type: ignore[attr-defined]
        raise HTTPException(
            status_code=503,
            detail=(
                "El servidor está procesando el máximo de conversiones simultáneas. "
                "Intenta de nuevo en unos segundos."
            ),
        )

    log.info("Iniciando conversión | archivo=%s | tamaño=%.1f KB", filename, len(raw) / 1024)
    t0 = time.perf_counter()
    tmpdir: str | None = None

    try:
        async with _sem:
            # Guardar PDF en disco temporal
            tmpdir = tempfile.mkdtemp(prefix="cpagos_")
            pdf_path = os.path.join(tmpdir, "input.pdf")
            with open(pdf_path, "wb") as f:
                f.write(raw)

            out_xlsx = os.path.join(tmpdir, "output.xlsx")

            # Correr conversión en hilo (no bloquea el event loop)
            loop = asyncio.get_event_loop()
            actual_out: str = await loop.run_in_executor(
                _executor,
                lambda: convert_pdf_to_excel(pdf_path, out_xlsx=out_xlsx),
            )

            with open(actual_out, "rb") as f:
                excel_bytes = f.read()

        elapsed = time.perf_counter() - t0
        stem = Path(filename).stem
        download_name = f"{stem}_excel.xlsx"

        log.info(
            "Conversión exitosa | archivo=%s | excel=%.1f KB | tiempo=%.2fs",
            filename, len(excel_bytes) / 1024, elapsed,
        )

        return Response(
            content=excel_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{download_name}"'},
        )

    except HTTPException:
        raise

    except ValueError as exc:
        # Errores de validación del conversor (PDF corrupto, vacío, contraseña, etc.)
        log.warning("PDF inválido | archivo=%s | error=%s", filename, exc)
        raise HTTPException(status_code=422, detail=str(exc))

    except Exception as exc:
        log.error("Error inesperado en conversión | archivo=%s | error=%s", filename, exc, exc_info=True)
        raise HTTPException(
            status_code=500,
            detail=(
                "Error interno al procesar el PDF. "
                f"Detalle: {exc}. "
                "Si el problema persiste, contacta al administrador."
            ),
        )

    finally:
        # Limpiar archivos temporales siempre, incluso si hay error
        if tmpdir:
            shutil.rmtree(tmpdir, ignore_errors=True)
