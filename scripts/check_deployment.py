"""
Smoke checks for the public or local web deployment.

Usage examples:
    python scripts/check_deployment.py --url https://example.up.railway.app
    python scripts/check_deployment.py --url http://127.0.0.1:8000 --convert --pdf sample.pdf
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
import urllib.error
import urllib.parse
import urllib.request


def read_response(req: urllib.request.Request, timeout: int):
    try:
        with urllib.request.urlopen(req, timeout=timeout) as response:
            headers = {key.lower(): value for key, value in response.headers.items()}
            return response.status, headers, response.read()
    except urllib.error.HTTPError as exc:
        headers = {key.lower(): value for key, value in exc.headers.items()}
        return exc.code, headers, exc.read()


def fetch_text(url: str, timeout: int):
    req = urllib.request.Request(url, method="GET")
    status, headers, body = read_response(req, timeout=timeout)
    text = body.decode("utf-8", errors="replace")
    return status, headers, text


def looks_like_railway_application_not_found(status: int, headers: dict[str, str], body: str) -> bool:
    server = headers.get("server", "").lower()
    edge = headers.get("x-railway-edge", "")
    fallback = headers.get("x-railway-fallback", "").lower()
    return (
        status == 404
        and server.startswith("railway-edge")
        and bool(edge)
        and fallback == "true"
        and "Application not found" in body
    )


def ensure_ok(base_url: str, timeout: int):
    health_url = urllib.parse.urljoin(base_url.rstrip("/") + "/", "health")
    index_url = urllib.parse.urljoin(base_url.rstrip("/") + "/", "")

    health_status, health_headers, health_body = fetch_text(health_url, timeout=timeout)
    if looks_like_railway_application_not_found(health_status, health_headers, health_body):
        raise RuntimeError(
            "Railway edge responde 'Application not found'. "
            "La URL publica existe, pero no apunta a un servicio activo."
        )
    if health_status != 200:
        raise RuntimeError(f"GET {health_url} devolvio {health_status}: {health_body[:200]}")

    try:
        payload = json.loads(health_body)
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"GET {health_url} no devolvio JSON valido: {exc}") from exc

    if payload.get("status") != "ok":
        raise RuntimeError(f"GET {health_url} devolvio estado no saludable: {payload}")

    index_status, index_headers, index_body = fetch_text(index_url, timeout=timeout)
    if looks_like_railway_application_not_found(index_status, index_headers, index_body):
        raise RuntimeError(
            "La raiz publica responde 'Application not found'. "
            "Revisa Public Networking y el dominio del servicio en Railway."
        )
    if index_status != 200:
        raise RuntimeError(f"GET {index_url} devolvio {index_status}: {index_body[:200]}")
    if "<title>" not in index_body or "Control de Pagos" not in index_body:
        raise RuntimeError(f"GET {index_url} no parece servir la app esperada.")


def smoke_convert(base_url: str, pdf_path: str, timeout: int):
    if not os.path.exists(pdf_path):
        raise RuntimeError(f"No se encontro el PDF de smoke test: {pdf_path}")

    convert_url = urllib.parse.urljoin(base_url.rstrip("/") + "/", "convert")
    with open(pdf_path, "rb") as handle:
        pdf_bytes = handle.read()

    boundary = b"----SmokeBoundaryRailway"
    body = (
        b"--" + boundary + b"\r\n"
        b'Content-Disposition: form-data; name="pdf"; filename="smoke.pdf"\r\n'
        b"Content-Type: application/pdf\r\n\r\n"
        + pdf_bytes + b"\r\n"
        b"--" + boundary + b"--\r\n"
    )

    req = urllib.request.Request(
        convert_url,
        data=body,
        method="POST",
        headers={"Content-Type": f"multipart/form-data; boundary={boundary.decode()}"},
    )
    status, headers, payload = read_response(req, timeout=timeout)
    body_text = payload.decode("utf-8", errors="replace")

    if looks_like_railway_application_not_found(status, headers, body_text):
        raise RuntimeError(
            "POST /convert no llego a la app. Railway edge responde 'Application not found'."
        )
    if status != 200:
        raise RuntimeError(f"POST {convert_url} devolvio {status}: {body_text[:300]}")
    if payload[:4] != b"PK\x03\x04":
        raise RuntimeError("POST /convert no devolvio un archivo XLSX valido.")


def main() -> int:
    parser = argparse.ArgumentParser(description="Smoke checks para el despliegue web")
    parser.add_argument("--url", required=True, help="Base URL del despliegue")
    parser.add_argument("--timeout", type=int, default=20, help="Timeout por request en segundos")
    parser.add_argument("--retries", type=int, default=1, help="Intentos maximos")
    parser.add_argument(
        "--sleep-seconds",
        type=int,
        default=5,
        help="Espera entre intentos fallidos",
    )
    parser.add_argument("--convert", action="store_true", help="Probar tambien POST /convert")
    parser.add_argument("--pdf", default=None, help="PDF de prueba para --convert")
    args = parser.parse_args()

    base_url = args.url.strip()
    if not base_url.startswith(("http://", "https://")):
        base_url = "https://" + base_url

    last_error: Exception | None = None
    for attempt in range(1, args.retries + 1):
        try:
            ensure_ok(base_url, timeout=args.timeout)
            if args.convert:
                if not args.pdf:
                    raise RuntimeError("--convert requiere --pdf")
                smoke_convert(base_url, pdf_path=args.pdf, timeout=max(args.timeout, 120))
            print(f"OK: smoke check exitoso para {base_url}")
            return 0
        except Exception as exc:  # noqa: BLE001
            last_error = exc
            print(f"Intento {attempt}/{args.retries} fallo: {exc}", file=sys.stderr)
            if attempt < args.retries:
                time.sleep(args.sleep_seconds)

    print(f"ERROR: smoke check fallido para {base_url}", file=sys.stderr)
    if last_error is not None:
        print(str(last_error), file=sys.stderr)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
