"""
scripts/test_conversion.py
==========================
Suite de tests reproducibles para el conversor PDF → Excel.

Cómo ejecutar:
    python scripts/test_conversion.py

Cómo ejecutar contra un servidor en vivo:
    python scripts/test_conversion.py --url http://localhost:8000

Todos los tests generan un resultado PASS/FAIL con detalle.
Un fallo en cualquier test termina con exit code 1.
"""

from __future__ import annotations

import argparse
import io
import os
import sys
import tempfile
import shutil

# Ensure UTF-8 output on Windows consoles (cp1252 can't encode arrows/accents)
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

# Añadir raíz al path
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

PASS = "\033[92mPASS\033[0m"
FAIL = "\033[91mFAIL\033[0m"
WARN = "\033[93mWARN\033[0m"

_failed = []

def check(name: str, condition: bool, detail: str = "") -> bool:
    status = PASS if condition else FAIL
    print(f"  [{status}] {name}" + (f" — {detail}" if detail else ""))
    if not condition:
        _failed.append(name)
    return condition


# ── Tests locales (sin servidor) ─────────────────────────────────────────────

def test_local(pdf_path: str):
    from core.converter import convert_pdf_to_excel
    import openpyxl

    print("\n=== TESTS LOCALES (core/converter.py) ===")

    # Test 1: PDF de prueba real
    print("\n[1] Conversión del PDF de prueba")
    tmpdir = tempfile.mkdtemp()
    try:
        out = convert_pdf_to_excel(pdf_path, out_xlsx=os.path.join(tmpdir, "out.xlsx"))
        wb = openpyxl.load_workbook(out)

        check("Genera archivo Excel", os.path.exists(out))
        check("Hoja INFO existe",    "INFO" in wb.sheetnames)
        check("Hoja RESUMEN existe", "RESUMEN" in wb.sheetnames)
        check("Hoja ERRORES existe", "ERRORES" in wb.sheetnames)
        check("Hoja escuela existe", any("DOCTORADO" in s.upper() for s in wb.sheetnames))

        ws_esc = next((wb[s] for s in wb.sheetnames if "DOCTORADO" in s.upper()), None)
        if ws_esc:
            total = sum(
                float(ws_esc.cell(r, 8).value)
                for r in range(5, ws_esc.max_row - 6)
                if isinstance(ws_esc.cell(r, 8).value, (int, float))
            )
            check("Suma importe pagado = 225,249.60",
                  abs(total - 225249.60) < 0.01,
                  f"obtenido: {total:.2f}")

            recs = sum(1 for r in range(5, ws_esc.max_row - 6)
                      if ws_esc.cell(r, 2).value is not None)
            check("580 registros de datos", recs == 580, f"obtenido: {recs}")

            empty_nombre = sum(1 for r in range(5, ws_esc.max_row - 6)
                               if ws_esc.cell(r, 2).value and not ws_esc.cell(r, 4).value)
            check("Sin nombres vacíos", empty_nombre == 0, f"vacios: {empty_nombre}")

            empty_doc = sum(1 for r in range(5, ws_esc.max_row - 6)
                            if ws_esc.cell(r, 2).value and not ws_esc.cell(r, 5).value)
            check("Sin DOC_DEUDA vacíos", empty_doc == 0, f"vacios: {empty_doc}")

            trailing = [ws_esc.cell(r, 12).value for r in range(5, ws_esc.max_row - 6)
                        if ws_esc.cell(r, 12).value and
                        str(ws_esc.cell(r, 12).value).strip().endswith((' -', ' –', ' —'))]
            check("Sin observaciones con trailing dash", len(trailing) == 0,
                  f"encontradas: {len(trailing)}")

            # La obs ambigua original era exactamente esta cadena truncada.
            # Tras la segunda pasada contextual debe haber sido resuelta.
            TRUNCATED_FORM = "INSCRIPCIÓN DEL PROYECTO DE TESIS Y"
            still_truncated = [ws_esc.cell(r, 12).value for r in range(5, ws_esc.max_row - 6)
                                if str(ws_esc.cell(r, 12).value or "").strip() == TRUNCATED_FORM]
            check("Obs 'INSCRIPCIÓN DEL PROYECTO DE TESIS Y' resueltas",
                  len(still_truncated) == 0,
                  f"aún truncadas: {len(still_truncated)}")

    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

    # Test 2: Validación de errores esperados
    print("\n[2] Validación de PDFs inválidos")
    from core.converter import convert_pdf_to_excel

    # Archivo que no existe
    try:
        convert_pdf_to_excel("/no/existe/archivo.pdf")
        check("PDF inexistente lanza error", False, "no lanzó excepción")
    except (ValueError, OSError):
        check("PDF inexistente lanza error", True)

    # Archivo con cabecera incorrecta (no PDF)
    tmpdir2 = tempfile.mkdtemp()
    try:
        fake = os.path.join(tmpdir2, "fake.pdf")
        with open(fake, "wb") as f:
            f.write(b"Esto no es un PDF\n" * 100)
        try:
            convert_pdf_to_excel(fake)
            check("PDF falso (sin cabecera %PDF-) lanza ValueError", False, "no lanzó excepción")
        except ValueError as e:
            check("PDF falso (sin cabecera %PDF-) lanza ValueError", "cabecera" in str(e).lower() or "válido" in str(e).lower(),
                  f"mensaje: {e}")
    finally:
        shutil.rmtree(tmpdir2, ignore_errors=True)

    # Archivo con extensión incorrecta
    try:
        convert_pdf_to_excel("archivo.xlsx")
        check("Extensión no-PDF lanza ValueError", False)
    except ValueError:
        check("Extensión no-PDF lanza ValueError", True)

    # Test 3: IMP_PAGADO tracking
    print("\n[3] Auditoría IMP_PAGADO")
    tmpdir3 = tempfile.mkdtemp()
    try:
        out = convert_pdf_to_excel(pdf_path, out_xlsx=os.path.join(tmpdir3, "out.xlsx"))
        wb = openpyxl.load_workbook(out)
        ws_info = wb["INFO"]
        imp_top_row = None
        for r in range(1, ws_info.max_row + 1):
            v = str(ws_info.cell(r, 1).value or "")
            if "IMP_PAGADO" in v.upper() and "TOP" in v.upper():
                imp_top_row = ws_info.cell(r, 2).value
                break
        if imp_top_row is not None:
            check("INFO tiene contador IMP_PAGADO desde TOP", True,
                  f"valor={imp_top_row}")
            check("En este PDF todos vienen de BOTTOM (0 desde TOP)",
                  imp_top_row == 0, f"desde TOP: {imp_top_row}")
        else:
            check("INFO tiene contador IMP_PAGADO desde TOP", False, "fila no encontrada")
    finally:
        shutil.rmtree(tmpdir3, ignore_errors=True)


# ── Tests contra servidor HTTP ────────────────────────────────────────────────

def test_http(url: str, pdf_path: str):
    import urllib.request
    import urllib.error

    base = url.rstrip("/")
    print(f"\n=== TESTS HTTP contra {base} ===")

    # Test 1: Healthcheck
    print("\n[1] Healthcheck")
    try:
        r = urllib.request.urlopen(f"{base}/health", timeout=15)
        data = r.read().decode("utf-8", errors="replace")
        check("GET /health -> 200", r.status == 200, f"status={r.status}")
        check("Responde JSON con status=ok", '"ok"' in data, f"body={data[:80]}")
    except Exception as e:
        check("GET /health accesible", False, str(e))
        return  # Si el servidor no responde, no tiene sentido continuar

    # Test 2: GET /
    print("\n[2] Interfaz web")
    try:
        r = urllib.request.urlopen(f"{base}/", timeout=15)
        html = r.read().decode("utf-8", errors="replace")
        check("GET / -> 200", r.status == 200)
        check("Contiene interfaz HTML", "<title>" in html and "PDF" in html)
    except Exception as e:
        check("GET / accesible", False, str(e))

    # Test 3: Conversión real
    print("\n[3] Conversión POST /convert")
    import email.mime.multipart, email.mime.base, email.encoders

    with open(pdf_path, "rb") as f:
        pdf_bytes = f.read()

    # Construir multipart/form-data manualmente (sin requests)
    boundary = b"----TestBoundary12345"
    body = (
        b"--" + boundary + b"\r\n"
        b'Content-Disposition: form-data; name="pdf"; filename="test.pdf"\r\n'
        b"Content-Type: application/pdf\r\n\r\n"
        + pdf_bytes + b"\r\n"
        b"--" + boundary + b"--\r\n"
    )
    req = urllib.request.Request(
        f"{base}/convert",
        data=body,
        method="POST",
        headers={"Content-Type": f"multipart/form-data; boundary={boundary.decode()}"},
    )
    try:
        r = urllib.request.urlopen(req, timeout=120)
        excel_data = r.read()
        check("POST /convert → 200", r.status == 200)
        check("Respuesta es Excel válido",
              excel_data[:4] == b"PK\x03\x04",  # ZIP/xlsx magic
              f"primeros bytes: {excel_data[:4]!r}")
        check("Excel tiene contenido (> 10 KB)", len(excel_data) > 10_000,
              f"tamaño: {len(excel_data)} bytes")
        cd = r.headers.get("Content-Disposition", "")
        check("Content-Disposition tiene filename", "filename=" in cd, cd)

        # Verificar contenido del Excel
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(excel_data))
        check("Excel tiene hoja INFO", "INFO" in wb.sheetnames)
        ws_esc = next((wb[s] for s in wb.sheetnames if "DOCTORADO" in s.upper()), None)
        if ws_esc:
            total = sum(
                float(ws_esc.cell(r, 8).value)
                for r in range(5, ws_esc.max_row - 6)
                if isinstance(ws_esc.cell(r, 8).value, (int, float))
            )
            check("Suma S/225,249.60 via HTTP", abs(total - 225249.60) < 0.01,
                  f"obtenido: {total:.2f}")
    except urllib.error.HTTPError as e:
        check("POST /convert exitoso", False, f"HTTP {e.code}: {e.read().decode()[:200]}")
    except Exception as e:
        check("POST /convert accesible", False, str(e))

    # Test 4: Archivo inválido
    print("\n[4] Manejo de errores")
    fake_body = (
        b"--" + boundary + b"\r\n"
        b'Content-Disposition: form-data; name="pdf"; filename="fake.pdf"\r\n'
        b"Content-Type: application/pdf\r\n\r\n"
        b"Esto no es un PDF real\n" * 10 + b"\r\n"
        b"--" + boundary + b"--\r\n"
    )
    req2 = urllib.request.Request(
        f"{base}/convert",
        data=fake_body,
        method="POST",
        headers={"Content-Type": f"multipart/form-data; boundary={boundary.decode()}"},
    )
    try:
        r2 = urllib.request.urlopen(req2, timeout=30)
        check("PDF inválido → error 4xx/5xx", False, "el servidor aceptó el archivo inválido")
    except urllib.error.HTTPError as e:
        check("PDF inválido → error 4xx/5xx", e.code in (400, 422, 500),
              f"status={e.code}")


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Tests de conversión PDF → Excel")
    parser.add_argument("--pdf", default="Control de Pagos-28-01-2026 00_23_36.pdf",
                        help="Ruta al PDF de prueba")
    parser.add_argument("--url", default=None,
                        help="URL del servidor para tests HTTP (ej. http://localhost:8000)")
    args = parser.parse_args()

    pdf_path = os.path.abspath(args.pdf)
    if not os.path.exists(pdf_path):
        print(f"ERROR: No se encontró el PDF de prueba en: {pdf_path}")
        print("Asegúrate de ejecutar desde la raíz del proyecto.")
        sys.exit(1)

    test_local(pdf_path)

    if args.url:
        test_http(args.url, pdf_path)
    else:
        print(f"\n[INFO] Para tests HTTP: python scripts/test_conversion.py --url http://localhost:8000")

    print()
    if _failed:
        print(f"  {FAIL} {len(_failed)} test(s) fallaron: {', '.join(_failed)}")
        sys.exit(1)
    else:
        print(f"  {PASS} Todos los tests pasaron.")
        sys.exit(0)


if __name__ == "__main__":
    main()
