#!/usr/bin/env bash
# Deploy local a Koyeb usando el Dockerfile del repo.

set -euo pipefail

APP_NAME="${APP_NAME:-control-pagos-excel}"
SERVICE_NAME="${SERVICE_NAME:-control-pagos-excel}"
REGION="${REGION:-was}"
INSTANCE_TYPE="${INSTANCE_TYPE:-free}"
MAX_UPLOAD_MB="${MAX_UPLOAD_MB:-20}"
MAX_CONCURRENT="${MAX_CONCURRENT:-1}"
WAIT_TIMEOUT="${WAIT_TIMEOUT:-15m}"
PDF_PATH="${PDF_PATH:-Control de Pagos-28-01-2026 00_23_36.pdf}"
SKIP_CONVERT_CHECK="${SKIP_CONVERT_CHECK:-0}"

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "${SCRIPT_DIR}/.." && pwd)"

find_koyeb() {
    if command -v koyeb >/dev/null 2>&1; then
        command -v koyeb
        return
    fi

    if [[ -x "${PROJECT_ROOT}/.tools/koyeb-cli/koyeb.exe" ]]; then
        printf '%s\n' "${PROJECT_ROOT}/.tools/koyeb-cli/koyeb.exe"
        return
    fi

    echo ""
}

find_python() {
    if command -v python3 >/dev/null 2>&1; then
        command -v python3
        return
    fi

    if command -v python >/dev/null 2>&1; then
        command -v python
        return
    fi

    echo ""
}

extract_url() {
    "${PYTHON_BIN}" - "$1" <<'PY'
import re
import sys

text = sys.argv[1]
match = re.search(r"https://[A-Za-z0-9.-]+\.koyeb\.app", text)
if match:
    print(match.group(0))
    raise SystemExit(0)

match = re.search(r"([A-Za-z0-9.-]+\.koyeb\.app)", text)
if match:
    print("https://" + match.group(1))
PY
}

KOYEB_BIN="$(find_koyeb)"
if [[ -z "${KOYEB_BIN}" ]]; then
    echo "ERROR: no se encontró Koyeb CLI."
    exit 1
fi

PYTHON_BIN="$(find_python)"
if [[ -z "${PYTHON_BIN}" ]]; then
    echo "ERROR: no se encontró python ni python3."
    exit 1
fi

pushd "${PROJECT_ROOT}" >/dev/null

if ! "${KOYEB_BIN}" whoami -o json >/dev/null 2>&1; then
    echo "No hay sesión activa en Koyeb. Ejecuta primero: ${KOYEB_BIN} login"
    exit 1
fi

"${KOYEB_BIN}" deploy . "${APP_NAME}/${SERVICE_NAME}" \
  --archive-builder docker \
  --archive-docker-dockerfile Dockerfile \
  --archive-ignore-dir .git \
  --archive-ignore-dir .venv \
  --archive-ignore-dir build \
  --archive-ignore-dir dist \
  --archive-ignore-dir memory \
  --archive-ignore-dir .tools \
  --ports 8000:http \
  --routes /:8000 \
  --checks 8000:http:/health \
  --checks-grace-period 8000=20 \
  --env "PORT=8000" \
  --env "MAX_UPLOAD_MB=${MAX_UPLOAD_MB}" \
  --env "MAX_CONCURRENT=${MAX_CONCURRENT}" \
  --instance-type "${INSTANCE_TYPE}" \
  --regions "${REGION}" \
  --wait \
  --wait-timeout "${WAIT_TIMEOUT}"

SERVICE_JSON="$("${KOYEB_BIN}" services get "${SERVICE_NAME}" --app "${APP_NAME}" -o json)"
PUBLIC_URL="$(extract_url "${SERVICE_JSON}" || true)"

if [[ -n "${PUBLIC_URL}" ]]; then
    SMOKE_ARGS=(scripts/check_deployment.py --url "${PUBLIC_URL}" --retries 12 --sleep-seconds 10)
    if [[ "${SKIP_CONVERT_CHECK}" != "1" && -f "${PDF_PATH}" ]]; then
        SMOKE_ARGS+=(--convert --pdf "${PDF_PATH}")
    fi
    "${PYTHON_BIN}" "${SMOKE_ARGS[@]}"
    echo "URL pública: ${PUBLIC_URL}"
else
    echo "No pude detectar la URL pública automáticamente."
    echo "${SERVICE_JSON}"
fi

popd >/dev/null
