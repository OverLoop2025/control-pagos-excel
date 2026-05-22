#!/usr/bin/env bash
# scripts/deploy.sh
# Deploy completo: GitHub + Railway + smoke checks
# Ejecutar desde la raíz del proyecto una vez autenticado con gh y railway.
#
# Requisitos previos (una sola vez):
#   gh auth login          <- abre browser para GitHub
#   railway login          <- abre browser para Railway
#
# Uso:
#   bash scripts/deploy.sh
#   bash scripts/deploy.sh --repo-name control-pagos-excel

set -euo pipefail

usage() {
    cat <<'EOF'
Uso:
  bash scripts/deploy.sh [--repo-name NOMBRE] [--service SERVICIO] [--environment ENTORNO] [--url URL_PUBLICA]

Variables opcionales:
  MAX_UPLOAD_MB   Default: 50
  MAX_CONCURRENT  Default: 3
  SMOKE_RETRIES   Default: 18
  SMOKE_SLEEP     Default: 10
  SMOKE_CONVERT   Default: 1
  SMOKE_PDF       Default: Control de Pagos-28-01-2026 00_23_36.pdf
EOF
}

REPO_NAME="control-pagos-excel"
SERVICE_NAME="${SERVICE_NAME:-}"
ENVIRONMENT_NAME="${ENVIRONMENT_NAME:-}"
PUBLIC_URL="${PUBLIC_URL:-}"
MAX_UPLOAD_MB="${MAX_UPLOAD_MB:-50}"
MAX_CONCURRENT="${MAX_CONCURRENT:-3}"
SMOKE_RETRIES="${SMOKE_RETRIES:-18}"
SMOKE_SLEEP="${SMOKE_SLEEP:-10}"
SMOKE_CONVERT="${SMOKE_CONVERT:-1}"
SMOKE_PDF="${SMOKE_PDF:-Control de Pagos-28-01-2026 00_23_36.pdf}"

while [[ $# -gt 0 ]]; do
    case "$1" in
        --repo-name)
            REPO_NAME="$2"
            shift 2
            ;;
        --service)
            SERVICE_NAME="$2"
            shift 2
            ;;
        --environment)
            ENVIRONMENT_NAME="$2"
            shift 2
            ;;
        --url)
            PUBLIC_URL="$2"
            shift 2
            ;;
        -h|--help)
            usage
            exit 0
            ;;
        *)
            echo "ERROR: argumento no reconocido: $1"
            usage
            exit 1
            ;;
    esac
done

need_cmd() {
    if ! command -v "$1" >/dev/null 2>&1; then
        echo "ERROR: falta el comando requerido: $1"
        exit 1
    fi
}

find_python() {
    if command -v python3 >/dev/null 2>&1; then
        echo "python3"
    elif command -v python >/dev/null 2>&1; then
        echo "python"
    else
        echo ""
    fi
}

normalize_url() {
    local raw="$1"
    raw="$(printf '%s' "$raw" | tr -d '\r' | tail -n 1)"
    raw="${raw#"${raw%%[![:space:]]*}"}"
    raw="${raw%"${raw##*[![:space:]]}"}"
    if [[ "$raw" =~ ^https?:// ]]; then
        printf '%s' "$raw"
    else
        printf 'https://%s' "$raw"
    fi
}

need_cmd git
need_cmd gh
need_cmd railway

PYTHON_BIN="$(find_python)"
if [[ -z "$PYTHON_BIN" ]]; then
    echo "ERROR: no se encontró python ni python3 para ejecutar el smoke check."
    exit 1
fi

BRANCH_NAME="$(git branch --show-current 2>/dev/null || echo master)"

echo ""
echo "=== DEPLOY: Control de Pagos Excel ==="
echo ""

# 1) Verificar autenticaciones
echo "[1/5] Verificando autenticaciones..."
if ! gh auth status &>/dev/null; then
    echo "ERROR: No estás autenticado en GitHub."
    echo "Ejecuta primero: gh auth login"
    exit 1
fi
if ! railway whoami &>/dev/null; then
    echo "ERROR: No estás autenticado en Railway."
    echo "Ejecuta primero: railway login"
    exit 1
fi
echo "      GitHub y Railway: OK"

# 2) Crear repositorio GitHub y subir código
echo ""
echo "[2/5] Creando repositorio GitHub y haciendo push..."

GH_USER=$(gh api user --jq .login)
REPO_FULL="$GH_USER/$REPO_NAME"
REMOTE_URL="https://github.com/$REPO_FULL.git"

if gh repo view "$REPO_FULL" &>/dev/null; then
    echo "      Repo $REPO_FULL ya existe, actualizando..."
    git remote set-url origin "$REMOTE_URL" 2>/dev/null || \
    git remote add origin "$REMOTE_URL"
    git push -u origin "$BRANCH_NAME"
else
    echo "      Creando $REPO_FULL..."
    gh repo create "$REPO_NAME" \
        --description "Conversor PDF Control de Pagos → Excel (web + desktop)" \
        --public \
        --source . \
        --remote origin \
        --push
fi
echo "      Repo: https://github.com/$REPO_FULL"

# 3) Crear proyecto Railway
echo ""
echo "[3/5] Configurando proyecto Railway..."

# Si ya existe un proyecto Railway vinculado, lo usamos
if railway status &>/dev/null; then
    echo "      Proyecto Railway ya vinculado."
else
    railway init --name "$REPO_NAME"
fi
if [[ -n "$SERVICE_NAME" ]]; then
    railway service link "$SERVICE_NAME"
fi

# 4) Variables de entorno en Railway
echo ""
echo "[4/5] Configurando variables de entorno..."
railway variables set MAX_UPLOAD_MB="$MAX_UPLOAD_MB" MAX_CONCURRENT="$MAX_CONCURRENT"

# 5) Deploy
echo ""
echo "[5/5] Desplegando..."
UP_ARGS=(up --detach --message "deploy $(date -u +%Y-%m-%dT%H:%M:%SZ)")
if [[ -n "$SERVICE_NAME" ]]; then
    UP_ARGS+=(--service "$SERVICE_NAME")
fi
if [[ -n "$ENVIRONMENT_NAME" ]]; then
    UP_ARGS+=(--environment "$ENVIRONMENT_NAME")
fi
railway "${UP_ARGS[@]}"

echo ""
echo "Estado del servicio:"
STATUS_ARGS=(service status --json)
if [[ -n "$SERVICE_NAME" ]]; then
    STATUS_ARGS+=(--service "$SERVICE_NAME")
else
    STATUS_ARGS+=(--all)
fi
if [[ -n "$ENVIRONMENT_NAME" ]]; then
    STATUS_ARGS+=(--environment "$ENVIRONMENT_NAME")
fi
railway "${STATUS_ARGS[@]}" || true

if [[ -z "$PUBLIC_URL" ]]; then
    DOMAIN_ARGS=(domain)
    if [[ -n "$SERVICE_NAME" ]]; then
        DOMAIN_ARGS+=(--service "$SERVICE_NAME")
    fi
    DOMAIN_RAW="$(railway "${DOMAIN_ARGS[@]}" 2>/dev/null || true)"
    if [[ -n "$DOMAIN_RAW" ]]; then
        PUBLIC_URL="$(normalize_url "$DOMAIN_RAW")"
    fi
else
    PUBLIC_URL="$(normalize_url "$PUBLIC_URL")"
fi

if [[ -z "$PUBLIC_URL" ]]; then
    echo "ERROR: no se pudo determinar la URL pública. Revísala en el dashboard de Railway."
    exit 1
fi

echo ""
echo "Esperando a que el servicio quede realmente disponible en: $PUBLIC_URL"
SMOKE_ARGS=(scripts/check_deployment.py --url "$PUBLIC_URL" --retries "$SMOKE_RETRIES" --sleep-seconds "$SMOKE_SLEEP")
if [[ "$SMOKE_CONVERT" != "0" && -f "$SMOKE_PDF" ]]; then
    SMOKE_ARGS+=(--convert --pdf "$SMOKE_PDF")
fi
"$PYTHON_BIN" "${SMOKE_ARGS[@]}"

echo ""
echo "=========================================="
echo " DEPLOY COMPLETADO"
echo "=========================================="
echo " URL pública: $PUBLIC_URL"
echo " GitHub:      https://github.com/$REPO_FULL"
echo " Dashboard:   https://railway.app/dashboard"
echo "=========================================="
echo ""
echo "Para validar otra vez: $PYTHON_BIN scripts/check_deployment.py --url $PUBLIC_URL"
