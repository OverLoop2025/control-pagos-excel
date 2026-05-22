#!/usr/bin/env bash
# scripts/deploy_render.sh
# Publica en Render.com (gratuito, sin tarjeta de crédito)
#
# Requisito previo (una sola vez):
#   gh auth login          ← abre browser para GitHub
#
# Primera vez:
#   1. bash scripts/deploy_render.sh        ← sube código a GitHub
#   2. Conecta el repo en https://dashboard.render.com → New → Blueprint
#   3. Render despliega automáticamente leyendo render.yaml
#
# Deploys posteriores (ya conectado):
#   bash scripts/deploy_render.sh --url https://control-pagos-excel.onrender.com
#
# Variables de entorno opcionales:
#   RENDER_URL     URL pública de tu servicio en Render
#   SMOKE_RETRIES  Intentos del smoke check (default: 40)
#   SMOKE_SLEEP    Segundos entre intentos   (default: 20)

set -euo pipefail

REPO_NAME="control-pagos-excel"
PUBLIC_URL="${RENDER_URL:-}"
SMOKE_RETRIES="${SMOKE_RETRIES:-40}"
SMOKE_SLEEP="${SMOKE_SLEEP:-20}"

while [[ $# -gt 0 ]]; do
    case "$1" in
        --url)       PUBLIC_URL="$2"; shift 2 ;;
        --repo-name) REPO_NAME="$2";  shift 2 ;;
        -h|--help)
            echo "Uso: bash scripts/deploy_render.sh [--url URL_RENDER] [--repo-name NOMBRE]"
            exit 0 ;;
        *)
            echo "ERROR: argumento no reconocido: $1"
            exit 1 ;;
    esac
done

need_cmd() {
    command -v "$1" >/dev/null 2>&1 || { echo "ERROR: falta el comando: $1"; exit 1; }
}

find_python() {
    if command -v python3 >/dev/null 2>&1; then echo "python3"
    elif command -v python >/dev/null 2>&1; then echo "python"
    else echo ""; fi
}

need_cmd git
need_cmd gh

PYTHON_BIN="$(find_python)"
[[ -z "$PYTHON_BIN" ]] && { echo "ERROR: no se encontró python ni python3."; exit 1; }

BRANCH_NAME="$(git branch --show-current 2>/dev/null || echo master)"

echo ""
echo "=== DEPLOY → Render.com ==="
echo ""

# ── 1. Verificar autenticación GitHub ────────────────────────────────────────
echo "[1/3] Verificando autenticación GitHub..."
if ! gh auth status &>/dev/null; then
    echo "ERROR: No estás autenticado en GitHub."
    echo "Ejecuta primero: gh auth login"
    exit 1
fi
GH_USER="$(gh api user --jq .login)"
REPO_FULL="$GH_USER/$REPO_NAME"
echo "      OK (usuario: $GH_USER)"

# ── 2. Crear / actualizar repo GitHub y hacer push ───────────────────────────
echo ""
echo "[2/3] Subiendo código a GitHub..."
REMOTE_URL="https://github.com/$REPO_FULL.git"

if gh repo view "$REPO_FULL" &>/dev/null; then
    echo "      Repo $REPO_FULL ya existe — actualizando..."
    git remote set-url origin "$REMOTE_URL" 2>/dev/null \
        || git remote add origin "$REMOTE_URL"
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

# ── 3. Smoke check o instrucciones de conexión ───────────────────────────────
echo ""
if [[ -z "$PUBLIC_URL" ]]; then
    cat <<EOF

[3/3] URL de Render no configurada — instrucciones de primera conexión:

  1. Ve a  https://dashboard.render.com
  2. Clic en  New  →  Blueprint
  3. Conecta el repo:  https://github.com/$REPO_FULL
  4. Render lee render.yaml y crea el servicio en el plan gratuito.
  5. Una vez desplegado (≈5-10 min), corre:
       bash scripts/deploy_render.sh --url https://control-pagos-excel.onrender.com

  O guarda la URL para siempre:
       export RENDER_URL=https://TU_APP.onrender.com
       bash scripts/deploy_render.sh

======================================================
 CÓDIGO SUBIDO A GITHUB
======================================================
 Repo:      https://github.com/$REPO_FULL
 Dashboard: https://dashboard.render.com
======================================================
EOF
else
    echo "[3/3] Esperando que Render despliegue (hasta $((SMOKE_RETRIES * SMOKE_SLEEP / 60)) min)..."
    "$PYTHON_BIN" scripts/check_deployment.py \
        --url "$PUBLIC_URL" \
        --retries "$SMOKE_RETRIES" \
        --sleep-seconds "$SMOKE_SLEEP"

    cat <<EOF

======================================================
 DEPLOY COMPLETADO
======================================================
 URL pública: $PUBLIC_URL
 GitHub:      https://github.com/$REPO_FULL
 Dashboard:   https://dashboard.render.com
======================================================

Para validar otra vez:
  $PYTHON_BIN scripts/check_deployment.py --url $PUBLIC_URL
EOF
fi
echo ""
