#!/usr/bin/env bash
# scripts/deploy.sh
# Deploy completo: GitHub + Railway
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

REPO_NAME="${1:-control-pagos-excel}"
if [[ "$1" == "--repo-name" ]]; then
    REPO_NAME="$2"
fi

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

if gh repo view "$REPO_FULL" &>/dev/null; then
    echo "      Repo $REPO_FULL ya existe, actualizando..."
    git remote set-url origin "https://github.com/$REPO_FULL.git" 2>/dev/null || \
    git remote add origin "https://github.com/$REPO_FULL.git"
    git push origin master --force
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

# 4) Variables de entorno en Railway
echo ""
echo "[4/5] Configurando variables de entorno..."
railway variables set MAX_UPLOAD_MB=50 MAX_CONCURRENT=3

# 5) Deploy
echo ""
echo "[5/5] Desplegando..."
railway up --detach

# Obtener URL pública
echo ""
echo "Esperando a que el servicio esté disponible..."
sleep 10
PUBLIC_URL=$(railway domain 2>/dev/null || echo "")
if [ -z "$PUBLIC_URL" ]; then
    # Intentar generar dominio
    railway domain generate 2>/dev/null || true
    sleep 5
    PUBLIC_URL=$(railway domain 2>/dev/null || echo "(ver en dashboard)")
fi

echo ""
echo "=========================================="
echo " DEPLOY COMPLETADO"
echo "=========================================="
echo " URL pública: https://$PUBLIC_URL"
echo " GitHub:      https://github.com/$REPO_FULL"
echo " Dashboard:   https://railway.app/dashboard"
echo "=========================================="
echo ""
echo "Para validar: python scripts/test_conversion.py --url https://$PUBLIC_URL"
