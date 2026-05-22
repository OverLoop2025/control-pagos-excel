# scripts/deploy_render.ps1
# Publica en Render.com (gratuito, sin tarjeta de crédito)
#
# Requisito previo (una sola vez):
#   gh auth login          <- abre browser para GitHub
#
# Primera vez:
#   1. .\scripts\deploy_render.ps1        <- sube código a GitHub
#   2. Conecta el repo en https://dashboard.render.com -> New -> Blueprint
#   3. Render despliega automáticamente leyendo render.yaml
#
# Deploys posteriores (ya conectado):
#   .\scripts\deploy_render.ps1 -RenderUrl https://control-pagos-excel.onrender.com

[CmdletBinding()]
param(
    [string]$RenderUrl  = $env:RENDER_URL,
    [string]$RepoName   = "control-pagos-excel",
    [int]   $SmokeRetries = 40,
    [int]   $SmokeSleep   = 20
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Need-Cmd($cmd) {
    if (-not (Get-Command $cmd -ErrorAction SilentlyContinue)) {
        Write-Error "ERROR: falta el comando requerido: $cmd"
        exit 1
    }
}

function Find-Python {
    foreach ($p in @("python", "python3", "py")) {
        if (Get-Command $p -ErrorAction SilentlyContinue) { return $p }
    }
    return $null
}

Need-Cmd "git"
Need-Cmd "gh"

$PythonBin = Find-Python
if (-not $PythonBin) {
    Write-Error "ERROR: no se encontró python. Instala Python 3.11+ y vuelve a intentarlo."
    exit 1
}

$BranchName = (git branch --show-current 2>$null) ?? "master"

Write-Host ""
Write-Host "=== DEPLOY -> Render.com ===" -ForegroundColor Cyan
Write-Host ""

# -- 1. Verificar autenticación GitHub ----------------------------------------
Write-Host "[1/3] Verificando autenticación GitHub..."
try { gh auth status 2>$null | Out-Null }
catch {
    Write-Host "ERROR: No estás autenticado en GitHub." -ForegroundColor Red
    Write-Host "Ejecuta primero: gh auth login"
    exit 1
}
$GhUser    = (gh api user --jq .login).Trim()
$RepoFull  = "$GhUser/$RepoName"
$RemoteUrl = "https://github.com/$RepoFull.git"
Write-Host "      OK (usuario: $GhUser)" -ForegroundColor Green

# -- 2. Crear / actualizar repo GitHub y hacer push ---------------------------
Write-Host ""
Write-Host "[2/3] Subiendo código a GitHub..."

$repoExists = $true
try { gh repo view $RepoFull 2>$null | Out-Null } catch { $repoExists = $false }

if ($repoExists) {
    Write-Host "      Repo $RepoFull ya existe — actualizando..."
    try { git remote set-url origin $RemoteUrl 2>$null } catch { git remote add origin $RemoteUrl }
    git push -u origin $BranchName
} else {
    Write-Host "      Creando $RepoFull..."
    gh repo create $RepoName `
        --description "Conversor PDF Control de Pagos -> Excel (web + desktop)" `
        --public `
        --source . `
        --remote origin `
        --push
}
Write-Host "      Repo: https://github.com/$RepoFull" -ForegroundColor Green

# -- 3. Smoke check o instrucciones de conexión --------------------------------
Write-Host ""
if (-not $RenderUrl) {
    $totalMin = [math]::Ceiling($SmokeRetries * $SmokeSleep / 60)
    Write-Host "[3/3] URL de Render no configurada — instrucciones de primera conexión:" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  1. Ve a  https://dashboard.render.com"
    Write-Host "  2. Clic en  New  ->  Blueprint"
    Write-Host "  3. Conecta el repo:  https://github.com/$RepoFull"
    Write-Host "  4. Render lee render.yaml y crea el servicio en el plan gratuito."
    Write-Host "  5. Una vez desplegado (aprox. 5-10 min), corre:"
    Write-Host "       .\scripts\deploy_render.ps1 -RenderUrl https://control-pagos-excel.onrender.com"
    Write-Host ""
    Write-Host "======================================================"
    Write-Host " CÓDIGO SUBIDO A GITHUB" -ForegroundColor Green
    Write-Host "======================================================"
    Write-Host " Repo:      https://github.com/$RepoFull"
    Write-Host " Dashboard: https://dashboard.render.com"
    Write-Host "======================================================"
} else {
    $totalMin = [math]::Ceiling($SmokeRetries * $SmokeSleep / 60)
    Write-Host "[3/3] Esperando que Render despliegue (hasta $totalMin min)..."
    & $PythonBin scripts/check_deployment.py `
        --url $RenderUrl `
        --retries $SmokeRetries `
        --sleep-seconds $SmokeSleep

    Write-Host ""
    Write-Host "======================================================"
    Write-Host " DEPLOY COMPLETADO" -ForegroundColor Green
    Write-Host "======================================================"
    Write-Host " URL publica: $RenderUrl"
    Write-Host " GitHub:      https://github.com/$RepoFull"
    Write-Host " Dashboard:   https://dashboard.render.com"
    Write-Host "======================================================"
    Write-Host ""
    Write-Host "Para validar otra vez:"
    Write-Host "  $PythonBin scripts/check_deployment.py --url $RenderUrl"
}
Write-Host ""
