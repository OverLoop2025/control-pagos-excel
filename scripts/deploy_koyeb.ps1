param(
    [string]$AppName = "control-pagos-excel",
    [string]$ServiceName = "control-pagos-excel",
    [string]$Region = "was",
    [string]$InstanceType = "free",
    [int]$MaxUploadMb = 20,
    [int]$MaxConcurrent = 1,
    [string]$WaitTimeout = "15m",
    [string]$PdfPath = "Control de Pagos-28-01-2026 00_23_36.pdf",
    [switch]$SkipConvertCheck
)

$ErrorActionPreference = "Stop"

function Get-ProjectRoot {
    return (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
}

function Find-KoyebCli {
    $projectRoot = Get-ProjectRoot
    $localCli = Join-Path $projectRoot ".tools\koyeb-cli\koyeb.exe"
    if (Test-Path $localCli) {
        return $localCli
    }

    $globalCli = Get-Command koyeb -ErrorAction SilentlyContinue
    if ($globalCli) {
        return $globalCli.Source
    }

    throw "No se encontró Koyeb CLI. Instálalo o descarga el binario en .tools\koyeb-cli\koyeb.exe."
}

function Find-Python {
    $python = Get-Command python -ErrorAction SilentlyContinue
    if ($python) {
        return @($python.Source)
    }

    $py = Get-Command py -ErrorAction SilentlyContinue
    if ($py) {
        return @($py.Source, "-3")
    }

    throw "No se encontró Python para ejecutar el smoke check."
}

function Invoke-Koyeb {
    param(
        [string]$CliPath,
        [string[]]$Arguments,
        [switch]$Capture
    )

    if ($Capture) {
        $output = & $CliPath @Arguments 2>&1 | Out-String
        if ($LASTEXITCODE -ne 0) {
            throw $output.Trim()
        }
        return $output
    }

    & $CliPath @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "Koyeb CLI devolvió código $LASTEXITCODE."
    }
}

function Ensure-KoyebLogin {
    param([string]$CliPath)

    & $CliPath whoami -o json | Out-Null
    if ($LASTEXITCODE -eq 0) {
        return
    }

    Write-Host "No hay sesión activa en Koyeb. Se abrirá el flujo de login..." -ForegroundColor Yellow
    & $CliPath login
    if ($LASTEXITCODE -ne 0) {
        throw "No se pudo completar el login de Koyeb."
    }

    & $CliPath whoami -o json | Out-Null
    if ($LASTEXITCODE -ne 0) {
        throw "Koyeb sigue sin autenticar después del login."
    }
}

function Get-PublicUrlFromJson {
    param([string]$JsonText)

    $httpsMatches = [regex]::Matches($JsonText, "https://[A-Za-z0-9.-]+\.koyeb\.app")
    if ($httpsMatches.Count -gt 0) {
        return $httpsMatches[0].Value
    }

    $hostMatches = [regex]::Matches($JsonText, "(?<!https://)([A-Za-z0-9.-]+\.koyeb\.app)")
    if ($hostMatches.Count -gt 0) {
        return "https://$($hostMatches[0].Groups[1].Value)"
    }

    return $null
}

$projectRoot = Get-ProjectRoot
$koyeb = Find-KoyebCli
$pythonCmd = Find-Python

Push-Location $projectRoot
try {
    Ensure-KoyebLogin -CliPath $koyeb

    Write-Host ""
    Write-Host "=== DEPLOY: Koyeb ===" -ForegroundColor Cyan
    Write-Host "App:      $AppName"
    Write-Host "Service:  $ServiceName"
    Write-Host "Region:   $Region"
    Write-Host "Instance: $InstanceType"
    Write-Host ""

    $deployArgs = @(
        "deploy",
        ".",
        "$AppName/$ServiceName",
        "--archive-builder", "docker",
        "--archive-docker-dockerfile", "Dockerfile",
        "--archive-ignore-dir", ".git",
        "--archive-ignore-dir", ".venv",
        "--archive-ignore-dir", "build",
        "--archive-ignore-dir", "dist",
        "--archive-ignore-dir", "memory",
        "--archive-ignore-dir", ".tools",
        "--ports", "8000:http",
        "--routes", "/:8000",
        "--checks", "8000:http:/health",
        "--checks-grace-period", "8000=20",
        "--env", "PORT=8000",
        "--env", "MAX_UPLOAD_MB=$MaxUploadMb",
        "--env", "MAX_CONCURRENT=$MaxConcurrent",
        "--instance-type", $InstanceType,
        "--regions", $Region,
        "--wait",
        "--wait-timeout", $WaitTimeout
    )

    Invoke-Koyeb -CliPath $koyeb -Arguments $deployArgs

    $serviceJson = Invoke-Koyeb -CliPath $koyeb -Arguments @(
        "services", "get", $ServiceName,
        "--app", $AppName,
        "-o", "json"
    ) -Capture

    $publicUrl = Get-PublicUrlFromJson -JsonText $serviceJson

    Write-Host ""
    if ($publicUrl) {
        Write-Host "URL pública detectada: $publicUrl" -ForegroundColor Green
    } else {
        Write-Host "No pude detectar automáticamente la URL pública en la respuesta de Koyeb." -ForegroundColor Yellow
        Write-Host $serviceJson
    }

    if ($publicUrl) {
        $smokeArgs = @(
            "scripts/check_deployment.py",
            "--url", $publicUrl,
            "--retries", "12",
            "--sleep-seconds", "10"
        )

        $samplePdf = Join-Path $projectRoot $PdfPath
        if ((-not $SkipConvertCheck) -and (Test-Path $samplePdf)) {
            $smokeArgs += @("--convert", "--pdf", $samplePdf)
        }

        Write-Host ""
        Write-Host "Ejecutando smoke check..." -ForegroundColor Cyan

        $pythonExec = $pythonCmd[0]
        $pythonArgs = @()
        if ($pythonCmd.Count -gt 1) {
            $pythonArgs = $pythonCmd[1..($pythonCmd.Count - 1)]
        }

        & $pythonExec @pythonArgs @smokeArgs
        if ($LASTEXITCODE -ne 0) {
            throw "El smoke check devolvió código $LASTEXITCODE."
        }
    }

    Write-Host ""
    Write-Host "Deploy Koyeb completado." -ForegroundColor Green
}
finally {
    Pop-Location
}
