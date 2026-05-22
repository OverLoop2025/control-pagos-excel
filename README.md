# Control de Pagos → Excel (App de Escritorio)

Este proyecto es una **base** lista para iterar. Ya integra tu algoritmo (core/converter.py) y una interfaz **minimalista estilo iOS** (PySide6).

## 1) Requisitos para DESARROLLAR (solo en tu PC)
- Windows 10/11
- Python 3.11 o 3.12 (recomendado 3.11)
- VS Code (recomendado) o Visual Studio Community (si ya lo usas)

## 2) Ejecutar en modo desarrollo
En la carpeta del proyecto:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python -m app.main
```

## 3) Generar el .exe (sin pedir Python en la PC del usuario)
> Nota realista: en PCs muy “limpias” puede faltar el runtime de Microsoft Visual C++.
> En Windows 10/11 normalmente ya está.

### Opción A: Un solo archivo (onefile)
```bash
pip install pyinstaller
pyinstaller --noconfirm --clean --windowed --onefile --name ControlPagosExcel app/main.py
```

Salida:
- `dist/ControlPagosExcel.exe`

### Opción B: Carpeta (onedir) — más estable
```bash
pyinstaller --noconfirm --clean --windowed --name ControlPagosExcel app/main.py
```

Salida:
- `dist/ControlPagosExcel/ControlPagosExcel.exe`

## 4) Cómo funciona la salida
- Seleccionas un PDF
- La app genera: `<mismo_nombre>_excel.xlsx` en la misma carpeta del PDF.
  - Si ya existe, crea automáticamente: `<mismo_nombre>_excel_1.xlsx`, `<mismo_nombre>_excel_2.xlsx`, etc.

## 5) Dónde tocar tu algoritmo
- `core/converter.py`
  - La función que usa la app es: `convert_pdf_to_excel(pdf_path, out_xlsx=None, ...)`
  - Puedes seguir mejorándolo sin tocar la interfaz.

## 6) Siguiente mejora (si quieres “Steve Jobs total”)
- Pantalla de bienvenida (hero) + micro-animaciones (fade/slide).
- Ícono y nombre final.
- Barra de progreso real (si luego calculas progreso por escuela/registro).

## 7) Despliegue web en Render.com (gratuito, sin tarjeta de crédito)

**Render** es la opción recomendada: gratuito real, sin sorpresas de cobro, auto-deploy desde GitHub.

### Primera vez (conectar Render con el repo)

**Paso 1 — Subir código a GitHub:**

```powershell
# Windows
.\scripts\deploy_render.ps1
```

```bash
# Linux / Mac / Git Bash
bash scripts/deploy_render.sh
```

**Paso 2 — Conectar en Render (una sola vez, tarda ~5 min):**

1. Ir a <https://dashboard.render.com> → registrarse con GitHub (gratis, sin tarjeta)
2. `New` → `Blueprint` → seleccionar el repo `control-pagos-excel`
3. Render lee `render.yaml` y crea el servicio automáticamente
4. Esperar el primer build (≈5-10 min la primera vez, Docker desde cero)

### Deploys posteriores

Cada `git push` a `master` despliega automáticamente. Para verificar:

```powershell
.\scripts\deploy_render.ps1 -RenderUrl https://control-pagos-excel.onrender.com
```

```bash
bash scripts/deploy_render.sh --url https://control-pagos-excel.onrender.com
```

### Smoke check manual

```bash
python scripts/check_deployment.py --url https://control-pagos-excel.onrender.com
```

### Limitaciones del plan gratuito de Render

| Recurso | Límite |
|---|---|
| RAM | 512 MB |
| vCPU | 0.1 |
| Horas activas | 750 h/mes (≈ 1 servicio 24/7) |
| Sleep tras inactividad | 15 min sin tráfico → cold start de ~30-60 s |

> El cold start de Render es esperado y aceptable: el primer request tras un periodo sin uso
> tarda ~30-60 segundos. Los siguientes son normales.

## 8) Automatizacion recomendada

- CI en GitHub Actions: [.github/workflows/ci.yml](.github/workflows/ci.yml)
- Smoke check cada 6 h: [.github/workflows/smoke-railway.yml](.github/workflows/smoke-railway.yml)
- Variable en GitHub → `Settings → Variables → Actions → DEPLOY_BASE_URL = https://TU_APP.onrender.com`

## 9) Archivos de configuración del despliegue

| Archivo | Propósito |
|---|---|
| `render.yaml` | Blueprint de Render (IaC) |
| `Dockerfile` | Imagen de producción |
| `scripts/deploy_render.ps1` | Script de deploy (Windows) |
| `scripts/deploy_render.sh` | Script de deploy (Linux/Mac) |
| `scripts/check_deployment.py` | Smoke check reutilizable |
| `web/main.py` | Backend FastAPI |
| `scripts/start-web.sh` | Entrypoint del contenedor |

## 10) Otras plataformas evaluadas

| Plataforma | ¿Por qué no? |
|---|---|
| Railway | Requiere pago después del crédito inicial |
| Koyeb | Plan gratuito ahora requiere tarjeta de crédito |
| Vercel | Límite de 4.5 MB en body; PDFs grandes no pasan |
| Fly.io | Requiere tarjeta de crédito aunque sea gratis |
| Heroku | Eliminó el plan gratuito en 2022 |
