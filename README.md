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
