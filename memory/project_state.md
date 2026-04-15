---
name: Estado del proyecto control_pagos_desktop_base_v3_safe_output
description: Arquitectura, cambios aplicados y deuda técnica del conversor PDF->Excel con capa web
type: project
---

App desktop Python (PySide6 + PyMuPDF + openpyxl) que convierte PDFs de "Control de Pagos" universitarios a Excel.

**Why:** Migrando a nube manteniendo exactitud de datos contables.

**Cambios aplicados (2026-04-15):**
- Eliminado `core/converter_autofill.py` (duplicado exacto de converter.py, sin usos)
- Fix `parse_bottom_tokens`: strip trailing ` -` de observaciones (artefacto PDF)
- Nueva función `_resolve_ambiguous_obs` + segunda pasada de autofill con contexto de escuela (desambigua MAESTRIA vs DOCTORADO)
- Creado `web/` con FastAPI backend (`web/main.py`), frontend HTML (`web/static/index.html`), `web/requirements.txt`
- Creado `Dockerfile` + `docker-compose.yml` para despliegue en nube
- Desktop (`app/`) intacto

**How to apply:** Al retomar, verificar que el PDF de prueba sigue produciendo 580 registros, suma S/225,249.60, 0 errores.
