import fitz
import re
import time
import statistics
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side


# ============================================================
# CONFIG
# ============================================================
PDF_PATH = None  # set by UI

OUT_XLSX = None  # set by UI

# Recorte vertical para eliminar cabeceras/pies repetitivos
Y_MIN = 68
Y_MAX = 785

# Agrupación de palabras en líneas
Y_TOL = 2.0

# Para separar "FACULTAD" vs "ESCUELA" (columna izquierda/derecha)
X_SPLIT_FAC_ESC = 200

# Cuando aparece "DISTRIBUCIÓN DE INGRESOS", dejamos de parsear el detalle
STOP_AT_DISTRIBUTION = True


# ============================================================
# DEDUPLICACIÓN DE FILAS (ROBUSTA)
# ============================================================
# Elimina filas duplicadas SOLO cuando todas las celdas "lógicas" del registro coinciden.
# - Por defecto compara todas las columnas que se exportan a Excel EXCEPTO RAW_TOP/RAW_BOTTOM.
# - Mantiene el orden (se conserva la primera ocurrencia).
DEDUP_EXACT_ROWS = True

# Si quieres un deduplicado aún más estricto, incluye también RAW_TOP/RAW_BOTTOM en la comparación.
DEDUP_INCLUDE_RAW_IN_SIGNATURE = False

# ============================================================
# AUTOFILL OBSERVACIÓN (TRÁMITES) usando DISTRIBUCIÓN - TRÁMITES
# ============================================================
# Objetivo:
# - Algunas observaciones en DETALLE vienen recortadas tal como aparecen en el PDF (p.ej. "CARNÉ UNIVERSITARIO - PREGRADO,").
# - La sección "DISTRIBUCIÓN DE INGRESOS - TRÁMITES" suele contener el concepto completo.
# - Autocompletamos OBSERVACION (solo para CONCEPTO == Trámite) cuando el match es de alta confianza.
AUTOFILL_OBSERVACION_FROM_DISTRIB_TRAMITES = True

# Umbrales estrictos para evitar ambigüedad
OBS_AUTOFILL_MIN_SCORE  = 0.92   # score_match >=
OBS_AUTOFILL_MIN_MARGIN = 0.06   # best_score - second_best_score >=
OBS_AUTOFILL_MIN_TOKENS = 3      # tokens mínimos (tras limpiar) para intentar match

# Formato de salida para OBSERVACION cuando se autocompleta
OBS_AUTOFILL_INCLUDE_ITEM_CODE     = False  # True -> "10.2d - ..."
OBS_AUTOFILL_INCLUDE_INTERNAL_CODE = False  # True -> "... - PAxxxx / SEyyyy"



def _excel_cell_value_for_signature(v, is_money=False):
    """Normaliza un valor como sería escrito en Excel, para deduplicación exacta."""
    if v is None:
        return None
    if is_money:
        fv = parse_money_float(v)
        return round(float(fv), 2) if fv is not None else None
    # textos
    s = str(v)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def dedup_exact_records(recs, col_specs):
    """Dedup exacto en orden estable. Retorna (recs_dedup, removed_count)."""
    if not recs:
        return recs, 0

    # columnas a comparar
    sig_specs = []
    for sp in col_specs:
        k = sp.get("key")
        if not k:
            continue
        if (not DEDUP_INCLUDE_RAW_IN_SIGNATURE) and k in ("_RAW_TOP", "_RAW_BOTTOM"):
            continue
        sig_specs.append(sp)

    seen = set()
    out = []
    removed = 0
    for rr in recs:
        sig = tuple(_excel_cell_value_for_signature(rr.get(sp["key"], ""), sp.get("type") == "money") for sp in sig_specs)
        if sig in seen:
            removed += 1
            continue
        seen.add(sig)
        out.append(rr)
    return out, removed

# TRÁMITES: X máximo para considerar que el número está en la columna "N°"
X_TRA_NUM_MAX = 70  # ajusta 60-90 si tu PDF varía

# TRÁMITES: X mínimo para considerar que un token está en columna "IMPORTE" (derecha)
X_TRA_AMT_LEFT = 450  # fallback si no se detecta por cabecera; ajustable 430-520

# ============================================================
# REGEX (compiladas una vez)
# ============================================================
period_re   = re.compile(r"^\d{4}[A-Z]$")                 # 2025B
cod_usuario_re = re.compile(r"^\d{5,}[A-Z]{0,2}$")        # 2501015123 o 078128F
date_re     = re.compile(r"^\d{2}-\d{2}-\d{4}$")          # 07-09-2025
time_re     = re.compile(r"^\d{2}:\d{2}:\d{2}$")          # 15:16:46

docdeuda_re = re.compile(r"^[A-Z]{2,10}-\d+$")            # UNAC-1783926
docpago_re  = re.compile(r"^[A-Z]{2,10}-\d+$")            # PD-1628334, etc.

money_plain_re  = re.compile(r"^\d+\.\d{2}$")
money_commas_re = re.compile(r"^\d{1,3}(?:,\d{3})+\.\d{2}$")

currency_set = {"PEN", "USD", "EUR"}


# ============================================================
# NORMALIZACIÓN (para verificación robusta)
# ============================================================
import unicodedata

def strip_accents(s: str) -> str:
    if s is None:
        return ""
    return "".join(ch for ch in unicodedata.normalize("NFD", str(s)) if unicodedata.category(ch) != "Mn")

def norm_key_text(s: str) -> str:
    """Normaliza textos para llaves (mayúsculas, sin acentos, espacios colapsados)."""
    s = strip_accents(s).upper()
    s = re.sub(r"\s+", " ", s).strip()
    return s

_tram_prefix_code_re = re.compile(r"^\s*\d+(?:\.\d+)?[A-Z]?\*?\s*-\s*", re.I)
_tram_suffix_codes_re = re.compile(r"(?:\s*-\s*)?\b(?:PA|SE)\d+[A-Z0-9]*\b", re.I)
_tram_money_noise_re  = re.compile(r"\bS/\b|\bSOLES\b|\bPEN\b", re.I)

def clean_tramite_text(s: str) -> str:
    """
    Limpia el texto de un trámite para matching:
    - quita prefijo de subinciso '10.4a -'
    - quita códigos PA/SE
    - normaliza acentos/puntuación/espacios
    Nota: el matching respeta cada subnúcleo porque el resultado se asigna por fila,
    pero esto evita choques por variaciones triviales.
    """
    if not s:
        return ""
    s = str(s)
    s = _tram_prefix_code_re.sub("", s)
    s = _tram_suffix_codes_re.sub("", s)
    s = _tram_money_noise_re.sub("", s)
    s = strip_accents(s).upper()
    s = re.sub(r"[\(\)\[\]\{\},;:]+", " ", s)
    s = re.sub(r"[\-–—]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    s = s.strip(" -")
    return s

def score_match(obs_text: str, dist_text: str) -> float:
    """
    Score 0..1 para matching OBSERVACION (detalle) vs CONCEPTO (distribución).
    - igualdad / contención (útil cuando la observación viene truncada)
    - similitud por tokens
    """
    a = clean_tramite_text(obs_text)
    b = clean_tramite_text(dist_text)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    if a in b or b in a:
        return 0.98
    sa = set(a.split())
    sb = set(b.split())
    if not sa or not sb:
        return 0.0
    inter = len(sa & sb)
    union = len(sa | sb)
    jacc = inter / union if union else 0.0
    cov  = inter / max(len(sa), 1)
    return max(jacc, cov * 0.92)


# ============================================================
# AUTOFILL OBSERVACION (TRÁMITES) a partir de DISTRIBUCIÓN
# ============================================================
def _obs_key_autofill(s: str) -> str:
    """Key normalizada para agrupar observaciones (sin acentos, mayúsculas, espacios colapsados)."""
    s = strip_accents(s or "").upper()
    s = re.sub(r"\s+", " ", s).strip()
    # quitar puntuación final típica de recorte
    s = s.strip(" ,;:-")
    return s


_item_code_prefix_re = re.compile(r"^\s*\d{1,3}\.\d{1,3}[A-Z]\*?\s*-\s*", re.I)
_internal_code_suffix_re = re.compile(r"\s*-\s*\b(?:PA|SE)\d+[A-Z0-9]*\b\s*$", re.I)

def concept_to_observacion(concepto: str, *, include_item_code: bool, include_internal_code: bool) -> str:
    """
    Convierte un CONCEPTO (de DISTRIBUCIÓN - TRÁMITES) al texto que se colocará en OBSERVACION (DETALLE).
    Por defecto:
    - Quita el prefijo del subinciso ("10.2d - ")
    - Quita el sufijo de código ("- PA..." / "- SE...")
    - Normaliza espacios, comas y paréntesis
    """
    s = re.sub(r"\s+", " ", (concepto or "")).strip()
    if not include_item_code:
        s = _item_code_prefix_re.sub("", s)
    if not include_internal_code:
        s = _internal_code_suffix_re.sub("", s)

    # Normalizaciones de formato (no tocar guiones internos tipo 028-2025)
    s = re.sub(r"\s*,\s*", ", ", s)
    s = re.sub(r"\(\s+", "(", s)
    s = re.sub(r"\s+\)", ")", s)
    # espacio antes de '(' si está pegado
    s = re.sub(r"(?<=[0-9A-Za-zÁÉÍÓÚÑ])\(", " (", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def build_tramites_concept_catalog(dist_groups: list[dict]) -> list[dict]:
    """
    Construye un catálogo de conceptos únicos de DISTRIBUCIÓN - TRÁMITES para matching.
    Dedupe por 'clean_tramite_text' (así evitamos duplicados por repetición de grupos).
    """
    by_clean: dict[str, dict] = {}
    for g in dist_groups or []:
        for it in (g.get("items") or []):
            raw = (it.get("concepto") or "").strip()
            if not raw:
                continue
            clean = clean_tramite_text(raw)
            if not clean:
                continue
            display = concept_to_observacion(
                raw,
                include_item_code=OBS_AUTOFILL_INCLUDE_ITEM_CODE,
                include_internal_code=OBS_AUTOFILL_INCLUDE_INTERNAL_CODE,
            )
            cur = by_clean.get(clean)
            if (cur is None) or (len(display) > len(cur.get("display") or "")):
                by_clean[clean] = {"raw": raw, "clean": clean, "display": display}
    return list(by_clean.values())


def build_observacion_autofill_map(
    obs_examples: list[str],
    dist_entries: list[dict],
    *,
    min_score: float,
    min_margin: float,
    min_tokens: int,
) -> tuple[dict[str, str], list[dict]]:
    """
    Genera un mapa {obs_key -> observacion_autocompletada} de alta confianza, más filas de auditoría.
    La idea es NO rellenar si es ambiguo.
    """
    out_map: dict[str, str] = {}
    audit_rows: list[dict] = []

    for obs_raw in (obs_examples or []):
        obs_raw = re.sub(r"\s+", " ", (obs_raw or "")).strip()
        k = _obs_key_autofill(obs_raw)
        if not k:
            continue

        obs_clean = clean_tramite_text(obs_raw)
        tok_count = len(obs_clean.split()) if obs_clean else 0
        if tok_count < int(min_tokens):
            audit_rows.append({
                "KEY": k,
                "OBS_PDF": obs_raw,
                "STATUS": "TOO_SHORT",
                "TOKENS": tok_count,
                "BEST_SCORE": 0.0,
                "BEST": "",
                "SECOND_SCORE": 0.0,
                "SECOND": "",
                "CHOSEN": "",
            })
            continue

        best_sc = -1.0
        best = None
        second_sc = -1.0
        second = None

        for ent in (dist_entries or []):
            sc = score_match(obs_raw, ent.get("raw") or "")
            if sc > best_sc:
                second_sc, second = best_sc, best
                best_sc, best = sc, ent
            elif sc > second_sc:
                second_sc, second = sc, ent

        best_disp = (best or {}).get("display") or ""
        second_disp = (second or {}).get("display") or ""

        status = "NO_MATCH"
        chosen = ""

        # Regla de decisión: score alto + diferencia suficiente vs 2do
        if best is not None and best_sc >= float(min_score):
            if (second_sc < 0) or ((best_sc - second_sc) >= float(min_margin)):
                # Solo vale la pena reemplazar si el resultado agrega información real
                if len(clean_tramite_text(best_disp)) >= len(obs_clean) + 6:
                    status = "OK"
                    chosen = best_disp
                    out_map[k] = chosen
                else:
                    status = "NO_NEED"
            else:
                status = "AMBIGUOUS"

        audit_rows.append({
            "KEY": k,
            "OBS_PDF": obs_raw,
            "STATUS": status,
            "TOKENS": tok_count,
            "BEST_SCORE": float(best_sc if best_sc >= 0 else 0.0),
            "BEST": best_disp,
            "SECOND_SCORE": float(second_sc if second_sc >= 0 else 0.0),
            "SECOND": second_disp,
            "CHOSEN": chosen,
        })

    return out_map, audit_rows


# ============================================================
# DESAMBIGUACIÓN CONTEXTUAL (segunda pasada, solo para AMBIGUOUS)
# ============================================================
# Palabras vacías que no aportan señal de contexto
_CTX_STOP_WORDS = {
    "DE", "DEL", "LA", "LAS", "LOS", "EL", "EN", "Y", "A", "AL",
    "UN", "UNA", "CON", "POR", "PARA", "SU", "SE", "O", "U",
    "0151", "0152", "0153",  # códigos numéricos de escuela no aportan
}

def _ctx_tokens(s: str) -> set:
    """Tokens de contexto (escuela/facultad) filtrados de palabras vacías."""
    raw = set(re.sub(r"[^A-Z0-9\s]", " ", strip_accents(s.upper())).split())
    return raw - _CTX_STOP_WORDS


def _resolve_ambiguous_obs(obs_raw: str, dist_entries: list, school: str, faculty: str) -> str | None:
    """
    Intenta resolver una observación marcada como AMBIGUOUS usando el nombre
    de escuela y facultad como señal de desambiguación.

    Ejemplo: "INSCRIPCIÓN DEL PROYECTO DE TESIS Y" es ambiguo entre
    - 18.6a MAESTRIA  → favorecido si la escuela contiene "MAESTRIA"
    - 18.7a DOCTORADO → favorecido si la escuela contiene "DOCTORADO"

    Solo actúa si, tras el bonus de contexto, hay un ganador claro (margen >= 0.005).
    Si no se puede resolver con confianza, devuelve None (no modifica nada).
    """
    ctx = _ctx_tokens(school + " " + faculty)
    if not ctx:
        return None

    obs_clean = clean_tramite_text(obs_raw)
    if not obs_clean:
        return None

    best_sc = -1.0
    best_ent = None
    second_sc = -1.0

    for ent in (dist_entries or []):
        base = score_match(obs_raw, ent.get("raw") or "")
        if base <= 0:
            continue
        # Bonus pequeño por tokens de contexto compartidos con el concepto
        dist_toks = _ctx_tokens(ent.get("raw") or "")
        shared = ctx & dist_toks
        bonus = 0.01 * len(shared)
        sc = min(1.0, base + bonus)

        if sc > best_sc:
            second_sc = best_sc
            best_sc = sc
            best_ent = ent
        elif sc > second_sc:
            second_sc = sc

    if best_ent is None or best_sc <= 0:
        return None
    # Solo resolver si hay margen suficiente tras el bonus
    if best_sc - second_sc < 0.005:
        return None
    best_disp = best_ent.get("display") or ""
    # Solo vale si el resultado es genuinamente más completo que la observación truncada
    if len(clean_tramite_text(best_disp)) < len(obs_clean) + 6:
        return None
    return best_disp


# ------------------------------------------------------------
# FIX NOMBRE_USUARIO: cuando el nombre se parte en 2-3 líneas
# (una línea solo-nombre arriba de '2025B ...' y/o otra abajo)
# ------------------------------------------------------------
BOTTOM_PREFIX_WORDS = {
    "INTERCONECTADOS",
    "CANAL",
    "SCOTIABANK",
    "BBVA",
    "BCP",
    "INTERBANK",
    "BANBIF",
    "PICHINCHA",
    "NACION",
}

def looks_like_bottom_prefix(ln) -> bool:
    """Heurística: la línea parece inicio del bloque inferior (canal/banco)."""
    toks = [t.upper() for t in line_tokens(ln)]
    if not toks:
        return False
    # suele empezar a la izquierda, no en la columna de nombre
    if first_token_x0(ln) > 120:
        return False
    if any(t in ("INTERCONECTADOS", "CANAL") for t in toks):
        return True
    return False

def _is_probable_name_token(t: str) -> bool:
    """Token que parece parte de nombre (sin dígitos, sin montos, sin docs)."""
    if not t:
        return False
    up = t.upper().strip()
    if not up:
        return False
    if up in currency_set or is_money(t) or amount_token_re.match(t):
        return False
    if any(ch.isdigit() for ch in t):
        return False
    if docdeuda_re.match(t) or docpago_re.match(t) or cod_usuario_re.match(t) or nrecibo_re.match(t):
        return False
    if date_re.match(t) or time_re.match(t):
        return False
    if any(ch in t for ch in [",", "/", ":"]):
        return False
    return any(ch.isalpha() for ch in t)

def name_prefix_tokens_for_top(lines, i, x_min=120):
    """Si la línea anterior al TOP parece 'solo nombre', devuelve sus tokens."""
    if i <= 0:
        return []
    prev_ln = lines[i-1]
    prev_txt = line_text(prev_ln).strip()
    if not prev_txt:
        return []
    prev_up = prev_txt.upper()

    if is_start_of_top(prev_ln):
        return []
    if is_hard_boundary(prev_up) or is_noise_detail_header(prev_up) or is_fac_esc_header_line(prev_up):
        return []
    # no debe ser bloque inferior
    if looks_like_bottom_prefix(prev_ln):
        return []

    # debe estar en la columna de nombre (a la derecha)
    if first_token_x0(prev_ln) < x_min:
        return []

    toks = line_tokens(prev_ln)

    # descarta líneas con estructuras típicas
    if any(period_re.match(t) for t in toks):
        return []
    if any(cod_usuario_re.match(t) for t in toks):
        return []
    if any(docdeuda_re.match(t) or docpago_re.match(t) for t in toks):
        return []
    if any(date_re.match(t) or time_re.match(t) for t in toks):
        return []
    if any(is_money(t) for t in toks):
        return []
    if any((t.upper() in currency_set) or ("S/" in t.upper()) for t in toks):
        return []

    probs = [t for t in toks if _is_probable_name_token(t)]
    if not probs:
        return []
    if len(probs) / max(1, len(toks)) < 0.6:
        return []
    return toks

def inject_prefix_after_cod(top_tokens, prefix_toks):
    """Inserta el prefijo del nombre inmediatamente después de COD_USUARIO."""
    if not prefix_toks:
        return top_tokens
    idx_cod = next((j for j,t in enumerate(top_tokens) if cod_usuario_re.match(t)), None)
    if idx_cod is None:
        return top_tokens
    if " ".join(prefix_toks) in " ".join(top_tokens):
        return top_tokens
    return top_tokens[:idx_cod+1] + prefix_toks + top_tokens[idx_cod+1:]

amount_in_text_re = re.compile(r"\b(\d{1,3}(?:,\d{3})*\.\d{2})\b") # 61,150.60
nrecibo_re = re.compile(r"^\d{9,}$")                            # 784651008029

# ====== EXTRA REGEX PARA "DISTRIBUCIÓN DE INGRESOS" ======
amount_token_re = re.compile(r"^\d{1,3}(?:,\d{3})*\.\d{2}$")  # 32,500.00

mat_header_re = re.compile(r"DISTRIBUCI[ÓO]N\s+DE\s+INGRESOS:\s*MATR[ÍI]CULA\s+Y\s+PENSIONES", re.IGNORECASE)
tra_header_re = re.compile(r"DISTRIBUCI[ÓO]N\s+DE\s+INGRESOS:\s*TR[ÁA]MITES", re.IGNORECASE)

school_row_re  = re.compile(r"^\d{4}\s*-\s*")  # 0101 - MAESTRIA...
faculty_row_re = re.compile(r"^[A-Z]{2,10}\s*-\s*UNIDAD\s+DE\s+POSGRADO", re.IGNORECASE)  # UPFCA - UNIDAD...

total_nivel_re    = re.compile(r"^TOTAL\s+NIVEL", re.IGNORECASE)
total_ingresos_re = re.compile(r"^TOTAL\s+INGRESOS", re.IGNORECASE)

# “agrupador” en TRÁMITES (aparece DESPUÉS de sus items)
tram_group_re = re.compile(
    r"^(?:\.\.\.\s*-\s*|(?:\d{1,4}\s*-\s*)?[A-ZÁÉÍÓÚÑ0-9]{2,40}\s*-\s*)",
    re.IGNORECASE
)
tram_group_soft_re = re.compile(r"^\d{1,4}\s*-\s*\S+", re.IGNORECASE)

tra_item_code_re = re.compile(r"^\d{1,3}\.\d{1,3}[A-Z]\*?$", re.IGNORECASE)
tra_group_line_re = re.compile(r"^(?:(?:\d{1,4}\s*[-–—]\s+(?:[A-Z]{2,10}\s*[-–—]\s+)?)|(?:(?:[A-Z]{2,10}|---)\s*[-–—]\s+)).+", re.IGNORECASE)
tra_group_prefix_re = re.compile(r"^(?:\d{1,4}|---)\s*-\s*$", re.IGNORECASE)  # ej: "02 -" o "--- -"


# ============================================================
# HELPERS: zona útil + líneas
# ============================================================
def keep_body(words, y_min=Y_MIN, y_max=Y_MAX):
    """Filtra palabras por coordenada Y para eliminar cabeceras/pies."""
    out = []
    for x0, y0, x1, y1, text, b, l, w in words:
        if y0 < y_min:
            continue
        if y1 > y_max:
            continue
        out.append((x0, y0, x1, y1, text))
    return out

def group_lines(words, y_tol=Y_TOL):
    """Agrupa palabras (x0,y0,...) por líneas según tolerancia vertical."""
    words = sorted(words, key=lambda t: (t[1], t[0]))  # y0, x0
    lines = []
    cur = []
    cur_y = None
    for w in words:
        x0, y0, x1, y1, text = w
        if cur_y is None or abs(y0 - cur_y) <= y_tol:
            cur.append(w)
            cur_y = y0 if cur_y is None else (cur_y + y0) / 2
        else:
            lines.append(cur)
            cur = [w]
            cur_y = y0
    if cur:
        lines.append(cur)
    return lines

def group_rows_by_ycenter(words):
    """
    Agrupa palabras en filas usando el centro vertical (y_center) con tolerancia adaptativa.
    words: lista de (x0, y0, x1, y1, text)
    """
    if not words:
        return []

    # centro y altura de cada palabra
    ycenters = [ (w[1] + w[3]) / 2 for w in words ]
    heights  = [ (w[3] - w[1]) for w in words ]

    med_h = statistics.median(heights) if heights else 10.0

    ys = sorted(ycenters)
    diffs = [ys[i+1] - ys[i] for i in range(len(ys)-1)]
    big = [d for d in diffs if d > med_h * 0.45]
    med_gap = statistics.median(big) if big else med_h * 0.9

    # tolerancia siempre menor que media separación entre filas
    tol = min(med_gap * 0.35, med_h * 0.28)
    tol = max(0.6, min(1.4, tol))  # límites seguros

    ws = sorted(words, key=lambda w: (((w[1]+w[3])/2), w[0]))
    rows = []
    cur = []
    cur_y = None

    for w in ws:
        y = (w[1] + w[3]) / 2
        if cur_y is None or abs(y - cur_y) <= tol:
            cur.append(w)
            cur_y = y if cur_y is None else (cur_y * 0.85 + y * 0.15)
        else:
            rows.append(cur)
            cur = [w]
            cur_y = y

    if cur:
        rows.append(cur)

    return rows


def detect_tramites_columns(rows):
    """
    Intenta detectar los cortes de columna buscando una fila que contenga CONCEPTOS e IMPORTE.
    Retorna (x_num_right, x_amt_left, found)
    """
    for r in rows:
        words = sorted(r, key=lambda w: w[0])
        txt = " ".join(w[4] for w in words).upper()

        if ("CONCEPTOS" in txt) and ("IMPORTE" in txt):
            x_num_right = None
            x_amt_left = None

            for x0, y0, x1, y1, t in words:
                up = t.upper()
                if up in {"N°", "Nº", "N°.", "Nº.", "N"}:
                    x_num_right = x1
                if up == "IMPORTE":
                    x_amt_left = x0 - 10

            if x_num_right is None:
                x_num_right = X_TRA_NUM_MAX
            if x_amt_left is None:
                x_amt_left = X_TRA_AMT_LEFT

            return x_num_right, x_amt_left, True

    return None, None, False


def split_row_cols(row_words, x_num_right, x_amt_left):
    """
    Separa una fila en 3 zonas por coordenada X:
    - num_txt: lado izquierdo (N°)
    - concept_txt: zona central (Concepto)
    - amt_str: último monto encontrado en la zona derecha (Importe)
    """
    row_words = sorted(row_words, key=lambda w: w[0])

    num_tokens = []
    concept_tokens = []
    right_tokens = []

    for x0, y0, x1, y1, t in row_words:
        if x0 <= x_num_right:
            num_tokens.append(t)
        elif x0 >= x_amt_left:
            right_tokens.append(t)
        else:
            concept_tokens.append(t)

    amt_str = None
    for t in reversed(right_tokens):
        t2 = (t or "").strip()

        # quita basura típica pegada al token
        t2 = t2.strip(",:;|–—-")

        # 1) match estricto
        if amount_token_re.match(t2):
            amt_str = t2
            break

        # 2) fallback: acepta "S/600.00" o "600.00" (pero NO enteros tipo "440")
        up = t2.upper()
        looks_money = ("S/" in up) or ("$" in t2) or ("€" in t2) or ("." in t2) or ("," in t2)
        if looks_money and (parse_money_float(t2) is not None):
            amt_str = t2
            break

    num_txt = " ".join(num_tokens).strip()
    concept_txt = " ".join(concept_tokens).strip()
    return num_txt, concept_txt, amt_str



def line_words_sorted(ln):
    return sorted(ln, key=lambda t: t[0])

def line_text(ln):
    return " ".join(w[4] for w in line_words_sorted(ln))

def line_tokens(ln):
    return [w[4] for w in line_words_sorted(ln)]

def line_has_date(ln):
    return any(date_re.match(t) for t in line_tokens(ln))

def is_noise_detail_header(up: str) -> bool:
    if not up:
        return True
    if up.startswith("UNIVERSIDAD "):
        return True
    if up.startswith("CONTROL DE PAGOS"):
        return True
    if up.startswith("CANAL"):
        return True
    if up.startswith("PÁG.") or up.startswith("PAG."):
        return True
    # pie de página típico: "02-01-2026 09:28:21 Pág. 437 de 440"
    if re.search(r"\d{2}-\d{2}-\d{4}", up) and ("PÁG" in up or "PAG" in up):
        return True
    return False

def first_token_x0(ln):
    w = line_words_sorted(ln)
    return w[0][0] if w else 9999


# ============================================================
# FACULTAD / ESCUELA
# ============================================================
def split_fac_esc_from_value_line(value_line_words, x_split=X_SPLIT_FAC_ESC):
    ln = line_words_sorted(value_line_words)
    fac = " ".join(w[4] for w in ln if w[0] < x_split).strip()
    esc = " ".join(w[4] for w in ln if w[0] >= x_split).strip()
    return fac, esc

def is_fac_esc_header_line(up):
    return ("FACULTAD" in up) and ("ESCUELA" in up)

# ============================================================
# DINERO
# ============================================================
def is_money(t: str) -> bool:
    return parse_money_float(t) is not None

def parse_money_float(s):
    s = (s or "").strip()
    if not s:
        return None

    # limpia símbolos comunes
    s = s.replace("S/", "").replace("$", "").replace("€", "")
    s = s.replace(" ", "")

    # si tiene ambos separadores, el último suele ser el decimal
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            # 32.121,30 -> 32121.30
            s = s.replace(".", "").replace(",", ".")
        else:
            # 32,121.30 -> 32121.30
            s = s.replace(",", "")
    elif "," in s:
        # si termina con ,dd => decimal comma
        if re.search(r",\d{1,2}$", s):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    # else: solo '.' o entero

    try:
        return float(s)
    except:
        return None
# ============================================================
# SECCIONES / TOTALES
# ============================================================
def looks_like_distribution_or_summary(up):
    return ("DISTRIBUCIÓN DE INGRESOS" in up) or ("DISTRIBUCION DE INGRESOS" in up)

def parse_amount_from_line(text):
    """Extrae el último monto tipo 61,150.60 / 100.00 de una línea."""
    m = amount_in_text_re.findall(text)
    if not m:
        return None, None
    last_str = m[-1]
    try:
        val = float(last_str.replace(",", ""))
        return val, last_str
    except:
        return None, last_str

# ============================================================
# PARSEO TOP / BOTTOM (tokens)
# ============================================================

def parse_top_tokens(tokens):
    """Parsea el bloque superior (periodo, concepto, código, nombre, deuda, importes, estado)."""
    tokens = [t for t in tokens if t and t.strip()]
    if not tokens:
        return {}

    # Estado: NO siempre es el último token (a veces el nombre continúa después de 'Cobrado')
    ESTADOS = {"COBRADO", "PENDIENTE", "ANULADO", "EXTORNADO", "RECHAZADO"}

    estado_idx = None
    for j, t in enumerate(tokens):
        if t.upper() in ESTADOS:
            estado_idx = j
    if estado_idx is None:
        # fallback: último token
        estado_idx = len(tokens) - 1

    # Identificadores clave
    idx_cod = next((i for i, t in enumerate(tokens) if cod_usuario_re.match(t)), None)
    idx_doc = None
    if idx_cod is not None:
        idx_doc = next((i for i, t in enumerate(tokens[idx_cod+1:], start=idx_cod+1) if docdeuda_re.match(t)), None)

    idx_mon = next((i for i, t in enumerate(tokens) if t.upper() in currency_set), None)

    periodo  = tokens[0] if period_re.match(tokens[0]) else ""
    concepto = ""
    if idx_cod is not None and idx_cod > 1:
        concepto = " ".join(tokens[1:idx_cod])

    cod_usuario = tokens[idx_cod] if idx_cod is not None else ""
    doc_deuda   = tokens[idx_doc] if idx_doc is not None else ""

    # Nombre base: entre COD_USUARIO y DOC_DEUDA
    nombre_parts = []
    if idx_cod is not None and idx_doc is not None and idx_doc > idx_cod + 1:
        nombre_parts.extend(tokens[idx_cod+1:idx_doc])

    # Nombre partido (cola): tokens después del ESTADO que parezcan nombre
    tail = tokens[estado_idx+1:] if estado_idx is not None and estado_idx+1 < len(tokens) else []
    tail_name = [t for t in tail if _is_probable_name_token(t)]
    if tail_name:
        nombre_parts.extend(tail_name)

    nombre = " ".join(nombre_parts).strip()

    # Importes: buscamos solo antes del ESTADO (evitar confundir cola del nombre)
    money_before_estado = [t for t in tokens[:estado_idx] if is_money(t)]
    # IMP_DEUDA suele ser el último monto antes de la moneda (PEN) dentro del bloque
    imp_deuda = ""
    if idx_mon is not None:
        money_before_mon = [t for t in tokens[:idx_mon] if is_money(t)]
        if money_before_mon:
            imp_deuda = money_before_mon[-1]
    elif money_before_estado:
        imp_deuda = money_before_estado[-1]

    # IMPORTE_PAGADO suele ser el último monto antes del ESTADO
    imp_pagado = money_before_estado[-1] if money_before_estado else ""

    moneda = tokens[idx_mon] if idx_mon is not None else ""
    estado = tokens[estado_idx] if estado_idx is not None else ""

    return {
        "PERIODO": periodo,
        "CONCEPTO": concepto,
        "COD_USUARIO": cod_usuario,
        "NOMBRE_USUARIO": nombre,
        "DOC_DEUDA": doc_deuda,
        "IMP_DEUDA": imp_deuda,
        "MONEDA": moneda,
        "IMPORTE_PAGADO": imp_pagado,
        "ESTADO": estado
    }

def parse_bottom_tokens(tokens):
    if not tokens:
        raise ValueError("BOTTOM vacío.")

    idx_date = next((i for i,t in enumerate(tokens) if date_re.match(t)), None)
    if idx_date is None:
        raise ValueError("No encontré FECHA BOTTOM.")

    canal = " ".join(tokens[:idx_date]).strip()

    idx_time = idx_date + 1 if idx_date+1 < len(tokens) and time_re.match(tokens[idx_date+1]) else None
    if idx_time is not None:
        fecha_pago = tokens[idx_date] + " " + tokens[idx_time]
        after_dt = idx_time + 1
    else:
        fecha_pago = tokens[idx_date]
        after_dt = idx_date + 1

    idx_docp = next((i for i,t in enumerate(tokens[after_dt:], start=after_dt)
                     if docpago_re.match(t) and t.upper().startswith("PD-")), None)
    if idx_docp is None:
        idx_docp = next((i for i,t in enumerate(tokens[after_dt:], start=after_dt) if docpago_re.match(t)), None)
    if idx_docp is None:
        raise ValueError("No encontré DOC_PAGO BOTTOM.")

    idx_nrec = next((i for i,t in enumerate(tokens[idx_docp+1:], start=idx_docp+1) if nrecibo_re.match(t)), None)
    nrec = tokens[idx_nrec] if idx_nrec is not None else ""

    observ = " ".join(tokens[after_dt:idx_docp]).strip()
    # Eliminar artefactos de truncación de línea del PDF:
    # El parser a veces captura el guion de separación de columna que el PDF deja
    # al final de una línea cortada, ej. "CONSTANCIA DE ESTUDIOS (NUEVO) -" → sin " -"
    # Solo se elimina si el guion es el último elemento (no si es parte del texto, ej. "- POSGRADO").
    observ = re.sub(r'\s+[-–—]\s*$', '', observ).strip()

    out = {
        "CANAL_DE_PAGO": canal,
        "FECHA_DE_PAGO": fecha_pago,
        "OBSERVACION": observ,
        "DOC_PAGO": tokens[idx_docp],
        "N_RECIBO": nrec,
    }

    # --------------------------------------------------------
    # IMPORTE PAGADO real: suele aparecer en el bloque inferior
    # después del N° recibo. Cuando se encuentra, es el valor
    # definitivo (pago fraccionado / parcial / importe exacto).
    # Cuando NO se encuentra, el registro conserva el importe
    # del TOP (que puede ser IMP_DEUDA si el PDF no repite el
    # monto en la línea de pago). Se marca _IMP_PAGADO_FROM_BOTTOM
    # para auditoría posterior.
    # --------------------------------------------------------
    ESTADOS = {"COBRADO", "PENDIENTE", "ANULADO", "EXTORNADO", "RECHAZADO"}

    # Estado al final (si existe)
    idx_estado = None
    for k in range(len(tokens)-1, -1, -1):
        if (tokens[k] or "").upper() in ESTADOS:
            idx_estado = k
            break

    # Buscar monto pagado después de N° recibo (o después de DOC_PAGO)
    search_start = (idx_nrec + 1) if idx_nrec is not None else (idx_docp + 1)
    search_end = idx_estado if idx_estado is not None else len(tokens)

    money_tail = [t for t in tokens[search_start:search_end] if is_money(t)]
    if money_tail:
        out["IMPORTE_PAGADO"] = money_tail[-1]
        out["_IMP_PAGADO_FROM_BOTTOM"] = True   # fuente confirmada: bloque inferior
    else:
        out["_IMP_PAGADO_FROM_BOTTOM"] = False  # fallback: valor tomado del TOP

    if idx_estado is not None:
        out["ESTADO"] = tokens[idx_estado]

    return out
def parse_bottom_multi(tokens):
    """Retorna una lista de mapas BOTTOM.

    Este PDF a veces imprime **un TOP (deuda)** y luego **varios BOTTOMs (pagos)**
    en la MISMA línea/segmento (por ejemplo pagos fraccionados 500 + 100).
    Cuando eso pasa, el bloque inferior contiene más de una fecha, PD- y recibo.
    Esta función detecta ese caso y divide el BOTTOM en múltiples segmentos,
    devolviendo un mapa por pago.
    """
    if not tokens:
        return []

    # Si no hay más de una fecha, es el caso simple
    date_positions = [i for i,t in enumerate(tokens) if date_re.match(t)]
    if len(date_positions) <= 1:
        m = parse_bottom_tokens(tokens)
        m["_RAW_BOTTOM_SEG"] = " ".join(tokens)
        return [m]

    ESTADOS = {"COBRADO", "PENDIENTE", "ANULADO", "EXTORNADO", "RECHAZADO"}

    out = []
    i = 0
    guard = 0
    while i < len(tokens) and guard < 100:
        guard += 1

        # Buscar la siguiente fecha desde i
        idx_date = None
        for k in range(i, len(tokens)):
            if date_re.match(tokens[k]):
                idx_date = k
                break
        if idx_date is None:
            break

        # Encontrar el FIN del segmento: el primer ESTADO después de esa fecha
        idx_estado = None
        for k in range(idx_date, len(tokens)):
            if (tokens[k] or "").upper() in ESTADOS:
                idx_estado = k
                break

        if idx_estado is None:
            # no pude delimitar; parsear todo lo restante como uno solo
            seg_tokens = tokens[i:]
            try:
                m = parse_bottom_tokens(seg_tokens)
                m["_RAW_BOTTOM_SEG"] = " ".join(seg_tokens)
                out.append(m)
            except Exception:
                # fallback extremo: no dividir
                m = parse_bottom_tokens(tokens)
                m["_RAW_BOTTOM_SEG"] = " ".join(tokens)
                return [m]
            break

        seg_tokens = tokens[i:idx_estado+1]

        try:
            m = parse_bottom_tokens(seg_tokens)
            m["_RAW_BOTTOM_SEG"] = " ".join(seg_tokens)
            out.append(m)
        except Exception:
            # si falla el split, volver al parse simple de TODO el bloque
            m = parse_bottom_tokens(tokens)
            m["_RAW_BOTTOM_SEG"] = " ".join(tokens)
            return [m]

        i = idx_estado + 1

    if not out:
        m = parse_bottom_tokens(tokens)
        m["_RAW_BOTTOM_SEG"] = " ".join(tokens)
        return [m]

    return out

# ============================================================
# BLOQUES TOP/BOTTOM multi-línea
# ============================================================
def find_date_line_index(lines, start_i, lookahead=6):
    for j in range(1, lookahead+1):
        k = start_i + j
        if k >= len(lines):
            break
        if line_has_date(lines[k]):
            return k
    return None

def is_start_of_top(ln):
    toks = line_tokens(ln)
    return bool(toks) and period_re.match(toks[0])

def is_hard_boundary(up):
    return (
        looks_like_distribution_or_summary(up)
        or ("TOTAL ESCUELA" in up)
        or ("TOTAL GENERAL" in up)
        or is_fac_esc_header_line(up)
    )

def collect_tokens_range(lines, a, b_inclusive):
    out = []
    for k in range(a, b_inclusive+1):
        out.extend(line_tokens(lines[k]))
    return out

def find_first_non_header_line(lines, max_scan=12):
    for i in range(min(max_scan, len(lines))):
        txt = line_text(lines[i]).strip()
        if not txt:
            continue
        up = txt.upper()
        if is_fac_esc_header_line(up):
            continue
        if is_noise_detail_header(up):
            continue
        return i
    return 0

# ============================================================
# PARSEO DETALLE POR PÁGINA
# ============================================================
def parse_page_detail(page, fac_ctx, esc_ctx, pageno, pending_top, errors):
    # ✅ Detecta si la página contiene "DISTRIBUCIÓN..." pero NO retornes aún
    full_up = (page.get_text("text") or "").upper()
    distribution_in_page = STOP_AT_DISTRIBUTION and looks_like_distribution_or_summary(full_up)

    words_raw = page.get_text("words")

    # ✅ Si esta página tiene "DISTRIBUCIÓN...", incluye cabecera (y_min=0)
    # para poder ver el header y cortar correctamente dentro del while,
    # pero sin perder TOTAL ESCUELA / TOTAL GENERAL si están antes.
    y_min_local = 0 if distribution_in_page else Y_MIN

    words = keep_body(words_raw, y_min=y_min_local, y_max=Y_MAX)
    lines = group_lines(words, y_tol=Y_TOL)

    out_records = []
    out_totals  = []
    stop_here = False

    # 0) Cerrar pending_top si existe (registro partido entre páginas)
    if pending_top is not None:
        start_from = find_first_non_header_line(lines, max_scan=15)

        date_idx = None
        for j in range(start_from, min(start_from + 12, len(lines))):
            if line_has_date(lines[j]):
                date_idx = j
                break

        if date_idx is not None:
            bottom_start = date_idx
            if date_idx - 1 >= start_from:
                prev_txt = line_text(lines[date_idx - 1]).strip()
                prev_up  = prev_txt.upper()
                if prev_txt and (not line_has_date(lines[date_idx - 1])) and (not is_start_of_top(lines[date_idx - 1])) and (not is_hard_boundary(prev_up)) and looks_like_bottom_prefix(lines[date_idx - 1]):
                    bottom_start = date_idx - 1

            bottom_end = date_idx

            # si la línea siguiente parece continuación (PD- o recibo)
            if date_idx + 1 < len(lines):
                nxt_txt = line_text(lines[date_idx + 1]).strip()
                nxt_up  = nxt_txt.upper()
                nxt_toks = line_tokens(lines[date_idx + 1])
                if nxt_txt and (not is_start_of_top(lines[date_idx + 1])) and (not is_hard_boundary(nxt_up)):
                    if any(t.upper().startswith("PD-") for t in nxt_toks) or any(nrecibo_re.match(t) for t in nxt_toks):
                        bottom_end = date_idx + 1

            bottom_tokens = collect_tokens_range(lines, bottom_start, bottom_end)

            try:
                top_map = parse_top_tokens(pending_top["TOP_TOKENS"])
                bot_maps = parse_bottom_multi(bottom_tokens)

                for bm in bot_maps:
                    rec = {}
                    rec.update(top_map)
                    rec.update(bm)

                    rec["_PAGINA"] = pending_top["PAGINA"]
                    rec["_RAW_TOP"] = pending_top["RAW_TOP"]
                    rec["_RAW_BOTTOM"] = bm.get("_RAW_BOTTOM_SEG", " ".join(bottom_tokens))

                    out_records.append((pending_top["FACULTAD"], pending_top["ESCUELA"], rec))

                pending_top = None
            except Exception:
                # sigue pendiente; se reporta al final si nunca se cierra
                pass

    # 1) Parseo normal
    i = 0
    while i < len(lines):
        txt = line_text(lines[i]).strip()
        up  = txt.upper()

        # ✅ Saltar cabeceras/pies y texto repetitivo antes de evaluar lógica
        if is_noise_detail_header(up):
            i += 1
            continue

        if STOP_AT_DISTRIBUTION and looks_like_distribution_or_summary(up):
            stop_here = True
            break

        # cambio de FAC/ESC
        if is_fac_esc_header_line(up):
            if i+1 < len(lines):
                fac_new, esc_new = split_fac_esc_from_value_line(lines[i+1])
                if fac_new or esc_new:
                    fac_ctx, esc_ctx = fac_new, esc_new
            i += 2
            continue

        # totales
        if "TOTAL ESCUELA" in up:
            amt, _ = parse_amount_from_line(txt)
            out_totals.append({
                "TIPO": "TOTAL_ESCUELA",
                "FACULTAD": fac_ctx,
                "ESCUELA": esc_ctx,
                "MONTO": amt,
                "PAGINA": pageno,
                "RAW": txt
            })
            i += 1
            continue

        if "TOTAL GENERAL" in up:
            amt, _ = parse_amount_from_line(txt)
            out_totals.append({
                "TIPO": "TOTAL_GENERAL",
                "FACULTAD": "",
                "ESCUELA": "",
                "MONTO": amt,
                "PAGINA": pageno,
                "RAW": txt
            })
            i += 1
            continue

        # registro
        if is_start_of_top(lines[i]):
            prefix_toks = name_prefix_tokens_for_top(lines, i)
            date_idx = find_date_line_index(lines, i, lookahead=6)

            # si no hay fecha en esta página, el bottom está en la siguiente página
            if date_idx is None:
                top_end = i
                if i + 1 < len(lines):
                    nxt_txt = line_text(lines[i+1]).strip()
                    nxt_up  = nxt_txt.upper()
                    if nxt_txt and (not line_has_date(lines[i+1])) and (not is_start_of_top(lines[i+1])) and (not is_hard_boundary(nxt_up)):
                        top_end = i + 1

                top_tokens = collect_tokens_range(lines, i, top_end)
                top_tokens = inject_prefix_after_cod(top_tokens, prefix_toks)
                pending_top = {
                    "FACULTAD": fac_ctx,
                    "ESCUELA": esc_ctx,
                    "TOP_TOKENS": top_tokens,
                    "PAGINA": pageno,
                    "RAW_TOP": " ".join(top_tokens)
                }
                break

            # bottom puede empezar en date_idx o una línea antes
            bottom_start = date_idx
            if date_idx - 1 > i:
                prev_txt = line_text(lines[date_idx - 1]).strip()
                prev_up  = prev_txt.upper()
                if prev_txt and (not line_has_date(lines[date_idx - 1])) and (not is_start_of_top(lines[date_idx - 1])) and (not is_hard_boundary(prev_up)) and looks_like_bottom_prefix(lines[date_idx - 1]):
                    bottom_start = date_idx - 1

            if bottom_start <= i:
                i += 1
                continue

            # TOP = desde i hasta bottom_start-1
            top_tokens = collect_tokens_range(lines, i, bottom_start - 1)
            top_tokens = inject_prefix_after_cod(top_tokens, prefix_toks)

            # BOTTOM = desde bottom_start hasta date_idx, y quizá +1 si parece continuación
            bottom_end = date_idx
            if date_idx + 1 < len(lines):
                nxt_txt = line_text(lines[date_idx + 1]).strip()
                nxt_up  = nxt_txt.upper()
                nxt_toks = line_tokens(lines[date_idx + 1])
                if nxt_txt and (not is_start_of_top(lines[date_idx + 1])) and (not is_hard_boundary(nxt_up)):
                    if any(t.upper().startswith("PD-") for t in nxt_toks) or any(nrecibo_re.match(t) for t in nxt_toks):
                        bottom_end = date_idx + 1

            bottom_tokens = collect_tokens_range(lines, bottom_start, bottom_end)

            try:
                top_map = parse_top_tokens(top_tokens)
                bot_maps = parse_bottom_multi(bottom_tokens)

                for bm in bot_maps:
                    rec = {}
                    rec.update(top_map)
                    rec.update(bm)

                    rec["_PAGINA"] = pageno
                    rec["_RAW_TOP"] = " ".join(top_tokens)
                    rec["_RAW_BOTTOM"] = bm.get("_RAW_BOTTOM_SEG", " ".join(bottom_tokens))

                    out_records.append((fac_ctx, esc_ctx, rec))

                i = bottom_end + 1
                continue
            except Exception as e:
                errors.append({
                    "PAGINA": pageno,
                    "FACULTAD": fac_ctx,
                    "ESCUELA": esc_ctx,
                    "ERROR": str(e),
                    "RAW_TOP": " ".join(top_tokens),
                    "RAW_BOTTOM": " ".join(bottom_tokens)
                })
                i += 1
                continue

        i += 1

    return fac_ctx, esc_ctx, out_records, out_totals, stop_here, pending_top

# ============================================================
# INFO GLOBAL (cabecera 1 vez)
# ============================================================
def extract_global_info(doc):
    txt = (doc[0].get_text("text") or "")

    # Del dd-mm-yyyy al dd-mm-yyyy
    m = re.search(r"CONTROL\s+DE\s+PAGOS\s*:\s*Del\s*(\d{2}-\d{2}-\d{4})\s*al\s*(\d{2}-\d{2}-\d{4})", txt, re.IGNORECASE)
    rango = f"{m.group(1)} a {m.group(2)}" if m else ""

    per = re.search(r"\b(\d{4}[A-Z])\b", txt)
    periodo = per.group(1) if per else ""

    canal = ""
    mc = re.search(r"CANAL\s*:\s*([^\r\n]+)", txt, re.IGNORECASE)
    if mc:
        canal = mc.group(1).strip()

    return {"RANGO_FECHAS": rango, "PERIODO": periodo, "CANAL": canal}
# ===== ESTILOS EXCEL =====
HEADER_FILL = PatternFill("solid", fgColor="FF1F4E79")   # azul
HEADER_FONT = Font(bold=True, color="FFFFFFFF")

TITLE_FILL  = PatternFill("solid", fgColor="FFD9E1F2")   # celeste suave
TITLE_FONT  = Font(bold=True, color="FF1F4E79")

ZEBRA_FILL  = PatternFill("solid", fgColor="FFF7F7F7")   # gris suave

THIN = Side(style="thin", color="FFD9D9D9")
BORDER_THIN = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

MONEY_FMT = '"S/ " #,##0.00'

def strip_amount_currency_from_tokens(tokens):
    """
    Devuelve texto limpio quitando: S/ (aunque venga pegado), PEN/USD/EUR y tokens de monto.
    """
    cleaned = []
    for t in tokens:
        up = (t or "").upper().strip()

        if not up:
            continue

        # moneda
        if up in currency_set:
            continue

        # "S/" (a veces viene pegado: "S/" "S/." "S/:" "S/," etc)
        if "S/" in up:
            continue

        # montos
        if amount_token_re.match(t):
            continue

        cleaned.append(t)

    return " ".join(cleaned).strip()

def is_noise_distribution_line(up):
    # cabeceras repetidas / cosas que NO son data
    if not up:
        return True
    if up.startswith("UNIVERSIDAD "):
        return True
    if up.startswith("CONTROL DE PAGOS"):
        return True
    if up.startswith("CANAL"):
        return True
    if up.startswith("PÁG.") or up.startswith("PAG."):
        return True
    # headers de tabla
    if up in {"POSGRADO", "ESCUELA", "IMPORTE", "CONCEPTOS", "N°", "Nº", "N°.", "Nº."}:
        return True
    # cabecera típica: "N° CONCEPTOS IMPORTE"
    if ("CONCEPTOS" in up) and ("IMPORTE" in up):
        return True
    return False

# ============================================================
# EXCEL HELPERS
# ============================================================
def safe_sheet_name(name, used):
    r"""Excel: max 31, sin \ / ? * [ ] y nombre único."""
    bad = r'[]:*?/\\'
    for c in bad:
        name = name.replace(c, " ")
    name = re.sub(r"\s+", " ", name).strip()
    if not name:
        name = "HOJA"

    base = name[:31]
    candidate = base
    k = 1
    while candidate in used:
        suffix = f"_{k}"
        candidate = (base[:31-len(suffix)] + suffix)
        k += 1
    used.add(candidate)
    return candidate

def autosize(ws, max_col=20, min_w=10, max_w=80, pad=2, factor=1.15):
    for col in range(1, max_col+1):
        letter = get_column_letter(col)
        maxlen = 0
        for cell in ws[letter]:
            if cell.value is None:
                continue
            s = str(cell.value)
            if len(s) > 120:
                s = s[:120]
            if len(s) > maxlen:
                maxlen = len(s)

        width = int((maxlen + pad) * factor)
        ws.column_dimensions[letter].width = max(min_w, min(max_w, width))


def school_code_from_esc(esc: str) -> str:
    if not esc:
        return "ESCUELA"
    m = re.match(r"^(\d{4})\s*-", esc.strip())
    return m.group(1) if m else esc.split("-")[0].strip()

def parse_distribution_section(doc, start_page_idx):
    """
    Lee desde start_page_idx hasta el final:
    - MATRÍCULA Y PENSIONES: agrupa escuelas hasta encontrar la fila de FACULTAD (subtotal)
    - TRÁMITES: acumula items y cuando aparece el "agrupador" (fila inferior) cierra el bloque
    """
    mode = None  # "MAT" o "TRA"

    # ----- MATRÍCULA/PENSIONES -----
    mat_faculties = []
    mat_pending_schools = []
    mat_total_nivel = None
    mat_total_ingresos = None

    # ----- TRÁMITES -----
    tra_groups = []
    tra_pending_items = []
    tra_total_ingresos = None
    last_item = None  # para concatenar conceptos partidos en 2+ líneas
    pending_group_prefix = None  # para títulos de bloque partidos en varias líneas
    tra_x_num_right = None
    tra_x_amt_left = None
    tra_item_seq = 0

    for p in range(start_page_idx, doc.page_count):
        page = doc[p]
        pageno = p + 1

        words_raw = page.get_text("words")
        # En DISTRIBUCIÓN conviene incluir cabecera -> y_min=0
        # En DISTRIBUCIÓN no conviene cortar a 785; usa casi todo el alto
        y_max_dist = int(page.rect.height) - 8   # margen pequeño al pie
        words = keep_body(words_raw, y_min=0, y_max=y_max_dist)

        # filas robustas (NO usar group_lines aquí)
        lines = group_rows_by_ycenter(words)

        # intenta detectar columnas de TRÁMITES si la cabecera está en esta página
        xnr, xal, found = detect_tramites_columns(lines)
        if found:
            tra_x_num_right, tra_x_amt_left = xnr, xal

        for ln in lines:
            txt = line_text(ln).strip()
            if not txt:
                continue
            up = txt.upper()

            # detectar cambio de sección
            if mat_header_re.search(up):
                mode = "MAT"
                continue
            if tra_header_re.search(up):
                mode = "TRA"
                continue

            # ignorar ruido
            if is_noise_distribution_line(up):
                continue

            # --------- MATRÍCULA / PENSIONES ----------
            if mode == "MAT":
                # Totales
                if total_nivel_re.match(up):
                    amt, _ = parse_amount_from_line(txt)
                    if amt is not None:
                        mat_total_nivel = amt
                    continue

                if total_ingresos_re.match(up):
                    amt, _ = parse_amount_from_line(txt)
                    if amt is not None:
                        mat_total_ingresos = amt
                    continue

                amt, _ = parse_amount_from_line(txt)
                if amt is None:
                    continue

                tokens = line_tokens(ln)
                left = strip_amount_currency_from_tokens(tokens)
                if not left:
                    continue

                # fila escuela
                if school_row_re.match(left):
                    mat_pending_schools.append({
                        "escuela": left,
                        "importe": amt,
                        "pagina": pageno
                    })
                    continue

                # fila facultad/subtotal (cierra bloque)
                if faculty_row_re.match(left):
                    calc_sum = sum(x["importe"] for x in mat_pending_schools if x["importe"] is not None)

                    mat_faculties.append({
                        "facultad": left,
                        "schools": mat_pending_schools,
                        "total_pdf": amt,
                        "calc_sum": calc_sum,
                        "diff": (amt - calc_sum) if (amt is not None) else None,
                        "pagina": pageno
                    })
                    mat_pending_schools = []
                    continue

                continue

            # --------- TRÁMITES ----------
            if mode == "TRA":
                # 0) usar split por columnas (evita mezclar num/concepto/importe)
                xnr = tra_x_num_right if tra_x_num_right is not None else X_TRA_NUM_MAX
                xal = tra_x_amt_left  if tra_x_amt_left  is not None else X_TRA_AMT_LEFT

                num_txt, concept_txt, amt_str = split_row_cols(ln, xnr, xal)

                left_txt = re.sub(r"\s+", " ", (concept_txt or "").strip())
                num_txt  = re.sub(r"\s+", " ", (num_txt or "").strip())
                left_txt = strip_amount_currency_from_tokens(left_txt.split())
                num_txt  = strip_amount_currency_from_tokens(num_txt.split())

                # monto: preferir el token de la columna derecha (amt_str)
                amt_val = parse_money_float(amt_str) if amt_str else None
                if amt_val is None:
                    amt_val, _ = parse_amount_from_line(txt)  # fallback

                # para detectar grupo con prefijo "02 -" en columna N°
                group_candidate = re.sub(r"\s+", " ", f"{num_txt} {left_txt}".strip())
                gc_up = group_candidate.upper()

                # TOTAL INGRESOS (final)
                if "TOTAL INGRESOS" in up:
                    if amt_val is not None:
                        tra_total_ingresos = amt_val
                    continue

                # A) Si viene un prefijo de grupo partido (ej "02 -" o "--- -"), NO lo pegues al item
                if group_candidate and tra_group_prefix_re.match(group_candidate):
                    pending_group_prefix = (pending_group_prefix + " " + group_candidate).strip() if pending_group_prefix else group_candidate
                    last_item = None
                    continue

                # B) Si ya tenemos título de grupo acumulado y esta línea es SOLO monto (sin texto), cerrar grupo
                if pending_group_prefix and (amt_val is not None) and (not group_candidate):
                    calc_sum = sum((x["importe"] or 0) for x in tra_pending_items)
                    tra_groups.append({
                        "grupo": pending_group_prefix,
                        "items": tra_pending_items,
                        "total_pdf": amt_val,
                        "calc_sum": calc_sum,
                        "diff": (amt_val - calc_sum) if amt_val is not None else None,
                        "pagina": pageno
                    })
                    tra_pending_items = []
                    last_item = None
                    pending_group_prefix = None
                    continue

                # C) Si parece línea de grupo pero NO tiene monto, trátala como título partido (no como continuación del item)
                if group_candidate and tra_group_line_re.match(group_candidate) and (amt_val is None):
                    pending_group_prefix = (pending_group_prefix + " " + group_candidate).strip() if pending_group_prefix else group_candidate
                    last_item = None
                    continue

                # D) Línea de grupo con monto -> cerrar bloque
                if group_candidate and tra_group_line_re.match(group_candidate) and (amt_val is not None):
                    group_name = (pending_group_prefix + " " + group_candidate).strip() if pending_group_prefix else group_candidate
                    pending_group_prefix = None

                    calc_sum = sum((x["importe"] or 0) for x in tra_pending_items)
                    tra_groups.append({
                        "grupo": group_name,
                        "items": tra_pending_items,
                        "total_pdf": amt_val,
                        "calc_sum": calc_sum,
                        "diff": (amt_val - calc_sum) if amt_val is not None else None,
                        "pagina": pageno
                    })
                    tra_pending_items = []
                    last_item = None
                    continue

                # E) ITEM: detectar por código 10.4a / 14.17b* aunque el split X lo haya dejado en num_txt
                cand = re.sub(r"\s+", " ", f"{num_txt} {left_txt}".strip())
                toks = cand.split()
                
                # quitar N° de fila (22, 23, ...) si está al inicio
                if toks and re.fullmatch(r"\d+", toks[0]):
                    toks = toks[1:]
                
                first_word = toks[0].rstrip("-.–—:;") if toks else ""
                if first_word and tra_item_code_re.match(first_word):
                    tra_item_seq += 1
                    concepto_norm = " ".join(toks).strip()   # asegura que incluya el código aunque estuviera en num_txt
                    item = {"n": tra_item_seq, "concepto": concepto_norm, "importe": amt_val, "pagina": pageno}
                    tra_pending_items.append(item)
                    last_item = item
                    pending_group_prefix = None
                    continue

                # F) “monto suelto” del último item (cuando el importe viene en otra línea)
                if (amt_val is not None) and (last_item is not None) and (last_item.get("importe") is None):
                    last_item["importe"] = amt_val
                    continue

                # G) Continuación de texto
                if left_txt:
                    if last_item is not None:
                        last_item["concepto"] = (last_item["concepto"] + " " + left_txt).strip()
                    else:
                        # si no hay item activo, esto pertenece al título del grupo (wrap)
                        pending_group_prefix = (pending_group_prefix + " " + group_candidate).strip() if pending_group_prefix else group_candidate

                continue


    # si quedó algo suelto en trámites (raro pero posible)
    if tra_pending_items:
        calc_sum = sum(x["importe"] for x in tra_pending_items if x["importe"] is not None)
        tra_groups.append({
            "grupo": "(SIN GRUPO DETECTADO)",
            "items": tra_pending_items,
            "total_pdf": calc_sum,
            "calc_sum": calc_sum,
            "diff": 0.0,
            "pagina": None
        })

    return {
        "MAT": {
            "faculties": mat_faculties,
            "total_nivel": mat_total_nivel,
            "total_ingresos": mat_total_ingresos
        },
        "TRA": {
            "groups": tra_groups,
            "total_ingresos": tra_total_ingresos
        }
    }
SEP_BLUE = Side(style="thin", color="FF2F75B5")  # celeste/azul
BORDER_SEP = Border(top=SEP_BLUE, bottom=SEP_BLUE, left=THIN, right=THIN)

GROUP_FILL = PatternFill("solid", fgColor="FFE8F1FB")  # celeste muy suave

def write_sheet_mat_pens(wb, used_sheet_names, data_mat, *, matpens_verif_refs_by_code=None, matpens_verif_refs=None):
    """
    Hoja: DISTR_MATR_PENS

    Objetivo:
    - Mantener el IMPORTE (PDF) tal como aparece en el PDF (por escuela).
    - Agregar una columna de verificación por escuela, que referencia (con fórmula) al cálculo en la hoja de cada escuela:
        SUMA de IMPORTE_PAGADO donde CONCEPTO ∈ {Matrícula, Pensión}
    - Comparar IMPORTE (PDF) vs SUMA ESCUELA (FÓRMULA) para detectar desbalances.

    Notas:
    - NO se incluye SUBTOTAL (FÓRMULA) ni DIF (PDF - FÓRMULA) porque ya es redundante con la verificación escuela.
    """
    ws = wb.create_sheet(safe_sheet_name("DISTR_MATR_PENS", used_sheet_names))
    ws.sheet_view.showGridLines = False

    ws["A1"] = "DISTRIBUCIÓN DE INGRESOS - MATRÍCULA Y PENSIONES"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:E1")

    # Fila 2: indicador visual de "solo pruebas"
    ws.append([])  # fila 2
    ws["D2"] = "PRUEBAS RESPECTIVAS"
    ws.merge_cells("D2:E2")
    verif_hdr = ws["D2"]
    verif_hdr.font = Font(bold=True, size=11)
    verif_hdr.alignment = Alignment(horizontal="center", vertical="center")
    verif_fill = PatternFill("solid", fgColor="FFF2CC")  # amarillo suave
    for c in ("D2", "E2"):
        ws[c].fill = verif_fill
        ws[c].border = BORDER_THIN
    ws.row_dimensions[2].height = 18

    headers = [
        "FACULTAD",
        "ESCUELA",
        "IMPORTE (PDF)",
        "SUMA ESCUELA (FÓRMULA)",
        "DIF (PDF - ESCUELA)",
    ]
    ws.append(headers)  # fila 3

    for c in range(1, 6):
        cell = ws.cell(row=3, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_THIN
        # sombreado a columnas de verificación
        if c in (4, 5):
            cell.fill = verif_fill
    ws.row_dimensions[3].height = 22

    # Índices de referencia a celdas de verificación MAT/PENS en hojas de escuela
    matpens_verif_refs_by_code = matpens_verif_refs_by_code or {}
    matpens_verif_refs = matpens_verif_refs or {}

    r = 4
    for fac in data_mat["faculties"]:
        schools = fac["schools"]
        if not schools:
            continue

        start_r = r

        for s in schools:
            esc_name = s["escuela"]
            pdf_amt = s["importe"]

            ws.cell(row=r, column=2, value=esc_name).alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(row=r, column=3, value=pdf_amt).number_format = MONEY_FMT

            # Columna D: referencia a la verificación MAT/PENS de la hoja de esta escuela (FÓRMULA)
            esc_code = school_code_from_esc(esc_name)
            ref = matpens_verif_refs_by_code.get(esc_code)

            if ref is None:
                ref = matpens_verif_refs.get((fac.get("facultad", ""), esc_name))

            if ref is None:
                # fallback: intenta por escuela sin considerar facultad (normalizado)
                for (f2, e2), v2 in matpens_verif_refs.items():
                    if norm_key_text(e2) == norm_key_text(esc_name):
                        ref = v2
                        break

            if ref is not None:
                ref_sheet, ref_cell = ref
                ws.cell(row=r, column=4, value=f"='{ref_sheet}'!{ref_cell}").number_format = MONEY_FMT
            else:
                ws.cell(row=r, column=4, value=0).number_format = MONEY_FMT

            ws.cell(row=r, column=5, value=f"=C{r}-D{r}").number_format = MONEY_FMT

            # estilo base + sombreado columnas verificación
            for c in range(1, 6):
                cell = ws.cell(row=r, column=c)
                cell.border = BORDER_THIN
                if c in (4, 5):
                    cell.fill = verif_fill

            r += 1

        end_r = r - 1

        # merge facultad si corresponde
        if start_r < end_r:
            ws.merge_cells(start_row=start_r, start_column=1, end_row=end_r, end_column=1)

        cfac = ws.cell(row=start_r, column=1, value=fac["facultad"])
        cfac.alignment = Alignment(vertical="top", wrap_text=True)
        cfac.fill = GROUP_FILL
        cfac.border = BORDER_THIN

        # fila subtotal facultad
        ws.cell(row=r, column=2, value="SUBTOTAL FACULTAD (PDF)").font = Font(bold=True)

        ws.cell(row=r, column=3, value=fac["total_pdf"]).font = Font(bold=True)
        ws.cell(row=r, column=3).number_format = MONEY_FMT

        ws.cell(row=r, column=4, value=f"=SUM(D{start_r}:D{end_r})").font = Font(bold=True)
        ws.cell(row=r, column=4).number_format = MONEY_FMT

        ws.cell(row=r, column=5, value=f"=C{r}-D{r}").font = Font(bold=True)
        ws.cell(row=r, column=5).number_format = MONEY_FMT

        for c in range(1, 6):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER_SEP
            cell.fill = GROUP_FILL if c in (1, 2, 3) else verif_fill
        r += 1

    # Totales al final (PDF)
    r += 1
    if data_mat.get("total_nivel") is not None:
        ws.cell(row=r, column=2, value="TOTAL NIVEL (PDF)").font = Font(bold=True)
        ws.cell(row=r, column=3, value=data_mat["total_nivel"]).font = Font(bold=True)
        ws.cell(row=r, column=3).number_format = MONEY_FMT
        r += 1

    if data_mat.get("total_ingresos") is not None:
        ws.cell(row=r, column=2, value="TOTAL INGRESOS (PDF)").font = Font(bold=True)
        ws.cell(row=r, column=3, value=data_mat["total_ingresos"]).font = Font(bold=True)
        ws.cell(row=r, column=3).number_format = MONEY_FMT

    ws.column_dimensions["A"].width = 45
    ws.column_dimensions["B"].width = 60
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 22
    ws.column_dimensions["E"].width = 18

    ws.freeze_panes = ws["A4"]
    return ws



def write_sheet_tramites(wb, used_sheet_names, data_tra, *, item_detail_sums=None, group_detail_sums=None):
    """
    Hoja: DISTR_TRAMITES

    Ajuste solicitado:
    - Eliminar columnas: SUMA (DETALLE), DIF (PDF - DETALLE), TOTAL GRUPO (PDF).
    - Mantener información útil:
        * Items con su IMPORTE (ITEM) (PDF)
        * Fila de total por grupo: el TOTAL (PDF) se coloca en la columna IMPORTE (ITEM)
        * Columna de subtotal (fórmula) y diferencia (PDF - fórmula) por grupo

    Nota:
    - item_detail_sums / group_detail_sums se aceptan para no romper llamadas existentes, pero ya no se usan.
    """
    ws = wb.create_sheet(safe_sheet_name("DISTR_TRAMITES", used_sheet_names))
    ws.sheet_view.showGridLines = False

    ws["A1"] = "DISTRIBUCIÓN DE INGRESOS - TRÁMITES"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:E1")

    headers = [
        "N°",
        "CONCEPTO",
        "IMPORTE (ITEM)",
        "SUBTOTAL GRUPO (FÓRMULA)",
        "DIF (PDF - FÓRMULA)",
    ]
    ws.append([])
    ws.append(headers)  # fila 3

    for c in range(1, 6):
        cell = ws.cell(row=3, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_THIN
    ws.row_dimensions[3].height = 22

    r = 4
    last_item_row = 3
    group_total_rows = []

    for g_idx, g in enumerate(data_tra["groups"]):
        start_items = r

        # items
        for i_idx, it in enumerate(g["items"]):
            ws.cell(row=r, column=1, value=it["n"]).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=2, value=it["concepto"]).alignment = Alignment(wrap_text=True, vertical="top")

            ws.cell(row=r, column=3, value=it["importe"])
            ws.cell(row=r, column=3).number_format = MONEY_FMT

            for c in range(1, 6):
                ws.cell(row=r, column=c).border = BORDER_THIN

            last_item_row = r
            r += 1

        end_items = r - 1

        # fila total de grupo (el TOTAL del PDF se coloca en la misma columna de importe)
        ws.cell(row=r, column=2, value=g["grupo"]).font = Font(bold=True)
        ws.cell(row=r, column=2).fill = GROUP_FILL

        ws.cell(row=r, column=3, value=g["total_pdf"]).font = Font(bold=True)
        ws.cell(row=r, column=3).number_format = MONEY_FMT

        if end_items >= start_items:
            ws.cell(row=r, column=4, value=f"=SUM(C{start_items}:C{end_items})").font = Font(bold=True)
        else:
            ws.cell(row=r, column=4, value=0).font = Font(bold=True)
        ws.cell(row=r, column=4).number_format = MONEY_FMT

        ws.cell(row=r, column=5, value=f"=C{r}-D{r}").font = Font(bold=True)
        ws.cell(row=r, column=5).number_format = MONEY_FMT

        for c in range(1, 6):
            ws.cell(row=r, column=c).border = BORDER_SEP
            if c in (1, 2, 3, 4, 5):
                ws.cell(row=r, column=c).fill = GROUP_FILL

        group_total_rows.append(r)
        r += 1

    # Totales finales
    r += 1
    last_data_row = r - 2

    ws.cell(row=r, column=2, value="TOTAL TRÁMITES (FÓRMULA - suma items)").font = Font(bold=True)
    ws.cell(row=r, column=3, value=f"=SUM(C4:C{last_item_row})").font = Font(bold=True)
    ws.cell(row=r, column=3).number_format = MONEY_FMT
    r += 1

    ws.cell(row=r, column=2, value="TOTAL TRÁMITES (PDF - suma totales de grupo)").font = Font(bold=True)
    if group_total_rows:
        refs = ",".join([f"C{rr}" for rr in group_total_rows])
        ws.cell(row=r, column=3, value=f"=SUM({refs})").font = Font(bold=True)
    else:
        ws.cell(row=r, column=3, value=0).font = Font(bold=True)
    ws.cell(row=r, column=3).number_format = MONEY_FMT
    r += 1

    if data_tra.get("total_ingresos") is not None:
        ws.cell(row=r, column=2, value="TOTAL INGRESOS (PDF)").font = Font(bold=True)
        ws.cell(row=r, column=3, value=data_tra["total_ingresos"]).font = Font(bold=True)
        ws.cell(row=r, column=3).number_format = MONEY_FMT

        ws.cell(row=r+1, column=2, value="DIF (TOTAL INGRESOS PDF - TOTAL GRUPOS PDF)").font = Font(bold=True)
        ws.cell(row=r+1, column=3, value=f"=C{r}-C{r-1}").font = Font(bold=True)
        ws.cell(row=r+1, column=3).number_format = MONEY_FMT
        r += 2

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 85
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 24
    ws.column_dimensions["E"].width = 20

    ws.freeze_panes = ws["A4"]
    return ws


# ============================================================
# PUBLIC API: usar desde la app de escritorio
# ============================================================
from pathlib import Path as _Path

def _default_out_xlsx(pdf_path: str) -> str:
    p = _Path(pdf_path)
    return str(p.with_name(p.stem + "_excel.xlsx"))


def _candidate_paths(base: _Path, max_tries: int = 1000):
    """Genera rutas: base, base_1, base_2, ... (sin acumular sufijos)."""
    stem = base.stem
    suf = base.suffix
    parent = base.parent
    for i in range(max_tries):
        if i == 0:
            yield base
        else:
            yield parent / f"{stem}_{i}{suf}"


def propose_out_xlsx(pdf_path: str, out_xlsx: str | None = None) -> str:
    """Devuelve una ruta de salida libre (no existente) para evitar sobrescrituras."""
    if out_xlsx:
        base = _Path(out_xlsx)
    else:
        p = _Path(pdf_path)
        base = p.with_name(p.stem + "_excel.xlsx")

    if base.suffix.lower() != ".xlsx":
        base = base.with_suffix(".xlsx")

    for cand in _candidate_paths(base):
        if not cand.exists():
            return str(cand)
    # fallback extremo (muy raro)
    return str(base)


# ============================================================
# ESQUEMA DE COLUMNAS (DETALLE) - ÚNICO ORIGEN DE VERDAD
# ============================================================
# ============================================================
# ESQUEMA DE COLUMNAS (DETALLE) - ÚNICO ORIGEN DE VERDAD
# ============================================================
DETAIL_COL_SPECS = [
    {"key":"PERIODO",        "label":"Periodo",           "type":"text"},
    {"key":"CONCEPTO",       "label":"Concepto",          "type":"text"},
    {"key":"COD_USUARIO",    "label":"Cod. Usuario",      "type":"text"},

    {"key":"NOMBRE_USUARIO", "label":"Nombre del usuario","type":"text"},
    {"key":"DOC_DEUDA",      "label":"Doc. Deuda",        "type":"text"},
    {"key":"IMP_DEUDA",      "label":"Imp. Deuda",        "type":"money"},
    {"key":"MONEDA",         "label":"Moneda",            "type":"text"},

    {"key":"IMPORTE_PAGADO", "label":"Importe pagado",    "type":"money"},
    {"key":"ESTADO",         "label":"Estado",            "type":"text"},

    {"key":"CANAL_DE_PAGO",  "label":"Canal de pago",     "type":"text"},
    {"key":"FECHA_DE_PAGO",  "label":"Fecha de pago",     "type":"text"},
    {"key":"OBSERVACION",    "label":"Observación",       "type":"text"},
    {"key":"DOC_PAGO",       "label":"Doc. pago",         "type":"text"},
    {"key":"N_RECIBO",       "label":"N° recibo",         "type":"text"},

    {"key":"_PAGINA",        "label":"Página",            "type":"text"},
    {"key":"_RAW_TOP",       "label":"RAW_TOP",           "type":"text", "hidden": True},
    {"key":"_RAW_BOTTOM",    "label":"RAW_BOTTOM",        "type":"text", "hidden": True},
]

def convert_pdf_to_excel(
    pdf_path: str,
    out_xlsx: str | None = None,
    *,
    stop_at_distribution: bool = True,
    on_status=None,    # callable(str) | None
    on_progress=None,  # callable(int, int) | None  (current_page, total_pages)
) -> str:
    """
    Convierte un PDF de "CONTROL DE PAGOS" a Excel usando el algoritmo actual.
    - pdf_path: ruta al PDF
    - out_xlsx: ruta de salida (si None -> <pdf>_excel.xlsx en la misma carpeta)
    - stop_at_distribution: corta el DETALLE cuando aparece "DISTRIBUCIÓN DE INGRESOS"
    - on_status: callback para UI (mensajes)
    - on_progress: callback para UI (progreso por página)
    Retorna la ruta del Excel generado.
    """
    global STOP_AT_DISTRIBUTION
    STOP_AT_DISTRIBUTION = bool(stop_at_distribution)

    if not pdf_path or not str(pdf_path).lower().endswith(".pdf"):
        raise ValueError("Debes seleccionar un archivo PDF válido.")

    # ── Validación temprana: verificar que el archivo es un PDF real ──────────
    # Leemos solo los primeros bytes para detectar magia antes de abrir con fitz.
    try:
        with open(pdf_path, "rb") as _fh:
            _magic = _fh.read(5)
        if _magic != b"%PDF-":
            raise ValueError(
                "El archivo no es un PDF válido (cabecera incorrecta). "
                "Asegúrate de subir un PDF real, no un archivo renombrado."
            )
    except OSError as _oe:
        raise ValueError(f"No se puede leer el archivo: {_oe}") from _oe

    # Salida por defecto: <pdf_stem>_excel.xlsx.
    # Si ya existe (o el usuario lo tiene abierto en Excel), usa _1, _2, ...
    out_xlsx = propose_out_xlsx(pdf_path, out_xlsx)

    t0 = time.time()
    if on_status:
        on_status("Abriendo PDF…")

    # Abrir con fitz y validar que tenga páginas (PDF vacío o corrupto)
    try:
        doc = fitz.open(pdf_path)
    except Exception as _e:
        raise ValueError(
            f"No se pudo abrir el PDF (posiblemente corrupto o protegido con contraseña): {_e}"
        ) from _e

    if doc.page_count == 0:
        doc.close()
        raise ValueError(
            "El PDF no contiene páginas. Verifica que el archivo esté completo y no esté dañado."
        )

    if doc.needs_pass:
        doc.close()
        raise ValueError(
            "El PDF está protegido con contraseña. Desbloquéalo antes de convertir."
        )

    try:
        info = extract_global_info(doc)

        grouped = defaultdict(list)             # (fac,esc) -> [records...]
        totals_by_school = defaultdict(list)    # (fac,esc) -> [total dicts...]
        totals_general = []
        errors = []

        # Para ordenar hojas según aparecen en el PDF
        seen_schools = set()
        school_order = []  # lista de keys (fac,esc) en orden de aparición

        fac_ctx, esc_ctx = "", ""
        pending_top = None
        stop_all = False
        distribution_start_page_idx = None

        total_pages = doc.page_count

        for p in range(total_pages):
            if stop_all:
                break

            if on_progress:
                on_progress(p + 1, total_pages)
            if on_status:
                on_status(f"Procesando página {p+1}/{total_pages}…")

            page = doc[p]
            pageno = p + 1

            fac_ctx, esc_ctx, rec_tuples, totals_found, stop_here, pending_top = parse_page_detail(
                page, fac_ctx, esc_ctx, pageno, pending_top, errors
            )

            for fac, esc, rec in rec_tuples:
                key = (fac, esc)
                grouped[key].append(rec)
                if key not in seen_schools:
                    seen_schools.add(key)
                    school_order.append(key)

            for t in totals_found:
                if t["TIPO"] == "TOTAL_ESCUELA":
                    totals_by_school[(t["FACULTAD"], t["ESCUELA"])].append(t)
                else:
                    totals_general.append(t)

            if stop_here:
                stop_all = True
                distribution_start_page_idx = p  # aquí empieza “DISTRIBUCIÓN...”

        # ---- ahora sí: parsear distribución una vez que ya sabemos dónde empieza ----
        dist_data = None
        if distribution_start_page_idx is not None:
            if on_status:
                on_status("Leyendo sección de DISTRIBUCIÓN DE INGRESOS…")
            dist_data = parse_distribution_section(doc, distribution_start_page_idx)
        
        # ============================================================
        # DEDUP EXACTO POR ESCUELA (antes de verificaciones y Excel)
        # ============================================================
        if DEDUP_EXACT_ROWS:
            for _k in list(grouped.keys()):
                _recs = grouped[_k]
                _recs2, _removed = dedup_exact_records(_recs, DETAIL_COL_SPECS)
                grouped[_k] = _recs2

# ============================================================
        # AUTOCOMPLETAR OBSERVACIÓN (TRÁMITES) usando DISTRIBUCIÓN - TRÁMITES
        # ============================================================
        obs_autofill_report = None
        if AUTOFILL_OBSERVACION_FROM_DISTRIB_TRAMITES and dist_data is not None and dist_data.get("TRA", {}).get("groups"):
            try:
                if on_status:
                    on_status("Autocompletando OBSERVACIÓN (TRÁMITES) usando DISTRIBUCIÓN…")

                # Catálogo (único) de conceptos completos (distribución)
                dist_entries = build_tramites_concept_catalog(dist_data["TRA"]["groups"])

                # Observaciones únicas (detalle) + stats para auditoría
                obs_stats = {}  # key -> {"OBS_PDF": str, "COUNT": int, "SUMA": float}
                for (_fac, _esc), _recs in grouped.items():
                    for _rr in _recs:
                        _concepto = (_rr.get("CONCEPTO") or "").strip()
                        if _concepto not in ("Trámite", "Tramite"):
                            continue
                        _obs = (_rr.get("OBSERVACION") or "").strip()
                        if not _obs:
                            continue
                        _k = _obs_key_autofill(_obs)
                        if not _k:
                            continue
                        st = obs_stats.get(_k)
                        if st is None:
                            st = {"OBS_PDF": _obs, "COUNT": 0, "SUMA": 0.0}
                            obs_stats[_k] = st
                        st["COUNT"] += 1
                        _amt = parse_money_float(_rr.get("IMPORTE_PAGADO"))
                        if _amt is not None:
                            st["SUMA"] += float(_amt)

                obs_examples = [v["OBS_PDF"] for v in obs_stats.values()]

                obs_map, obs_audit_rows = build_observacion_autofill_map(
                    obs_examples,
                    dist_entries,
                    min_score=OBS_AUTOFILL_MIN_SCORE,
                    min_margin=OBS_AUTOFILL_MIN_MARGIN,
                    min_tokens=OBS_AUTOFILL_MIN_TOKENS,
                )

                replaced = 0
                for (_fac, _esc), _recs in grouped.items():
                    for _rr in _recs:
                        _concepto = (_rr.get("CONCEPTO") or "").strip()
                        if _concepto not in ("Trámite", "Tramite"):
                            continue
                        _obs0 = (_rr.get("OBSERVACION") or "").strip()
                        if not _obs0:
                            continue
                        _k = _obs_key_autofill(_obs0)
                        new_obs = obs_map.get(_k)
                        if new_obs and new_obs != _obs0:
                            _rr["OBSERVACION"] = new_obs
                            replaced += 1

                # ── Segunda pasada: resolver AMBIGUOUS usando contexto de escuela ──
                # Para observaciones truncadas donde dos ítems de distribución son
                # indistinguibles sin saber el nivel académico (MAESTRIA vs DOCTORADO),
                # el nombre de la escuela actúa como señal de desambiguación.
                ambiguous_keys = {
                    row["KEY"] for row in obs_audit_rows
                    if row.get("STATUS") == "AMBIGUOUS"
                }
                if ambiguous_keys:
                    ctx_resolved = 0
                    for (_fac2, _esc2), _recs2 in grouped.items():
                        for _rr2 in _recs2:
                            if (_rr2.get("CONCEPTO") or "").strip() not in ("Trámite", "Tramite"):
                                continue
                            _obs2 = (_rr2.get("OBSERVACION") or "").strip()
                            if not _obs2:
                                continue
                            if _obs_key_autofill(_obs2) not in ambiguous_keys:
                                continue
                            resolved = _resolve_ambiguous_obs(
                                _obs2, dist_entries, _esc2, _fac2
                            )
                            if resolved and resolved != _obs2:
                                _rr2["OBSERVACION"] = resolved
                                ctx_resolved += 1
                    if ctx_resolved:
                        replaced += ctx_resolved
                        if on_status:
                            on_status(
                                f"Resolvió {ctx_resolved} observación(es) ambigua(s) "
                                "con contexto de escuela…"
                            )

                # Enriquecer auditoría con conteo y suma del detalle
                for row in obs_audit_rows:
                    st = obs_stats.get(row.get("KEY") or "")
                    row["COUNT"] = st["COUNT"] if st else 0
                    row["SUMA_DETALLE"] = st["SUMA"] if st else 0.0

                obs_autofill_report = {
                    "replaced": replaced,
                    "unique_obs": len(obs_stats),
                    "audit_rows": obs_audit_rows,
                }
            except Exception as e:
                # No abortar conversión por esto: solo registrar para auditoría
                errors.append({
                    "PAGINA": None,
                    "FACULTAD": "",
                    "ESCUELA": "",
                    "ERROR": f"AUTOFILL OBSERVACION (TRÁMITES): {e}",
                    "RAW_TOP": "",
                    "RAW_BOTTOM": "",
                })
                obs_autofill_report = None

        

# ============================================================
        # VERIFICACIÓN (DETALLE): sumas por escuela y trámites globales
        # ============================================================
        # Sumas DETALLE por escuela: Matrícula+Pensión y Trámite
        detail_school_totals = {}          # (fac, esc) -> sum_mat_pens
        detail_tramites_by_school = {}     # (fac, esc) -> {obs: sum}
        detail_tramites_obs_global = defaultdict(float)  # obs -> sum (global)

        for (fac, esc), recs in grouped.items():
            matpens_sum = 0.0
            tram_obs = defaultdict(float)

            for rr in recs:
                concepto = (rr.get("CONCEPTO") or "").strip()
                amt = parse_money_float(rr.get("IMPORTE_PAGADO"))
                if amt is None:
                    continue

                if concepto in ("Matrícula", "Matricula", "Pensión", "Pension"):
                    matpens_sum += float(amt)
                elif concepto in ("Trámite", "Tramite"):
                    obs = (rr.get("OBSERVACION") or "").strip()
                    if obs:
                        tram_obs[obs] += float(amt)
                        detail_tramites_obs_global[obs] += float(amt)

            detail_school_totals[(fac, esc)] = matpens_sum
            detail_tramites_by_school[(fac, esc)] = dict(tram_obs)

        # Matching: OBSERVACION (detalle) -> item (distribución) por fila
        item_detail_sums = {}   # (g_idx, i_idx) -> sum detalle
        group_detail_sums = {}  # g_idx -> sum detalle

        if dist_data is not None and dist_data.get("TRA", {}).get("groups"):
            # Prelimpiar conceptos de distribución
            dist_clean = []
            for g_idx, g in enumerate(dist_data["TRA"]["groups"]):
                for i_idx, it in enumerate(g["items"]):
                    dist_clean.append(((g_idx, i_idx), clean_tramite_text(it.get("concepto") or "")))

            # Asignación: cada observación global se asigna al mejor item (evita doble conteo)
            umbral = 0.86
            for obs, tot in detail_tramites_obs_global.items():
                if not tot:
                    continue
                best_sc = 0.0
                best_key = None
                for key, conc_clean in dist_clean:
                    sc = score_match(obs, conc_clean)
                    if sc > best_sc:
                        best_sc = sc
                        best_key = key
                if best_key is not None and best_sc >= umbral:
                    item_detail_sums[best_key] = item_detail_sums.get(best_key, 0.0) + float(tot)

            # Sumas por grupo
            for (g_idx, _), v in item_detail_sums.items():
                group_detail_sums[g_idx] = group_detail_sums.get(g_idx, 0.0) + float(v)

        pending_final = pending_top is not None
        processed_pages = (distribution_start_page_idx + 1) if distribution_start_page_idx is not None else total_pages

        # ── Auditoría de IMP_PAGADO: detectar registros donde el importe pagado
        # viene solo del TOP (no confirmado por el bloque inferior).
        # Esto puede indicar pagos parciales donde el monto exacto no está en el PDF
        # en la posición esperada, o PDFs con formato inusual.
        imp_pagado_from_top_count = 0
        imp_pagado_from_top_examples = []  # hasta 5 ejemplos para INFO
        total_records_count = 0
        for _k, _recs in grouped.items():
            for _rr in _recs:
                total_records_count += 1
                if not _rr.get("_IMP_PAGADO_FROM_BOTTOM", True):
                    imp_pagado_from_top_count += 1
                    if len(imp_pagado_from_top_examples) < 5:
                        imp_pagado_from_top_examples.append(
                            f"pág.{_rr.get('_PAGINA','?')} cod={_rr.get('COD_USUARIO','?')} "
                            f"imp_deuda={_rr.get('IMP_DEUDA','?')} estado={_rr.get('ESTADO','?')}"
                        )

        if on_status:
            on_status("Armando Excel…")

        # ============================================================
        # CREAR EXCEL (DETALLE + RESUMEN + INFO + ERRORES + DISTRIBUCIÓN)
        # ============================================================
        wb = Workbook()
        wb.remove(wb.active)  # borrar hoja por defecto
        used_sheet_names = set()

        # ---- INFO ----
        ws_info = wb.create_sheet(safe_sheet_name("INFO", used_sheet_names))
        ws_info["A1"] = "CONTROL DE PAGOS (INFO GLOBAL)"
        ws_info["A1"].font = Font(bold=True, size=14)

        ws_info["A3"] = "Rango de fechas (cabecera PDF):"
        ws_info["B3"] = info["RANGO_FECHAS"]

        ws_info["A4"] = "Periodo encontrado:"
        ws_info["B4"] = info["PERIODO"]

        ws_info["A5"] = "Canal encontrado:"
        ws_info["B5"] = info["CANAL"]

        ws_info["A7"] = "Páginas procesadas (detalle):"
        ws_info["B7"] = processed_pages

        ws_info["A8"] = "¿Registro partido al final? (pending_top)"
        ws_info["B8"] = "SÍ" if pending_final else "NO"

        ws_info["A9"] = "Errores de parseo (detalle):"
        ws_info["B9"] = len(errors)

        ws_info["A10"] = "Total registros extraídos:"
        ws_info["B10"] = total_records_count

        # Advertencia de IMP_PAGADO: si algún registro no tiene el monto confirmado
        # por el bloque inferior (posible pago parcial o formato inusual del PDF)
        ws_info["A11"] = "Registros con IMP_PAGADO solo desde TOP (sin confirmar en bloque pago):"
        ws_info["B11"] = imp_pagado_from_top_count
        if imp_pagado_from_top_count > 0:
            ws_info["A11"].font = Font(bold=True, color="FF8C00")  # naranja = advertencia
            ws_info["B11"].font = Font(bold=True, color="FF8C00")
            for i, ex in enumerate(imp_pagado_from_top_examples, start=12):
                ws_info[f"A{i}"] = f"  ↳ {ex}"
                ws_info[f"A{i}"].font = Font(color="FF8C00", italic=True)
            next_row = 12 + len(imp_pagado_from_top_examples)
        else:
            next_row = 12

        ws_info[f"A{next_row+1}"] = "Nota:"
        ws_info[f"A{next_row+2}"] = "Elimina cabeceras/pies repetitivos por página (recorte Y). Auditoría completa en hojas RAW/ERRORES/AUD_*."
        ws_info[f"A{next_row+1}"].font = Font(bold=True)

        autosize(ws_info, max_col=4)

        # ---- RESUMEN ----
        ws_sum = wb.create_sheet(safe_sheet_name("RESUMEN", used_sheet_names))
        ws_sum["A1"] = "RESUMEN POR ESCUELA"
        ws_sum["A1"].font = Font(bold=True, size=14)

        headers_sum = ["ORDEN_PDF","FACULTAD","ESCUELA","TOTAL_ESCUELA_PDF","PAGINA_TOTAL","TOTAL_CALCULADO_HOJA","DIFERENCIA"]
        ws_sum.append(headers_sum)
        for c in range(1, len(headers_sum)+1):
            ws_sum.cell(row=2, column=c).font = Font(bold=True)

        # ---- HOJAS POR ESCUELA ----
        COL_SPECS = [
            {"key":"PERIODO",        "label":"Periodo",           "type":"text"},
            {"key":"CONCEPTO",       "label":"Concepto",          "type":"text"},
            {"key":"COD_USUARIO",    "label":"Cod. Usuario",      "type":"text"},

            {"key":"NOMBRE_USUARIO", "label":"Nombre del usuario","type":"text"},
            {"key":"DOC_DEUDA",      "label":"Doc. Deuda",        "type":"text"},
            {"key":"IMP_DEUDA",      "label":"Imp. Deuda",        "type":"money"},
            {"key":"MONEDA",         "label":"Moneda",            "type":"text"},

            {"key":"IMPORTE_PAGADO", "label":"Importe pagado",    "type":"money"},
            {"key":"ESTADO",         "label":"Estado",            "type":"text"},

            {"key":"CANAL_DE_PAGO",  "label":"Canal de pago",     "type":"text"},
            {"key":"FECHA_DE_PAGO",  "label":"Fecha de pago",     "type":"text"},
            {"key":"OBSERVACION",    "label":"Observación",       "type":"text"},
            {"key":"DOC_PAGO",       "label":"Doc. pago",         "type":"text"},
            {"key":"N_RECIBO",       "label":"N° recibo",         "type":"text"},

            {"key":"_PAGINA",        "label":"Página",            "type":"text"},
            {"key":"_RAW_TOP",       "label":"RAW_TOP",           "type":"text", "hidden": True},
            {"key":"_RAW_BOTTOM",    "label":"RAW_BOTTOM",        "type":"text", "hidden": True},
        ]

        desired_cols   = [c["key"] for c in COL_SPECS]
        header_labels  = [c["label"] for c in COL_SPECS]
        money_cols     = [i+1 for i,c in enumerate(COL_SPECS) if c.get("type") == "money"]
        hidden_cols    = [i+1 for i,c in enumerate(COL_SPECS) if c.get("hidden")]

        COL_WIDTH_OVERRIDES = {
            "PERIODO": 8,
            "CONCEPTO": 14,
            "COD_USUARIO": 12,
            "NOMBRE_USUARIO": 32,
            "DOC_DEUDA": 14,
            "IMP_DEUDA": 12,
            "MONEDA": 8,
            "IMPORTE_PAGADO": 14,
            "ESTADO": 10,
            "CANAL_DE_PAGO": 24,
            "FECHA_DE_PAGO": 19,
            "OBSERVACION": 45,
            "DOC_PAGO": 12,
            "N_RECIBO": 12,
            "_PAGINA": 8,
        }

        col_importe_pagado = next(i for i,c in enumerate(COL_SPECS, start=1) if c["key"] == "IMPORTE_PAGADO")
        col_importe_pagado_letter = get_column_letter(col_importe_pagado)

        row_idx = 3

        # Referencias a la celda de verificación MAT/PENS por hoja de escuela
        # - key exacto: (facultad, escuela) del DETALLE
        # - key estable: código de escuela (4 dígitos) para matchear en DISTRIBUCIÓN
        matpens_verif_refs = {}
        matpens_verif_refs_by_code = {}

        for order_i, key in enumerate(school_order, start=1):
            fac, esc = key
            recs = grouped.get(key, [])

            base_name = esc if esc else "ESCUELA"
            sheet_name = safe_sheet_name(base_name, used_sheet_names)

            ws = wb.create_sheet(sheet_name)

            # título
            ws["A1"] = "FACULTAD:"
            ws["B1"] = fac
            ws["A2"] = "ESCUELA:"
            ws["B2"] = esc
            ws["A1"].font = ws["A2"].font = Font(bold=True)

            # Estilo cabecera de hoja
            for addr in ("A1", "A2"):
                c = ws[addr]
                c.fill = TITLE_FILL
                c.font = TITLE_FONT
                c.alignment = Alignment(horizontal="right", vertical="center")

            for addr in ("B1", "B2"):
                c = ws[addr]
                c.font = TITLE_FONT
                c.alignment = Alignment(horizontal="left", vertical="center")

            ws.row_dimensions[1].height = 18
            ws.row_dimensions[2].height = 18
            ws.sheet_view.showGridLines = False

            # header tabla
            start_row = 4
            ws.append([])               # fila 3 vacía
            ws.append(header_labels)     # fila 4
            ws.row_dimensions[start_row].height = 22
            for c in range(1, len(desired_cols)+1):
                cell = ws.cell(row=start_row, column=c)
                cell.font = HEADER_FONT
                cell.fill = HEADER_FILL
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = BORDER_THIN

            # data
            for rr in recs:
                row = []
                for spec in COL_SPECS:
                    k = spec["key"]
                    v = rr.get(k, "")
                    if spec.get("type") == "money":
                        fv = parse_money_float(v)
                        row.append(fv if fv is not None else v)
                    else:
                        row.append(v)
                ws.append(row)

            n_data = len(recs)
            first_data_row = start_row + 1
            last_data_row = start_row + n_data


            # Habilitar filtros en la tabla (cabecera + data). No incluye totales/verificaciones.
            last_col_letter = get_column_letter(len(desired_cols))
            if n_data > 0:
                ws.auto_filter.ref = f"A{start_row}:{last_col_letter}{last_data_row}"
            else:
                ws.auto_filter.ref = f"A{start_row}:{last_col_letter}{start_row}"
            # Estilo data: bordes + zebra
            if n_data > 0:
                for rr in range(first_data_row, last_data_row + 1):
                    is_zebra = ((rr - first_data_row) % 2 == 1)
                    for cc in range(1, len(desired_cols) + 1):
                        cell = ws.cell(row=rr, column=cc)
                        cell.border = BORDER_THIN
                        if is_zebra:
                            cell.fill = ZEBRA_FILL

            # Totales al final (si hay data)
            total_row = last_data_row + 2 if n_data > 0 else start_row + 2

            ws[f"G{total_row}"] = "TOTAL (FÓRMULA)"
            ws[f"G{total_row}"].font = Font(bold=True)

            if n_data > 0:
                ws[f"{col_importe_pagado_letter}{total_row}"] = f"=SUM({col_importe_pagado_letter}{first_data_row}:{col_importe_pagado_letter}{last_data_row})"
            else:
                ws[f"{col_importe_pagado_letter}{total_row}"] = 0

            # total PDF (si existe)
            totals_list = totals_by_school.get((fac, esc), [])
            pdf_total = totals_list[-1]["MONTO"] if totals_list and totals_list[-1].get("MONTO") is not None else None
            pdf_page  = totals_list[-1]["PAGINA"] if totals_list else ""

            ws[f"G{total_row+1}"] = "TOTAL ESCUELA (PDF)"
            ws[f"G{total_row+1}"].font = Font(bold=True)
            ws[f"{col_importe_pagado_letter}{total_row+1}"] = pdf_total

            ws[f"G{total_row+2}"] = "DIFERENCIA (PDF - FÓRMULA)"
            ws[f"G{total_row+2}"].font = Font(bold=True)
            ws[f"{col_importe_pagado_letter}{total_row+2}"] = f"={col_importe_pagado_letter}{total_row+1}-{col_importe_pagado_letter}{total_row}"

            # Formato moneda para data + filas de totales (incluye fórmulas)
            start_money_row = first_data_row if n_data > 0 else total_row
            end_money_row = total_row + 2
            for rr in range(start_money_row, end_money_row + 1):
                for cc in money_cols:
                    cell = ws.cell(row=rr, column=cc)
                    if cell.value is not None:
                        cell.number_format = MONEY_FMT

            # ============================================================
            # PRUEBAS / VERIFICACIÓN (FÓRMULAS)
            # Ubicación: debajo de los totales, en la parte derecha (columna G + columna IMPORTE_PAGADO)
            # ============================================================
            verif_hdr_row = total_row + 4

            # Encabezado agrupador
            ws[f"G{verif_hdr_row}"] = "PRUEBAS / VERIFICACIÓN"
            ws[f"G{verif_hdr_row}"].font = Font(bold=True)
            ws.merge_cells(f"G{verif_hdr_row}:{col_importe_pagado_letter}{verif_hdr_row}")

            _verif_fill = PatternFill("solid", fgColor="FFF2CC")  # amarillo suave
            for cc in range(7, col_importe_pagado + 1):  # G..H (o G..col_importe_pagado)
                cell = ws.cell(row=verif_hdr_row, column=cc)
                cell.fill = _verif_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = BORDER_THIN
            ws.row_dimensions[verif_hdr_row].height = 18

            # 1) Matrícula + Pensión
            verif_row_mat = verif_hdr_row + 1
            ws[f"G{verif_row_mat}"] = "VERIF MAT/PENS (FÓRMULA)"
            ws[f"G{verif_row_mat}"].font = Font(bold=True)

            ws[f"{col_importe_pagado_letter}{verif_row_mat}"] = (
                f'=SUM(SUMIF(B:B,{{"Matrícula","Pensión"}},'
                f'{col_importe_pagado_letter}:{col_importe_pagado_letter}))'
            )
            ws[f"{col_importe_pagado_letter}{verif_row_mat}"].number_format = MONEY_FMT

            # Guardar referencia para la hoja de DISTRIBUCIÓN (para comparar vs IMPORTE (PDF))
            matpens_verif_refs[(fac, esc)] = (sheet_name, f"{col_importe_pagado_letter}{verif_row_mat}")
            matpens_verif_refs_by_code[school_code_from_esc(esc)] = (sheet_name, f"{col_importe_pagado_letter}{verif_row_mat}")

            # 2) Trámites (total por escuela) - fórmula base (se puede desglosar por OBSERVACIÓN más abajo si se requiere)
            verif_row_tra = verif_hdr_row + 2
            ws[f"G{verif_row_tra}"] = "VERIF TRÁMITES (FÓRMULA)"
            ws[f"G{verif_row_tra}"].font = Font(bold=True)

            ws[f"{col_importe_pagado_letter}{verif_row_tra}"] = (
                f'=SUMIF(B:B,"Trámite",{col_importe_pagado_letter}:{col_importe_pagado_letter})'
            )
            ws[f"{col_importe_pagado_letter}{verif_row_tra}"].number_format = MONEY_FMT


            # ocultar columnas RAW
            for col_idx in hidden_cols:
                ws.column_dimensions[get_column_letter(col_idx)].hidden = True

            # autosize base
            autosize(ws, max_col=len(desired_cols), max_w=80)

            # overrides (anchos mínimos/ideal por columna)
            for idx, k in enumerate(desired_cols, start=1):
                if k in COL_WIDTH_OVERRIDES:
                    letter = get_column_letter(idx)
                    ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width or 0,
                                                             COL_WIDTH_OVERRIDES[k])

            # resumen row
            total_formula_ref = f"='{sheet_name}'!{col_importe_pagado_letter}{total_row}"
            ws_sum.append([
                order_i, fac, esc,
                pdf_total,
                pdf_page,
                total_formula_ref,
                f"=D{row_idx}-F{row_idx}"
            ])
            row_idx += 1

        # total general en resumen
        last_sum_row = row_idx - 1
        ws_sum[f"C{last_sum_row+2}"] = "TOTAL GENERAL (FÓRMULA desde TOTAL_ESCUELA_PDF)"
        ws_sum[f"C{last_sum_row+2}"].font = Font(bold=True)
        ws_sum[f"D{last_sum_row+2}"] = f"=SUM(D3:D{last_sum_row})"

        pdf_total_general = totals_general[-1]["MONTO"] if totals_general and totals_general[-1].get("MONTO") is not None else None
        ws_sum[f"C{last_sum_row+3}"] = "TOTAL GENERAL (PDF) detectado"
        ws_sum[f"C{last_sum_row+3}"].font = Font(bold=True)
        ws_sum[f"D{last_sum_row+3}"] = pdf_total_general

        ws_sum[f"C{last_sum_row+4}"] = "DIFERENCIA (PDF - FÓRMULA)"
        ws_sum[f"C{last_sum_row+4}"].font = Font(bold=True)
        ws_sum[f"D{last_sum_row+4}"] = f"=D{last_sum_row+3}-D{last_sum_row+2}"

        ws_sum.freeze_panes = ws_sum["A3"]
        for c in range(1, len(headers_sum)+1):
            cell = ws_sum.cell(row=2, column=c)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER_THIN
        ws_sum.row_dimensions[2].height = 22
        ws_sum.sheet_view.showGridLines = False

        for rr in range(3, ws_sum.max_row + 1):
            for col in (4, 6, 7):
                cell = ws_sum.cell(row=rr, column=col)
                if cell.value is not None:
                    cell.number_format = MONEY_FMT

        autosize(ws_sum, max_col=10)

        # ---- ERRORES ----
        ws_err = wb.create_sheet(safe_sheet_name("ERRORES", used_sheet_names))
        ws_err["A1"] = "ERRORES DE PARSEO (para auditoría)"
        ws_err["A1"].font = Font(bold=True, size=14)
        ws_err.append(["PAGINA","FACULTAD","ESCUELA","ERROR","RAW_TOP","RAW_BOTTOM"])
        for e in errors:
            ws_err.append([e["PAGINA"], e["FACULTAD"], e["ESCUELA"], e["ERROR"], e["RAW_TOP"], e["RAW_BOTTOM"]])
        autosize(ws_err, max_col=6)

        # ---- DISTRIBUCIÓN (si existe) ----
        if dist_data is not None:
            if dist_data["MAT"]["faculties"]:
                write_sheet_mat_pens(wb, used_sheet_names, dist_data["MAT"], matpens_verif_refs_by_code=matpens_verif_refs_by_code, matpens_verif_refs=matpens_verif_refs)
            if dist_data["TRA"]["groups"]:
                write_sheet_tramites(wb, used_sheet_names, dist_data["TRA"], item_detail_sums=item_detail_sums, group_detail_sums=group_detail_sums)
            # ---- AUDITORÍA AUTOFILL OBSERVACIÓN (opcional) ----
            if obs_autofill_report is not None and obs_autofill_report.get("audit_rows"):
                ws_auto = wb.create_sheet(safe_sheet_name("AUD_OBS_AUTOFILL", used_sheet_names))
                ws_auto["A1"] = "AUDITORÍA - AUTOCOMPLETADO DE OBSERVACIÓN (TRÁMITES)"
                ws_auto["A1"].font = Font(bold=True, size=14)
                ws_auto.append([])
                headers = ["STATUS","OBSERVACIÓN (PDF)","OBSERVACIÓN AUTOCOMPLETADA","BEST_SCORE","SECOND_SCORE","TOKENS","COUNT_REGISTROS","SUMA_DETALLE"]
                ws_auto.append(headers)
                for c in range(1, len(headers)+1):
                    cell = ws_auto.cell(row=3, column=c)
                    cell.font = HEADER_FONT
                    cell.fill = HEADER_FILL
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    cell.border = BORDER_THIN
                rr = 4
                # ordenar: primero AMBIGUOUS/NO_MATCH, luego OK
                order_key = {"AMBIGUOUS":0, "NO_MATCH":1, "TOO_SHORT":2, "NO_NEED":3, "OK":4}
                rows_sorted = sorted(
                    obs_autofill_report["audit_rows"],
                    key=lambda r: (order_key.get(r.get("STATUS",""), 9), -(r.get("SUMA_DETALLE") or 0.0)),
                )
                for row in rows_sorted:
                    ws_auto.cell(row=rr, column=1, value=row.get("STATUS"))
                    ws_auto.cell(row=rr, column=2, value=row.get("OBS_PDF")).alignment = Alignment(wrap_text=True, vertical="top")
                    ws_auto.cell(row=rr, column=3, value=row.get("CHOSEN") or "").alignment = Alignment(wrap_text=True, vertical="top")
                    ws_auto.cell(row=rr, column=4, value=row.get("BEST_SCORE"))
                    ws_auto.cell(row=rr, column=5, value=row.get("SECOND_SCORE"))
                    ws_auto.cell(row=rr, column=6, value=row.get("TOKENS"))
                    ws_auto.cell(row=rr, column=7, value=row.get("COUNT"))
                    ws_auto.cell(row=rr, column=8, value=row.get("SUMA_DETALLE"))
                    ws_auto.cell(row=rr, column=8).number_format = MONEY_FMT
                    for c in range(1, len(headers)+1):
                        ws_auto.cell(row=rr, column=c).border = BORDER_THIN
                    rr += 1
                ws_auto.column_dimensions["A"].width = 14
                ws_auto.column_dimensions["B"].width = 80
                ws_auto.column_dimensions["C"].width = 90
                ws_auto.column_dimensions["D"].width = 11
                ws_auto.column_dimensions["E"].width = 11
                ws_auto.column_dimensions["F"].width = 8
                ws_auto.column_dimensions["G"].width = 14
                ws_auto.column_dimensions["H"].width = 16
                ws_auto.freeze_panes = ws_auto["A4"]

            # ---- AUDITORÍA MATCH TRÁMITES (opcional) ----
            # Lista observaciones de detalle que no pudieron asignarse a ningún item (score < umbral)
            if dist_data.get("TRA", {}).get("groups"):
                dist_clean = []
                for g_idx, g in enumerate(dist_data["TRA"]["groups"]):
                    for i_idx, it in enumerate(g["items"]):
                        dist_clean.append(clean_tramite_text(it.get("concepto") or ""))

                umbral = 0.86
                not_matched = []
                for obs, tot in detail_tramites_obs_global.items():
                    if not tot:
                        continue
                    best_sc = 0.0
                    for conc_clean in dist_clean:
                        sc = score_match(obs, conc_clean)
                        if sc > best_sc:
                            best_sc = sc
                    if best_sc < umbral:
                        not_matched.append((obs, float(tot), best_sc))

                if not_matched:
                    ws_aud = wb.create_sheet(safe_sheet_name("AUD_TRAMITES_MATCH", used_sheet_names))
                    ws_aud["A1"] = "AUDITORÍA - TRÁMITES NO MATCHEADOS (DETALLE vs DISTRIBUCIÓN)"
                    ws_aud["A1"].font = Font(bold=True, size=14)
                    ws_aud.append([])
                    ws_aud.append(["OBSERVACIÓN (DETALLE)", "SUMA DETALLE", "BEST_SCORE"])
                    for c in range(1, 4):
                        cell = ws_aud.cell(row=3, column=c)
                        cell.font = HEADER_FONT
                        cell.fill = HEADER_FILL
                        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                        cell.border = BORDER_THIN
                    rr = 4
                    for obs, tot, sc in sorted(not_matched, key=lambda x: x[1], reverse=True):
                        ws_aud.cell(row=rr, column=1, value=obs).alignment = Alignment(wrap_text=True, vertical="top")
                        ws_aud.cell(row=rr, column=2, value=tot).number_format = MONEY_FMT
                        ws_aud.cell(row=rr, column=3, value=sc)
                        for c in range(1, 4):
                            ws_aud.cell(row=rr, column=c).border = BORDER_THIN
                        rr += 1
                    ws_aud.column_dimensions["A"].width = 90
                    ws_aud.column_dimensions["B"].width = 18
                    ws_aud.column_dimensions["C"].width = 12
                    ws_aud.freeze_panes = ws_aud["A4"]

        base_out = _Path(out_xlsx)
        base_out.parent.mkdir(parents=True, exist_ok=True)

        # Guardado robusto:
        # 1) No sobreescribe si el archivo ya existe -> usa _1, _2, ...
        # 2) Si hay PermissionError (archivo en uso / permisos), intenta con el siguiente nombre.
        saved_out = None
        for cand in _candidate_paths(base_out):
            if cand.exists():
                continue
            try:
                wb.save(str(cand))
                saved_out = str(cand)
                break
            except PermissionError:
                if on_status:
                    on_status(f"Salida ocupada o sin permisos: {cand.name}. Probando otro nombre…")
                continue

        if saved_out is None:
            raise PermissionError(
                f"No se pudo guardar el Excel en '{base_out.parent}'. "
                "Cierra el archivo si está abierto o elige otra carpeta."
            )

        elapsed = time.time() - t0
        if on_status:
            on_status(f"Listo. Excel generado en {elapsed:.2f}s")

        return saved_out

    finally:
        doc.close()