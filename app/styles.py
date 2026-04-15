# styles.py (app/styles.py)
# Tema oscuro minimalista (iOS-like) con hover y estados suaves.
# Enfoque de experiencia de usuario (User Experience):
# - Layout estable (sin saltos)
# - Jerarquía clara: info + acción principal + resultado
# - Tipografía más grande y limpia

IOS_DARK = r"""
/* =========================
   Base
   ========================= */
QWidget {
    color: #F5F5F7;
    font-family: "Segoe UI Variable", "Segoe UI", Inter, Arial;
    font-size: 14px;
    background: transparent;
}

QMainWindow {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 #0B0B10,
        stop:1 #07070B);
}

QWidget#Root { background: transparent; }

QLabel#Title {
    font-size: 28px;
    font-weight: 850;
    letter-spacing: 0.2px;
    background: transparent;
}

QLabel#Subtitle {
    color: rgba(245, 245, 247, 0.70);
    background: transparent;
}

QLabel#SectionTitle {
    margin-top: 6px;
    font-size: 14px;
    font-weight: 800;
    font-weight: 950;
    color: rgba(245, 245, 247, 0.92);
    background: transparent;
}

QDialog#ChoiceDialog {
    background: #0B0B10;
}

QLabel#DialogTitle {
    font-size: 18px;
    font-weight: 950;
    color: rgba(245, 245, 247, 0.92);
    background: transparent;
}

QLabel#DialogSubtitle {
    font-size: 13px;
    color: rgba(245, 245, 247, 0.68);
    background: transparent;
}

QLabel#SectionHint {
    color: rgba(245, 245, 247, 0.68);
    font-size: 12px;
    background: transparent;
}


/* Estado inferior (más legible) */
QLabel#StatusText {
    color: rgba(245, 245, 247, 0.78);
    font-size: 13px;
    background: transparent;
}

/* =========================
   Card
   ========================= */
QFrame#Card {
    background: rgba(255, 255, 255, 0.03);
    border: 1px solid rgba(255, 255, 255, 0.08);
    border-radius: 18px;
}

/* =========================
   DropZone
   ========================= */
QFrame#DropZone {
    background: transparent;
    border: 2px dashed rgba(245, 245, 247, 0.14);
    border-radius: 18px;
    margin-bottom: 10px;
}

QFrame#DropZone:hover {
    background: rgba(255, 255, 255, 0.02);
    border: 2px dashed rgba(10, 132, 255, 0.55);
}

QFrame#DropZone[dragActive="true"] {
    background: rgba(10, 132, 255, 0.07);
    border: 2px solid rgba(10, 132, 255, 0.90);
}

QLabel#DropHint {
    color: rgba(245, 245, 247, 0.62);
    font-size: 13px;
    background: transparent;
}

/* Botón grande dentro del DropZone */
QPushButton#DropPickButton {
    min-height: 62px;
    border-radius: 16px;
    padding: 12px 22px;

    font-weight: 900;
    font-size: 20px;

    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255,255,255,0.12),
        stop:1 rgba(255,255,255,0.07));
    border: 1px solid rgba(255, 255, 255, 0.16);
}

QPushButton#DropPickButton:hover {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255,255,255,0.15),
        stop:1 rgba(255,255,255,0.09));
    border: 1px solid rgba(10, 132, 255, 0.55);
}

QPushButton#DropPickButton:pressed {
    background: rgba(255, 255, 255, 0.06);
    border: 1px solid rgba(255, 255, 255, 0.18);
}

/* =========================
   Preview (iLovePDF-like)
   ========================= */
QFrame#PdfPreview {
    background: rgba(255, 255, 255, 0.02);
    border: 1px solid rgba(255, 255, 255, 0.08);
    border-radius: 16px;
}

QFrame#PdfThumbWrap { background: transparent; }

QLabel#PdfThumb {
    border-radius: 14px;
    background: rgba(255,255,255,0.03);
    border: 1px solid rgba(255,255,255,0.08);
}

QLabel#PdfName {
    color: rgba(245,245,247,0.78);
    font-size: 12px;
    background: transparent;
}

/* Botón X overlay */
QPushButton#PdfClearButton {
    border-radius: 14px;
    font-size: 18px;
    font-weight: 900;
    padding: 0px;
    background: rgba(255, 69, 58, 0.92);
    color: #FFFFFF;
    border: 1px solid rgba(255, 255, 255, 0.18);
}

QPushButton#PdfClearButton:hover { background: rgba(255, 69, 58, 1.0); }
QPushButton#PdfClearButton:pressed { background: rgba(220, 55, 48, 1.0); }

/* =========================
   Panel Detalles (PDF / Salida)
   ========================= */
QFrame#InfoPanel {
    background: rgba(255, 255, 255, 0.02);
    border: 1px solid rgba(255, 255, 255, 0.08);
    border-radius: 14px;
}

QLabel#InfoLine {
    font-size: 14px;
    font-weight: 800;
    color: rgba(245, 245, 247, 0.88);
    background: transparent;
}

/* =========================
   Segmented mode buttons
   ========================= */
QPushButton#ModeButton {
    border-radius: 12px;
    padding: 10px 16px;
    font-weight: 800;
    background: rgba(255, 255, 255, 0.04);
    border: 1px solid rgba(255, 255, 255, 0.10);
}

QPushButton#ModeButton:hover {
    background: rgba(255, 255, 255, 0.06);
    border: 1px solid rgba(255, 255, 255, 0.16);
}

QPushButton#ModeButton:checked {
    background: rgba(10, 132, 255, 0.22);
    border: 1px solid rgba(10, 132, 255, 0.55);
}

/* Panel de opciones (General) */
QFrame#GeneralPanel {
    background: rgba(255, 255, 255, 0.02);
    border: 1px solid rgba(255, 255, 255, 0.07);
    border-radius: 14px;
}

/* Botones de opciones internas */
QPushButton#OptionButton {
    border-radius: 12px;
    padding: 10px 16px;
    font-weight: 800;
    background: rgba(255, 255, 255, 0.04);
    border: 1px solid rgba(255, 255, 255, 0.10);
}

QPushButton#OptionButton:hover {
    background: rgba(255, 255, 255, 0.06);
    border: 1px solid rgba(255, 255, 255, 0.16);
}

QPushButton#OptionButton:checked {
    background: rgba(10, 132, 255, 0.22);
    border: 1px solid rgba(10, 132, 255, 0.55);
}

/* =========================
   Botón principal (Convertir a Excel)
   ========================= */
QPushButton#PrimaryButton {
    border-radius: 14px;
    padding: 12px 18px;
    font-weight: 950;
    font-size: 18px;

    background: rgba(20, 20, 26, 0.92);
    border: 1px solid rgba(255, 255, 255, 0.12);
    color: #F5F5F7;
}

QPushButton#PrimaryButton:hover {
    background: rgba(255, 214, 10, 0.95);
    border: 1px solid rgba(255, 214, 10, 0.95);
    color: #0B0B10;
}

QPushButton#PrimaryButton:pressed {
    background: rgba(230, 192, 0, 0.98);
    border: 1px solid rgba(230, 192, 0, 0.98);
    color: #0B0B10;
}

QPushButton#PrimaryButton:disabled {
    background: rgba(255, 255, 255, 0.05);
    border: 1px solid rgba(255, 255, 255, 0.08);
    color: rgba(245, 245, 247, 0.35);
}

/* =========================
   Resultado (OPERACIÓN EXITOSA + Abrir carpeta)
   ========================= */
QFrame#ResultSection {
    border-radius: 14px;
    border: 1px solid transparent;
    background: transparent;
}

QFrame#ResultSection[variant="none"] {
    background: transparent;
    border: 1px solid transparent;
}

QFrame#ResultSection[variant="success"] {
    background: rgba(255, 214, 10, 0.95);
    border: 1px solid rgba(255, 214, 10, 0.95);
}

QFrame#ResultSection[variant="error"] {
    background: rgba(255, 69, 58, 0.90);
    border: 1px solid rgba(255, 69, 58, 0.90);
}

QLabel#ResultText {
    font-size: 18px;
    font-weight: 950;
    background: transparent;
}

QLabel#ResultText[variant="none"] { color: transparent; }
QLabel#ResultText[variant="success"] { color: #0B0B10; }
QLabel#ResultText[variant="error"] { color: #F5F5F7; }

QPushButton#ResultActionButton {
    border-radius: 12px;
    padding: 10px 14px;
    font-weight: 950;
    font-size: 14px;
    background: rgba(20, 20, 26, 0.92);
    border: 1px solid rgba(0, 0, 0, 0.35);
    color: #F5F5F7;
}

QPushButton#ResultActionButton:hover {
    background: rgba(0, 0, 0, 0.78);
}

QPushButton#ResultActionButton:disabled {
    background: rgba(255, 255, 255, 0.08);
    border: 1px solid rgba(255, 255, 255, 0.12);
    color: rgba(245, 245, 247, 0.35);
}

/* =========================
   Progress
   ========================= */
QProgressBar {
    height: 12px;
    border-radius: 8px;
    border: 1px solid rgba(255, 255, 255, 0.08);
    background: rgba(255, 255, 255, 0.02);
    text-align: center;
}

QProgressBar::chunk {
    background: rgba(10, 132, 255, 0.85);
    border-radius: 8px;
}

QPushButton:focus { outline: none; }
"""
