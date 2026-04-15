# main.py
import sys
from pathlib import Path

from PySide6.QtCore import Qt, QThread, Signal, QObject, QUrl, QSize, QRectF
from PySide6.QtGui import (
    QDesktopServices,
    QPixmap,
    QImage,
    QPainter,
    QPainterPath,
    QIcon,
)
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QPushButton, QFileDialog, QFrame, QProgressBar, QMessageBox,
    QCheckBox, QDialog, QButtonGroup, QStackedLayout, QSizePolicy
)

from app.styles import IOS_DARK
from core.converter import convert_pdf_to_excel, propose_out_xlsx

def resource_path(relative: str) -> str:
    """
    Devuelve la ruta correcta tanto en modo dev como cuando está empaquetado en .exe.
    Asume que 'assets/' está en la raíz del proyecto.
    """
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    return str(base / relative)


# ----------------------------
# Helpers de UI (thumbnail + rounded)
# ----------------------------
def _cover_pixmap(src: QPixmap, target: QSize) -> QPixmap:
    """Escala tipo 'cover': llena el target recortando el exceso."""
    if src.isNull():
        return src
    scaled = src.scaled(target, Qt.KeepAspectRatioByExpanding, Qt.SmoothTransformation)
    x = max(0, (scaled.width() - target.width()) // 2)
    y = max(0, (scaled.height() - target.height()) // 2)
    return scaled.copy(x, y, target.width(), target.height())


def _rounded_pixmap(src: QPixmap, radius: int = 14) -> QPixmap:
    if src.isNull():
        return src
    out = QPixmap(src.size())
    out.fill(Qt.transparent)

    p = QPainter(out)
    p.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform, True)

    path = QPainterPath()
    rect = QRectF(0, 0, src.width(), src.height())
    path.addRoundedRect(rect, radius, radius)
    p.setClipPath(path)

    p.drawPixmap(0, 0, src)
    p.end()
    return out


def render_pdf_thumbnail(pdf_path: str, target_size: QSize) -> QPixmap | None:
    """
    Renderiza la primera página del PDF a un thumbnail (requiere PyMuPDF/fitz).
    Si algo falla, retorna None (para fallback).
    """
    try:
        import fitz  # PyMuPDF

        doc = fitz.open(pdf_path)
        if doc.page_count <= 0:
            doc.close()
            return None

        page = doc.load_page(0)
        zoom = 2.0
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        doc.close()

        img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
        pm = QPixmap.fromImage(img)

        pm = _cover_pixmap(pm, target_size)
        pm = _rounded_pixmap(pm, radius=14)
        return pm
    except Exception:
        return None


def _repolish(w: QWidget) -> None:
    """Fuerza refresco de QSS cuando cambian propiedades dinámicas."""
    w.style().unpolish(w)
    w.style().polish(w)
    w.update()


def _shorten_path(path: str | None, max_len: int = 64) -> str:
    if not path:
        return "—"
    s = str(path)
    if len(s) <= max_len:
        return s
    head = max(10, (max_len // 2) - 2)
    tail = max(10, max_len - head - 3)
    return f"{s[:head]}...{s[-tail:]}"


# ----------------------------
# Worker de conversión
# ----------------------------
class Worker(QObject):
    status = Signal(str)
    progress = Signal(int, int)
    finished = Signal(str)
    failed = Signal(str)

    def __init__(self, pdf_path: str, stop_at_distribution: bool):
        super().__init__()
        self.pdf_path = pdf_path
        self.stop_at_distribution = stop_at_distribution

    def run(self):
        try:
            out = convert_pdf_to_excel(
                self.pdf_path,
                out_xlsx=None,
                stop_at_distribution=self.stop_at_distribution,
                on_status=lambda s: self.status.emit(s),
                on_progress=lambda cur, total: self.progress.emit(cur, total),
            )
            self.finished.emit(out)
        except Exception as e:
            self.failed.emit(str(e))


# ----------------------------
# Vista previa tipo iLovePDF
# ----------------------------
class PdfPreview(QFrame):
    cleared = Signal()

    def __init__(self):
        super().__init__()
        self.setObjectName("PdfPreview")
        self.setMouseTracking(True)
        self.setAcceptDrops(False)

        v = QVBoxLayout(self)
        v.setContentsMargins(10, 10, 10, 10)
        v.setSpacing(8)
        v.setAlignment(Qt.AlignCenter)

        self.thumb_wrap = QFrame()
        self.thumb_wrap.setObjectName("PdfThumbWrap")
        self.thumb_wrap.setMouseTracking(True)

        self.thumb = QLabel()
        self.thumb.setObjectName("PdfThumb")
        self.thumb.setAlignment(Qt.AlignCenter)
        self.thumb.setFixedSize(170, 220)
        self.thumb.setMouseTracking(True)

        self.btn_clear = QPushButton("×")
        self.btn_clear.setObjectName("PdfClearButton")
        self.btn_clear.setCursor(Qt.PointingHandCursor)
        self.btn_clear.setFixedSize(28, 28)
        self.btn_clear.clicked.connect(self.cleared.emit)
        self.btn_clear.setVisible(False)

        wrap = QVBoxLayout(self.thumb_wrap)
        wrap.setContentsMargins(0, 0, 0, 0)
        wrap.setSpacing(0)
        wrap.setAlignment(Qt.AlignCenter)
        wrap.addWidget(self.thumb, alignment=Qt.AlignCenter)

        self.btn_clear.setParent(self.thumb_wrap)

        self.name = QLabel("")
        self.name.setObjectName("PdfName")
        self.name.setAlignment(Qt.AlignCenter)

        v.addWidget(self.thumb_wrap, alignment=Qt.AlignCenter)
        v.addWidget(self.name, alignment=Qt.AlignCenter)

        self._placeholder()

    def _placeholder(self):
        pm = QPixmap(self.thumb.size())
        pm.fill(Qt.transparent)
        self.thumb.setPixmap(pm)
        self.name.setText("")

    def set_pdf(self, pdf_path: str):
        self.name.setText(Path(pdf_path).name)

        target = self.thumb.size()
        pm = render_pdf_thumbnail(pdf_path, target)

        if pm is None or pm.isNull():
            fallback = QPixmap(target)
            fallback.fill(Qt.transparent)
            self.thumb.setPixmap(fallback)
            self.thumb.setText("PDF")
        else:
            self.thumb.setPixmap(pm)

        self._place_clear_button()

    def _place_clear_button(self):
        x = self.thumb.x() + self.thumb.width() - self.btn_clear.width() - 6
        y = self.thumb.y() + 6
        self.btn_clear.move(x, y)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._place_clear_button()

    def enterEvent(self, event):
        self.btn_clear.setVisible(True)
        super().enterEvent(event)

    def leaveEvent(self, event):
        self.btn_clear.setVisible(False)
        super().leaveEvent(event)


# ----------------------------
# DropZone con estados (empty / preview)
# ----------------------------
class DropZone(QFrame):
    file_dropped = Signal(str)
    pick_clicked = Signal()
    cleared = Signal()

    def __init__(self):
        super().__init__()
        self.setObjectName("DropZone")
        self.setProperty("dragActive", False)
        self.setAcceptDrops(True)
        self.setFixedHeight(210)
        self.setMouseTracking(True)

        self.stack = QStackedLayout(self)
        self.stack.setContentsMargins(18, 18, 18, 18)

        # ---------- Página vacía ----------
        empty = QWidget()
        ev = QVBoxLayout(empty)
        ev.setContentsMargins(0, 0, 0, 0)
        ev.setSpacing(10)
        ev.setAlignment(Qt.AlignCenter)

        self.btn_pick_in = QPushButton("Seleccionar PDF")
        self.btn_pick_in.setObjectName("DropPickButton")
        self.btn_pick_in.setCursor(Qt.PointingHandCursor)
        self.btn_pick_in.clicked.connect(self.pick_clicked.emit)
        self.btn_pick_in.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)

        self.hint = QLabel("o arrastra y suelta el PDF aquí")
        self.hint.setObjectName("DropHint")
        self.hint.setAlignment(Qt.AlignCenter)

        ev.addWidget(self.btn_pick_in, alignment=Qt.AlignCenter)
        ev.addWidget(self.hint, alignment=Qt.AlignCenter)

        # ---------- Página preview ----------
        prev = QWidget()
        pv = QVBoxLayout(prev)
        pv.setContentsMargins(0, 0, 0, 0)
        pv.setSpacing(8)
        pv.setAlignment(Qt.AlignCenter)

        self.preview = PdfPreview()
        self.preview.cleared.connect(self.cleared.emit)

        pv.addWidget(self.preview, alignment=Qt.AlignCenter)

        self.stack.addWidget(empty)
        self.stack.addWidget(prev)
        self.stack.setCurrentIndex(0)

    def set_selected(self, path: str | None):
        if not path:
            self.stack.setCurrentIndex(0)
            return
        self.preview.set_pdf(path)
        self.stack.setCurrentIndex(1)

    def _set_drag_active(self, active: bool) -> None:
        self.setProperty("dragActive", bool(active))
        _repolish(self)

    def dragEnterEvent(self, event):
        if not self.isEnabled():
            event.ignore()
            return

        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            if urls and urls[0].toLocalFile().lower().endswith(".pdf"):
                self._set_drag_active(True)
                event.acceptProposedAction()
                return

        self._set_drag_active(False)
        event.ignore()

    def dragLeaveEvent(self, event):
        self._set_drag_active(False)
        event.accept()

    def dropEvent(self, event):
        self._set_drag_active(False)
        urls = event.mimeData().urls()
        if not urls:
            return

        path = urls[0].toLocalFile()
        if path.lower().endswith(".pdf"):
            self.file_dropped.emit(path)

        event.acceptProposedAction()


# ----------------------------
# Main Window
# ----------------------------
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()

        self.setWindowTitle("Conversor")
        self.setFixedSize(660, 720)

        self.pdf_path: str | None = None
        self.out_path: str | None = None
        self.busy = False
        self.general_choice: str | None = None  # "TABLES" o "PRO"

        root = QWidget()
        root.setObjectName("Root")
        self.setCentralWidget(root)

        v = QVBoxLayout(root)
        v.setContentsMargins(22, 22, 22, 22)
        v.setSpacing(12)

        title = QLabel("Convierte tus pdf's contables a excel!")
        title.setObjectName("Title")

        subtitle = QLabel("Dev by Jose Alvarez")
        subtitle.setObjectName("Subtitle")

        v.addWidget(title)
        v.addWidget(subtitle)

        card = QFrame()
        card.setObjectName("Card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(16, 16, 16, 16)
        cv.setSpacing(10)

        # DropZone (con preview y X)
        self.drop = DropZone()
        self.drop.file_dropped.connect(self.set_pdf)
        self.drop.pick_clicked.connect(self.pick_pdf)
        self.drop.cleared.connect(self.clear_pdf)

        # Detalles (PDF y salida)
        self.info_panel = QFrame()
        self.info_panel.setObjectName("InfoPanel")
        iv = QVBoxLayout(self.info_panel)
        iv.setContentsMargins(12, 10, 12, 10)
        iv.setSpacing(6)

        self.lbl_file = QLabel("PDF: —")
        self.lbl_file.setObjectName("InfoLine")
        self.lbl_file.setTextInteractionFlags(Qt.TextSelectableByMouse)

        self.lbl_out = QLabel("Salida: —")
        self.lbl_out.setObjectName("InfoLine")
        self.lbl_out.setTextInteractionFlags(Qt.TextSelectableByMouse)

        iv.addWidget(self.lbl_file)
        iv.addWidget(self.lbl_out)

        # Sección: estilo
        self.lbl_style = QLabel("Selecciona estilo del Excel")
        self.lbl_style.setObjectName("SectionTitle")
        self.lbl_style_hint = QLabel("Seleccionado: —")
        self.lbl_style_hint.setObjectName("SectionHint")
        self.lbl_style_hint.setWordWrap(True)

        mode_row = QHBoxLayout()
        mode_row.setSpacing(10)

        self.btn_mode_template = QPushButton("Plantilla de pagos")
        self.btn_mode_template.setObjectName("ModeButton")
        self.btn_mode_template.setCheckable(True)
        self.btn_mode_template.setCursor(Qt.PointingHandCursor)

        self.btn_mode_general = QPushButton("PDFs en general")
        self.btn_mode_general.setObjectName("ModeButton")
        self.btn_mode_general.setCheckable(True)
        self.btn_mode_general.setCursor(Qt.PointingHandCursor)

        self.mode_group = QButtonGroup(self)
        self.mode_group.setExclusive(True)
        self.mode_group.addButton(self.btn_mode_template, 1)
        self.mode_group.addButton(self.btn_mode_general, 2)
        self.mode_group.buttonClicked.connect(self.on_mode_changed)

        mode_row.addWidget(self.btn_mode_template)
        mode_row.addWidget(self.btn_mode_general)

        # Panel desplegable de General
        #self.general_panel = QFrame()
        #self.general_panel.setObjectName("GeneralPanel")
        #gp = QVBoxLayout(self.general_panel)
        #gp.setContentsMargins(12, 10, 12, 10)
        #gp.setSpacing(10)

        # Botón principal (siempre visible; disabled si falta algo)
        self.btn_convert = QPushButton("Convertir a Excel")
        self.btn_convert.setObjectName("PrimaryButton")
        self.btn_convert.setCursor(Qt.PointingHandCursor)
        self.btn_convert.setFixedHeight(58)
        self.btn_convert.setEnabled(False)
        self.btn_convert.clicked.connect(self.convert)

        # Resultado (altura fija para NO mover nada)
        self.result_frame = QFrame()
        self.result_frame.setObjectName("ResultSection")
        self.result_frame.setProperty("variant", "none")
        self.result_frame.setFixedHeight(58)

        rr = QHBoxLayout(self.result_frame)
        rr.setContentsMargins(14, 0, 14, 0)
        rr.setSpacing(12)

        self.result_text = QLabel("")
        self.result_text.setObjectName("ResultText")
        self.result_text.setProperty("variant", "none")
        self.result_text.setAlignment(Qt.AlignVCenter | Qt.AlignLeft)

        self.btn_result_open = QPushButton("Abrir carpeta")

        # NUEVO: abrir archivo
        self.btn_result_open_file = QPushButton("Abrir archivo")
        self.btn_result_open_file.setObjectName("ResultActionButton")
        self.btn_result_open_file.setCursor(Qt.PointingHandCursor)
        self.btn_result_open_file.setVisible(False)
        self.btn_result_open_file.clicked.connect(self.open_file)

        self.btn_result_open.setObjectName("ResultActionButton")
        self.btn_result_open.setCursor(Qt.PointingHandCursor)
        self.btn_result_open.setVisible(False)
        self.btn_result_open.clicked.connect(self.open_folder)

        rr.addWidget(self.result_text, 1)
        rr.addWidget(self.btn_result_open_file, 0, alignment=Qt.AlignRight | Qt.AlignVCenter)
        rr.addWidget(self.btn_result_open, 0, alignment=Qt.AlignRight | Qt.AlignVCenter)

        # Progreso + estado
        self.progress = QProgressBar()
        self.progress.setVisible(False)
        self.progress.setRange(0, 0)

        self.lbl_status = QLabel("Selecciona un PDF para comenzar.")
        self.lbl_status.setObjectName("StatusText")
        self.lbl_status.setWordWrap(True)

        cv.addWidget(self.drop)
        cv.addSpacing(10)   # <-- aire entre recuadros (8–12 queda bien)
        cv.addWidget(self.info_panel)
        cv.addWidget(self.lbl_style)
        cv.addLayout(mode_row)
        cv.addWidget(self.lbl_style_hint)

        cv.addSpacing(10)  # aire limpio antes del CTA (Convertir)

        cv.addWidget(self.btn_convert)
        cv.addWidget(self.result_frame)
        cv.addWidget(self.progress)
        cv.addWidget(self.lbl_status)

        v.addWidget(card)
        v.addStretch(1)

        self.apply_style()
        self._update_actions()

        self.thread: QThread | None = None
        self.worker: Worker | None = None

    def apply_style(self):
        self.setStyleSheet(IOS_DARK)

    # ----------------------------
    # Estado UI
    # ----------------------------
    def _mode_selected(self) -> str | None:
        if self.btn_mode_template.isChecked():
            return "TEMPLATE"
        if self.btn_mode_general.isChecked():
            return "GENERAL"
        return None

    def _general_detail_selected(self) -> str | None:
        return self.general_choice


    def _style_ready(self) -> bool:
        mode = self._mode_selected()
        if mode is None:
            return False
        if mode == "TEMPLATE":
            return True
        return self._general_detail_selected() is not None

    def _can_convert(self) -> bool:
        return (not self.busy) and bool(self.pdf_path) and self._style_ready()

    def _set_result(self, variant: str, text: str = ""):
        self.result_frame.setProperty("variant", variant)
        self.result_text.setProperty("variant", variant)
        self.result_text.setText(text)

        ok = (variant == "success")
        self.btn_result_open.setVisible(ok)
        self.btn_result_open_file.setVisible(ok)

        enabled = bool(self.out_path) and (not self.busy)
        self.btn_result_open.setEnabled(enabled)
        self.btn_result_open_file.setEnabled(enabled)

        _repolish(self.result_frame)
        _repolish(self.result_text)
        _repolish(self.btn_result_open)
        _repolish(self.btn_result_open_file)


    def _update_actions(self):
        self.btn_convert.setEnabled(self._can_convert())
        enabled = bool(self.out_path) and (not self.busy)
        self.btn_result_open.setEnabled(enabled)
        self.btn_result_open_file.setEnabled(enabled)


    def _update_style_hint(self):
        mode = self._mode_selected()

        if mode == "TEMPLATE":
            text = "Seleccionado: Plantilla de pagos"
        elif mode == "GENERAL":
            if self.general_choice == "TABLES":
                text = "Seleccionado: PDFs en general · Tablas (editable)"
            elif self.general_choice == "PRO":
                text = "Seleccionado: PDFs en general · Alta precisión (no editable)"
            else:
                text = "Seleccionado: PDFs en general"
        else:
            text = "Seleccionado: —"

        self.lbl_style_hint.setText(text)



    def ask_general_choice(self) -> str | None:
        dlg = QDialog(self)
        dlg.setObjectName("ChoiceDialog")
        dlg.setWindowTitle("Elegir estilo")
        dlg.setModal(True)
        dlg.setFixedSize(560, 240)

        lay = QVBoxLayout(dlg)
        lay.setContentsMargins(22, 18, 22, 18)
        lay.setSpacing(12)

        lay.addStretch(1)

        title = QLabel("¿Cómo quieres convertir tu PDF a Excel?")
        title.setObjectName("DialogTitle")
        title.setAlignment(Qt.AlignCenter)

        subtitle = QLabel("Elige un estilo de salida. Puedes cambiarlo cuando quieras.")
        subtitle.setObjectName("DialogSubtitle")
        subtitle.setAlignment(Qt.AlignCenter)
        subtitle.setWordWrap(True)

        lay.addWidget(title)
        lay.addWidget(subtitle)

        lay.addSpacing(10)

        row = QHBoxLayout()
        row.setSpacing(14)

        btn_tables = QPushButton("Tablas (editable)")
        btn_tables.setObjectName("OptionButton")
        btn_tables.setCursor(Qt.PointingHandCursor)
        btn_tables.setFixedHeight(58)
        btn_tables.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

        btn_pro = QPushButton("Alta precisión (no editable)")
        btn_pro.setObjectName("OptionButton")
        btn_pro.setCursor(Qt.PointingHandCursor)
        btn_pro.setFixedHeight(58)
        btn_pro.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

        def pick(choice: str):
            dlg.choice = choice
            dlg.accept()

        btn_tables.clicked.connect(lambda: pick("TABLES"))
        btn_pro.clicked.connect(lambda: pick("PRO"))

        row.addWidget(btn_tables)
        row.addWidget(btn_pro)
        lay.addLayout(row)

        lay.addStretch(1)

        dlg.choice = None
        dlg.exec()
        return dlg.choice

    # ----------------------------
    # Eventos
    # ----------------------------
    def on_mode_changed(self):
        self.out_path = None
        self._set_result("none", "")

        if self.btn_mode_general.isChecked():
            choice = self.ask_general_choice()

            # Si cancelan/cierra, volvemos a Plantilla (para no quedar en un estado raro)
            if choice is None:
                self.mode_group.blockSignals(True)
                self.btn_mode_template.setChecked(True)
                self.mode_group.blockSignals(False)

                self.general_choice = None
                self.lbl_status.setText("Selecciona un PDF para comenzar." if not self.pdf_path else "Selecciona una opción y luego convierte.")
                self._update_actions()
                self._update_style_hint()
                
                return

            self.general_choice = choice
            if choice == "TABLES":
                self.lbl_status.setText("General: Tablas (próximamente).")
            else:
                self.lbl_status.setText("General: Alta fidelidad (próximamente).")

        else:
            # Plantilla
            self.general_choice = None
            self.lbl_status.setText("Selecciona una opción y luego convierte." if self.pdf_path else "Selecciona un PDF para comenzar.")
        
        self._update_style_hint()
        self._update_actions()

    def pick_pdf(self):
        path, _ = QFileDialog.getOpenFileName(self, "Selecciona un PDF", "", "PDF (*.pdf)")
        if path:
            self.set_pdf(path)

    def set_pdf(self, path: str):
        self.pdf_path = path
        self.drop.set_selected(path)

        self.out_path = None
        self._set_result("none", "")

        out_guess = propose_out_xlsx(self.pdf_path, None)

        self.lbl_file.setText(f"PDF: {_shorten_path(path)}")
        self.lbl_file.setToolTip(path)

        self.lbl_out.setText(f"Salida: {_shorten_path(out_guess)}")
        self.lbl_out.setToolTip(out_guess)

        if not self._mode_selected():
            self.lbl_status.setText("Ahora selecciona el estilo del Excel.")
        else:
            self.lbl_status.setText("Completa el estilo para habilitar Convertir.")

        self._update_actions()

    def clear_pdf(self):
        if self.busy:
            return

        self.pdf_path = None
        self.out_path = None

        self.drop.set_selected(None)
        self._set_result("none", "")

        self.lbl_file.setText("PDF: —")
        self.lbl_file.setToolTip("")
        self.lbl_out.setText("Salida: —")
        self.lbl_out.setToolTip("")

        self.lbl_status.setText("Selecciona un PDF para comenzar.")
        self._update_actions()

    def set_busy(self, busy: bool):
        self.busy = bool(busy)
        self.progress.setVisible(busy)

        self.drop.setEnabled(not busy)
        self.btn_mode_template.setEnabled(not busy)
        self.btn_mode_general.setEnabled(not busy)

        self.btn_convert.setText("Convirtiendo…" if busy else "Convertir a Excel")
        self._update_actions()

    # ----------------------------
    # Conversión
    # ----------------------------
    def convert(self):
        if not self.pdf_path:
            return
        if not self._style_ready():
            QMessageBox.information(self, "Falta selección", "Selecciona el estilo del Excel antes de convertir.")
            return

        if self._mode_selected() == "GENERAL":
            QMessageBox.information(self, "Modo General", "Este modo lo implementaremos después (core pendiente).")
            return

        self.set_busy(True)
        self._set_result("none", "")
        self.lbl_status.setText("Iniciando…")

        self.thread = QThread(self)
        # El checkbox se eliminó: queda fijo para no confundir al usuario
        self.worker = Worker(self.pdf_path, True)
        self.worker.moveToThread(self.thread)

        self.thread.started.connect(self.worker.run)
        self.worker.status.connect(self.on_status)
        self.worker.progress.connect(self.on_progress)
        self.worker.finished.connect(self.on_done)
        self.worker.failed.connect(self.on_fail)

        self.worker.finished.connect(self.thread.quit)
        self.worker.failed.connect(self.thread.quit)
        self.thread.finished.connect(self.thread.deleteLater)

        self.thread.start()

    def on_status(self, s: str):
        self.lbl_status.setText(s)

    def on_progress(self, cur: int, total: int):
        self.lbl_status.setText(f"Procesando página {cur}/{total}…")

    def on_done(self, out_path: str):
        self.set_busy(False)
        self.out_path = out_path

        self.lbl_out.setText(f"Salida: {_shorten_path(out_path)}")
        self.lbl_out.setToolTip(out_path)

        self._set_result("success", "OPERACIÓN EXITOSA")
        self.lbl_status.setText("Conversión completada.")
        self._update_actions()

    def on_fail(self, msg: str):
        self.set_busy(False)
        self._set_result("error", "OCURRIÓ UN ERROR")
        self.lbl_status.setText("Revisa el mensaje de error.")
        self._update_actions()
        QMessageBox.critical(self, "Error", msg)

    def open_folder(self):
        if not self.out_path:
            return
        folder = str(Path(self.out_path).parent)
        QDesktopServices.openUrl(QUrl.fromLocalFile(folder))

    def open_file(self):
        if not self.out_path:
            return
        p = Path(self.out_path)
        if not p.exists():
            QMessageBox.warning(self, "Archivo no encontrado", "El Excel ya no existe en la ruta indicada.")
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(p)))

def main():
    app = QApplication(sys.argv)
    icon_path = resource_path("assets/icono.ico")
    app.setWindowIcon(QIcon(icon_path))  # icono general de la app
    w = MainWindow()
    w.setWindowIcon(QIcon(icon_path))    # icono específico de la ventana
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
