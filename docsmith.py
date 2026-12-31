# Right Now DocSmith — built with coding assistance from Google Gemini.
import os
import sys
import json
import shutil
import subprocess
from pathlib import Path
from datetime import datetime

from PyQt6.QtCore import Qt, QFileSystemWatcher, QTimer, QUrl
from PyQt6.QtGui import QPixmap, QDesktopServices, QFont, QColor, QIcon
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QHBoxLayout, QVBoxLayout,
    QListWidget, QListWidgetItem, QPushButton, QLabel, QLineEdit,
    QScrollArea, QGridLayout, QFrame, QDialog, QFormLayout,
    QComboBox, QDialogButtonBox, QMessageBox, QInputDialog, QSplitter,
    QColorDialog
)

# --- Paths (Cross-Platform: Windows & Linux) ---
if sys.platform == "win32":
    BASE_DIR = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local")) / "RightNowDocSmith"
else:
    BASE_DIR = Path.home() / ".local" / "share" / "RightNowDocSmith"

DOCS_DIR = BASE_DIR / "documents"
THUMBS_DIR = BASE_DIR / "thumbnails"
META_FILE = BASE_DIR / "metadata.json"

SUPPORTED_EXTS = {".odt", ".ods", ".odp", ".docx", ".xlsx", ".pptx", ".pdf", ".txt", ".md"}

SUBPROCESS_FLAGS = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0


def ensure_dirs():
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    THUMBS_DIR.mkdir(parents=True, exist_ok=True)
    if not META_FILE.exists():
        META_FILE.write_text("{}", encoding="utf-8")


def load_metadata() -> dict:
    try:
        return json.loads(META_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_metadata(data: dict):
    META_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")


def get_doc_entry(metadata: dict, filename: str) -> dict:
    """Normalizes old list-based tag entries and new dict-based entries."""
    val = metadata.get(filename)
    if isinstance(val, list):
        return {"tags": val, "color": None}
    if isinstance(val, dict):
        return {"tags": val.get("tags", []), "color": val.get("color")}
    return {"tags": [], "color": None}


def set_doc_entry(metadata: dict, filename: str, tags: list[str], color: str | None):
    if tags or color:
        metadata[filename] = {"tags": tags, "color": color}
    else:
        metadata.pop(filename, None)


def find_libreoffice() -> str | None:
    """Finds LibreOffice executable on Windows or Linux."""
    found = shutil.which("libreoffice") or shutil.which("soffice")
    if found:
        return found
    if sys.platform == "win32":
        candidates = [
            Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "LibreOffice" / "program" / "soffice.exe",
            Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "LibreOffice" / "program" / "soffice.exe",
        ]
        for c in candidates:
            if c.exists():
                return str(c)
    return None


def pdf_first_page_to_png(pdf_path: Path, thumb_path: Path) -> bool:
    """Renders page 1 of a PDF to PNG using pdftoppm (if available) or PyMuPDF."""
    if shutil.which("pdftoppm"):
        tmp_prefix = THUMBS_DIR / f"_tmp_{pdf_path.stem}"
        subprocess.run(
            ["pdftoppm", "-png", "-f", "1", "-l", "1", "-scale-to", "240", str(pdf_path), str(tmp_prefix)],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=15,
            creationflags=SUBPROCESS_FLAGS,
        )
        generated = next(THUMBS_DIR.glob(f"_tmp_{pdf_path.stem}*.png"), None)
        if generated:
            generated.replace(thumb_path)
            return True

    # Fallback: PyMuPDF (great for Windows without Poppler)
    try:
        import fitz  # pymupdf
        doc = fitz.open(str(pdf_path))
        if len(doc) > 0:
            page = doc[0]
            pix = page.get_pixmap(dpi=72)
            pix.save(str(thumb_path))
            doc.close()
            return True
        doc.close()
    except Exception:
        pass
    return False


# --- Document Generators ---
def create_document(filename: str, fmt: str, title: str, body: str) -> Path:
    safe_name = filename.strip().replace("/", "_").replace("\\", "_")
    if not safe_name.lower().endswith(fmt):
        safe_name += fmt
    out_path = DOCS_DIR / safe_name

    if fmt in {".txt", ".md"}:
        content = f"# {title}\n\n{body}\n" if fmt == ".md" else f"{title}\n\n{body}\n"
        out_path.write_text(content, encoding="utf-8")

    elif fmt == ".docx":
        from docx import Document
        doc = Document()
        if title:
            doc.add_heading(title, level=1)
        for line in body.splitlines() or [""]:
            doc.add_paragraph(line)
        doc.save(out_path)

    elif fmt == ".odt":
        from odf.opendocument import OpenDocumentText
        from odf.text import H, P
        doc = OpenDocumentText()
        if title:
            doc.text.addElement(H(outlinelevel=1, text=title))
        for line in body.splitlines() or [""]:
            doc.text.addElement(P(text=line))
        doc.save(str(out_path))

    elif fmt == ".pdf":
        from reportlab.lib.pagesizes import letter
        from reportlab.pdfgen import canvas
        c = canvas.Canvas(str(out_path), pagesize=letter)
        width, height = letter
        y = height - 72
        if title:
            c.setFont("Helvetica-Bold", 18)
            c.drawString(72, y, title)
            y -= 32
        c.setFont("Helvetica", 11)
        for line in body.splitlines():
            if y < 72:
                c.showPage()
                y = height - 72
                c.setFont("Helvetica", 11)
            c.drawString(72, y, line)
            y -= 16
        c.save()

    elif fmt == ".xlsx":
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = (title[:31] if title else "Sheet1")
        if title:
            ws.append([title])
        if body:
            for line in body.splitlines():
                ws.append([cell.strip() for cell in line.split(",")])
        wb.save(out_path)

    elif fmt == ".ods":
        from odf.opendocument import OpenDocumentSpreadsheet
        from odf.table import Table, TableRow, TableCell
        from odf.text import P
        doc = OpenDocumentSpreadsheet()
        table = Table(name=(title or "Sheet1"))
        if title:
            tr = TableRow()
            tc = TableCell()
            tc.addElement(P(text=title))
            tr.addElement(tc)
            table.addElement(tr)
        if body:
            for line in body.splitlines():
                tr = TableRow()
                for val in line.split(","):
                    tc = TableCell()
                    tc.addElement(P(text=val.strip()))
                    tr.addElement(tc)
                table.addElement(tr)
        doc.spreadsheet.addElement(table)
        doc.save(str(out_path))

    elif fmt == ".pptx":
        from pptx import Presentation
        prs = Presentation()
        slide_layout = prs.slide_layouts[0]
        slide = prs.slides.add_slide(slide_layout)
        slide.shapes.title.text = title or safe_name
        if body:
            slide.placeholders[1].text = body
        prs.save(out_path)

    elif fmt == ".odp":
        from odf.opendocument import OpenDocumentPresentation
        from odf.draw import Page, Frame, TextBox
        from odf.text import P
        doc = OpenDocumentPresentation()
        page = Page(name="page1")
        frame = Frame(width="20cm", height="10cm", x="3cm", y="3cm")
        tb = TextBox()
        if title:
            tb.addElement(P(text=title))
        if body:
            for line in body.splitlines():
                tb.addElement(P(text=line))
        frame.addElement(tb)
        page.addElement(frame)
        doc.presentation.addElement(page)
        doc.save(str(out_path))

    return out_path


# --- Thumbnail Generator ---
def get_or_create_thumbnail(doc_path: Path) -> QPixmap | None:
    thumb_path = THUMBS_DIR / f"{doc_path.name}.png"
    needs_gen = not thumb_path.exists() or thumb_path.stat().st_mtime < doc_path.stat().st_mtime

    if needs_gen:
        try:
            ext = doc_path.suffix.lower()
            if ext == ".pdf":
                pdf_first_page_to_png(doc_path, thumb_path)
            elif ext in {".odt", ".docx", ".ods", ".xlsx", ".odp", ".pptx"}:
                lo_bin = find_libreoffice()
                if lo_bin:
                    subprocess.run(
                        [lo_bin, "--headless", "--convert-to", "pdf", "--outdir", str(THUMBS_DIR), str(doc_path)],
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                        timeout=25,
                        creationflags=SUBPROCESS_FLAGS,
                    )
                    tmp_pdf = THUMBS_DIR / f"{doc_path.stem}.pdf"
                    if tmp_pdf.exists():
                        pdf_first_page_to_png(tmp_pdf, thumb_path)
                        tmp_pdf.unlink(missing_ok=True)
        except Exception:
            pass

    if thumb_path.exists():
        return QPixmap(str(thumb_path))
    return None


# --- New Document Dialog ---
class NewDocDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("New Document — Right Now DocSmith")
        self.setMinimumWidth(420)
        self.selected_color: str | None = None
        layout = QFormLayout(self)

        self.name_input = QLineEdit()
        self.name_input.setPlaceholderText("e.g., meeting-notes")
        self.fmt_box = QComboBox()
        self.fmt_box.addItems([
            ".odt", ".ods", ".odp",
            ".docx", ".xlsx", ".pptx",
            ".pdf", ".txt", ".md"
        ])
        self.title_input = QLineEdit()
        self.title_input.setPlaceholderText("Document heading (optional)")
        self.body_input = QLineEdit()
        self.body_input.setPlaceholderText("Opening text (or comma-separated cells for spreadsheets)")
        self.tags_input = QLineEdit()
        self.tags_input.setPlaceholderText("Comma-separated tags, e.g., work, ubuntu-touch")

        color_row = QHBoxLayout()
        self.color_btn = QPushButton("Choose Color...")
        self.color_btn.clicked.connect(self._pick_color)
        clear_color_btn = QPushButton("Default")
        clear_color_btn.clicked.connect(self._clear_color)
        color_row.addWidget(self.color_btn)
        color_row.addWidget(clear_color_btn)

        layout.addRow("File name:", self.name_input)
        layout.addRow("Format:", self.fmt_box)
        layout.addRow("Title:", self.title_input)
        layout.addRow("Initial text:", self.body_input)
        layout.addRow("Tags:", self.tags_input)
        layout.addRow("Card color:", color_row)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)

    def _pick_color(self):
        color = QColorDialog.getColor(
            QColor(self.selected_color) if self.selected_color else QColor("#2f3542"),
            self,
            "Pick Card Color",
        )
        if color.isValid():
            self.selected_color = color.name()
            self.color_btn.setText(self.selected_color)
            self.color_btn.setStyleSheet(
                f"background-color: {self.selected_color}; color: {'#000' if color.lightness() > 140 else '#fff'};"
            )

    def _clear_color(self):
        self.selected_color = None
        self.color_btn.setText("Choose Color...")
        self.color_btn.setStyleSheet("")

    def get_values(self):
        tags = [t.strip() for t in self.tags_input.text().split(",") if t.strip()]
        return (
            self.name_input.text().strip(),
            self.fmt_box.currentText(),
            self.title_input.text().strip(),
            self.body_input.text().strip(),
            tags,
            self.selected_color,
        )


# --- Document Card Widget ---
class DocCard(QFrame):
    def __init__(self, doc_path: Path, tags: list[str], card_color: str | None, on_open, on_edit_tags, on_pick_color, parent=None):
        super().__init__(parent)
        self.setFrameShape(QFrame.Shape.StyledPanel)
        self.setFixedSize(210, 285)

        if card_color and QColor(card_color).isValid():
            qc = QColor(card_color)
            text_color = "#111111" if qc.lightness() > 140 else "#f5f5f5"
            sub_color = "#333333" if qc.lightness() > 140 else "#cccccc"
            border_color = qc.darker(125).name()
            self.setStyleSheet(f"""
                DocCard {{
                    background-color: {card_color};
                    border: 2px solid {border_color};
                    border-radius: 10px;
                }}
                DocCard:hover {{
                    border: 2px solid palette(highlight);
                }}
            """)
        else:
            text_color = "palette(text)"
            sub_color = "palette(mid)"
            self.setStyleSheet("""
                DocCard {
                    background-color: palette(base);
                    border: 1px solid palette(mid);
                    border-radius: 10px;
                }
                DocCard:hover {
                    border: 1px solid palette(highlight);
                }
            """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(6)

        thumb_lbl = QLabel()
        thumb_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        thumb_lbl.setFixedSize(188, 138)
        thumb_lbl.setStyleSheet("background-color: palette(alternate-base); border-radius: 6px;")
        pix = get_or_create_thumbnail(doc_path)
        if pix and not pix.isNull():
            thumb_lbl.setPixmap(pix.scaled(188, 138, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
        else:
            thumb_lbl.setText(doc_path.suffix.upper().lstrip(".") or "FILE")
            thumb_lbl.setFont(QFont("Sans", 16, QFont.Weight.Bold))
        layout.addWidget(thumb_lbl)

        name_lbl = QLabel(doc_path.name)
        name_lbl.setWordWrap(True)
        name_lbl.setFont(QFont("Sans", 10, QFont.Weight.Bold))
        name_lbl.setStyleSheet(f"color: {text_color}; background: transparent;")
        layout.addWidget(name_lbl)

        mtime = datetime.fromtimestamp(doc_path.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
        meta_lbl = QLabel(f"Updated {mtime}")
        meta_lbl.setStyleSheet(f"color: {sub_color}; font-size: 11px; background: transparent;")
        layout.addWidget(meta_lbl)

        tag_text = ", ".join(f"#{t}" for t in tags) if tags else "No tags"
        tag_lbl = QLabel(tag_text)
        tag_lbl.setWordWrap(True)
        tag_lbl.setStyleSheet(f"color: {text_color if card_color else 'palette(highlight)'}; font-size: 11px; background: transparent;")
        layout.addWidget(tag_lbl)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(4)
        open_btn = QPushButton("Open")
        open_btn.clicked.connect(lambda: on_open(doc_path))
        tags_btn = QPushButton("Tags")
        tags_btn.clicked.connect(lambda: on_edit_tags(doc_path))
        color_btn = QPushButton("Color")
        color_btn.clicked.connect(lambda: on_pick_color(doc_path))
        btn_row.addWidget(open_btn)
        btn_row.addWidget(tags_btn)
        btn_row.addWidget(color_btn)
        layout.addLayout(btn_row)


# --- Main Window ---
class DocSmithWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Right Now DocSmith")
        self.resize(1080, 720)
        self.metadata = load_metadata()
        self.active_tag = "All Documents"

        self._build_ui()
        self._setup_watcher()
        self.refresh_all()

    def _build_ui(self):
        splitter = QSplitter(Qt.Orientation.Horizontal)
        self.setCentralWidget(splitter)

        sidebar = QWidget()
        sidebar.setMinimumWidth(200)
        sidebar.setMaximumWidth(280)
        side_layout = QVBoxLayout(sidebar)

        title = QLabel("Tags")
        title.setFont(QFont("Sans", 13, QFont.Weight.Bold))
        side_layout.addWidget(title)

        self.tag_list = QListWidget()
        self.tag_list.currentItemChanged.connect(self._on_tag_selected)
        side_layout.addWidget(self.tag_list)

        sync_info = QLabel(f"Sync Folder:\n{DOCS_DIR}")
        sync_info.setWordWrap(True)
        sync_info.setStyleSheet("font-size: 11px; color: palette(mid);")
        side_layout.addWidget(sync_info)

        open_folder_btn = QPushButton("Open Sync Folder")
        open_folder_btn.clicked.connect(lambda: self._open_doc(DOCS_DIR))
        side_layout.addWidget(open_folder_btn)

        splitter.addWidget(sidebar)

        main_panel = QWidget()
        main_layout = QVBoxLayout(main_panel)

        top_bar = QHBoxLayout()
        new_btn = QPushButton("+ New Document")
        new_btn.clicked.connect(self._create_new_doc)
        refresh_btn = QPushButton("Refresh")
        refresh_btn.clicked.connect(self.refresh_all)
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Search documents by name or tag...")
        self.search_input.textChanged.connect(self.refresh_cards)

        top_bar.addWidget(new_btn)
        top_bar.addWidget(refresh_btn)
        top_bar.addWidget(self.search_input, stretch=1)
        main_layout.addLayout(top_bar)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.card_container = QWidget()
        self.card_grid = QGridLayout(self.card_container)
        self.card_grid.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.card_grid.setSpacing(14)
        self.scroll.setWidget(self.card_container)
        main_layout.addWidget(self.scroll)

        splitter.addWidget(main_panel)
        splitter.setSizes([230, 850])

    def _setup_watcher(self):
        self.watcher = QFileSystemWatcher([str(DOCS_DIR)])
        self._debounce = QTimer()
        self._debounce.setSingleShot(True)
        self._debounce.setInterval(800)
        self._debounce.timeout.connect(self.refresh_all)
        self.watcher.directoryChanged.connect(lambda _: self._debounce.start())

    def refresh_all(self):
        self.metadata = load_metadata()
        self._refresh_sidebar()
        self.refresh_cards()

    def _refresh_sidebar(self):
        all_tags = set()
        for fname in self.metadata:
            all_tags.update(get_doc_entry(self.metadata, fname)["tags"])

        current = self.active_tag
        self.tag_list.blockSignals(True)
        self.tag_list.clear()
        self.tag_list.addItem("All Documents")
        self.tag_list.addItem("Untagged")
        for tag in sorted(all_tags, key=str.lower):
            self.tag_list.addItem(tag)

        matches = self.tag_list.findItems(current, Qt.MatchFlag.MatchExactly)
        if matches:
            self.tag_list.setCurrentItem(matches[0])
        else:
            self.tag_list.setCurrentRow(0)
            self.active_tag = "All Documents"
        self.tag_list.blockSignals(False)

    def _on_tag_selected(self, item: QListWidgetItem):
        if item:
            self.active_tag = item.text()
            self.refresh_cards()

    def refresh_cards(self):
        while self.card_grid.count():
            child = self.card_grid.takeAt(0)
            if child.widget():
                child.widget().deleteLater()

        query = self.search_input.text().strip().lower()
        docs = sorted(
            [p for p in DOCS_DIR.iterdir() if p.is_file() and p.suffix.lower() in SUPPORTED_EXTS],
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )

        cols = max(1, (self.scroll.viewport().width() - 20) // 228)
        idx = 0
        for doc_path in docs:
            entry = get_doc_entry(self.metadata, doc_path.name)
            tags = entry["tags"]
            card_color = entry["color"]
            if self.active_tag == "Untagged" and tags:
                continue
            if self.active_tag not in {"All Documents", "Untagged"} and self.active_tag not in tags:
                continue
            if query and query not in doc_path.name.lower() and not any(query in t.lower() for t in tags):
                continue

            card = DocCard(doc_path, tags, card_color, self._open_doc, self._edit_tags, self._pick_card_color)
            self.card_grid.addWidget(card, idx // cols, idx % cols)
            idx += 1

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.refresh_cards()

    def _create_new_doc(self):
        dlg = NewDocDialog(self)
        if dlg.exec():
            name, fmt, title, body, tags, color = dlg.get_values()
            if not name:
                QMessageBox.warning(self, "Missing Name", "Please enter a file name.")
                return
            out_path = create_document(name, fmt, title, body)
            set_doc_entry(self.metadata, out_path.name, tags, color)
            save_metadata(self.metadata)
            self.refresh_all()

    def _open_doc(self, doc_path: Path):
        if sys.platform == "win32":
            try:
                os.startfile(str(doc_path))
            except Exception as e:
                QMessageBox.warning(self, "Could Not Open File", str(e))
        else:
            try:
                subprocess.Popen(["xdg-open", str(doc_path)], start_new_session=True)
            except FileNotFoundError:
                QDesktopServices.openUrl(QUrl.fromLocalFile(str(doc_path)))

    def _edit_tags(self, doc_path: Path):
        entry = get_doc_entry(self.metadata, doc_path.name)
        current = ", ".join(entry["tags"])
        text, ok = QInputDialog.getText(
            self,
            f"Edit Tags — {doc_path.name}",
            "Enter comma-separated tags:",
            text=current,
        )
        if ok:
            tags = [t.strip() for t in text.split(",") if t.strip()]
            set_doc_entry(self.metadata, doc_path.name, tags, entry["color"])
            save_metadata(self.metadata)
            self.refresh_all()

    def _pick_card_color(self, doc_path: Path):
        entry = get_doc_entry(self.metadata, doc_path.name)
        initial = QColor(entry["color"]) if entry["color"] else QColor("#3b82f6")
        color = QColorDialog.getColor(initial, self, f"Pick Card Color — {doc_path.name}")
        if color.isValid():
            set_doc_entry(self.metadata, doc_path.name, entry["tags"], color.name())
            save_metadata(self.metadata)
            self.refresh_all()


if __name__ == "__main__":
    ensure_dirs()

    # Tell Windows to use our custom taskbar icon instead of the default Python icon
    if sys.platform == "win32":
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("rightnoworegon.docsmith.1.0")

    app = QApplication(sys.argv)
    app.setApplicationName("Right Now DocSmith")

    # Resolve icon path whether running as a script or a PyInstaller .exe (prefer .ico over .svg)
    res_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    icon_path = res_dir / "docsmith-icon.ico"
    if not icon_path.exists():
        icon_path = res_dir / "docsmith-icon.svg"
    icon = QIcon(str(icon_path)) if icon_path.exists() else None
    if icon:
        app.setWindowIcon(icon)

    win = DocSmithWindow()
    if icon:
        win.setWindowIcon(icon)
    win.show()
    sys.exit(app.exec())