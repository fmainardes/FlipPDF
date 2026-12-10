from __future__ import annotations

import queue
import re
import os
import json
import math
import shutil
import subprocess
import sys
import tempfile
import threading
import webbrowser
import tkinter as tk
from dataclasses import dataclass, field, fields
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz  # compatibilidade com versões anteriores do PyMuPDF
    except ImportError:
        fitz = None


APP_TITLE = "FlipPDF"
THUMBNAIL_WIDTH = 150
THUMBNAIL_HEIGHT = 205
CARD_WIDTH = 190
CARD_HEIGHT = 255
MAX_ORIGINAL_PIXELS = 40_000_000
MAX_ORIGINAL_DIMENSION = 15_000
MAX_CUSTOM_MM = 2_000.0
ScanQuad = tuple[tuple[float, float], ...]
FULL_PAGE_QUAD: ScanQuad = ((0, 0), (1, 0), (1, 1), (0, 1))
PAGE_FILTERS = {
    "none": "Sem filtro",
    "lighten": "Clarear",
    "document": "Documento",
    "binary": "Preto e branco",
}


class ExportCancelled(Exception):
    pass


def resource_path(relative: str) -> Path:
    """Localiza recursos tanto no código-fonte quanto no diretório temporário do onefile."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / relative


def persistent_app_directory() -> Path:
    """Local do JSON legado ao lado do executável ou do código-fonte."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent

def user_data_directory() -> Path:
    return Path(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()) / APP_TITLE


def window_work_area(root: tk.Tk, position: tuple[int, int] | None = None) -> tuple[int, int, int, int]:
    if os.name == "nt":
        import ctypes
        from ctypes import wintypes

        class MonitorInfo(ctypes.Structure):
            _fields_ = [("size", wintypes.DWORD), ("monitor", wintypes.RECT),
                        ("work", wintypes.RECT), ("flags", wintypes.DWORD)]

        user32 = ctypes.windll.user32
        user32.MonitorFromPoint.argtypes = (wintypes.POINT, wintypes.DWORD)
        user32.MonitorFromPoint.restype = wintypes.HMONITOR
        user32.GetMonitorInfoW.argtypes = (wintypes.HMONITOR, ctypes.POINTER(MonitorInfo))
        user32.GetMonitorInfoW.restype = wintypes.BOOL
        monitor = user32.MonitorFromPoint(wintypes.POINT(*(position or (0, 0))), 0)
        if not monitor:
            monitor = user32.MonitorFromPoint(wintypes.POINT(0, 0), 1)
        info = MonitorInfo()
        info.size = ctypes.sizeof(info)
        if monitor and user32.GetMonitorInfoW(monitor, ctypes.byref(info)):
            return info.work.left, info.work.top, info.work.right, info.work.bottom
    return 0, 0, root.winfo_screenwidth(), root.winfo_screenheight()


def write_json_atomically(path: Path, value: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", delete=False,
                                         dir=path.parent, suffix=".tmp") as stream:
            temporary = Path(stream.name)
            json.dump(value, stream, ensure_ascii=False, indent=2)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)

PAGE_SIZES_MM = {
    "A1 (retrato)": (594.0, 841.0), "A2 (retrato)": (420.0, 594.0),
    "A3 (retrato)": (297.0, 420.0), "A4 (retrato)": (210.0, 297.0),
    "A5 (retrato)": (148.0, 210.0), "A6 (retrato)": (105.0, 148.0),
    "B1 (retrato)": (707.0, 1000.0), "B2 (retrato)": (500.0, 707.0),
    "B3 (retrato)": (353.0, 500.0), "B4 (retrato)": (250.0, 353.0),
    "B5 (retrato)": (176.0, 250.0), "B6 (retrato)": (125.0, 176.0),
    "Carta (retrato)": (215.9, 279.4),
}
PAGE_SIZES_MM.update({
    name.replace("(retrato)", "(paisagem)"): (height, width)
    for name, (width, height) in list(PAGE_SIZES_MM.items())
})


@dataclass
class PdfPage:
    source: Path
    original_page: int
    thumbnail: bytes | None = None
    photo: tk.PhotoImage | None = field(default=None, repr=False)
    rotation: int = 0
    mirrored: bool = False
    source_kind: str = "pdf"
    image_width: int | None = None
    image_height: int | None = None
    resize_mode: str = "original"
    page_width_mm: float | None = None
    page_height_mm: float | None = None
    ocr: bool = False
    source_page_count: int = 1
    scan_quad: ScanQuad | None = None
    scan_history: list[ScanQuad | None] = field(default_factory=list, repr=False)
    page_filter: str = "none"
    filter_intensity: int = 100

    @property
    def has_scan(self) -> bool:
        return self.scan_quad is not None or self.page_filter != "none"

    def session_record(self) -> dict:
        record = {entry.name: getattr(self, entry.name) for entry in fields(self)
                  if entry.name not in {"thumbnail", "photo"}}
        record["source"] = str(self.source.absolute())
        record["scan_history"] = list(self.scan_history)
        return record

    @classmethod
    def from_session_record(cls, record: dict) -> PdfPage:
        def read_quad(points):
            return tuple(tuple(point) for point in points) if points is not None else None

        values = dict(record)
        values["source"] = Path(values["source"])
        values["scan_quad"] = read_quad(values.get("scan_quad"))
        values["scan_history"] = [read_quad(quad) for quad in values.get("scan_history", [])]
        if values.get("page_filter") not in PAGE_FILTERS:
            values["page_filter"] = "none"
        return cls(**values)

    def orient_scan_quad(self, quad: ScanQuad, *, inverse: bool = False) -> ScanQuad:
        """Converte entre a página original e a orientação atual da visualização."""
        matrix = fitz.Matrix(1, 1).prerotate(self.rotation)
        if self.mirrored:
            matrix.prescale(-1, 1)
        bounds = fitz.Rect(0, 0, 1, 1) * matrix
        matrix.e -= bounds.x0
        matrix.f -= bounds.y0
        if inverse:
            matrix = ~matrix
        # A permutação vem dos cantos da página, inclusive se o recorte passa da borda.
        order = tuple(tuple(fitz.Point(x, y) * matrix) for x, y in FULL_PAGE_QUAD)
        transformed = [None] * 4
        for point, corner in zip(quad, order):
            transformed[FULL_PAGE_QUAD.index(corner)] = tuple(fitz.Point(*point) * matrix)
        return tuple(transformed)


def scan_dependencies():
    try:
        import cv2
        import numpy as np
    except ImportError as exc:
        raise RuntimeError("Para escanear, instale as dependências de requirements.txt.") from exc
    return cv2, np


def apply_page_filter(pixmap, page_filter: str, intensity: int = 100):
    if page_filter == "none":
        return pixmap

    cv2, np = scan_dependencies()
    width, height = pixmap.width, pixmap.height
    strength = intensity / 100
    rgb = np.frombuffer(pixmap.samples, dtype=np.uint8).reshape(height, width, 3)
    if page_filter == "lighten":
        values = np.arange(256) / 255
        lut = np.rint(values ** (1 - .28 * strength) * 255).astype(np.uint8)
        result = cv2.LUT(rgb, lut)
        return fitz.Pixmap(fitz.csRGB, width, height, result.tobytes(), False)

    gray = cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY)
    # Estima o fundo em escala reduzida para remover sombras sem suavizar o texto.
    scale = min(1, 450 / max(width, height))
    small = cv2.resize(gray, (max(1, round(width * scale)), max(1, round(height * scale))),
                       interpolation=cv2.INTER_AREA)
    radius = max(1, round(min(small.shape) * .025))
    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (2 * radius + 1, 2 * radius + 1))
    background = cv2.morphologyEx(small, cv2.MORPH_CLOSE, kernel)
    background = cv2.GaussianBlur(background, (0, 0), max(1, radius / 2))
    background = cv2.resize(background, (width, height), interpolation=cv2.INTER_LINEAR)
    normalized = cv2.divide(gray, cv2.max(background, 32), scale=255)
    if page_filter == "document":
        lut = np.rint(np.linspace(0, 1, 256) ** 1.5 * 255).astype(np.uint8)
        result = cv2.LUT(normalized, lut)
        result = cv2.addWeighted(gray, 1 - strength, result, strength, 0)
    else:
        _, result = cv2.threshold(normalized, 90 + 90 * strength, 255, cv2.THRESH_BINARY)
    return fitz.Pixmap(fitz.csGRAY, width, height, result.tobytes(), False)


def detect_scan_quad(pixmap) -> ScanQuad | None:
    cv2, np = scan_dependencies()
    gray = np.frombuffer(pixmap.samples, dtype=np.uint8).reshape(pixmap.height, pixmap.width)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)
    edges = cv2.Canny(blur, 35, 110)
    edges = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, np.ones((5, 5), np.uint8))
    _, light = cv2.threshold(blur, 0, 255, cv2.THRESH_BINARY | cv2.THRESH_OTSU)
    area = pixmap.width * pixmap.height
    best = None
    best_score = 0.0
    for mask in (edges, light):
        contours, _ = cv2.findContours(mask, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
        for contour in sorted(contours, key=cv2.contourArea, reverse=True)[:12]:
            perimeter = cv2.arcLength(contour, True)
            for epsilon in (.015, .025, .04):
                polygon = cv2.approxPolyDP(contour, epsilon * perimeter, True)
                if len(polygon) != 4 or not cv2.isContourConvex(polygon):
                    continue
                score = cv2.contourArea(polygon) / area
                if not .22 <= score <= .97 or score <= best_score:
                    continue
                points = polygon.reshape(4, 2).astype(float)
                center = points.mean(axis=0)
                angles = np.arctan2(points[:, 1] - center[1], points[:, 0] - center[0])
                points = points[np.argsort(angles)]
                start = int(np.argmin(points[:, 0] / pixmap.width + points[:, 1] / pixmap.height))
                points = np.roll(points, -start, axis=0)
                best = tuple((float(x / pixmap.width), float(y / pixmap.height)) for x, y in points)
                best_score = score
    return best


class PdfToolsApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.pages: list[PdfPage] = []
        self.selected: set[int] = set()
        self.selection_anchor: int | None = None
        self.loading = False
        self.events: queue.Queue[tuple[str, object]] = queue.Queue()
        self.resize_job: str | None = None
        self.layout_columns = 0
        self.card_widgets: dict[int, tuple[tk.Frame, tk.Label, tk.Label]] = {}
        self.selection_indicators: dict[int, list[tk.Frame]] = {}
        self.ocr_badges: dict[int, tk.Label] = {}
        self.drag_start: tuple[int, int] | None = None
        self.drag_source_index: int | None = None
        self.drag_armed = False
        self.drag_arm_job: str | None = None
        self.dragged_pages: list[PdfPage] | None = None
        self.drag_original_pages: list[PdfPage] | None = None
        self.drop_index: int | None = None
        self.drag_badge: tk.Toplevel | None = None
        self.drop_marker: tk.Frame | None = None
        self.menu_tooltip: tk.Toplevel | None = None
        self.menu_tooltip_job: str | None = None
        self.marquee_active = False
        self.marquee_borders: list[tk.Toplevel] = []
        self.marquee_start_canvas: tuple[float, float] | None = None
        self.marquee_start_screen: tuple[int, int] | None = None
        self.marquee_base_selection: set[int] = set()
        self.marquee_moved = False
        self.settings_window: tk.Toplevel | None = None
        self.export_progress_window: tk.Toplevel | None = None
        self.export_progress_var: tk.StringVar | None = None
        self.export_cancel_event = threading.Event()
        self.export_process: subprocess.Popen | None = None
        data_directory = user_data_directory()
        self.settings_path = data_directory / "pdf-tools-settings.json"
        self.saved_tool_paths = self.load_tool_settings()
        self.optional_tools = self.find_optional_tools()
        self.session_path = data_directory / "session-recovery.json"
        self.session_lock = None
        self.session_state = {"previous": None, "current": None}
        self.window_save_job = None
        self.session_write_error = False
        self.previous_session_opened = False
        self.closing = False
        self.open_session_journal()

        root.title(APP_TITLE)
        self.apply_window_icon(root)
        root.minsize(820, 560)
        self.restore_main_window()

        self.build_toolbar()
        self.build_workspace()
        self.build_statusbar()
        self.bind_shortcuts()
        self.update_controls()
        root.bind("<Configure>", self.queue_window_save, add="+")
        root.bind("<Map>", self.queue_window_save, add="+")

        self.event_poll_job = root.after(80, self.process_events)
        self.session_startup_job = root.after_idle(self.restore_interrupted_session)
        root.protocol("WM_DELETE_WINDOW", self.close_app)

    def open_session_journal(self) -> None:
        lock = None
        try:
            self.session_path.parent.mkdir(parents=True, exist_ok=True)
            if os.name == "nt":
                import msvcrt
                lock = self.session_path.with_suffix(".lock").open("a+b")
                lock.seek(0)
                msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
                self.session_lock = lock
            if self.session_path.exists():
                state = json.loads(self.session_path.read_text(encoding="utf-8"))
                if state["version"] != 1 or any(
                    state[key] is not None and not isinstance(state[key], list)
                    for key in ("current", "previous")
                ):
                    raise ValueError("Formato de sessão inválido.")
                self.session_state = {"previous": state["previous"], "current": state["current"]}
                if isinstance(state.get("window"), dict):
                    self.session_state["window"] = state["window"]
        except (OSError, ValueError, KeyError, TypeError):
            if lock is not None and self.session_lock is None:
                lock.close()

    def restore_main_window(self) -> None:
        saved = self.session_state.get("window", {})
        bounds = saved.get("bounds")
        if not (isinstance(bounds, list) and len(bounds) == 4 and all(type(v) is int for v in bounds)):
            bounds = None
        left, top, right, bottom = window_work_area(self.root, tuple(bounds[:2]) if bounds else None)
        width = min(max(820, bounds[2] if bounds else 1180), right - left)
        height = min(max(560, bounds[3] if bounds else 760), bottom - top)
        x = bounds[0] if bounds else left + (right - left - width) // 2
        y = bounds[1] if bounds else top + (bottom - top - height) // 2
        x = max(left, min(x, right - width))
        y = max(top, min(y, bottom - height))
        self.normal_window_bounds = [x, y, width, height]
        self.root.geometry(f"{width}x{height}+{x}+{y}")
        if saved.get("maximized") is True:
            self.root.state("zoomed")

    def current_window_layout(self) -> dict:
        state = self.root.state()
        if state == "normal" and self.root.winfo_ismapped():
            geometry = re.fullmatch(r"(\d+)x(\d+)\+(-?\d+)\+(-?\d+)", self.root.geometry())
            if geometry:
                width, height, x, y = map(int, geometry.groups())
                self.normal_window_bounds = [x, y, width, height]
        maximized = (state == "zoomed" if state in {"normal", "zoomed"}
                     else self.session_state.get("window", {}).get("maximized", False))
        return {"bounds": self.normal_window_bounds, "maximized": maximized}

    def queue_window_save(self, event: tk.Event) -> None:
        if event.widget is not self.root:
            return
        layout = self.current_window_layout()
        if self.window_save_job is not None:
            self.root.after_cancel(self.window_save_job)
            self.window_save_job = None
        if layout != self.session_state.get("window"):
            self.window_save_job = self.root.after(300, self.save_window_layout)

    def save_window_layout(self) -> None:
        self.window_save_job = None
        state = {**self.session_state, "window": self.current_window_layout()}
        try:
            self.write_session_journal(state)
        except OSError:
            return  # O fechamento normal tentará salvar novamente.
        self.session_state = state

    def write_session_journal(self, state: dict) -> None:
        if os.name == "nt" and self.session_lock is None:
            return
        temporary = None
        try:
            with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", delete=False,
                                             dir=self.session_path.parent, suffix=".tmp") as stream:
                temporary = Path(stream.name)
                json.dump({"version": 1, **state}, stream, ensure_ascii=False, separators=(",", ":"))
                stream.flush()
                os.fsync(stream.fileno())
            os.replace(temporary, self.session_path)
        finally:
            if temporary is not None:
                temporary.unlink(missing_ok=True)

    def save_current_session(self) -> None:
        if self.loading or self.drag_original_pages is not None:
            return
        records = [page.session_record() for page in self.pages]
        if records == self.session_state["current"]:
            return
        state = {**self.session_state, "current": records}
        try:
            self.write_session_journal(state)
        except OSError as exc:
            if not self.session_write_error:
                self.session_write_error = True
                messagebox.showwarning("Sessão do FlipPDF", f"Falha ao salvar a recuperação.\n\n{exc}", parent=self.root)
            return
        self.session_write_error = False
        self.session_state = state

    def restore_interrupted_session(self) -> None:
        self.session_startup_job = None
        records = self.session_state["current"]
        if records:
            self.restore_session(records, previous=False)
        else:
            self.warn_missing_optional_tools()

    def reopen_previous_session(self) -> None:
        records = self.session_state["previous"]
        if not records or self.previous_session_opened or self.loading or self.dragged_pages is not None:
            return
        if (self.pages or self.session_state["current"] is not None) and not messagebox.askyesno(
            "Reabrir sessão anterior",
            "Reabrir a sessão anterior e descartar as alterações da sessão atual?",
            parent=self.root,
        ):
            return
        self.restore_session(records, previous=True)

    def can_reopen_previous_session(self) -> bool:
        return bool(self.session_state["previous"]) and not self.previous_session_opened

    def restore_session(self, records: list, *, previous: bool) -> None:
        self.loading = True
        self.update_controls()
        self.status_var.set("Restaurando sessão...")
        threading.Thread(target=self.load_session_pages, args=(records, previous),
                         daemon=True, name="session-restore").start()

    def load_session_pages(self, records: list, previous: bool) -> None:
        pages = []
        errors = set()
        source_path = document = None
        try:
            for record in records:
                try:
                    page = PdfPage.from_session_record(record)
                    if page.source != source_path:
                        if document is not None:
                            document.close()
                        document = source_path = None
                        if not page.source.is_file():
                            raise FileNotFoundError("arquivo original não encontrado")
                        document = fitz.open(page.source)
                        source_path = page.source
                    page.thumbnail = self.render_transformed_thumbnail(document[page.original_page - 1], page)
                    pages.append(page)
                except Exception as exc:
                    source_name = record.get("source", "Página sem origem") if isinstance(record, dict) else "Página inválida"
                    errors.add(f"{source_name}: {exc}")
        finally:
            if document is not None:
                document.close()
        self.events.put(("session_restored", (pages, errors, previous)))

    def close_app(self) -> None:
        if self.loading:
            messagebox.showinfo("FlipPDF", "Aguarde a operação atual para fechar.", parent=self.root)
            return
        pages = self.drag_original_pages if self.drag_original_pages is not None else self.pages
        state = {"previous": [page.session_record() for page in pages], "current": None,
                 "window": self.current_window_layout()}
        try:
            self.write_session_journal(state)
        except OSError as exc:
            if not messagebox.askyesno(
                "Sessão do FlipPDF", f"Não foi possível guardar a sessão. Fechar mesmo assim?\n\n{exc}", parent=self.root
            ):
                return
        if self.event_poll_job is not None:
            self.root.after_cancel(self.event_poll_job)
        if self.session_startup_job is not None:
            self.root.after_cancel(self.session_startup_job)
        if self.window_save_job is not None:
            self.root.after_cancel(self.window_save_job)
        self.closing = True
        self.root.destroy()
        if self.session_lock is not None:
            self.session_lock.close()

    def load_tool_settings(self) -> dict[str, str]:
        legacy_path = persistent_app_directory() / self.settings_path.name
        try:
            try:
                data = self.settings_path.read_text(encoding="utf-8")
                migrate = False
            except FileNotFoundError:
                data = legacy_path.read_text(encoding="utf-8")
                migrate = True
            value = json.loads(data)
            if not isinstance(value, dict):
                return {}
            paths = {key: path for key, path in value.items() if isinstance(path, str)}
            if migrate:
                try:
                    write_json_atomically(self.settings_path, paths)
                except OSError as exc:
                    self.root.after_idle(lambda detail=str(exc): messagebox.showwarning(
                        "Configurações",
                        f"As configurações antigas foram lidas, mas não puderam ser migradas.\n\n{detail}",
                        parent=self.root,
                    ))
            return paths
        except (OSError, ValueError):
            return {}

    def find_optional_tools(self) -> dict[str, str | None]:
        definitions = self.external_tool_definitions()
        found: dict[str, str | None] = {}
        for name, definition in definitions.items():
            saved = self.saved_tool_paths.get(name)
            if saved and Path(saved).is_file():
                found[name] = str(Path(saved))
                continue
            path_value = next((shutil.which(exe) for exe in definition["executables"] if shutil.which(exe)), None)
            if not path_value:
                path_value = self.find_tool_in_common_locations(name)
            found[name] = path_value
        return found

    @staticmethod
    def external_tool_definitions() -> dict[str, dict[str, object]]:
        return {
            "Tesseract": {
                "executables": ("tesseract.exe", "tesseract"),
                "filename": "tesseract.exe",
                "description": "Reconhece texto em páginas marcadas para OCR.",
                "downloads": (
                    (
                        "Baixar Tesseract",
                        "https://github.com/UB-Mannheim/tesseract/wiki#tesseract-installer-for-windows",
                        "Abre a página do instalador do Tesseract para Windows. Baixe o executável mais recente "
                        "para 64 bits e execute-o para instalar.",
                    ),
                    (
                        "Baixar arquivo por.traineddata",
                        "https://github.com/tesseract-ocr/tessdata_fast/blob/4.1.0/por.traineddata",
                        "Abre a página do arquivo de idioma português. Clique em “Download raw file”. "
                        "Com o Tesseract instalado, mova o arquivo para a pasta tessdata, dentro da instalação.",
                    ),
                ),
            },
            "Ghostscript": {
                "executables": ("gswin64c.exe", "gswin32c.exe", "gs"),
                "filename": "gswin64c.exe",
                "description": "Reprocessa e compacta o PDF nos níveis de qualidade escolhidos.",
                "downloads": ((
                    "Baixar Ghostscript", "https://www.ghostscript.com/releases/gsdnld.html",
                    "Abre a página oficial da Artifex. Na linha Windows (64 bit), clique em "
                    "“Ghostscript AGPL Release”, baixe o executável e execute-o para instalar.",
                ),),
            },
        }

    @staticmethod
    def find_tool_in_common_locations(name: str) -> str | None:
        program_files = Path(os.environ.get("ProgramFiles", r"C:\Program Files"))
        candidates: list[Path] = []
        if name == "Tesseract":
            candidates.append(Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"))
        elif name == "Ghostscript":
            candidates.append(Path(r"C:\Program Files\gs\gs10.06.0\bin\gswin64c.exe"))
            candidates.extend(sorted((program_files / "gs").glob("gs*\\bin\\gswin64c.exe"), reverse=True))
            candidates.extend(sorted((program_files / "gs").glob("gs*\\bin\\gswin32c.exe"), reverse=True))
        return next((str(path) for path in candidates if path.is_file()), None)

    def build_toolbar(self) -> None:
        bar = ttk.Frame(self.root, padding=(8, 8, 8, 7))
        bar.pack(fill="x")

        self.icons = {
            name: self.load_svg_icon(name)
            for name in (
                "add", "image-add", "remove", "up", "down", "tools",
                "rotate-left", "rotate-right", "mirror", "export", "cancel",
                "remove-page-menu", "remove-pdf", "clear-all", "reorder", "view",
                "select-all", "select-pdf", "clear-selection", "ocr",
                "settings",
            )
        }
        self.add_button = ttk.Button(
            bar, text="Adicionar PDF", image=self.icons["add"], compound="left", command=self.show_add_menu
        )
        self.add_image_button = ttk.Button(
            bar, text="Adicionar Imagem", image=self.icons["image-add"], compound="left",
            command=self.show_add_image_menu,
        )
        self.remove_button = ttk.Button(
            bar, text="Remover", image=self.icons["remove"], compound="left", command=self.show_remove_menu
        )
        self.up_button = ttk.Button(
            bar, text="Mover para cima", image=self.icons["up"], compound="left",
            command=lambda: self.move_selected("up"),
        )
        self.down_button = ttk.Button(
            bar, text="Mover para baixo", image=self.icons["down"], compound="left",
            command=lambda: self.move_selected("down"),
        )
        self.tools_button = ttk.Button(
            bar, text="Ferramentas", image=self.icons["tools"], compound="left", command=self.show_tools_menu
        )
        self.export_button = ttk.Button(
            bar, text="Exportar", image=self.icons["export"], compound="left", command=self.show_export_dialog
        )
        self.settings_button = ttk.Button(
            bar, text="Configurações", image=self.icons["settings"], compound="left",
            command=self.show_settings_dialog,
        )

        selection_hint = (
            "Ctrl + clique: seleciona várias páginas.\n"
            "Shift + clique: seleciona um intervalo.\n"
            "Clique duplo: abre a visualização da página."
        )
        help_button = ttk.Button(
            bar, text="?", width=3,
            command=lambda: messagebox.showinfo("Atalhos de seleção", selection_hint, parent=self.root),
        )
        help_button.pack(side="right")
        self.attach_widget_tooltip(help_button, selection_hint)

        for button in (
            self.add_button, self.add_image_button, self.remove_button,
            self.up_button, self.down_button, self.tools_button, self.export_button, self.settings_button,
        ):
            button.pack(side="left", padx=(0, 6))

        button_tips = {
            self.add_button: "Adiciona um ou mais PDFs ao espaço de trabalho.",
            self.add_image_button: "Adiciona uma ou mais imagens como páginas.",
            self.remove_button: "Remove páginas, PDFs inteiros ou limpa todo o painel.",
            self.up_button: "Move o bloco selecionado uma posição para cima.",
            self.down_button: "Move o bloco selecionado uma posição para baixo.",
            self.tools_button: "Abre ferramentas de organização, seleção e transformação.",
            self.export_button: "Configura a exportação das páginas do painel.",
            self.settings_button: "Localiza e configura os programas externos usados pelo FlipPDF.",
        }
        for button, text in button_tips.items():
            self.attach_widget_tooltip(button, text)

    def load_svg_icon(self, name: str) -> tk.PhotoImage:
        icon_path = resource_path(f"icons/{name}.svg")
        try:
            with fitz.open(icon_path) as document:
                png = document[0].get_pixmap(alpha=True).tobytes("png")
            return tk.PhotoImage(data=png)
        except Exception:
            return tk.PhotoImage(width=1, height=1)

    @staticmethod
    def apply_window_icon(window: tk.Tk | tk.Toplevel) -> None:
        icon_path = resource_path("flipPDF.ico")
        try:
            window.iconbitmap(default=str(icon_path))
        except tk.TclError:
            pass

    def build_workspace(self) -> None:
        self.preview_windows: set[tk.Toplevel] = set()
        outer = ttk.Frame(self.root)
        outer.pack(fill="both", expand=True, padx=8)

        self.canvas = tk.Canvas(outer, background="#f2f2f2", highlightthickness=1, highlightbackground="#c8c8c8")
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=self.scroll_workspace)
        self.canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        self.cards = ttk.Frame(self.canvas)
        self.cards_window = self.canvas.create_window((0, 0), window=self.cards, anchor="nw")
        self.cards.bind("<Configure>", self.on_cards_configure)
        self.cards.bind("<ButtonPress-1>", self.start_marquee)
        self.canvas.bind("<Configure>", self.on_canvas_configure)
        self.canvas.bind("<ButtonPress-1>", self.start_marquee)
        self.root.bind("<MouseWheel>", self.on_mousewheel)

        self.empty_label = ttk.Label(
            self.cards,
            text="Adicione um PDF para visualizar e organizar suas páginas.",
            foreground="#666666",
            font=("Segoe UI", 12),
        )

    def build_statusbar(self) -> None:
        bar = ttk.Frame(self.root, relief="sunken", padding=(8, 4))
        bar.pack(fill="x", side="bottom")
        self.status_var = tk.StringVar(value="Pronto — nenhuma página")
        ttk.Label(bar, textvariable=self.status_var, anchor="w").pack(side="left", fill="x", expand=True)
        ttk.Label(bar, text="Desenvolvido por Filipe Mainardes • assistência OpenAI Codex", anchor="e").pack(side="right")

    def bind_shortcuts(self) -> None:
        self.root.bind("<Control-o>", lambda _event: self.show_add_menu())
        self.root.bind("<Delete>", lambda _event: self.remove_selected())
        self.root.bind("<Control-a>", self.select_all)
        self.root.bind("<Escape>", self.clear_selection)
        self.root.bind_all("<B1-Motion>", self.on_drag_motion, add="+")
        self.root.bind_all("<ButtonRelease-1>", self.on_drag_release, add="+")
        self.root.bind_all("<B1-Motion>", self.move_marquee, add="+")
        self.root.bind_all("<ButtonRelease-1>", self.finish_marquee, add="+")

    def warn_missing_optional_tools(self) -> None:
        missing = [name for name, path in self.optional_tools.items() if not path]
        if not missing:
            return
        self.show_settings_dialog(startup_missing=missing)

    def show_settings_dialog(self, startup_missing: list[str] | None = None) -> None:
        if self.settings_window and self.settings_window.winfo_exists():
            self.settings_window.deiconify()
            self.settings_window.lift()
            self.settings_window.focus_force()
            return
        definitions = self.external_tool_definitions()
        window = tk.Toplevel(self.root)
        self.settings_window = window
        window.title("Configurações — programas externos")
        window.resizable(True, False)
        window.transient(self.root)
        body = ttk.Frame(window, padding=14)
        body.pack(fill="both", expand=True)
        if startup_missing:
            ttk.Label(
                body,
                text="OCR e compactação são opcionais. Você pode usar as demais funções normalmente. "
                     "Você pode escolher os executáveis diretamente, sem alterar o PATH do Windows.",
                foreground="#9a4d00", wraplength=720, justify="left",
            ).grid(row=0, column=0, columnspan=4, sticky="ew", pady=(0, 12))

        path_vars = {
            name: tk.StringVar(value=self.optional_tools.get(name) or "") for name in definitions
        }
        first_row = 1
        for offset, (name, definition) in enumerate(definitions.items()):
            row = first_row + offset * 5
            ttk.Label(body, text=name, font=("Segoe UI", 10, "bold")).grid(row=row, column=0, sticky="w")
            ttk.Label(body, text=str(definition["description"]), foreground="#555555").grid(
                row=row, column=1, columnspan=3, sticky="w", padx=(10, 0)
            )
            entry = ttk.Entry(body, textvariable=path_vars[name], width=72)
            entry.grid(row=row + 1, column=0, columnspan=3, sticky="ew", pady=(4, 2))

            def browse(tool_name=name, expected=str(definition["filename"])) -> None:
                chosen = filedialog.askopenfilename(
                    parent=window, title=f"Localizar {tool_name}",
                    filetypes=[(f"Executável {expected}", expected), ("Executáveis", "*.exe"), ("Todos", "*.*")],
                )
                if chosen:
                    path_vars[tool_name].set(chosen)

            ttk.Button(body, text="Procurar...", command=browse).grid(row=row + 1, column=3, padx=(8, 0))
            if name == "Tesseract":
                languages = self.tesseract_languages()
                language_text = (
                    "Idiomas disponíveis: " + ", ".join(sorted(languages))
                    if languages else "Idiomas disponíveis: não foi possível consultar"
                )
                ttk.Label(body, text=language_text, foreground="#555555").grid(
                    row=row + 2, column=0, columnspan=3, sticky="w", pady=(2, 0)
                )
                guide = (
                    "O OCR torna pesquisável o texto de páginas digitalizadas e usa um programa de terceiros. "
                    "Instale o Tesseract-OCR. Depois, baixe por.traineddata e coloque o arquivo na pasta "
                    "tessdata para reconhecer texto em português. Se o caminho acima ficar vazio depois da instalação, "
                    "clique em Procurar, selecione tesseract.exe e clique em Salvar."
                )
            else:
                guide = (
                    "A compactação de PDF usa o Ghostscript, um programa de terceiros. "
                    "Na página de download, escolha Windows (64 bit), baixe o instalador na coluna AGPL e execute-o. "
                    "Se o caminho acima ficar vazio depois da instalação, clique em Procurar, "
                    "selecione gswin64c.exe na pasta bin do Ghostscript e clique em Salvar."
                )
            guide_row = row + (3 if name == "Tesseract" else 2)
            ttk.Label(body, text=guide, wraplength=650, justify="left").grid(
                row=guide_row, column=0, columnspan=4, sticky="w", pady=(5, 5)
            )
            download_links = ttk.Frame(body)
            download_links.grid(
                row=guide_row + 1,
                column=0, columnspan=4, sticky="w", pady=(0, 10),
            )
            for label, url, tip in definition["downloads"]:
                link = ttk.Button(download_links, text=label, cursor="hand2",
                                  command=lambda destination=url: webbrowser.open(destination))
                link.pack(side="left", padx=(0, 8))
                self.attach_widget_tooltip(link, tip)
            if name == "Tesseract":
                tessdata_button = ttk.Button(download_links, text="Abrir pasta tessdata", state="disabled")
                tessdata_button.pack(side="left")
                self.attach_widget_tooltip(
                    tessdata_button, "Abre a pasta onde o Tesseract lê os arquivos de idioma. "
                    "O Tesseract precisa estar instalado."
                )

                def tesseract_path():
                    value = path_vars["Tesseract"].get().strip()
                    if not value:
                        value = self.find_optional_tools().get("Tesseract") or ""
                    if value and Path(value).name.lower() in {"tesseract.exe", "tesseract"} and Path(value).is_file():
                        return Path(value)
                    return None

                def refresh_tessdata_button(*_args):
                    tessdata_button.configure(state="normal" if tesseract_path() else "disabled")

                def open_tessdata():
                    executable = tesseract_path()
                    if executable is None:
                        refresh_tessdata_button()
                        return
                    configured = os.environ.get("TESSDATA_PREFIX")
                    folder = Path(configured) if configured else executable.parent / "tessdata"
                    try:
                        if not folder.is_dir():
                            raise FileNotFoundError(folder)
                        os.startfile(folder)
                    except OSError:
                        messagebox.showwarning("Pasta tessdata", f"Não foi possível abrir esta pasta:\n\n{folder}",
                                               parent=window)

                tessdata_button.configure(command=open_tessdata)
                path_vars["Tesseract"].trace_add("write", refresh_tessdata_button)
                window.bind("<FocusIn>", lambda _event: refresh_tessdata_button())
                refresh_tessdata_button()

        buttons = ttk.Frame(body)
        buttons.grid(row=first_row + len(definitions) * 5, column=0, columnspan=4, sticky="e")

        def close_window() -> None:
            self.settings_window = None
            window.destroy()

        def save_settings() -> None:
            invalid = [name for name, variable in path_vars.items() if variable.get().strip() and not Path(variable.get().strip()).is_file()]
            if invalid:
                messagebox.showerror(
                    "Caminho inválido", "Não foi possível encontrar:\n\n" + "\n".join(invalid), parent=window
                )
                return
            values = {name: variable.get().strip() for name, variable in path_vars.items() if variable.get().strip()}
            try:
                write_json_atomically(self.settings_path, values)
            except OSError as exc:
                messagebox.showerror("Configurações", f"Não foi possível salvar as configurações.\n\n{exc}", parent=window)
                return
            self.saved_tool_paths = values
            self.optional_tools = self.find_optional_tools()
            close_window()
            missing = [name for name, path in self.optional_tools.items() if not path]
            if missing:
                messagebox.showwarning(
                    "Configurações salvas",
                    "Configurações salvas. Ainda não localizado:\n\n" + "\n".join(missing), parent=self.root,
                )
            else:
                messagebox.showinfo("Configurações salvas", "Os dois programas opcionais foram localizados.", parent=self.root)

        ttk.Button(buttons, text="Cancelar", command=close_window).pack(side="left", padx=(0, 7))
        ttk.Button(buttons, text="Salvar", command=save_settings).pack(side="left")
        body.columnconfigure(1, weight=1)
        window.protocol("WM_DELETE_WINDOW", close_window)
        window.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - window.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - window.winfo_height()) // 2
        window.geometry(f"+{max(0, x)}+{max(0, y)}")

    def show_add_menu(self) -> None:
        if not self.pages:
            self.add_pdf(0)
            return
        menu = tk.Menu(self.root, tearoff=False)
        menu.add_command(label="Adicionar no início", command=lambda: self.add_pdf(0))
        tips = {0: "Insere os PDFs antes de todas as páginas atuais."}
        if len(self.pages) > 1 and self.selected:
            menu.add_command(label="Inserir antes", command=lambda: self.add_pdf(min(self.selected)))
            menu.add_command(label="Inserir após", command=lambda: self.add_pdf(max(self.selected) + 1))
            tips[1] = "Insere os PDFs antes da primeira página selecionada."
            tips[2] = "Insere os PDFs depois da última página selecionada."
        menu.add_command(label="Adicionar no final", command=lambda: self.add_pdf(len(self.pages)))
        tips[menu.index("end")] = "Acrescenta os PDFs depois de todas as páginas atuais."
        self.attach_menu_tooltips(menu, tips)
        self.post_menu(menu, self.add_button)

    def show_add_image_menu(self) -> None:
        if not self.pages:
            self.choose_images(0)
            return
        menu = tk.Menu(self.root, tearoff=False)
        menu.add_command(label="Adicionar no início", command=lambda: self.choose_images(0))
        tips = {0: "Insere as imagens antes de todas as páginas atuais."}
        if len(self.pages) > 1 and self.selected:
            menu.add_command(label="Inserir antes", command=lambda: self.choose_images(min(self.selected)))
            menu.add_command(label="Inserir após", command=lambda: self.choose_images(max(self.selected) + 1))
            tips[1] = "Insere as imagens antes da primeira página selecionada."
            tips[2] = "Insere as imagens depois da última página selecionada."
        menu.add_command(label="Adicionar no final", command=lambda: self.choose_images(len(self.pages)))
        tips[menu.index("end")] = "Acrescenta as imagens depois de todas as páginas atuais."
        self.attach_menu_tooltips(menu, tips)
        self.post_menu(menu, self.add_image_button)

    def choose_images(self, insert_at: int) -> None:
        paths = filedialog.askopenfilenames(
            parent=self.root,
            title="Adicionar imagens",
            filetypes=[
                ("Imagens compatíveis", "*.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp"),
                ("JPEG", "*.jpg *.jpeg"),
                ("PNG", "*.png"),
                ("TIFF", "*.tif *.tiff"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not paths:
            return
        self.loading = True
        self.update_controls()
        self.status_var.set("Verificando dimensões das imagens...")
        threading.Thread(
            target=self.inspect_images_worker,
            args=([Path(path) for path in paths], insert_at),
            daemon=True,
            name="image-inspector",
        ).start()

    def inspect_images_worker(self, paths: list[Path], insert_at: int) -> None:
        images: list[tuple[Path, int, int]] = []
        errors: list[str] = []
        for path in paths:
            try:
                pixmap = fitz.Pixmap(path)
                images.append((path, pixmap.width, pixmap.height))
                del pixmap
            except Exception as exc:
                errors.append(f"{path.name}: {exc}")
        self.events.put(("images_inspected", (insert_at, images, errors)))

    def image_options_dialog(
        self, images: list[tuple[Path, int, int]]
    ) -> dict[str, object] | None:
        unsafe_original = any(
            width * height > MAX_ORIGINAL_PIXELS
            or width > MAX_ORIGINAL_DIMENSION
            or height > MAX_ORIGINAL_DIMENSION
            for _path, width, height in images
        )
        result: dict[str, object] | None = None
        window = tk.Toplevel(self.root)
        window.title("Opções para adicionar imagens")
        window.resizable(False, False)
        window.transient(self.root)
        window.grab_set()

        body = ttk.Frame(window, padding=14)
        body.pack(fill="both", expand=True)
        mode = tk.StringVar(value="all" if unsafe_original else "original")
        size_name = tk.StringVar(value="A4 (retrato)")
        custom_width = tk.StringVar(value="210")
        custom_height = tk.StringVar(value="297")
        apply_ocr = tk.BooleanVar(value=False)

        original_radio = ttk.Radiobutton(body, text="Manter o tamanho original", variable=mode, value="original")
        original_radio.grid(row=0, column=0, columnspan=3, sticky="w", pady=3)
        ttk.Radiobutton(body, text="Redimensionar todas para", variable=mode, value="all").grid(
            row=1, column=0, columnspan=3, sticky="w", pady=3
        )
        ttk.Radiobutton(body, text="Redimensionar as maiores que", variable=mode, value="larger").grid(
            row=2, column=0, columnspan=3, sticky="w", pady=3
        )
        if unsafe_original:
            original_radio.configure(state="disabled")
            ttk.Label(
                body,
                text="Tamanho original indisponível: ao menos uma imagem excede o limite seguro de 40 MP ou 15.000 px.",
                foreground="#b3261e",
                wraplength=520,
            ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(4, 8))

        ttk.Label(body, text="Tamanho da página:").grid(row=4, column=0, sticky="w", pady=(8, 4))
        sizes = list(PAGE_SIZES_MM) + ["Personalizado"]
        size_combo = ttk.Combobox(body, textvariable=size_name, values=sizes, state="readonly", width=28)
        size_combo.grid(row=4, column=1, columnspan=2, sticky="w", padx=(8, 0), pady=(8, 4))

        custom_frame = ttk.Frame(body)
        custom_frame.grid(row=5, column=0, columnspan=3, sticky="w", pady=5)
        ttk.Label(custom_frame, text="Largura (mm):").pack(side="left")
        width_entry = ttk.Entry(custom_frame, textvariable=custom_width, width=9)
        width_entry.pack(side="left", padx=(5, 12))
        ttk.Label(custom_frame, text="Altura (mm):").pack(side="left")
        height_entry = ttk.Entry(custom_frame, textvariable=custom_height, width=9)
        height_entry.pack(side="left", padx=(5, 0))

        def valid_number(proposed: str) -> bool:
            if proposed == "":
                return True
            normalized = proposed.replace(",", ".")
            return normalized.count(".") <= 1 and normalized.replace(".", "", 1).isdigit()

        validation = (window.register(valid_number), "%P")
        width_entry.configure(validate="key", validatecommand=validation)
        height_entry.configure(validate="key", validatecommand=validation)
        ttk.Checkbutton(body, text="Aplicar OCR", variable=apply_ocr).grid(
            row=6, column=0, columnspan=3, sticky="w", pady=(10, 4)
        )
        ttk.Label(
            body, text="O OCR será processado somente ao exportar o PDF.", foreground="#666666"
        ).grid(row=7, column=0, columnspan=3, sticky="w")

        def update_fields(*_args) -> None:
            resizing = mode.get() != "original"
            size_combo.configure(state="readonly" if resizing else "disabled")
            custom = resizing and size_name.get() == "Personalizado"
            width_entry.configure(state="normal" if custom else "disabled")
            height_entry.configure(state="normal" if custom else "disabled")

        mode.trace_add("write", update_fields)
        size_name.trace_add("write", update_fields)
        update_fields()

        def confirm() -> None:
            nonlocal result
            width_mm = height_mm = None
            if mode.get() != "original":
                if size_name.get() == "Personalizado":
                    try:
                        width_mm = float(custom_width.get().replace(",", "."))
                        height_mm = float(custom_height.get().replace(",", "."))
                    except ValueError:
                        messagebox.showwarning("Tamanho inválido", "Informe largura e altura numéricas.", parent=window)
                        return
                    if not (0 < width_mm <= MAX_CUSTOM_MM and 0 < height_mm <= MAX_CUSTOM_MM):
                        messagebox.showwarning(
                            "Tamanho inválido",
                            f"Largura e altura devem ser maiores que zero e ter no máximo {MAX_CUSTOM_MM:g} mm.",
                            parent=window,
                        )
                        return
                else:
                    width_mm, height_mm = PAGE_SIZES_MM[size_name.get()]
            result = {
                "mode": mode.get(), "size_name": size_name.get(),
                "width_mm": width_mm, "height_mm": height_mm, "ocr": apply_ocr.get(),
            }
            window.destroy()

        buttons = ttk.Frame(body)
        buttons.grid(row=8, column=0, columnspan=3, sticky="e", pady=(12, 0))
        ttk.Button(buttons, text="Cancelar", command=window.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(buttons, text="Adicionar", command=confirm).pack(side="right")
        window.protocol("WM_DELETE_WINDOW", window.destroy)
        window.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - window.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - window.winfo_height()) // 2
        window.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.root.wait_window(window)
        return result

    def load_images_worker(
        self, images: list[tuple[Path, int, int]], insert_at: int, settings: dict[str, object]
    ) -> None:
        loaded: list[PdfPage] = []
        errors: list[str] = []
        for path, width, height in images:
            try:
                with fitz.open(path) as document:
                    page = document[0]
                    rect = page.rect
                    scale = min(THUMBNAIL_WIDTH / rect.width, THUMBNAIL_HEIGHT / rect.height)
                    pixmap = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                    loaded.append(PdfPage(
                        source=path, original_page=1, thumbnail=pixmap.tobytes("png"),
                        source_kind="image", image_width=width, image_height=height,
                        resize_mode=str(settings["mode"]),
                        page_width_mm=settings["width_mm"], page_height_mm=settings["height_mm"],
                        ocr=bool(settings["ocr"]),
                    ))
            except Exception as exc:
                errors.append(f"{path.name}: {exc}")
        self.events.put(("images_loaded", (insert_at, loaded, errors)))

    def add_pdf(self, insert_at: int | None = None) -> None:
        if self.loading:
            return
        paths = filedialog.askopenfilenames(
            parent=self.root,
            title="Adicionar um ou mais PDFs",
            filetypes=[("Arquivos PDF", "*.pdf")],
        )
        if not paths:
            return

        if insert_at is None:
            insert_at = len(self.pages)
        self.loading = True
        self.add_button.configure(state="disabled")
        self.add_image_button.configure(state="disabled")
        self.status_var.set("Carregando PDF e criando miniaturas...")
        threading.Thread(
            target=self.load_pdfs_worker,
            args=([Path(path) for path in paths], insert_at),
            daemon=True,
            name="pdf-thumbnail-loader",
        ).start()

    def show_remove_menu(self) -> None:
        menu = tk.Menu(self.root, tearoff=False)
        selection_state = "normal" if self.selected else "disabled"
        menu.add_command(
            label="Remover página", image=self.icons["remove-page-menu"], compound="left",
            state=selection_state, command=self.remove_selected,
        )
        menu.add_command(
            label="Remover PDF", image=self.icons["remove-pdf"], compound="left",
            state=selection_state, command=self.remove_selected_pdfs,
        )
        menu.add_separator()
        menu.add_command(
            label="Limpar tudo", image=self.icons["clear-all"], compound="left", command=self.clear_pages
        )
        self.attach_menu_tooltips(menu, {
            0: "Remove somente as páginas selecionadas do painel.",
            1: "Remove todas as páginas dos arquivos relacionados à seleção.",
            3: "Remove todas as páginas do espaço de trabalho.",
        })
        self.post_menu(menu, self.remove_button)

    def show_tools_menu(self) -> None:
        menu = tk.Menu(self.root, tearoff=False)
        pages_state = "normal" if self.pages else "disabled"
        selection_state = "normal" if self.selected else "disabled"
        preview_state = "normal" if len(self.selected) == 1 else "disabled"
        menu.add_command(
            label="Reordenar páginas selecionadas",
            image=self.icons["reorder"], compound="left",
            state=selection_state,
            command=self.reorder_selected_pages,
        )
        menu.add_separator()
        menu.add_command(
            label="Girar para a esquerda", image=self.icons["rotate-left"], compound="left",
            state=pages_state,
            command=lambda: self.transform_pages("left"),
        )
        menu.add_command(
            label="Girar para a direita", image=self.icons["rotate-right"], compound="left",
            state=pages_state,
            command=lambda: self.transform_pages("right"),
        )
        menu.add_command(
            label="Espelhar", image=self.icons["mirror"], compound="left",
            state=pages_state,
            command=lambda: self.transform_pages("mirror"),
        )
        menu.add_command(
            label="Marcar/Desmarcar OCR", image=self.icons["ocr"], compound="left",
            state=pages_state, command=self.toggle_ocr,
        )
        menu.add_separator()
        menu.add_command(
            label="Selecionar tudo", image=self.icons["select-all"], compound="left",
            state=pages_state, command=self.select_all,
        )
        menu.add_command(
            label="Selecionar páginas do PDF",
            image=self.icons["select-pdf"], compound="left",
            state=selection_state,
            command=self.select_pdf_pages,
        )
        menu.add_command(
            label="Limpar seleção", image=self.icons["clear-selection"], compound="left",
            state=selection_state, command=self.clear_selection,
        )
        menu.add_command(
            label="Visualizar página", image=self.icons["view"], compound="left",
            state=preview_state, command=self.preview_selected_page,
        )
        help_texts = {
            0: "Ordena somente as páginas selecionadas de cada PDF nos lugares que elas já ocupam. As demais páginas permanecem nas lacunas.",
        }
        help_texts.update({
            2: "Gira as páginas selecionadas 90° para a esquerda; sem seleção, gira todas.",
            3: "Gira as páginas selecionadas 90° para a direita; sem seleção, gira todas.",
            4: "Espelha horizontalmente as páginas selecionadas; sem seleção, espelha todas.",
            5: "Alterna a marca de OCR nas páginas selecionadas; sem seleção, aplica a todas.",
            7: "Seleciona todas as páginas do painel.",
            8: "Seleciona todas as páginas dos PDFs presentes na seleção atual.",
            9: "Remove todas as marcas de seleção sem alterar as páginas.",
            10: "Abre a única página selecionada em tamanho maior.",
        })
        menu.add_separator()
        menu.add_command(
            label="Reabrir sessão anterior",
            state="normal" if self.can_reopen_previous_session() else "disabled",
            command=self.reopen_previous_session,
        )
        help_texts[menu.index("end")] = "Restaura as páginas e os ajustes da última sessão fechada normalmente."
        self.attach_menu_tooltips(menu, help_texts)
        self.post_menu(menu, self.tools_button)

    def show_export_dialog(self) -> None:
        if not self.pages or self.loading:
            return
        window = tk.Toplevel(self.root)
        window.title("Exportar PDF")
        window.resizable(False, False)
        window.transient(self.root)
        window.grab_set()
        body = ttk.Frame(window, padding=14)
        body.pack(fill="both", expand=True)

        selection_is_partial = bool(self.selected) and len(self.selected) < len(self.pages)
        scope = tk.StringVar(value="all")
        output_mode = tk.StringVar(value="single")
        compress = tk.BooleanVar(value=False)
        compression_level = tk.StringVar(value="moderate")

        row = 0
        if selection_is_partial:
            scope_group = ttk.LabelFrame(body, text="Páginas", padding=10)
            scope_group.grid(row=row, column=0, sticky="ew", pady=(0, 10))
            ttk.Radiobutton(
                scope_group, text="Exportar apenas páginas selecionadas",
                variable=scope, value="selected",
            ).pack(anchor="w", pady=2)
            ttk.Radiobutton(
                scope_group, text="Exportar todas as páginas",
                variable=scope, value="all",
            ).pack(anchor="w", pady=2)
            row += 1

        file_group = ttk.LabelFrame(body, text="Arquivos de saída", padding=10)
        file_group.grid(row=row, column=0, sticky="ew", pady=(0, 10))
        ttk.Radiobutton(
            file_group, text="Exportar para um arquivo PDF",
            variable=output_mode, value="single",
        ).pack(anchor="w", pady=2)
        ttk.Radiobutton(
            file_group, text="Exportar cada página em um PDF separado",
            variable=output_mode, value="separate",
        ).pack(anchor="w", pady=2)
        ttk.Radiobutton(
            file_group, text="Exportar cada página em um arquivo de imagem",
            variable=output_mode, value="images",
        ).pack(anchor="w", pady=2)
        row += 1

        compression_group = ttk.LabelFrame(body, text="Compactação", padding=10)
        compression_group.grid(row=row, column=0, sticky="ew", pady=(0, 10))
        compress_button = ttk.Checkbutton(compression_group, text="Compactar PDF", variable=compress)
        compress_button.pack(anchor="w", pady=(0, 5))
        levels = ttk.Frame(compression_group)
        levels.pack(anchor="w")
        level_buttons = []
        for text, value in (("Leve", "light"), ("Moderada", "moderate"), ("Avançada", "advanced")):
            button = ttk.Radiobutton(levels, text=text, variable=compression_level, value=value)
            button.pack(side="left", padx=(0, 12))
            level_buttons.append(button)
        estimate_var = tk.StringVar()
        ttk.Label(compression_group, textvariable=estimate_var).pack(anchor="w", pady=(8, 0))
        row += 1

        def scoped_pages() -> list[PdfPage]:
            if scope.get() == "selected":
                return [self.pages[index] for index in sorted(self.selected)]
            return list(self.pages)

        def estimated_source_bytes() -> float:
            total = 0.0
            for page in scoped_pages():
                try:
                    size = page.source.stat().st_size
                except OSError:
                    continue
                total += size if page.source_kind == "image" else size / max(1, page.source_page_count)
            return total

        def update_export_options(*_args) -> None:
            exporting_images = output_mode.get() == "images"
            can_compress = not exporting_images and bool(self.optional_tools.get("Ghostscript"))
            if not can_compress and compress.get():
                compress.set(False)
                return
            compress_button.configure(state="normal" if can_compress else "disabled")
            enabled = compress.get() and can_compress
            for button in level_buttons:
                button.configure(state="normal" if enabled else "disabled")
            if not enabled:
                estimate_var.set("Estimativa de compactação: —" if exporting_images or can_compress
                                 else "Compactação opcional: configure o Ghostscript para habilitar.")
                return
            multiplier = {"light": 0.85, "moderate": 0.65, "advanced": 0.45}[compression_level.get()]
            estimate_mb = estimated_source_bytes() * multiplier / (1024 * 1024)
            reduction = round((1 - multiplier) * 100)
            estimate_var.set(
                f"Estimativa aproximada: {estimate_mb:.2f} MB ({reduction}% de redução)"
            )

        compress.trace_add("write", update_export_options)
        compression_level.trace_add("write", update_export_options)
        scope.trace_add("write", update_export_options)
        output_mode.trace_add("write", update_export_options)
        update_export_options()

        def choose_destination() -> None:
            exporting_images = output_mode.get() == "images"
            if exporting_images:
                title = "Escolher nome-base das imagens"
                default_extension = ".png"
                file_types = [
                    ("Imagem PNG", "*.png"),
                    ("Imagem JPEG", "*.jpg *.jpeg"),
                ]
                initial_file = "resultado.png"
            else:
                title = "Salvar PDF" if output_mode.get() == "single" else "Escolher nome-base dos PDFs"
                default_extension = ".pdf"
                file_types = [("Arquivo PDF", "*.pdf")]
                initial_file = "resultado.pdf"
            destination = filedialog.asksaveasfilename(
                parent=window, title=title, defaultextension=default_extension,
                filetypes=file_types, initialfile=initial_file,
            )
            if not destination:
                return
            if exporting_images and Path(destination).suffix.lower() not in {".png", ".jpg", ".jpeg"}:
                messagebox.showerror(
                    "Formato de imagem inválido", "Escolha o formato PNG ou JPEG.", parent=window
                )
                return
            pages_to_export = scoped_pages()
            needs_ocr = not exporting_images and any(page.ocr for page in pages_to_export)
            ocr_issue = None
            if needs_ocr:
                import importlib.util
                if importlib.util.find_spec("ocrmypdf") is None:
                    ocr_issue = "OCRmyPDF não encontrado. Ao rodar pelo código-fonte, instale requirements-ocr.txt."
                elif not self.optional_tools.get("Tesseract"):
                    ocr_issue = "Tesseract não localizado. Selecione tesseract.exe em Configurações."
                else:
                    languages = self.tesseract_languages()
                    if languages is None:
                        ocr_issue = "Não foi possível consultar os idiomas do Tesseract."
                    elif "por" not in languages:
                        ocr_issue = "O Tesseract não tem o idioma português (por) instalado."
            if ocr_issue and not messagebox.askyesno(
                "OCR indisponível", f"{ocr_issue}\n\nExportar sem OCR desta vez?", parent=window,
            ):
                return
            if not exporting_images and compress.get() and not self.optional_tools.get("Ghostscript"):
                messagebox.showerror("Compactação indisponível", "Ghostscript não foi encontrado no PATH.", parent=window)
                return
            export_settings = {
                "output_mode": output_mode.get(),
                "run_ocr": needs_ocr and ocr_issue is None,
                "compress": compress.get(),
                "compression_level": compression_level.get(),
                "image_extension": Path(destination).suffix.lower() if exporting_images else None,
            }
            window.destroy()
            self.start_export(pages_to_export, Path(destination), export_settings)

        buttons = ttk.Frame(body)
        buttons.grid(row=row, column=0, sticky="e")
        cancel_button = ttk.Button(
            buttons, text="Cancelar", image=self.icons["cancel"], compound="left", command=window.destroy
        )
        cancel_button.pack(side="left", padx=(0, 7))
        export_dialog_button = ttk.Button(
            buttons, text="Exportar", image=self.icons["export"], compound="left", command=choose_destination
        )
        export_dialog_button.pack(side="left")
        self.attach_widget_tooltip(cancel_button, "Fecha esta janela sem escolher um destino.")
        self.attach_widget_tooltip(export_dialog_button, "Escolhe onde os arquivos exportados serão salvos.")

        window.protocol("WM_DELETE_WINDOW", window.destroy)
        window.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - window.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - window.winfo_height()) // 2
        window.geometry(f"+{max(0, x)}+{max(0, y)}")

    def start_export(self, pages: list[PdfPage], destination: Path, settings: dict[str, object]) -> None:
        missing = sorted({str(page.source) for page in pages if not page.source.is_file()})
        if missing:
            messagebox.showerror(
                "Arquivos de origem ausentes",
                "A exportação não pode começar porque estes arquivos não foram encontrados:\n\n"
                + "\n".join(missing),
                parent=self.root,
            )
            return
        self.export_cancel_event.clear()
        self.export_process = None
        self.loading = True
        self.update_controls()
        self.status_var.set("Preparando a exportação...")
        self.show_export_progress()
        settings = {**settings, "originals": {item.source.resolve() for item in self.pages}}
        threading.Thread(
            target=self.export_worker,
            args=(list(pages), destination, dict(settings)),
            daemon=True,
            name="pdf-exporter",
        ).start()

    def show_export_progress(self) -> None:
        window = tk.Toplevel(self.root)
        self.export_progress_window = window
        window.title("Exportando PDF")
        window.resizable(False, False)
        window.transient(self.root)
        window.grab_set()
        body = ttk.Frame(window, padding=18)
        body.pack(fill="both", expand=True)
        self.export_progress_var = tk.StringVar(value="Preparando a exportação...")
        ttk.Label(body, textvariable=self.export_progress_var, width=58, anchor="w").pack(fill="x")
        progress = ttk.Progressbar(body, mode="indeterminate", length=440)
        progress.pack(fill="x", pady=(12, 14))
        progress.start(12)
        cancel_button = ttk.Button(
            body, text="Cancelar", image=self.icons["cancel"], compound="left",
            command=lambda: self.cancel_export(cancel_button),
        )
        cancel_button.pack(anchor="e")
        self.attach_widget_tooltip(cancel_button, "Interrompe a exportação e descarta os resultados temporários.")
        window.protocol("WM_DELETE_WINDOW", lambda: None)
        window.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - window.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - window.winfo_height()) // 2
        window.geometry(f"+{max(0, x)}+{max(0, y)}")

    def cancel_export(self, button: ttk.Button) -> None:
        if self.export_cancel_event.is_set():
            return
        self.export_cancel_event.set()
        button.configure(state="disabled")
        if self.export_progress_var:
            self.export_progress_var.set("Cancelando... aguarde a finalização da etapa atual.")
        self.status_var.set("Cancelando exportação...")
        process = self.export_process
        if process and process.poll() is None:
            try:
                process.terminate()
            except OSError:
                pass

    def close_export_progress(self) -> None:
        window = self.export_progress_window
        self.export_progress_window = None
        self.export_progress_var = None
        self.export_process = None
        if window and window.winfo_exists():
            try:
                window.grab_release()
            except tk.TclError:
                pass
            window.destroy()

    def export_worker(self, pages: list[PdfPage], destination: Path, settings: dict[str, object]) -> None:
        try:
            with tempfile.TemporaryDirectory(prefix="pdf-tools-") as temp_name:
                temp_dir = Path(temp_name)
                prepared: list[Path] = []
                groups = [pages] if settings["output_mode"] == "single" else [[page] for page in pages]
                total = len(groups)
                for number, group in enumerate(groups, start=1):
                    self.check_export_cancelled()
                    output_is_image = settings["output_mode"] == "images"
                    action = "Preparando imagem" if output_is_image else "Montando PDF"
                    self.events.put(("progress", f"{action} {number} de {total}..."))
                    assembled = temp_dir / f"assembled-{number}.pdf"
                    self.build_export_pdf(group, assembled)
                    if output_is_image:
                        extension = str(settings["image_extension"])
                        final_temp = temp_dir / f"final-{number}{extension}"
                        self.render_pdf_page_image(assembled, final_temp)
                        prepared.append(final_temp)
                        continue
                    current = assembled
                    ocr_pages = [index for index, page in enumerate(group, start=1) if page.ocr]
                    if ocr_pages and settings.get("run_ocr", True):
                        self.events.put(("progress", f"Aplicando OCR no PDF {number} de {total}..."))
                        ocr_output = temp_dir / f"ocr-{number}.pdf"
                        self.apply_ocr(current, ocr_output, ocr_pages)
                        current = ocr_output
                    if settings["compress"]:
                        self.events.put(("progress", f"Compactando PDF {number} de {total}..."))
                        compressed = temp_dir / f"compressed-{number}.pdf"
                        self.compress_pdf(current, compressed, str(settings["compression_level"]))
                        if compressed.exists() and compressed.stat().st_size < current.stat().st_size:
                            current = compressed
                    final_temp = temp_dir / f"final-{number}.pdf"
                    shutil.copy2(current, final_temp)
                    prepared.append(final_temp)

                self.check_export_cancelled()
                destination.parent.mkdir(parents=True, exist_ok=True)
                if settings["output_mode"] == "single":
                    destinations = [destination]
                else:
                    destinations = self.separate_output_paths(destination, len(prepared))

                originals = settings.get("originals", {item.source.resolve() for item in pages})
                for target in destinations:
                    if target.resolve() in originals or (
                        target.exists() and any(target.samefile(source) for source in originals if source.exists())
                    ):
                        raise ValueError("Escolha outro nome para preservar o arquivo original.")

                for source, target in zip(prepared, destinations):
                    self.check_export_cancelled()
                    self.atomic_copy(source, target)
                total_bytes = sum(path.stat().st_size for path in destinations)
                self.events.put(("export_done", (destinations, total_bytes, settings["output_mode"])))
        except ExportCancelled:
            self.events.put(("export_cancelled", None))
        except Exception as exc:
            self.events.put(("export_error", str(exc)))

    def check_export_cancelled(self) -> None:
        if self.export_cancel_event.is_set():
            raise ExportCancelled()

    def build_export_pdf(self, pages: list[PdfPage], output: Path) -> None:
        document = fitz.open()
        try:
            for item in pages:
                self.check_export_cancelled()
                if not item.source.is_file():
                    raise FileNotFoundError(f"O arquivo de origem desapareceu: {item.source}")
                if item.scan_quad is not None:
                    self.append_scanned_page(document, item)
                elif item.source_kind == "pdf" and not item.mirrored and item.page_filter == "none":
                    with fitz.open(item.source) as source:
                        source_index = item.original_page - 1
                        if not 0 <= source_index < len(source):
                            raise ValueError(f"Página inexistente em {item.source.name}: {item.original_page}")
                        document.insert_pdf(source, from_page=source_index, to_page=source_index)
                    output_page = document[-1]
                    output_page.set_rotation((output_page.rotation + item.rotation) % 360)
                else:
                    self.append_raster_page(document, item)
            document.save(output, garbage=4, deflate=True)
        finally:
            document.close()
        self.validate_pdf(output, len(pages))

    @staticmethod
    def scan_dimensions(quad: ScanQuad, width: float, height: float) -> tuple[float, float]:
        tl, tr, br, bl = ((x * width, y * height) for x, y in quad)
        return (
            max(math.dist(tl, tr), math.dist(bl, br)),
            max(math.dist(tl, bl), math.dist(tr, br)),
        )

    @staticmethod
    def render_scan(page, item: PdfPage, quad: ScanQuad, scale: float):
        cv2, np = scan_dependencies()
        scale = min(scale, math.sqrt(24_000_000 / page.rect.get_area()))
        matrix = fitz.Matrix(scale, scale).prerotate(item.rotation)
        if item.mirrored:
            matrix.prescale(-1, 1)
        pixmap = page.get_pixmap(matrix=matrix, colorspace=fitz.csRGB, alpha=False)

        oriented = item.orient_scan_quad(quad)
        points = np.array(
            [(x * pixmap.width, y * pixmap.height) for x, y in oriented],
            dtype=np.float32,
        )
        width, height = page.rect.width, page.rect.height
        if item.rotation % 180:
            width, height = height, width
        width, height = PdfToolsApp.scan_dimensions(oriented, width, height)
        scale = min(scale, math.sqrt(24_000_000 / (width * height)))
        result_width, result_height = max(2, round(width * scale)), max(2, round(height * scale))
        target = np.array(
            [(0, 0), (result_width, 0), (result_width, result_height), (0, result_height)],
            dtype=np.float32,
        )
        matrix = cv2.getPerspectiveTransform(points, target)
        rgb = np.frombuffer(pixmap.samples, dtype=np.uint8).reshape(pixmap.height, pixmap.width, 3)
        result = cv2.warpPerspective(
            rgb, matrix, (result_width, result_height), borderMode=cv2.BORDER_CONSTANT,
            borderValue=(255, 255, 255),
        )
        scan = fitz.Pixmap(fitz.csRGB, result_width, result_height, result.tobytes(), False)
        return scan, width, height

    def append_scanned_page(self, output, item: PdfPage) -> None:
        quad = item.scan_quad
        if quad is None:
            raise ValueError("A página não tem recorte definido.")
        with fitz.open(item.source) as source:
            scan, width, height = self.render_scan(source[item.original_page - 1], item, quad, 300 / 72)
        self.check_export_cancelled()
        page = output.new_page(width=width, height=height)
        page.insert_image(page.rect, pixmap=apply_page_filter(scan, item.page_filter, item.filter_intensity))

    def append_raster_page(self, output: object, item: PdfPage) -> None:
        with fitz.open(item.source) as source:
            source_page = source.load_page(item.original_page - 1)
            rect = source_page.rect
            render_scale = 1
            if item.page_filter != "none":
                render_scale = min(300 / 72, math.sqrt(24_000_000 / rect.get_area()))
            matrix = fitz.Matrix(render_scale, render_scale)
            if item.mirrored:
                matrix.prescale(-1, 1)
            pixmap = source_page.get_pixmap(matrix=matrix, colorspace=fitz.csRGB, alpha=False)
            pixmap = apply_page_filter(pixmap, item.page_filter, item.filter_intensity)
            image_data = pixmap.tobytes("png")

        if item.source_kind == "image":
            pixel_width = item.image_width or pixmap.width / render_scale
            pixel_height = item.image_height or pixmap.height / render_scale
            width, height = pixel_width * 72 / 96, pixel_height * 72 / 96
            requested_width = (item.page_width_mm or 210.0) * 72 / 25.4
            requested_height = (item.page_height_mm or 297.0) * 72 / 25.4
            if item.resize_mode == "all" or (
                item.resize_mode == "larger" and (width > requested_width or height > requested_height)
            ):
                width, height = requested_width, requested_height
        else:
            width, height = rect.width, rect.height

        page = output.new_page(width=width, height=height)
        scale = min(width / pixmap.width, height / pixmap.height)
        drawn_width, drawn_height = pixmap.width * scale, pixmap.height * scale
        image_rect = fitz.Rect(
            (width - drawn_width) / 2, (height - drawn_height) / 2,
            (width + drawn_width) / 2, (height + drawn_height) / 2,
        )
        page.insert_image(image_rect, stream=image_data)
        page.set_rotation(item.rotation % 360)

    def render_pdf_page_image(self, source: Path, output: Path) -> None:
        self.check_export_cancelled()
        with fitz.open(source) as document:
            pixmap = document[0].get_pixmap(dpi=200, alpha=False)
            pixmap.save(output)
        if not output.is_file() or output.stat().st_size == 0:
            raise RuntimeError(f"Não foi possível gerar a imagem {output.name}.")

    def apply_ocr(self, source: Path, output: Path, page_numbers: list[int]) -> None:
        if getattr(sys, "frozen", False):
            command = [
                sys.executable, "--internal-ocr", str(source), str(output),
                ",".join(map(str, page_numbers)),
            ]
        else:
            command = [
                sys.executable, "-m", "ocrmypdf", "--force-ocr",
                "--pages", ",".join(map(str, page_numbers)), "-l", "por",
                "--output-type", "pdf", str(source), str(output),
            ]
        environment = os.environ.copy()
        configured_directories = [
            str(Path(executable).parent)
            for executable in self.optional_tools.values()
            if executable
        ]
        if configured_directories:
            environment["PATH"] = os.pathsep.join(configured_directories) + os.pathsep + environment.get("PATH", "")
        returncode, stdout, stderr = self.run_export_process(command, environment)
        if returncode:
            detail = (stderr or stdout or "erro desconhecido").strip()
            raise RuntimeError("OCRmyPDF não conseguiu processar o arquivo:\n" + detail[-1800:])
        self.validate_pdf(output)

    def tesseract_languages(self) -> set[str] | None:
        executable = self.optional_tools.get("Tesseract")
        if not executable:
            return None
        try:
            result = subprocess.run(
                [executable, "--list-langs"], capture_output=True, text=True, timeout=12,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except (OSError, subprocess.SubprocessError):
            return None
        if result.returncode:
            return None
        lines = (result.stdout or "").splitlines()
        return {line.strip() for line in lines if line.strip() and not line.startswith("List of available")}

    def compress_pdf(self, source: Path, output: Path, level: str) -> None:
        ghostscript = self.optional_tools.get("Ghostscript")
        if not ghostscript:
            raise RuntimeError("Ghostscript não foi encontrado no PATH.")
        profile = {"light": "/printer", "moderate": "/ebook", "advanced": "/screen"}[level]
        command = [
            ghostscript, "-sDEVICE=pdfwrite", "-dCompatibilityLevel=1.4",
            "-dNOPAUSE", "-dQUIET", "-dBATCH", f"-dPDFSETTINGS={profile}",
            "-dDetectDuplicateImages=true", "-dCompressFonts=true", "-dSubsetFonts=true",
            f"-sOutputFile={output}", str(source),
        ]
        returncode, stdout, stderr = self.run_export_process(command)
        if returncode:
            detail = (stderr or stdout or "erro desconhecido").strip()
            raise RuntimeError("Ghostscript não conseguiu compactar o arquivo:\n" + detail[-1800:])
        self.validate_pdf(output)

    def run_export_process(
        self, command: list[str], environment: dict[str, str] | None = None
    ) -> tuple[int, str, str]:
        self.check_export_cancelled()
        process = subprocess.Popen(
            command, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, env=environment,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        self.export_process = process
        try:
            while process.poll() is None:
                if self.export_cancel_event.wait(0.12):
                    try:
                        process.terminate()
                        process.wait(timeout=3)
                    except subprocess.TimeoutExpired:
                        process.kill()
                    raise ExportCancelled()
            stdout, stderr = process.communicate()
            self.check_export_cancelled()
            return process.returncode, stdout, stderr
        finally:
            self.export_process = None

    @staticmethod
    def validate_pdf(path: Path, expected_pages: int | None = None) -> None:
        if not path.is_file() or path.stat().st_size == 0:
            raise RuntimeError("O processamento não gerou um PDF válido.")
        with fitz.open(path) as document:
            if expected_pages is not None and len(document) != expected_pages:
                raise RuntimeError("O PDF gerado tem uma quantidade inesperada de páginas.")

    @staticmethod
    def separate_output_paths(base: Path, count: int) -> list[Path]:
        start = 1
        while True:
            candidates = [base.with_name(f"{base.stem} ({number}){base.suffix}")
                          for number in range(start, start + count)]
            if not any(path.exists() for path in candidates):
                return candidates
            start += 1

    @staticmethod
    def atomic_copy(source: Path, destination: Path) -> None:
        temporary: Path | None = None
        try:
            with tempfile.NamedTemporaryFile(
                prefix=".pdf-tools-", suffix=".tmp", dir=destination.parent, delete=False
            ) as handle:
                temporary = Path(handle.name)
            shutil.copy2(source, temporary)
            os.replace(temporary, destination)
        finally:
            if temporary and temporary.exists():
                temporary.unlink()

    def post_menu(self, menu: tk.Menu, button: ttk.Button) -> None:
        button.update_idletasks()
        try:
            menu.tk_popup(button.winfo_rootx(), button.winfo_rooty() + button.winfo_height())
        finally:
            menu.grab_release()

    def attach_menu_tooltips(self, menu: tk.Menu, help_texts: dict[int, str]) -> None:
        menu.bind("<<MenuSelect>>", lambda _event: self.schedule_menu_tooltip(menu, help_texts))
        menu.bind("<Unmap>", lambda _event: self.hide_menu_tooltip())

    def attach_widget_tooltip(self, widget: tk.Widget, text: str) -> None:
        widget.bind(
            "<Enter>",
            lambda _event: self.schedule_widget_tooltip(text),
            add="+",
        )
        widget.bind("<Leave>", lambda _event: self.hide_menu_tooltip(), add="+")
        widget.bind("<ButtonPress>", lambda _event: self.hide_menu_tooltip(), add="+")

    def schedule_widget_tooltip(self, text: str) -> None:
        self.hide_menu_tooltip()
        self.menu_tooltip_job = self.root.after(500, lambda: self.show_menu_tooltip(text))

    def schedule_menu_tooltip(self, menu: tk.Menu, help_texts: dict[int, str]) -> None:
        self.hide_menu_tooltip()
        try:
            active = menu.index("active")
        except tk.TclError:
            return
        if active in help_texts:
            self.menu_tooltip_job = self.root.after(450, lambda: self.show_menu_tooltip(help_texts[active]))

    def show_menu_tooltip(self, text: str) -> None:
        self.hide_menu_tooltip()
        tooltip = tk.Toplevel(self.root)
        tooltip.overrideredirect(True)
        try:
            tooltip.attributes("-topmost", True)
        except tk.TclError:
            pass
        tk.Label(
            tooltip,
            text=text,
            justify="left",
            wraplength=390,
            background="#fffbd6",
            foreground="#222222",
            relief="solid",
            borderwidth=1,
            padx=8,
            pady=6,
        ).pack()
        tooltip.geometry(f"+{self.root.winfo_pointerx() + 18}+{self.root.winfo_pointery() + 14}")
        self.menu_tooltip = tooltip

    def hide_menu_tooltip(self) -> None:
        if self.menu_tooltip_job:
            self.root.after_cancel(self.menu_tooltip_job)
            self.menu_tooltip_job = None
        if self.menu_tooltip:
            self.menu_tooltip.destroy()
            self.menu_tooltip = None

    def load_pdfs_worker(self, paths: list[Path], insert_at: int) -> None:
        loaded: list[PdfPage] = []
        errors: list[str] = []
        signed_files: list[Path] = []
        try:
            for path in paths:
                try:
                    with fitz.open(path) as document:
                        if document.needs_pass:
                            raise ValueError("o arquivo é protegido por senha")
                        if self.has_digital_signature(document):
                            signed_files.append(path)
                        for page_number, page in enumerate(document, start=1):
                            rect = page.rect
                            scale = min(THUMBNAIL_WIDTH / rect.width, THUMBNAIL_HEIGHT / rect.height)
                            pixmap = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                            loaded.append(PdfPage(
                                path, page_number, pixmap.tobytes("png"),
                                source_page_count=len(document),
                            ))
                    self.events.put(("progress", f"Miniaturas criadas: {path.name}"))
                except Exception as exc:
                    errors.append(f"{path.name}: {exc}")
            self.events.put(("loaded", (insert_at, loaded, errors, signed_files)))
        except Exception as exc:
            self.events.put(("fatal", str(exc)))

    @staticmethod
    def has_digital_signature(document) -> bool:
        """Detecta assinatura preenchida; não valida certificado nem cadeia de confiança."""
        try:
            for page in document:
                widgets = page.widgets()
                if widgets:
                    for widget in widgets:
                        if widget.field_type == fitz.PDF_WIDGET_TYPE_SIGNATURE and widget.field_value:
                            return True
        except Exception:
            pass

        def xrefs(value: str) -> list[int]:
            return [int(number) for number in re.findall(r"(\d+)\s+\d+\s+R", value or "")]

        try:
            catalog = document.pdf_catalog()
            perms_type, perms_value = document.xref_get_key(catalog, "Perms")
            if perms_type == "xref":
                perm_refs = xrefs(perms_value)
                if perm_refs:
                    docmdp_type, docmdp_value = document.xref_get_key(perm_refs[0], "DocMDP")
                    if docmdp_type not in ("null", "none") and docmdp_value not in ("null", ""):
                        return True

            form_type, form_value = document.xref_get_key(catalog, "AcroForm")
            if form_type != "xref":
                return False
            form_refs = xrefs(form_value)
            if not form_refs:
                return False
            _fields_type, fields_value = document.xref_get_key(form_refs[0], "Fields")

            def signed_field(field_xref: int, inherited_signature: bool = False) -> bool:
                ft_type, ft_value = document.xref_get_key(field_xref, "FT")
                is_signature = inherited_signature or (ft_type == "name" and ft_value == "/Sig")
                value_type, value = document.xref_get_key(field_xref, "V")
                if is_signature and value_type not in ("null", "none") and value not in ("null", ""):
                    return True
                _kids_type, kids_value = document.xref_get_key(field_xref, "Kids")
                return any(signed_field(child, is_signature) for child in xrefs(kids_value))

            return any(signed_field(field) for field in xrefs(fields_value))
        except Exception:
            return False

    def process_events(self) -> None:
        self.event_poll_job = None
        try:
            while True:
                event, value = self.events.get_nowait()
                if event == "progress":
                    self.status_var.set(str(value))
                    if self.export_progress_var is not None:
                        self.export_progress_var.set(str(value))
                elif event == "loaded":
                    insert_at, loaded, errors, signed_files = value
                    self.pages[insert_at:insert_at] = loaded
                    self.selected.clear()
                    self.loading = False
                    self.refresh_cards()
                    if errors:
                        messagebox.showwarning("Alguns PDFs não foram adicionados", "\n\n".join(errors), parent=self.root)
                    if signed_files:
                        names = "\n".join(f"• {path.name}" for path in signed_files)
                        messagebox.showwarning(
                            "PDF com assinatura digital",
                            "Foi detectada assinatura digital nos arquivos abaixo:\n\n"
                            f"{names}\n\nA assinatura digital será perdida ao exportar um novo PDF.",
                            parent=self.root,
                        )
                elif event == "session_restored":
                    pages, errors, previous = value
                    self.loading = False
                    if pages:
                        for window in tuple(self.preview_windows):
                            window.destroy()
                        self.pages = pages
                        self.selected.clear()
                        self.selection_anchor = None
                        if previous:
                            self.previous_session_opened = True
                        self.refresh_cards()
                        self.canvas.yview_moveto(0)
                    else:
                        self.update_controls()
                    if errors:
                        details = "\n".join(sorted(errors)[:10])
                        if len(errors) > 10:
                            details += f"\n… e mais {len(errors) - 10} arquivo(s) ou página(s)."
                        messagebox.showwarning(
                            "Restauração da sessão",
                            f"Algumas páginas não puderam ser restauradas.\n\n{details}",
                            parent=self.root,
                        )
                    if not previous:
                        self.warn_missing_optional_tools()
                elif event == "fatal":
                    self.loading = False
                    messagebox.showerror("Erro ao adicionar PDF", str(value), parent=self.root)
                    self.update_controls()
                elif event == "transformed":
                    rendered, errors = value
                    for item, thumbnail in rendered:
                        item.thumbnail = thumbnail
                        item.photo = None
                    self.loading = False
                    self.refresh_cards()
                    if errors:
                        messagebox.showwarning(
                            "Algumas páginas não foram atualizadas", "\n".join(errors), parent=self.root
                        )
                elif event == "images_inspected":
                    insert_at, images, errors = value
                    if errors:
                        messagebox.showwarning(
                            "Algumas imagens não puderam ser abertas", "\n".join(errors), parent=self.root
                        )
                    settings = self.image_options_dialog(images) if images else None
                    if settings:
                        self.status_var.set("Criando miniaturas das imagens...")
                        threading.Thread(
                            target=self.load_images_worker,
                            args=(images, insert_at, settings),
                            daemon=True,
                            name="image-loader",
                        ).start()
                    else:
                        self.loading = False
                        self.update_controls()
                elif event == "images_loaded":
                    insert_at, loaded, errors = value
                    self.pages[insert_at:insert_at] = loaded
                    self.selected = set(range(insert_at, insert_at + len(loaded)))
                    self.selection_anchor = insert_at if loaded else None
                    self.loading = False
                    self.refresh_cards()
                    if errors:
                        messagebox.showwarning(
                            "Algumas imagens não foram adicionadas", "\n".join(errors), parent=self.root
                        )
                elif event == "export_done":
                    destinations, total_bytes, output_mode = value
                    self.close_export_progress()
                    self.loading = False
                    self.update_controls()
                    total_mb = total_bytes / (1024 * 1024)
                    if len(destinations) == 1:
                        detail = str(destinations[0])
                    else:
                        detail = f"{len(destinations)} arquivos em:\n{destinations[0].parent}"
                    self.status_var.set(f"Exportação concluída — {total_mb:.2f} MB")
                    noun = "Imagem exportada" if output_mode == "images" and len(destinations) == 1 else (
                        "Imagens exportadas" if output_mode == "images" else "PDF exportado"
                    )
                    messagebox.showinfo(
                        "Exportação concluída",
                        f"{noun} com sucesso.\n\n{detail}\n\nTamanho final: {total_mb:.2f} MB",
                        parent=self.root,
                    )
                elif event == "export_error":
                    self.close_export_progress()
                    self.loading = False
                    self.update_controls()
                    self.status_var.set("A exportação não foi concluída.")
                    messagebox.showerror("Erro ao exportar", str(value), parent=self.root)
                elif event == "export_cancelled":
                    self.close_export_progress()
                    self.loading = False
                    self.update_controls()
                    self.status_var.set("Exportação cancelada.")
        except queue.Empty:
            pass
        if not self.closing:
            self.event_poll_job = self.root.after(80, self.process_events)

    def refresh_cards(self) -> None:
        self.save_current_session()
        previous_view = self.canvas.yview()[0] if self.pages else 0.0
        for widget in self.cards.winfo_children():
            widget.destroy()
        self.card_widgets.clear()
        self.selection_indicators.clear()
        self.ocr_badges.clear()

        if not self.pages:
            self.empty_label = ttk.Label(
                self.cards,
                text="Adicione um PDF para visualizar e organizar suas páginas.",
                foreground="#666666",
                font=("Segoe UI", 12),
            )
            self.empty_label.grid(row=0, column=0, padx=30, pady=60)
            self.canvas.yview_moveto(0)
            self.update_controls()
            return

        columns = max(1, self.canvas.winfo_width() // CARD_WIDTH)
        self.layout_columns = columns
        for index, page in enumerate(self.pages):
            row, column = divmod(index, columns)
            card = tk.Frame(
                self.cards,
                width=CARD_WIDTH - 12,
                height=CARD_HEIGHT - 12,
                background="#ffffff",
                highlightthickness=2,
                highlightbackground="#d0d0d0",
            )
            card.grid(row=row, column=column, padx=6, pady=6, sticky="n")
            card.grid_propagate(False)

            if page.thumbnail and page.photo is None:
                page.photo = tk.PhotoImage(data=page.thumbnail)
            preview = tk.Label(card, image=page.photo, background=card["background"], cursor="hand2")
            preview.pack(pady=(8, 5))

            label = tk.Label(
                card,
                text=self.page_card_label(index, page),
                background=card["background"],
                anchor="n",
                justify="center",
                wraplength=CARD_WIDTH - 28,
                cursor="hand2",
            )
            label.pack(fill="x", padx=5)
            self.card_widgets[index] = (card, preview, label)
            indicators = [
                tk.Frame(card, background="#2374c6"),
                tk.Frame(card, background="#2374c6"),
                tk.Frame(card, background="#2374c6"),
                tk.Frame(card, background="#2374c6"),
            ]
            self.selection_indicators[index] = indicators
            self.set_selection_indicator(index, index in self.selected)
            ocr_badge = tk.Label(
                card, text="OCR", background="#c62828", foreground="white",
                font=("Segoe UI", 8, "bold"), padx=4, pady=1,
            )
            self.ocr_badges[index] = ocr_badge
            self.set_ocr_badge(index, page.ocr)
            for widget in (card, preview, label):
                widget.bind("<ButtonPress-1>", lambda event, i=index: self.on_page_press(i, event))
                widget.bind("<Double-Button-1>", lambda _event, i=index: self.preview_page(i))
            for indicator in indicators:
                indicator.bind("<ButtonPress-1>", lambda event, i=index: self.on_page_press(i, event))
            ocr_badge.bind("<ButtonPress-1>", lambda event, i=index: self.on_page_press(i, event))

        self.update_controls()
        self.cards.update_idletasks()
        self.update_workspace_scrollregion()
        self.canvas.yview_moveto(previous_view)

    def select_page(self, index: int, state: int) -> None:
        ctrl = bool(state & 0x0004)
        shift = bool(state & 0x0001)
        if shift and self.selection_anchor is not None:
            start, end = sorted((self.selection_anchor, index))
            if not ctrl:
                self.selected.clear()
            self.selected.update(range(start, end + 1))
        elif ctrl:
            if index in self.selected:
                self.selected.remove(index)
            else:
                self.selected.add(index)
            self.selection_anchor = index
        else:
            self.selected = {index}
            self.selection_anchor = index
        self.update_selection_styles()

    def on_page_press(self, index: int, event: tk.Event) -> None:
        ctrl = bool(event.state & 0x0004)
        shift = bool(event.state & 0x0001)
        if index not in self.selected or ctrl or shift:
            self.select_page(index, event.state)
        self.drag_start = (event.x_root, event.y_root)
        self.drag_source_index = index
        self.drag_armed = False
        if self.drag_arm_job:
            self.root.after_cancel(self.drag_arm_job)
        self.drag_arm_job = self.root.after(180, self.arm_drag)

    def arm_drag(self) -> None:
        self.drag_armed = self.drag_start is not None
        self.drag_arm_job = None

    def on_drag_motion(self, event: tk.Event) -> None:
        if self.drag_start is None or self.drag_source_index is None:
            return
        if self.dragged_pages is None:
            if not self.drag_armed:
                return
            if max(abs(event.x_root - self.drag_start[0]), abs(event.y_root - self.drag_start[1])) < 10:
                return
            self.start_drag(event)
        self.move_drag_badge(event.x_root, event.y_root)
        self.update_drop_target(event.x_root, event.y_root)

    def start_drag(self, event: tk.Event) -> None:
        indices = sorted(self.selected)
        if not indices:
            return
        self.drag_original_pages = self.pages[:]
        self.dragged_pages = [self.pages[index] for index in indices]
        self.pages = [page for index, page in enumerate(self.pages) if index not in self.selected]
        self.selected.clear()
        self.selection_anchor = None
        self.refresh_cards()

        self.drag_badge = tk.Toplevel(self.root)
        self.drag_badge.overrideredirect(True)
        try:
            self.drag_badge.attributes("-topmost", True)
            self.drag_badge.attributes("-alpha", 0.92)
        except tk.TclError:
            pass
        quantity = len(self.dragged_pages)
        badge_text = "📄 1 página" if quantity == 1 else f"📚 {quantity} páginas"
        tk.Label(
            self.drag_badge,
            text=badge_text,
            background="#2374c6",
            foreground="white",
            relief="solid",
            borderwidth=1,
            padx=10,
            pady=6,
            font=("Segoe UI", 10, "bold"),
        ).pack()
        self.move_drag_badge(event.x_root, event.y_root)

    def move_drag_badge(self, x_root: int, y_root: int) -> None:
        if self.drag_badge:
            self.drag_badge.geometry(f"+{x_root + 18}+{y_root + 18}")

    def update_drop_target(self, x_root: int, y_root: int) -> None:
        left = self.canvas.winfo_rootx()
        top = self.canvas.winfo_rooty()
        right = left + self.canvas.winfo_width()
        bottom = top + self.canvas.winfo_height()
        if not (left <= x_root <= right and top <= y_root <= bottom):
            self.set_drop_marker(None)
            return

        x = x_root - self.cards.winfo_rootx()
        y = y_root - self.cards.winfo_rooty()
        slots = self.drop_slots()
        candidates = [
            slot for slot in slots
            if slot[2] - 18 <= y <= slot[2] + slot[3] + 18 and abs(x - slot[1]) <= 38
        ]
        if not candidates:
            self.set_drop_marker(None)
            return
        index, marker_x, marker_y, marker_height = min(
            candidates,
            key=lambda slot: abs(x - slot[1]) + abs(y - (slot[2] + slot[3] / 2)) / 5,
        )
        self.set_drop_marker(index, marker_x, marker_y, marker_height)

    def drop_slots(self) -> list[tuple[int, int, int, int]]:
        if not self.card_widgets:
            return [(0, 6, 10, CARD_HEIGHT - 20)]

        slots: list[tuple[int, int, int, int]] = []
        cards = [self.card_widgets[index][0] for index in sorted(self.card_widgets)]
        for index, card in enumerate(cards):
            card_x, card_y = card.winfo_x(), card.winfo_y()
            card_width, card_height = card.winfo_width(), card.winfo_height()
            marker_height = max(80, int(card_height * 0.72))
            marker_y = card_y + (card_height - marker_height) // 2
            if index and cards[index - 1].winfo_y() == card_y:
                previous = cards[index - 1]
                marker_x = (previous.winfo_x() + previous.winfo_width() + card_x) // 2
            else:
                marker_x = max(0, card_x - 6)
            slots.append((index, marker_x, marker_y, marker_height))

        last = cards[-1]
        marker_height = max(80, int(last.winfo_height() * 0.72))
        slots.append((
            len(cards),
            last.winfo_x() + last.winfo_width() + 6,
            last.winfo_y() + (last.winfo_height() - marker_height) // 2,
            marker_height,
        ))
        return slots

    def set_drop_marker(
        self,
        index: int | None,
        marker_x: int = 0,
        marker_y: int = 0,
        marker_height: int = 0,
    ) -> None:
        self.drop_index = index
        if index is None:
            if self.drop_marker:
                self.drop_marker.destroy()
                self.drop_marker = None
            return
        if not self.drop_marker:
            self.drop_marker = tk.Frame(self.cards, background="#1677d2")
        self.drop_marker.place(x=marker_x - 3, y=marker_y, width=6, height=marker_height)
        self.drop_marker.lift()

    def on_drag_release(self, _event: tk.Event) -> None:
        if self.dragged_pages is None:
            if self.drag_arm_job:
                self.root.after_cancel(self.drag_arm_job)
                self.drag_arm_job = None
            self.drag_start = None
            self.drag_source_index = None
            self.drag_armed = False
            return

        dragged = self.dragged_pages
        if self.drop_index is None:
            self.pages = self.drag_original_pages or self.pages
            dragged_ids = {id(page) for page in dragged}
            self.selected = {i for i, page in enumerate(self.pages) if id(page) in dragged_ids}
        else:
            self.pages[self.drop_index:self.drop_index] = dragged
            self.selected = set(range(self.drop_index, self.drop_index + len(dragged)))
        self.selection_anchor = min(self.selected) if self.selected else None
        self.finish_drag()
        self.refresh_cards()
        if self.selected:
            self.scroll_to_index(min(self.selected))

    def finish_drag(self) -> None:
        if self.drag_badge:
            self.drag_badge.destroy()
        if self.drop_marker:
            self.drop_marker.destroy()
        self.drag_badge = None
        self.drop_marker = None
        self.drag_start = None
        self.drag_source_index = None
        self.drag_armed = False
        if self.drag_arm_job:
            self.root.after_cancel(self.drag_arm_job)
            self.drag_arm_job = None
        self.dragged_pages = None
        self.drag_original_pages = None
        self.drop_index = None

    def select_all(self, _event=None) -> str:
        if self.pages:
            self.selected = set(range(len(self.pages)))
            self.selection_anchor = 0
            self.update_selection_styles()
        return "break"

    def select_pdf_pages(self) -> None:
        if not self.selected:
            return
        sources = {self.pages[index].source for index in self.selected}
        matching = {index for index, page in enumerate(self.pages) if page.source in sources}
        self.selected = matching
        self.selection_anchor = min(matching) if matching else None
        self.update_selection_styles()

    def clear_selection(self, _event=None) -> str:
        if self.selected:
            self.selected.clear()
            self.selection_anchor = None
            self.update_selection_styles()
        return "break"

    def update_selection_styles(self) -> None:
        for index in self.card_widgets:
            self.set_selection_indicator(index, index in self.selected)
        self.update_controls()

    def set_selection_indicator(self, index: int, visible: bool) -> None:
        indicators = self.selection_indicators.get(index)
        if not indicators:
            return
        if not visible:
            for indicator in indicators:
                indicator.place_forget()
            return
        top, bottom, left, right = indicators
        top.place(x=0, y=0, relwidth=1, height=4)
        bottom.place(x=0, rely=1, relwidth=1, height=4, anchor="sw")
        left.place(x=0, y=0, width=4, relheight=1)
        right.place(relx=1, y=0, width=4, relheight=1, anchor="ne")
        for indicator in indicators:
            indicator.lift()

    def set_ocr_badge(self, index: int, visible: bool) -> None:
        badge = self.ocr_badges.get(index)
        if not badge:
            return
        if visible:
            badge.place(relx=1, x=-14, y=8, anchor="ne")
            badge.lift()
        else:
            badge.place_forget()

    def toggle_ocr(self) -> None:
        indices = sorted(self.selected) if self.selected else list(range(len(self.pages)))
        for index in indices:
            self.pages[index].ocr = not self.pages[index].ocr
            self.set_ocr_badge(index, self.pages[index].ocr)
        self.save_current_session()

    def remove_selected(self) -> None:
        if not self.selected:
            return
        quantity = len(self.selected)
        noun = "página selecionada" if quantity == 1 else "páginas selecionadas"
        if not messagebox.askyesno(
            "Remover página",
            f"Remover {quantity} {noun} da janela de trabalho?\n\nOs PDFs originais não serão alterados.",
            parent=self.root,
        ):
            return
        self.pages = [page for index, page in enumerate(self.pages) if index not in self.selected]
        self.selected.clear()
        self.selection_anchor = None
        self.refresh_cards()

    def remove_selected_pdfs(self) -> None:
        if not self.selected:
            return
        sources = {self.pages[index].source for index in self.selected}
        names = "\n".join(f"• {source.name}" for source in sorted(sources, key=lambda path: path.name.lower()))
        if not messagebox.askyesno(
            "Remover PDF",
            "Remover todas as páginas dos seguintes PDFs da janela de trabalho?\n\n"
            f"{names}\n\nOs arquivos originais não serão alterados.",
            parent=self.root,
        ):
            return
        self.pages = [page for page in self.pages if page.source not in sources]
        self.selected.clear()
        self.selection_anchor = None
        self.refresh_cards()

    @staticmethod
    def render_transformed_thumbnail(page, item: PdfPage) -> bytes:
        """Renderizador usado somente por uma ação explícita de transformação."""
        rect = page.rect
        width, height = (rect.height, rect.width) if item.rotation % 180 else (rect.width, rect.height)
        scale = min(THUMBNAIL_WIDTH / width, THUMBNAIL_HEIGHT / height)
        matrix = fitz.Matrix(scale, scale).prerotate(item.rotation)
        if item.mirrored:
            matrix.prescale(-1, 1)
        return page.get_pixmap(matrix=matrix, alpha=False).tobytes("png")

    @staticmethod
    def transform_page_state(item: PdfPage, operation: str) -> None:
        if operation == "left":
            item.rotation = (item.rotation - 90) % 360
        elif operation == "right":
            item.rotation = (item.rotation + 90) % 360
        elif operation == "mirror":
            item.mirrored = not item.mirrored

    def transform_pages(self, operation: str) -> None:
        if self.loading or not self.pages:
            return
        indices = sorted(self.selected) if self.selected else list(range(len(self.pages)))
        snapshots: list[tuple[PdfPage, int, bool]] = []
        for index in indices:
            item = self.pages[index]
            snapshots.append((item, item.rotation, item.mirrored))
            self.transform_page_state(item, operation)

        self.loading = True
        self.update_controls()
        self.status_var.set(f"Atualizando {len(snapshots)} miniatura(s)...")
        threading.Thread(
            target=self.transform_worker,
            args=(snapshots,),
            daemon=True,
            name="pdf-transformer",
        ).start()

    def transform_worker(self, snapshots: list[tuple[PdfPage, int, bool]]) -> None:
        rendered: list[tuple[PdfPage, bytes]] = []
        errors: list[str] = []
        documents: dict[Path, object] = {}
        try:
            for item, old_rotation, old_mirrored in snapshots:
                try:
                    document = documents.get(item.source)
                    if document is None:
                        document = fitz.open(item.source)
                        documents[item.source] = document
                    page = document.load_page(item.original_page - 1)
                    rendered.append((item, self.render_transformed_thumbnail(page, item)))
                except Exception as exc:
                    item.rotation = old_rotation
                    item.mirrored = old_mirrored
                    errors.append(f"{item.source.name}, pág. {item.original_page}: {exc}")
        finally:
            for document in documents.values():
                document.close()
        self.events.put(("transformed", (rendered, errors)))

    def reorder_selected_pages(self) -> None:
        if not self.selected:
            return
        sources = {self.pages[index].source for index in self.selected}
        for source in sources:
            positions = [
                index for index in sorted(self.selected)
                if self.pages[index].source == source
            ]
            ordered = sorted((self.pages[index] for index in positions), key=lambda page: page.original_page)
            for position, page in zip(positions, ordered):
                self.pages[position] = page
        self.selected.clear()
        self.selection_anchor = None
        self.refresh_cards()

    def preview_selected_page(self) -> None:
        if len(self.selected) == 1:
            self.preview_page(next(iter(self.selected)))

    def move_selected(self, direction: str) -> None:
        if not self.selected:
            return
        selected_indices = sorted(self.selected)
        block = [self.pages[index] for index in selected_indices]
        first, last = selected_indices[0], selected_indices[-1]
        if direction == "up" and first == 0:
            return
        if direction == "down" and last == len(self.pages) - 1:
            return

        remaining = [page for index, page in enumerate(self.pages) if index not in self.selected]
        insert_at = first - 1 if direction == "up" else last + 2 - len(selected_indices)
        self.pages = remaining[:insert_at] + block + remaining[insert_at:]
        self.selected = set(range(insert_at, insert_at + len(block)))
        self.selection_anchor = insert_at
        self.refresh_cards()
        self.scroll_to_index(insert_at)

    def clear_pages(self) -> None:
        if not self.pages:
            return
        if not messagebox.askyesno(
            "Limpar espaço de trabalho",
            "Remover todas as páginas da janela de trabalho?\n\nOs PDFs originais não serão alterados.",
            parent=self.root,
        ):
            return
        self.pages.clear()
        self.selected.clear()
        self.selection_anchor = None
        self.refresh_cards()

    def update_controls(self) -> None:
        has_pages = bool(self.pages)
        has_selection = bool(self.selected)
        self.set_button_state(self.add_button, not self.loading)
        self.set_button_state(self.add_image_button, not self.loading)
        self.set_button_state(self.remove_button, has_pages and not self.loading)
        self.set_button_state(
            self.up_button, has_selection and min(self.selected) > 0 and not self.loading
        )
        self.set_button_state(
            self.down_button,
            has_selection and max(self.selected) < len(self.pages) - 1 and not self.loading,
        )
        self.set_button_state(self.tools_button, (has_pages or self.can_reopen_previous_session()) and not self.loading)
        self.set_button_state(self.export_button, has_pages and not self.loading)
        self.set_button_state(self.settings_button, not self.loading)
        selected_text = f" • {len(self.selected)} selecionada(s)" if has_selection else ""
        status = f"{len(self.pages)} página(s) no espaço de trabalho{selected_text}"
        if self.status_var.get() != status:
            self.status_var.set(status)

    @staticmethod
    def set_button_state(button: ttk.Button, enabled: bool) -> None:
        desired = "normal" if enabled else "disabled"
        if str(button.cget("state")) != desired:
            button.configure(state=desired)

    @staticmethod
    def short_filename(filename: str, limit: int = 28) -> str:
        if len(filename) <= limit:
            return filename
        path = Path(filename)
        suffix = path.suffix
        available = max(8, limit - len(suffix) - 3)
        left = (available + 1) // 2
        right = available // 2
        return f"{path.stem[:left]}...{path.stem[-right:]}{suffix}"

    def page_card_label(self, index: int, page: PdfPage) -> str:
        name = self.short_filename(page.source.name)
        if page.source_kind == "image":
            return f"{index + 1}. {name} (imagem)"
        return f"{index + 1}. {name} (pág. {page.original_page})"

    def preview_page(self, index: int) -> None:
        page_item = self.pages[index]
        try:
            with fitz.open(page_item.source) as document:
                rect = document.load_page(page_item.original_page - 1).rect
        except Exception as exc:
            messagebox.showerror("Visualizar página", f"Não foi possível abrir a página.\n\n{exc}", parent=self.root)
            return

        window = tk.Toplevel(self.root)
        window.title(f"{page_item.source.name} — página {page_item.original_page}")
        self.preview_windows.add(window)
        width, height = 1200, 700
        left, top, right, bottom = window_work_area(
            self.root, (self.root.winfo_rootx() + self.root.winfo_width() // 2,
                        self.root.winfo_rooty() + self.root.winfo_height() // 2),
        )
        width, height = min(width, right - left), min(height, bottom - top)
        x = left + (right - left - width) // 2
        y = top + (bottom - top - height) // 2
        window.geometry(f"{width}x{height}+{x}+{y}")
        window.minsize(500, 400)
        window.transient(self.root)

        header = ttk.Frame(window, padding=(10, 7))
        header.pack(fill="x")
        zoom_choices = ("Ajustar à largura", "Ajustar à altura", "Tamanho original")
        zoom_value = tk.StringVar(window, value=zoom_choices[0])
        zoom_box = ttk.Combobox(header, textvariable=zoom_value, values=zoom_choices, width=19)
        zoom_box.pack(side="right")
        ttk.Label(header, text="Zoom").pack(side="right", padx=(8, 5))
        self.attach_widget_tooltip(zoom_box, "Digite de 1 a 1000% ou use Ctrl + roda do mouse.")
        page_label = ttk.Label(
            header,
            text=f"{index + 1}. {page_item.source.name} (pág. {page_item.original_page})",
            anchor="w",
        )
        page_label.pack(side="left", fill="x", expand=True)

        toolbar = ttk.Frame(window, padding=(10, 0, 10, 7))
        toolbar.pack(fill="x")
        toolbar_buttons = []

        def toolbar_button(label, icon=None, *, enabled=True, command=None):
            button = ttk.Button(toolbar, text=label, image=self.icons[icon] if icon else "",
                                compound="left", command=command,
                                state="normal" if enabled else "disabled")
            button.pack(side="left", padx=(0, 4))
            toolbar_buttons.append(button)
            return button

        def separator():
            ttk.Separator(toolbar, orient="vertical").pack(side="left", fill="y", padx=(3, 7))

        previous = toolbar_button("↑", enabled=index > 0, command=lambda: navigate(-1))
        following = toolbar_button("↓", enabled=index + 1 < len(self.pages), command=lambda: navigate(1))
        self.attach_widget_tooltip(previous, "Página anterior")
        self.attach_widget_tooltip(following, "Página seguinte")
        separator()
        for label, icon, action, tip in (
            ("Girar para a esquerda", "rotate-left", "left", "Gira esta página 90° para a esquerda."),
            ("Girar para a direita", "rotate-right", "right", "Gira esta página 90° para a direita."),
            ("Espelhar", "mirror", "mirror", "Espelha horizontalmente esta página."),
        ):
            button = toolbar_button(label, icon, command=lambda operation=action: transform_preview(operation))
            self.attach_widget_tooltip(button, tip)
        ocr_value = tk.BooleanVar(window, value=page_item.ocr)
        ocr_checkbox = ttk.Checkbutton(toolbar, text="OCR", variable=ocr_value,
                                       command=lambda: toggle_preview_ocr())
        ocr_checkbox.pack(side="left", padx=(0, 4))
        toolbar_buttons.append(ocr_checkbox)
        self.attach_widget_tooltip(ocr_checkbox, "Marca apenas esta página para OCR ao exportar o PDF.")
        separator()
        scan_button = toolbar_button("Escanear")
        self.attach_widget_tooltip(scan_button, "Abre o painel de recorte e ajuste das bordas.")
        separator()
        close_button = toolbar_button("Fechar", command=window.destroy)
        self.attach_widget_tooltip(close_button, "Fecha a visualização da página.")

        scan_panel = ttk.Frame(window, padding=(10, 8))
        filter_value = tk.StringVar(window, value="none")
        filter_strength = tk.DoubleVar(window, value=100)
        scan_options = ttk.Frame(scan_panel)
        scan_options.pack(pady=(0, 6))
        for label, command in (
            ("Imagem inteira", lambda: set_scan_bounds(FULL_PAGE_QUAD)),
            ("Detectar bordas", lambda: redetect_edges()),
        ):
            ttk.Button(scan_options, text=label, command=command).pack(side="left", padx=3)
        ttk.Separator(scan_options, orient="vertical").pack(side="left", fill="y", padx=8)
        for key, label in PAGE_FILTERS.items():
            if key == "none":
                continue
            ttk.Checkbutton(scan_options, text=label, variable=filter_value, onvalue=key,
                            offvalue="none", command=lambda: change_scan_filter()).pack(side="left", padx=3)
        intensity_controls = ttk.Frame(scan_panel)
        ttk.Label(intensity_controls, text="Intensidade").pack(side="left")
        ttk.Scale(intensity_controls, from_=1, to=100, variable=filter_strength, length=150,
                  command=lambda _value: change_scan_filter()).pack(side="left", padx=6)
        intensity_label = ttk.Label(intensity_controls, width=5)
        intensity_label.pack(side="left")
        scan_actions = ttk.Frame(scan_panel)
        scan_actions.pack()
        apply_buttons = []
        for label, tip in (
            ("Aplicar apenas nesta", "Aplica o recorte apenas nesta imagem."),
            ("Aplicar e avançar", "Aplica o recorte nesta imagem e avança para a imagem seguinte."),
        ):
            button = ttk.Button(scan_actions, text=label)
            button.pack(side="left", padx=3)
            apply_buttons.append(button)
            self.attach_widget_tooltip(button, tip)
        revert_button = ttk.Button(scan_actions, text="Reverter")
        cancel_button = ttk.Button(scan_actions, text="Cancelar")
        cancel_button.pack(side="left", padx=3)
        self.attach_widget_tooltip(revert_button, "Remove o escaneamento aplicado, incluindo o recorte e o filtro.")
        self.attach_widget_tooltip(cancel_button, "Fecha o painel de escaneamento e descarta os ajustes do contorno.")

        frame = ttk.Frame(window)
        frame.pack(fill="both", expand=True)
        canvas = tk.Canvas(frame, background="#555555", highlightthickness=0)
        vertical = ttk.Scrollbar(frame, orient="vertical", command=canvas.yview)
        horizontal = ttk.Scrollbar(frame, orient="horizontal", command=canvas.xview)
        canvas.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        vertical.pack(side="right", fill="y")
        horizontal.pack(side="bottom", fill="x")
        canvas.pack(side="left", fill="both", expand=True)

        margin = 12
        left = top = margin
        image_id = canvas.create_image(left, top, anchor="nw")
        image_width = image_height = 1
        rendered_view = None
        zoom_mode = zoom_choices[0]
        resize_job = None
        quad = FULL_PAGE_QUAD
        scan_active = False
        scan_bleed = 0.5
        drag = None
        panning = False
        scan_handles = {}

        def layout_preview():
            nonlocal left, top, drag
            viewport_width, viewport_height = canvas.winfo_width(), canvas.winfo_height()
            view_x, view_y = canvas.canvasx(0), canvas.canvasy(0)
            left = max(margin, (viewport_width - image_width) / 2)
            top = max(margin, (viewport_height - image_height) / 2)
            canvas.coords(image_id, left, top)
            x0 = y0 = 0
            x1 = max(viewport_width, image_width + 2 * margin)
            y1 = max(viewport_height, image_height + 2 * margin)
            if scan_active:
                extra_x, extra_y = scan_bleed * image_width, scan_bleed * image_height
                x0 = min(x0, math.floor(left - extra_x - margin))
                y0 = min(y0, math.floor(top - extra_y - margin))
                x1 = max(x1, math.ceil(left + image_width + extra_x + margin))
                y1 = max(y1, math.ceil(top + image_height + extra_y + margin))
            canvas.configure(scrollregion=(x0, y0, x1, y1))
            canvas.xview_moveto((view_x - x0) / (x1 - x0))
            canvas.yview_moveto((view_y - y0) / (y1 - y0))
            drag = None
            if scan_active:
                draw_quad()

        def render_preview(*, editing=None):
            nonlocal image_width, image_height, rendered_view
            if editing is None:
                editing = scan_active
            applied_quad = None if editing else page_item.scan_quad
            active_filter = filter_value.get() if editing else page_item.page_filter
            intensity = round(filter_strength.get()) if editing else page_item.filter_intensity
            width, height = (rect.height, rect.width) if page_item.rotation % 180 else (rect.width, rect.height)
            if applied_quad is not None:
                width, height = self.scan_dimensions(page_item.orient_scan_quad(applied_quad), width, height)
            if zoom_mode == zoom_choices[0]:
                scale = max(1, canvas.winfo_width() - 2 * margin) / width
            elif zoom_mode == zoom_choices[1]:
                scale = max(1, canvas.winfo_height() - 2 * margin) / height
            elif zoom_mode == zoom_choices[2]:
                scale = 1
            else:
                scale = int(zoom_mode[:-1]) / 100
            # Limita a memória consumida por páginas excepcionalmente grandes.
            scale = min(scale, 10, math.sqrt(48_000_000 / (width * height)))
            view = (scale, id(page_item), page_item.rotation, page_item.mirrored, applied_quad,
                    active_filter, intensity)
            if view == rendered_view:
                layout_preview()
                return
            with fitz.open(page_item.source) as document:
                page = document.load_page(page_item.original_page - 1)
                if applied_quad is not None:
                    pixmap, _, _ = self.render_scan(page, page_item, applied_quad, scale)
                else:
                    matrix = fitz.Matrix(scale, scale).prerotate(page_item.rotation)
                    if page_item.mirrored:
                        matrix.prescale(-1, 1)
                    pixmap = page.get_pixmap(matrix=matrix, colorspace=fitz.csRGB, alpha=False)
                pixmap = apply_page_filter(pixmap, active_filter, intensity)
                data = pixmap.tobytes("png")
            window.preview_photo = tk.PhotoImage(master=window, data=data)
            image_width, image_height = window.preview_photo.width(), window.preview_photo.height()
            canvas.itemconfigure(image_id, image=window.preview_photo)
            rendered_view = view
            layout_preview()

        def update_intensity_controls():
            intensity_label.configure(text=f"{round(filter_strength.get())}%")
            if filter_value.get() == "none":
                intensity_controls.pack_forget()
            else:
                intensity_controls.pack(before=scan_actions, pady=(0, 6))

        def change_scan_filter():
            if scan_active:
                update_intensity_controls()
                queue_preview()

        def refresh_preview():
            nonlocal resize_job
            resize_job = None
            try:
                render_preview()
            except Exception as exc:
                messagebox.showerror("Visualizar página", str(exc), parent=window)

        def queue_preview(_event=None):
            nonlocal resize_job
            if resize_job is not None:
                window.after_cancel(resize_job)
            resize_job = window.after(75, refresh_preview)

        def commit_zoom(_event=None):
            nonlocal zoom_mode
            value = zoom_value.get().strip()
            if value in zoom_choices:
                zoom_mode = value
            elif re.fullmatch(r"[0-9]{1,4}%?", value) and 1 <= int(value.rstrip("%")) <= 1000:
                zoom_mode = f"{int(value.rstrip('%'))}%"
            else:
                window.bell()
            zoom_value.set(zoom_mode)
            queue_preview()

        def wheel_zoom(event):
            nonlocal zoom_mode
            if rendered_view is not None and event.delta:
                current = rendered_view[0] * 100
                if resize_job is not None and zoom_mode.endswith("%"):
                    current = int(zoom_mode[:-1])
                ratio = 1.2 ** (event.delta / 120)
                percentage = max(1, min(1000, round(current * ratio)))
                if percentage == round(current):
                    percentage = max(1, min(1000, percentage + (1 if event.delta > 0 else -1)))
                zoom_mode = f"{percentage}%"
                zoom_value.set(zoom_mode)
                queue_preview()
            return "break"

        def current_page_index():
            return next((i for i, item in enumerate(self.pages) if item is page_item), None)

        def toggle_preview_ocr():
            current = current_page_index()
            if self.loading or scan_active or current is None:
                ocr_value.set(page_item.ocr)
                return
            page_item.ocr = ocr_value.get()
            self.set_ocr_badge(current, page_item.ocr)
            self.save_current_session()

        def update_navigation():
            current = current_page_index()
            previous.configure(state="normal" if current is not None and current > 0 else "disabled")
            following.configure(
                state="normal" if current is not None and current + 1 < len(self.pages) else "disabled"
            )

        def update_page_label():
            current = current_page_index()
            position = f"{current + 1}. " if current is not None else ""
            marker = " · Escaneamento aplicado" if page_item.has_scan else ""
            page_label.configure(
                text=f"{position}{page_item.source.name} (pág. {page_item.original_page}){marker}"
            )

        def navigate(offset):
            nonlocal page_item, rect
            if scan_active:
                return
            current = current_page_index()
            if current is None or not 0 <= current + offset < len(self.pages):
                update_navigation()
                return
            target_index = current + offset
            target = self.pages[target_index]
            old_item, old_rect = page_item, rect
            try:
                with fitz.open(target.source) as document:
                    rect = document.load_page(target.original_page - 1).rect
                page_item = target
                render_preview()
            except Exception as exc:
                page_item, rect = old_item, old_rect
                messagebox.showerror(
                    "Visualizar página", f"Não foi possível abrir a página.\n\n{exc}", parent=window
                )
                return
            canvas.xview_moveto(0)
            canvas.yview_moveto(0)
            window.title(f"{target.source.name} — página {target.original_page}")
            ocr_value.set(target.ocr)
            update_page_label()
            update_navigation()
            return True

        def transform_preview(operation):
            if self.loading or not any(item is page_item for item in self.pages):
                return
            previous = (page_item.rotation, page_item.mirrored)
            self.transform_page_state(page_item, operation)
            try:
                with fitz.open(page_item.source) as document:
                    thumbnail = self.render_transformed_thumbnail(document[page_item.original_page - 1], page_item)
                render_preview()
            except Exception as exc:
                page_item.rotation, page_item.mirrored = previous
                messagebox.showerror("Visualizar página", str(exc), parent=window)
                return
            page_item.thumbnail = thumbnail
            page_item.photo = None
            self.refresh_cards()

        def draw_quad():
            canvas.delete("scan-overlay")
            scan_handles.clear()
            points = tuple((left + x * image_width, top + y * image_height) for x, y in quad)
            for i, (x, y) in enumerate(points):
                j = (i + 1) % 4
                for color, width in (("#123049", 5), ("#40cfff", 2)):
                    canvas.create_line(x, y, *points[j], fill=color, width=width, tags="scan-overlay")

            def handle(x, y, indices, size, fill):
                item = canvas.create_oval(x - size, y - size, x + size, y + size,
                                          fill=fill, outline="#123049", width=2, tags="scan-overlay")
                scan_handles[item] = indices

            handle(sum(x for x, _ in points) / 4, sum(y for _, y in points) / 4,
                   range(4), 8, "#40cfff")
            for i, (x, y) in enumerate(points):
                j = (i + 1) % 4
                nx, ny = points[j]
                handle((x + nx) / 2, (y + ny) / 2, (i, j), 5, "#40cfff")
                handle(x, y, (i,), 7, "white")

        def start_drag(event):
            nonlocal drag, panning
            current = canvas.find_withtag("current")
            indices = scan_handles.get(current[0]) if scan_active and current else None
            if indices is not None:
                drag = (canvas.canvasx(event.x), canvas.canvasy(event.y), quad, indices)
                return
            panning = any(last - first < 1 for first, last in (canvas.xview(), canvas.yview()))
            if panning:
                canvas.scan_mark(event.x, event.y)
                canvas.configure(cursor="fleur")

        def move_drag(event):
            nonlocal quad
            if panning:
                canvas.scan_dragto(event.x, event.y, gain=1)
                return
            if drag is None:
                return
            start_x, start_y, points, indices = drag
            dx = canvas.canvasx(event.x) - start_x
            dy = canvas.canvasy(event.y) - start_y
            if len(indices) == 2:
                a, b = (points[i] for i in indices)
                edge_x = (b[0] - a[0]) * image_width
                edge_y = (b[1] - a[1]) * image_height
                length = math.hypot(edge_x, edge_y)
                nx, ny = -edge_y / length, edge_x / length
                distance = dx * nx + dy * ny
                # Intersecta a aresta deslocada com as retas das duas laterais.
                shifts = {}
                for i, opposite in zip(indices, ((indices[0] - 1) % 4, (indices[1] + 1) % 4)):
                    sx = points[i][0] - points[opposite][0]
                    sy = points[i][1] - points[opposite][1]
                    projection = nx * sx * image_width + ny * sy * image_height
                    shifts[i] = (sx * distance / projection, sy * distance / projection)
            else:
                shifts = {i: (dx / image_width, dy / image_height) for i in indices}
            # Limita ambas as componentes pelo mesmo fator para manter a direção.
            fraction = 1.0
            lower, upper = -scan_bleed, 1 + scan_bleed
            for i, shift in shifts.items():
                for position, delta in zip(points[i], shift):
                    if delta:
                        bound = upper if delta > 0 else lower
                        fraction = min(fraction, (bound - position) / delta)
            candidate = list(points)
            for i, (sx, sy) in shifts.items():
                x, y = points[i]
                candidate[i] = (
                    max(lower, min(upper, x + sx * fraction)),
                    max(lower, min(upper, y + sy * fraction)),
                )
            for i, (ax, ay) in enumerate(candidate):
                bx, by = candidate[(i + 1) % 4]
                cx, cy = candidate[(i + 2) % 4]
                if (bx - ax) * (cy - by) - (by - ay) * (cx - bx) <= 1e-6:
                    return
            quad = tuple(candidate)
            draw_quad()

        def end_drag(_event=None):
            nonlocal drag, panning
            drag = None
            panning = False
            canvas.configure(cursor="")

        def revert_scan():
            if self.loading or current_page_index() is None or not page_item.has_scan:
                return
            targets = [item for item in self.pages if item.has_scan]
            if len(targets) > 1:
                choice = messagebox.askyesnocancel(
                    "Reverter escaneamento",
                    "Reverter o escaneamento de todas as páginas?\n\n"
                    "Sim: todas as páginas escaneadas\nNão: apenas esta página\nCancelar: manter como está",
                    parent=window,
                )
                if choice is None:
                    return
                if not choice:
                    targets = [page_item]
            old_settings = (page_item.scan_quad, page_item.page_filter, page_item.filter_intensity)
            page_item.scan_quad, page_item.page_filter, page_item.filter_intensity = None, "none", 100
            if not close_scan_panel():
                page_item.scan_quad, page_item.page_filter, page_item.filter_intensity = old_settings
                return
            for item in targets:
                item.scan_quad, item.page_filter, item.filter_intensity = None, "none", 100
                item.scan_history.clear()
            self.save_current_session()
            update_page_label()

        def set_scan_bounds(bounds):
            nonlocal quad
            end_drag()
            quad = bounds
            draw_quad()

        def apply_quad(advance=False):
            if self.loading or current_page_index() is None:
                return
            old_settings = (page_item.scan_quad, page_item.page_filter, page_item.filter_intensity)
            page_item.scan_quad = page_item.orient_scan_quad(quad, inverse=True)
            page_item.page_filter = filter_value.get()
            page_item.filter_intensity = round(filter_strength.get()) if page_item.page_filter != "none" else 100
            if not close_scan_panel():
                page_item.scan_quad, page_item.page_filter, page_item.filter_intensity = old_settings
                return
            page_item.scan_history.clear()
            self.save_current_session()
            update_page_label()
            if advance and navigate(1):
                open_scan_panel()

        def detect_current_bounds():
            with fitz.open(page_item.source) as document:
                page = document.load_page(page_item.original_page - 1)
                scale = min(2, 1000 / max(page.rect.width, page.rect.height))
                matrix = fitz.Matrix(scale, scale).prerotate(page_item.rotation)
                if page_item.mirrored:
                    matrix.prescale(-1, 1)
                gray = page.get_pixmap(matrix=matrix, colorspace=fitz.csGRAY, alpha=False)
                return detect_scan_quad(gray) or FULL_PAGE_QUAD

        def redetect_edges():
            try:
                set_scan_bounds(detect_current_bounds())
            except Exception as exc:
                messagebox.showerror("Detectar bordas", str(exc), parent=window)

        def open_scan_panel():
            nonlocal scan_active, quad
            if self.loading or current_page_index() is None:
                return
            try:
                quad = (page_item.orient_scan_quad(page_item.scan_quad)
                        if page_item.scan_quad is not None else detect_current_bounds())
                filter_value.set(page_item.page_filter)
                filter_strength.set(page_item.filter_intensity)
                render_preview(editing=True)
            except Exception as exc:
                messagebox.showerror("Escanear", str(exc), parent=window)
                return
            scan_active = True
            update_intensity_controls()
            if page_item.has_scan:
                revert_button.pack(side="left", before=cancel_button, padx=3)
            else:
                revert_button.pack_forget()
            current = current_page_index()
            apply_buttons[1].configure(state="normal" if current + 1 < len(self.pages) else "disabled")
            for button in toolbar_buttons:
                button.configure(state="disabled")
            scan_panel.pack(side="bottom", fill="x", before=frame)
            layout_preview()

        def close_scan_panel():
            nonlocal scan_active, quad
            try:
                render_preview(editing=False)
            except Exception as exc:
                messagebox.showerror("Escanear", str(exc), parent=window)
                return False
            scan_active = False
            end_drag()
            quad = FULL_PAGE_QUAD
            canvas.delete("scan-overlay")
            scan_handles.clear()
            scan_panel.pack_forget()
            layout_preview()
            for button in toolbar_buttons:
                button.configure(state="normal")
            update_navigation()
            return True

        canvas.bind("<ButtonPress-1>", start_drag)
        canvas.bind("<B1-Motion>", move_drag)
        canvas.bind("<ButtonRelease-1>", end_drag)
        def scroll_preview(event):
            canvas.yview_scroll(int(-event.delta / 120), "units")
            return "break"

        canvas.bind("<MouseWheel>", scroll_preview)
        canvas.bind("<Control-MouseWheel>", wheel_zoom)
        canvas.bind("<Configure>", queue_preview)
        zoom_box.bind("<<ComboboxSelected>>", commit_zoom)
        zoom_box.bind("<Return>", commit_zoom)
        zoom_box.bind("<FocusOut>", commit_zoom)
        def cleanup_preview(event):
            if event.widget is not window:
                return
            self.preview_windows.discard(window)
            if resize_job is not None:
                window.after_cancel(resize_job)

        window.bind("<Destroy>", cleanup_preview)
        window.protocol("WM_DELETE_WINDOW", window.destroy)
        scan_button.configure(command=open_scan_panel)
        apply_buttons[0].configure(command=apply_quad)
        apply_buttons[1].configure(command=lambda: apply_quad(advance=True))
        revert_button.configure(command=revert_scan)
        cancel_button.configure(command=close_scan_panel)
        update_page_label()
        window.update_idletasks()
        window.minsize(max(toolbar.winfo_reqwidth(), scan_panel.winfo_reqwidth()), 400)
        queue_preview()

    def on_cards_configure(self, _event=None) -> None:
        self.update_workspace_scrollregion()

    def update_workspace_scrollregion(self) -> None:
        bounds = self.canvas.bbox(self.cards_window)
        viewport_height = max(1, self.canvas.winfo_height() - 2)
        width, height = bounds[2:] if bounds else (1, 1)
        # Uma região menor que a área visível permite que o Canvas desloque a grade.
        self.canvas.configure(scrollregion=(0, 0, width, max(height, viewport_height)))
        if height <= viewport_height:
            self.canvas.yview_moveto(0)

    def on_canvas_configure(self, event: tk.Event) -> None:
        self.canvas.itemconfigure(self.cards_window, width=event.width)
        self.update_workspace_scrollregion()
        columns = max(1, event.width // CARD_WIDTH)
        if not self.pages or columns == self.layout_columns:
            return
        if self.resize_job:
            self.root.after_cancel(self.resize_job)
        self.resize_job = self.root.after(120, lambda: self.relayout_cards(columns))

    def relayout_cards(self, columns: int) -> None:
        """Reposiciona os cards existentes sem recriar widgets ou imagens."""
        if not self.card_widgets:
            return
        previous_view = self.canvas.yview()[0]
        for index, (card, _preview, _label) in self.card_widgets.items():
            row, column = divmod(index, columns)
            card.grid_configure(row=row, column=column)
        self.layout_columns = columns
        self.cards.update_idletasks()
        self.update_workspace_scrollregion()
        self.canvas.yview_moveto(previous_view)
        self.resize_job = None

    def scroll_workspace(self, *args: str | int) -> None:
        if not self.preview_windows and self.canvas.yview() != (0.0, 1.0):
            self.canvas.yview(*args)

    def on_mousewheel(self, event: tk.Event) -> None:
        widget = event.widget
        while widget is not None:
            if widget is self.canvas:
                self.scroll_workspace("scroll", int(-event.delta / 120), "units")
                return
            widget = widget.master

    def start_marquee(self, event: tk.Event) -> None:
        if self.loading or not self.pages:
            return
        x, y = self.marquee_canvas_coordinates(event)
        self.marquee_start_canvas = (x, y)
        self.marquee_start_screen = (event.x_root, event.y_root)
        additive_selection = event.state & (0x0004 | 0x0001)  # Ctrl ou Shift
        self.marquee_base_selection = set(self.selected) if additive_selection else set()
        self.marquee_moved = False
        self.marquee_active = True
        self.destroy_marquee_borders()

    def move_marquee(self, event: tk.Event) -> None:
        if not self.marquee_active or self.marquee_start_screen is None:
            return
        if max(
            abs(event.x_root - self.marquee_start_screen[0]),
            abs(event.y_root - self.marquee_start_screen[1]),
        ) < 5:
            return
        self.marquee_moved = True
        left, right = sorted((self.marquee_start_screen[0], event.x_root))
        top, bottom = sorted((self.marquee_start_screen[1], event.y_root))
        self.show_marquee_borders(left, top, right, bottom)
        self.selected = self.marquee_base_selection | self.pages_in_rectangle(left, top, right, bottom)
        self.selection_anchor = min(self.selected) if self.selected else None
        self.update_selection_styles()

    def finish_marquee(self, event: tk.Event) -> None:
        if not self.marquee_active or self.marquee_start_screen is None:
            return
        if self.marquee_moved:
            left, right = sorted((self.marquee_start_screen[0], event.x_root))
            top, bottom = sorted((self.marquee_start_screen[1], event.y_root))
            matching = self.pages_in_rectangle(left, top, right, bottom)
            self.selected = self.marquee_base_selection | matching
            self.selection_anchor = min(self.selected) if self.selected else None
            self.update_selection_styles()
        self.destroy_marquee_borders()
        self.marquee_active = False
        self.marquee_start_canvas = None
        self.marquee_start_screen = None
        self.marquee_base_selection.clear()
        self.marquee_moved = False

    def pages_in_rectangle(self, left: int, top: int, right: int, bottom: int) -> set[int]:
        return {
            index
            for index, (card, _preview, _label) in self.card_widgets.items()
            if card.winfo_rootx() < right
            and card.winfo_rootx() + card.winfo_width() > left
            and card.winfo_rooty() < bottom
            and card.winfo_rooty() + card.winfo_height() > top
        }

    def show_marquee_borders(self, left: int, top: int, right: int, bottom: int) -> None:
        if not self.marquee_borders:
            for _ in range(4):
                border = tk.Toplevel(self.root)
                border.overrideredirect(True)
                border.configure(background="#1677d2")
                try:
                    border.attributes("-topmost", True)
                    border.attributes("-disabled", True)
                except tk.TclError:
                    pass
                self.marquee_borders.append(border)
        width = max(2, right - left)
        height = max(2, bottom - top)
        thickness = 2
        geometries = (
            f"{width}x{thickness}+{left}+{top}",
            f"{width}x{thickness}+{left}+{bottom - thickness}",
            f"{thickness}x{height}+{left}+{top}",
            f"{thickness}x{height}+{right - thickness}+{top}",
        )
        for border, geometry in zip(self.marquee_borders, geometries):
            border.geometry(geometry)
            border.deiconify()

    def destroy_marquee_borders(self) -> None:
        for border in self.marquee_borders:
            border.destroy()
        self.marquee_borders.clear()

    def marquee_canvas_coordinates(self, event: tk.Event) -> tuple[float, float]:
        viewport_x = event.x_root - self.canvas.winfo_rootx()
        viewport_y = event.y_root - self.canvas.winfo_rooty()
        return self.canvas.canvasx(viewport_x), self.canvas.canvasy(viewport_y)

    def scroll_to_index(self, index: int) -> None:
        columns = max(1, self.canvas.winfo_width() // CARD_WIDTH)
        row = index // columns
        total_rows = max(1, (len(self.pages) + columns - 1) // columns)
        self.canvas.yview_moveto(row / total_rows)


def show_missing_python_dependency() -> None:
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(
        APP_TITLE,
        "A dependência essencial PyMuPDF não está instalada.\n\n"
        f"Interpretador em uso:\n{sys.executable}\n\n"
        "No terminal, abra a pasta do programa e execute:\n"
        f'"{sys.executable}" -m pip install -r requirements.txt',
        parent=root,
    )
    root.destroy()


def main() -> None:
    if len(sys.argv) == 5 and sys.argv[1] == "--internal-ocr":
        from ocrmypdf import ocr
        ocr(
            sys.argv[2], sys.argv[3], language=["por"], pages=sys.argv[4],
            force_ocr=True, output_type="pdf",
        )
        return
    if fitz is None:
        show_missing_python_dependency()
        raise SystemExit(1)
    root = tk.Tk()
    PdfToolsApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
