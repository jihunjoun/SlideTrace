"""Graphical interface (PySide6)."""

from __future__ import annotations

import os
import sys
from typing import List, Optional, Tuple

from PySide6.QtCore import QByteArray, QRectF, Qt, QThread, Signal
from PySide6.QtGui import QColor, QFont, QIcon, QImage, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QCheckBox, QComboBox, QFileDialog, QFrame,
                               QHBoxLayout, QHeaderView, QLabel, QLineEdit, QListWidget, QListWidgetItem,
                               QMainWindow, QMessageBox, QPlainTextEdit, QPushButton, QScrollArea, QSplitter,
                               QStackedWidget, QTableWidget, QTableWidgetItem, QTabWidget, QTreeWidget,
                               QTreeWidgetItem, QVBoxLayout, QWidget)

from . import __version__
from .compare import Comparison, compare_files, is_shared, object_ids, table_ids
from .parser import PptxFile
from .report import expand_paths, export_all, load_files
from .visual import COLORS, PairDiagram, graph_svg

EXTENSIONS = (".pptx", ".ppsx", ".potx")

STYLE = """
* { font-family: "Segoe UI", "Helvetica Neue", Arial, sans-serif; font-size: 10pt; color: #1f2933; }
QMainWindow, QWidget#root { background: #f4f5f7; }
QWidget#side { background: #243b53; }
QWidget#side QLabel { color: #d9e2ec; }
QLabel#brand { color: white; font-size: 15pt; font-weight: 600; }
QLabel#tagline { color: #9fb3c8; font-size: 9pt; }
QListWidget#files { background: #1b2d41; border: none; border-radius: 8px; padding: 4px; outline: none; }
QListWidget#files::item { color: #e6edf5; padding: 7px 8px; border-radius: 6px; }
QListWidget#files::item:selected { background: #3d5a80; }
QListWidget#files::item:hover:!selected { background: #2b425c; }
QPushButton { background: white; border: 1px solid #c5ccd6; border-radius: 6px; padding: 6px 14px; }
QPushButton:hover { background: #eef1f5; }
QPushButton:disabled { color: #9aa5b1; background: #f1f3f6; }
QPushButton#primary { background: #2f7dd1; border-color: #2f7dd1; color: white; font-weight: 600; }
QPushButton#primary:hover { background: #2769b3; }
QPushButton#primary:disabled { background: #a9c4e4; border-color: #a9c4e4; color: white; }
QPushButton#ghost { background: transparent; border: 1px solid #486581; color: #d9e2ec; }
QPushButton#ghost:hover { background: #2b425c; }
QTabWidget::pane { border: 1px solid #d9dee5; border-radius: 8px; background: white; top: -1px; }
QTabBar::tab { background: transparent; padding: 8px 18px; margin-right: 2px; color: #52606d;
               border-bottom: 2px solid transparent; }
QTabBar::tab:selected { color: #1f2933; font-weight: 600; border-bottom: 2px solid #2f7dd1; }
QTabBar::tab:hover:!selected { color: #1f2933; }
QTableWidget, QTreeWidget { background: white; border: 1px solid #e1e5ea; border-radius: 6px;
                            gridline-color: #eef0f3; alternate-background-color: #fafbfc;
                            selection-background-color: #dbe9fb; selection-color: #1f2933; }
QHeaderView::section { background: #f1f3f6; border: none; border-bottom: 1px solid #d9dee5;
                       padding: 6px 8px; font-weight: 600; color: #52606d; }
QLineEdit, QComboBox { background: white; border: 1px solid #c5ccd6; border-radius: 6px; padding: 5px 8px; }
QComboBox QAbstractItemView { background: white; selection-background-color: #dbe9fb; selection-color: #1f2933; }
QFrame#card { background: white; border: 1px solid #e1e5ea; border-radius: 10px; }
QLabel#cardValue { font-size: 22pt; font-weight: 600; }
QLabel#cardLabel { color: #6b7785; font-size: 9pt; }
QLabel#h2 { font-size: 11pt; font-weight: 600; }
QLabel#muted { color: #6b7785; }
QLabel#drop { color: #6b7785; font-size: 12pt; border: 2px dashed #c5ccd6; border-radius: 14px; background: white; }
QPlainTextEdit { background: white; border: 1px solid #e1e5ea; border-radius: 6px; font-family: Consolas, Menlo, monospace; }
QScrollArea { border: 1px solid #e1e5ea; border-radius: 6px; background: #f7f8fa; }
QSplitter::handle { background: transparent; }
QStatusBar { background: #f4f5f7; color: #52606d; }
"""


def _dot(color: str) -> QIcon:
    pm = QPixmap(14, 14)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.setBrush(QColor(color))
    p.setPen(Qt.NoPen)
    p.drawEllipse(2, 2, 10, 10)
    p.end()
    return QIcon(pm)


class Worker(QThread):
    progress = Signal(int, int)
    done = Signal(object)
    failed = Signal(str)

    def __init__(self, paths: List[str]):
        super().__init__()
        self.paths = paths

    def run(self):
        try:
            files = load_files(self.paths, progress=lambda n, total: self.progress.emit(n, total))
            self.done.emit(compare_files(files))
        except Exception as exc:  # reported in the window instead of being lost in the thread
            self.failed.emit(str(exc))


class SvgView(QWidget):
    """Shows SVG text at its natural size, scaled by a zoom factor."""

    clicked = Signal(float, float)  # position in SVG units

    def __init__(self):
        super().__init__()
        self.renderer = QSvgRenderer()
        self.zoom = 1.0
        self.svg = ""

    def set_svg(self, svg: str, zoom: Optional[float] = None):
        self.svg = svg
        self.renderer.load(QByteArray(svg.encode("utf-8")))
        if zoom is not None:
            self.zoom = zoom
        size = self.renderer.defaultSize()
        self.setFixedSize(int(size.width() * self.zoom), int(size.height() * self.zoom))
        self.update()

    def paintEvent(self, _event):
        if self.svg:
            p = QPainter(self)
            p.setRenderHint(QPainter.Antialiasing)
            self.renderer.render(p, QRectF(0, 0, self.width(), self.height()))
            p.end()

    def mousePressEvent(self, event):
        pos = event.position()
        self.clicked.emit(pos.x() / self.zoom, pos.y() / self.zoom)

    def save(self, path: str, scale: float = 3.0):
        if path.lower().endswith(".svg"):
            with open(path, "w", encoding="utf-8") as fh:
                fh.write(self.svg)
            return
        size = self.renderer.defaultSize()
        image = QImage(int(size.width() * scale), int(size.height() * scale), QImage.Format_ARGB32)
        image.fill(QColor("white"))
        p = QPainter(image)
        p.setRenderHint(QPainter.Antialiasing)
        self.renderer.render(p)
        p.end()
        image.setDotsPerMeterX(11811)  # 300 dpi
        image.setDotsPerMeterY(11811)
        image.save(path)


def _table(columns: List[str], stretch: int = -1) -> QTableWidget:
    t = QTableWidget(0, len(columns))
    t.setHorizontalHeaderLabels(columns)
    t.verticalHeader().setVisible(False)
    t.verticalHeader().setDefaultSectionSize(26)
    t.setEditTriggers(QAbstractItemView.NoEditTriggers)
    t.setSelectionBehavior(QAbstractItemView.SelectRows)
    t.setAlternatingRowColors(True)
    t.setShowGrid(False)
    t.setSortingEnabled(True)
    t.setWordWrap(False)
    head = t.horizontalHeader()
    head.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    head.setSectionResizeMode(QHeaderView.Interactive)
    if stretch >= 0:
        head.setSectionResizeMode(stretch, QHeaderView.Stretch)
    else:
        head.setStretchLastSection(True)
    return t


class _Cell(QTableWidgetItem):
    """Table cell that sorts numbers as numbers and 'slide 10' after 'slide 2'."""

    def __lt__(self, other):
        a, b = self.data(Qt.UserRole), other.data(Qt.UserRole)
        if a is not None and b is not None:
            try:
                return a < b
            except TypeError:
                pass
        return self.text().lower() < other.text().lower()


def _fill(table: QTableWidget, rows: List[list], colors=None, widths=None):
    table.setSortingEnabled(False)
    table.setRowCount(len(rows))
    mono = QFont("Consolas")
    mono.setStyleHint(QFont.Monospace)
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            text = str(value)
            item = _Cell(text)
            digits = "".join(ch for ch in text if ch.isdigit())
            if isinstance(value, int):
                item.setData(Qt.UserRole, value)
            elif text.startswith("slide ") and digits:
                item.setData(Qt.UserRole, int(digits))
            if text.startswith("{") or (text.isdigit() and len(text) > 6):
                item.setFont(mono)
            item.setToolTip(text)
            if colors and c == 0 and colors[r]:
                item.setIcon(_dot(colors[r]))
            table.setItem(r, c, item)
    table.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)  # keep the given order until a header is clicked
    table.setSortingEnabled(True)
    if widths:
        for c, w in enumerate(widths):
            if w:
                table.setColumnWidth(c, w)


class Card(QFrame):
    def __init__(self, label: str):
        super().__init__()
        self.setObjectName("card")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 10, 16, 12)
        lay.setSpacing(0)
        self.value = QLabel("0")
        self.value.setObjectName("cardValue")
        text = QLabel(label)
        text.setObjectName("cardLabel")
        lay.addWidget(self.value)
        lay.addWidget(text)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("SlideTrace %s" % __version__)
        self.resize(1360, 860)
        self.setAcceptDrops(True)
        self.paths: List[str] = []
        self.result: Optional[Comparison] = None
        self.worker: Optional[Worker] = None
        self.diagram: Optional[PairDiagram] = None
        self.selected: Optional[Tuple[str, int]] = None
        self._build()
        self._refresh()

    # ---- layout ---------------------------------------------------------------
    def _build(self):
        root = QWidget()
        root.setObjectName("root")
        self.setCentralWidget(root)
        outer = QHBoxLayout(root)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        side = QWidget()
        side.setObjectName("side")
        side.setFixedWidth(300)
        s = QVBoxLayout(side)
        s.setContentsMargins(16, 18, 16, 16)
        s.setSpacing(10)
        brand = QLabel("SlideTrace")
        brand.setObjectName("brand")
        tagline = QLabel("Origin of slides across PPTX files")
        tagline.setObjectName("tagline")
        s.addWidget(brand)
        s.addWidget(tagline)
        s.addSpacing(8)
        row = QHBoxLayout()
        self.add_btn = QPushButton("Add files")
        self.add_btn.setObjectName("primary")
        self.add_btn.clicked.connect(self.add_files)
        self.folder_btn = QPushButton("Add folder")
        self.folder_btn.setObjectName("ghost")
        self.folder_btn.clicked.connect(self.add_folder)
        row.addWidget(self.add_btn)
        row.addWidget(self.folder_btn)
        s.addLayout(row)
        self.count_label = QLabel("No files")
        s.addWidget(self.count_label)
        self.file_list = QListWidget()
        self.file_list.setObjectName("files")
        self.file_list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.file_list.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.file_list.setTextElideMode(Qt.ElideMiddle)
        self.file_list.setWordWrap(False)
        self.file_list.currentRowChanged.connect(lambda _r: self._show_file())
        s.addWidget(self.file_list, 1)
        row = QHBoxLayout()
        self.remove_btn = QPushButton("Remove")
        self.remove_btn.setObjectName("ghost")
        self.remove_btn.clicked.connect(self.remove_selected)
        self.clear_btn = QPushButton("Clear")
        self.clear_btn.setObjectName("ghost")
        self.clear_btn.clicked.connect(self.clear)
        row.addWidget(self.remove_btn)
        row.addWidget(self.clear_btn)
        s.addLayout(row)
        self.export_btn = QPushButton("Export report")
        self.export_btn.setObjectName("ghost")
        self.export_btn.clicked.connect(self.export)
        s.addWidget(self.export_btn)
        outer.addWidget(side)

        self.stack = QStackedWidget()
        outer.addWidget(self.stack, 1)
        drop = QLabel("Drop PPTX files or a folder here\n\nor use Add files on the left")
        drop.setObjectName("drop")
        drop.setAlignment(Qt.AlignCenter)
        holder = QWidget()
        h = QVBoxLayout(holder)
        h.setContentsMargins(60, 60, 60, 60)
        h.addWidget(drop)
        self.stack.addWidget(holder)

        main = QWidget()
        m = QVBoxLayout(main)
        m.setContentsMargins(18, 14, 18, 8)
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(False)
        m.addWidget(self.tabs)
        self.stack.addWidget(main)
        self.tabs.addTab(self._overview_tab(), "Overview")
        self.tabs.addTab(self._compare_tab(), "Compare")
        self.tabs.addTab(self._matches_tab(), "Shared identifiers")
        self.tabs.addTab(self._inventory_tab(), "File contents")
        self.tabs.currentChanged.connect(lambda _i: (self._fit_graph(), self.diagram and self._draw_pair()))
        self.statusBar().showMessage("Ready")

    def _overview_tab(self) -> QWidget:
        tab = QWidget()
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(16, 16, 16, 16)
        lay.setSpacing(14)
        row = QHBoxLayout()
        row.setSpacing(12)
        self.cards = {}
        for key, label in (("files", "Files"), ("slide", "Shared slides"), ("table", "Shared tables"),
                           ("object", "Shared objects outside shared slides"),
                           ("dups", "Identifiers repeated in one file")):
            self.cards[key] = Card(label)
            row.addWidget(self.cards[key])
        lay.addLayout(row)
        split = QSplitter(Qt.Horizontal)
        left = QWidget()
        l = QVBoxLayout(left)
        l.setContentsMargins(0, 0, 0, 0)
        title = QLabel("Relationships between files")
        title.setObjectName("h2")
        l.addWidget(title)
        self.graph = SvgView()
        self.graph_area = QScrollArea()
        self.graph_area.setWidget(self.graph)
        self.graph_area.setAlignment(Qt.AlignCenter)
        self.graph_area.setStyleSheet("QScrollArea { background: white; }")
        self.graph_area.viewport().setStyleSheet("background: white;")
        l.addWidget(self.graph_area)
        split.addWidget(left)
        right = QWidget()
        r = QVBoxLayout(right)
        r.setContentsMargins(0, 0, 0, 0)
        title = QLabel("File pairs")
        title.setObjectName("h2")
        hint = QLabel("Double-click a pair to compare the two files.")
        hint.setObjectName("muted")
        r.addWidget(title)
        self.pairs = _table(["File A", "File B", "Slides", "Tables", "Objects"], stretch=0)
        self.pairs.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.pairs.horizontalHeader().setStretchLastSection(False)
        self.pairs.cellDoubleClicked.connect(self._open_pair)
        r.addWidget(self.pairs)
        r.addWidget(hint)
        split.addWidget(right)
        split.setSizes([640, 520])
        lay.addWidget(split, 1)
        return tab

    def _compare_tab(self) -> QWidget:
        tab = QWidget()
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(16, 16, 16, 16)
        row = QHBoxLayout()
        self.combo_a, self.combo_b = QComboBox(), QComboBox()
        for combo in (self.combo_a, self.combo_b):
            combo.setMinimumWidth(240)
            combo.currentIndexChanged.connect(lambda _i: self._show_pair())
        row.addWidget(QLabel("File A"))
        row.addWidget(self.combo_a)
        row.addSpacing(12)
        row.addWidget(QLabel("File B"))
        row.addWidget(self.combo_b)
        row.addStretch(1)
        save = QPushButton("Save figure")
        save.clicked.connect(self.save_figure)
        row.addWidget(save)
        lay.addLayout(row)
        split = QSplitter(Qt.Vertical)
        self.pair_view = SvgView()
        self.pair_view.clicked.connect(self._pair_clicked)
        self.pair_area = QScrollArea()
        self.pair_area.setWidget(self.pair_view)
        self.pair_area.setAlignment(Qt.AlignHCenter | Qt.AlignTop)
        split.addWidget(self.pair_area)
        bottom = QWidget()
        b = QVBoxLayout(bottom)
        b.setContentsMargins(0, 6, 0, 0)
        self.slide_title = QLabel("Click a slide to list its objects.")
        self.slide_title.setObjectName("h2")
        self.slide_info = QLabel("")
        self.slide_info.setObjectName("muted")
        self.slide_info.setTextInteractionFlags(Qt.TextSelectableByMouse)
        b.addWidget(self.slide_title)
        b.addWidget(self.slide_info)
        self.slide_objects = _table(["Object", "Kind", "a16:creationId", "In other file", "Table row and column IDs",
                                     "Text"])
        b.addWidget(self.slide_objects)
        split.addWidget(bottom)
        split.setSizes([520, 220])
        lay.addWidget(split, 1)
        return tab

    def _matches_tab(self) -> QWidget:
        tab = QWidget()
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(16, 16, 16, 16)
        row = QHBoxLayout()
        self.kind = QComboBox()
        self.kind.addItems(["All kinds", "slide", "table", "object"])
        self.kind.currentIndexChanged.connect(lambda _i: self._show_matches())
        self.search = QLineEdit()
        self.search.setPlaceholderText("Filter by file name, identifier or object name")
        self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(lambda _t: self._show_matches())
        self.inner = QCheckBox("Include objects inside shared slides")
        self.inner.toggled.connect(lambda _c: self._show_matches())
        row.addWidget(self.kind)
        row.addWidget(self.search, 1)
        row.addWidget(self.inner)
        lay.addLayout(row)
        self.matches = _table(["Kind", "Identifier", "File A", "Slide", "Item", "File B", "Slide", "Item", "Detail"])
        lay.addWidget(self.matches, 1)
        self.dup_title = QLabel("Identifiers repeated inside one file")
        self.dup_title.setObjectName("h2")
        lay.addWidget(self.dup_title)
        self.dups = _table(["Kind", "Identifier", "File", "Places"])
        self.dups.setMaximumHeight(150)
        lay.addWidget(self.dups)
        return tab

    def _inventory_tab(self) -> QWidget:
        tab = QWidget()
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(16, 16, 16, 16)
        self.file_title = QLabel("Select a file in the list on the left.")
        self.file_title.setObjectName("h2")
        lay.addWidget(self.file_title)
        split = QSplitter(Qt.Vertical)
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["Slide / object", "Kind", "Identifier", "sldId / p14:modId",
                                   "Table row and column IDs", "Text"])
        self.tree.setAlternatingRowColors(True)
        self.tree.setUniformRowHeights(True)
        split.addWidget(self.tree)
        self.details = QPlainTextEdit()
        self.details.setReadOnly(True)
        split.addWidget(self.details)
        split.setSizes([460, 200])
        lay.addWidget(split, 1)
        return tab

    # ---- file list ------------------------------------------------------------
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        self.add_paths([u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()])

    def add_files(self):
        names, _ = QFileDialog.getOpenFileNames(self, "Add PPTX files", "",
                                                "PowerPoint files (*.pptx *.ppsx *.potx);;All files (*)")
        self.add_paths(names)

    def add_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "Add a folder (searched recursively)")
        if folder:
            self.add_paths([folder])

    def add_paths(self, items: List[str]):
        known = {os.path.normcase(os.path.abspath(p)) for p in self.paths}
        added = 0
        for p in expand_paths([i for i in items if i]):
            key = os.path.normcase(os.path.abspath(p))
            if key not in known and p.lower().endswith(EXTENSIONS):
                known.add(key)
                self.paths.append(p)
                added += 1
        if added:
            self.analyze()
        elif items:
            self.statusBar().showMessage("No new PPTX files in the selection.")

    def remove_selected(self):
        rows = sorted({i.row() for i in self.file_list.selectedIndexes()}, reverse=True)
        for r in rows:
            if r < len(self.paths):
                del self.paths[r]
        if rows:
            self.analyze()

    def clear(self):
        self.paths = []
        self.analyze()

    # ---- analysis --------------------------------------------------------------
    def analyze(self):
        if self.worker and self.worker.isRunning():
            self.worker.wait()
        if not self.paths:
            self.result = None
            self._refresh()
            return
        self._busy(True)
        self.worker = Worker(list(self.paths))
        self.worker.progress.connect(lambda n, total: self.statusBar().showMessage("Reading %d of %d..." % (n, total)))
        self.worker.done.connect(self._done)
        self.worker.failed.connect(self._failed)
        self.worker.start()

    def _busy(self, busy: bool):
        for b in (self.add_btn, self.folder_btn, self.remove_btn, self.clear_btn, self.export_btn):
            b.setEnabled(not busy)

    def _failed(self, message: str):
        self._busy(False)
        QMessageBox.critical(self, "SlideTrace", "The analysis failed:\n%s" % message)

    def _done(self, result: Comparison):
        self._busy(False)
        self.result = result
        self._refresh()

    def _shown_matches(self):
        return [m for m in self.result.matches if not (m.kind != "slide" and m.inside_slide_match)]

    def _refresh(self):
        result = self.result
        has = bool(result and result.files)
        self.stack.setCurrentIndex(1 if has else 0)
        for b in (self.remove_btn, self.clear_btn, self.export_btn):
            b.setEnabled(has)
        self.file_list.clear()
        if not has:
            self.count_label.setText("No files")
            self.statusBar().showMessage("Ready")
            return
        linked = {n for p in result.pairs for n in (p.file_a, p.file_b)}
        for f in result.files:
            if f.error:
                line, color = f.error, "#e5484d"
            else:
                line = "%d slide%s  ·  %d object%s" % (len(f.slides), "" if len(f.slides) == 1 else "s",
                                                           f.object_count, "" if f.object_count == 1 else "s")
                if f.slides_with_id == 0 and f.objects_with_id == 0:
                    line += "  ·  no identifiers"
                color = "#3ecf8e" if f.name in linked else "#829ab1"
            item = QListWidgetItem(_dot(color), "%s\n%s" % (f.name, line))
            item.setToolTip(f.path)
            self.file_list.addItem(item)
        self.count_label.setText("%d file%s" % (len(result.files), "" if len(result.files) == 1 else "s"))

        shown = self._shown_matches()
        self.cards["files"].value.setText(str(len(result.files)))
        for kind in ("slide", "table", "object"):
            self.cards[kind].value.setText(str(sum(1 for m in shown if m.kind == kind and not m.template)))
        self.cards["dups"].value.setText(str(len(result.duplicates)))
        self.graph.set_svg(graph_svg(result, 760, 500))
        self._fit_graph()
        _fill(self.pairs, [[p.file_a, p.file_b, p.slides, p.tables, p.objects] for p in result.pairs],
              widths=[0, 0, 64, 64, 72])

        names = [f.name for f in result.files if not f.error]
        for combo in (self.combo_a, self.combo_b):
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(names)
            combo.blockSignals(False)
        if result.pairs:
            self._select_pair(result.pairs[0].file_a, result.pairs[0].file_b)
        else:
            if len(names) > 1:
                self.combo_b.setCurrentIndex(1)
            self._show_pair()
        self._show_matches()
        _fill(self.dups, [[d.kind, d.identifier, d.file, d.places] for d in result.duplicates],
              widths=[70, 300, 220])
        self.dup_title.setVisible(bool(result.duplicates))
        self.dups.setVisible(bool(result.duplicates))
        self.file_list.setCurrentRow(0)
        errors = sum(1 for f in result.files if f.error)
        if result.pairs:
            text = "%d files analyzed. %d file pair%s share identifiers." % (
                len(result.files), len(result.pairs), "" if len(result.pairs) == 1 else "s")
        else:
            text = "%d files analyzed. No identifiers are shared between them." % len(result.files)
        if errors:
            text += " %d file%s could not be read." % (errors, "" if errors == 1 else "s")
        self.statusBar().showMessage(text)

    # ---- compare ----------------------------------------------------------------
    def _file(self, name: str) -> Optional[PptxFile]:
        return next((f for f in self.result.files if f.name == name), None) if self.result else None

    def _select_pair(self, a: str, b: str):
        for combo, name in ((self.combo_a, a), (self.combo_b, b)):
            combo.blockSignals(True)
            combo.setCurrentIndex(max(combo.findText(name), 0))
            combo.blockSignals(False)
        self._show_pair()

    def _open_pair(self, row: int, _col: int):
        self._select_pair(self.pairs.item(row, 0).text(), self.pairs.item(row, 1).text())
        self.tabs.setCurrentIndex(1)

    def _show_pair(self):
        fa, fb = self._file(self.combo_a.currentText()), self._file(self.combo_b.currentText())
        self.selected = None
        self.slide_title.setText("Click a slide to list its objects.")
        self.slide_info.setText("")
        self.slide_objects.setRowCount(0)
        if fa is None or fb is None:
            self.diagram = None
            self.pair_view.set_svg("")
            return
        self.diagram = PairDiagram(fa, fb)
        self._draw_pair()

    def _draw_pair(self):
        self.diagram.selected = self.selected
        width = max(self.pair_area.viewport().width() - 8, 600)
        self.pair_view.set_svg(self.diagram.svg(), min(max(width / PairDiagram.WIDTH, 0.8), 1.5))

    def _fit_graph(self):
        if not self.graph.svg:
            return
        if not self.result:
            return
        view = self.graph_area.viewport().size()
        self.graph.set_svg(graph_svg(self.result, max(view.width() - 4, 460), max(view.height() - 4, 320)), 1.0)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._fit_graph()
        if self.diagram:
            self._draw_pair()

    def showEvent(self, event):
        super().showEvent(event)
        self._fit_graph()

    def _pair_clicked(self, x: float, y: float):
        if not self.diagram:
            return
        hit = self.diagram.hit(x, y)
        if hit is None:
            return
        self.selected = hit
        self._draw_pair()
        side, index = hit
        f, other = (self.diagram.fa, self.diagram.fb) if side == "a" else (self.diagram.fb, self.diagram.fa)
        s = f.slides[index]
        other_objects, other_tables = object_ids(other), table_ids(other)
        self.slide_title.setText("%s, %s" % (f.name, s.label))
        self.slide_info.setText("p14:creationId %s    sldId %s    part %s    SHA-256 %s" % (
            s.creation_id or "(none)", s.sld_id or "(none)", s.part, s.sha256))
        rows, colors = [], []
        for o in s.objects:
            hit_o = is_shared(o, other_objects, other_tables)
            rows.append(["    " * o.depth + (o.name or "unnamed"), o.kind, o.creation_id or "(none)",
                         "yes" if hit_o else "no", " ".join(o.row_ids + o.col_ids), o.text])
            colors.append(COLORS["object"] if hit_o else "#c5ccd6")
        _fill(self.slide_objects, rows, colors, widths=[220, 90, 320, 100, 220])

    def save_figure(self):
        if not self.diagram:
            return
        name, _ = QFileDialog.getSaveFileName(self, "Save figure", "slide_correspondence.png",
                                              "PNG image, 300 dpi (*.png);;SVG drawing (*.svg)")
        if name:
            self.pair_view.save(name)
            self.statusBar().showMessage("Figure saved to %s" % name)

    # ---- matches -----------------------------------------------------------------
    def _show_matches(self):
        if not self.result:
            return
        kind = self.kind.currentText()
        needle = self.search.text().strip().lower()
        rows, colors = [], []
        for m in self.result.matches:
            if kind != "All kinds" and m.kind != kind:
                continue
            if m.kind != "slide" and m.inside_slide_match and not self.inner.isChecked():
                continue
            row = [m.kind, m.identifier, m.file_a, m.slide_a, m.item_a, m.file_b, m.slide_b, m.item_b, m.detail]
            if needle and needle not in " ".join(row).lower():
                continue
            rows.append(row)
            if m.template:
                colors.append("#9aa5b1")
            elif m.kind == "slide":
                colors.append(COLORS["identical" if "identical" in m.detail else "modified"])
            else:
                colors.append(COLORS[m.kind])
        _fill(self.matches, rows, colors, widths=[80, 250, 170, 70, 180, 170, 70, 180])

    # ---- one file ------------------------------------------------------------------
    def _show_file(self):
        row = self.file_list.currentRow()
        self.tree.clear()
        if not self.result or row < 0 or row >= len(self.result.files):
            return
        f = self.result.files[row]
        self.file_title.setText(f.name)
        for s in f.slides:
            top = QTreeWidgetItem([s.label, "slide", s.creation_id or "(no p14:creationId)", s.sld_id, "", ""])
            font = top.font(0)
            font.setBold(True)
            top.setFont(0, font)
            parents = {0: top}
            for o in s.objects:
                node = QTreeWidgetItem([o.name or "unnamed", o.kind, o.creation_id or "(no a16:creationId)", o.mod_id,
                                        " ".join(o.row_ids + o.col_ids), o.text])
                parents.get(o.depth, top).addChild(node)
                parents[o.depth + 1] = node
            self.tree.addTopLevelItem(top)
        self.tree.expandAll()
        for c, w in enumerate((240, 100, 320, 130, 220)):
            self.tree.setColumnWidth(c, w)
        lines = ["Path              %s" % f.path, "SHA-256           %s" % f.sha256, "Size              %d bytes" % f.size]
        if f.error:
            lines.append("Error             %s" % f.error)
        else:
            lines += ["Application       %s %s" % (f.application or "(not stated)", f.app_version),
                      "Created           %s" % f.created, "Modified          %s" % f.modified,
                      "Last modified by  %s" % f.last_modified_by, "Revision          %s" % f.revision, "",
                      "Observations (limited to the applications examined in the study)"]
            lines += ["  - " + i for i in f.indicators]
        self.details.setPlainText("\n".join(lines))

    # ---- export ----------------------------------------------------------------------
    def export(self):
        if not self.result:
            return
        folder = QFileDialog.getExistingDirectory(self, "Choose a folder for the report")
        if not folder:
            return
        try:
            written = export_all(self.result, folder)
        except OSError as exc:
            QMessageBox.critical(self, "SlideTrace", "Could not write the report:\n%s" % exc)
            return
        self.statusBar().showMessage("Wrote %d files to %s" % (len(written), folder))
        QMessageBox.information(self, "SlideTrace", "Report written to:\n%s\n\nOpen report.html to read it."
                                % folder)


def run(paths: Optional[List[str]] = None) -> int:
    app = QApplication.instance() or QApplication(sys.argv[:1])
    app.setStyle("Fusion")
    app.setStyleSheet(STYLE)
    window = MainWindow()
    window.show()
    if paths:
        window.add_paths(paths)
    return app.exec()
