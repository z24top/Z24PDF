# -*- coding: utf-8 -*-
"""Z24PDF工作台：合并 / 查看编辑 / 打印 / 导出图片。"""
import io
import os
import shutil
import sys
import tempfile
import traceback
import ctypes
from pathlib import Path

import pymupdf as fitz
from PIL import Image

from PySide6.QtCore import Qt, QSize, QRect, QEvent, Signal, QTimer
from PySide6.QtGui import QPixmap, QImage, QPainter, QAction, QIcon, QKeySequence, QFont, QColor, QFontMetrics, QPalette, QPen
from PySide6.QtPrintSupport import QPrinter, QPrintDialog
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QDialog, QVBoxLayout, QHBoxLayout,
    QToolBar, QListWidget, QListWidgetItem, QScrollArea, QLabel, QSplitter,
    QPushButton, QFileDialog, QMessageBox, QInputDialog, QComboBox,
    QSpinBox, QFormLayout, QDialogButtonBox, QAbstractItemView, QSlider, QSizePolicy,
    QAbstractSpinBox, QStyledItemDelegate, QStyle
)

from i18n import tr, current_language, set_language, LANG_ZH, LANG_EN

VERSION = '1.01'  # 应用版本号，显示在窗口标题中

IMAGE_EXTS = {'.png', '.jpg', '.jpeg', '.bmp', '.gif', '.tif', '.tiff', '.webp'}
WORD_EXTS = {'.doc', '.docx', '.docm', '.rtf'}
SUPPORTED = IMAGE_EXTS | WORD_EXTS | {'.pdf'}


def resource(name):
    """兼容源码运行与 PyInstaller 单文件模式。"""
    return os.path.join(getattr(sys, '_MEIPASS', str(Path(__file__).parent)), name)


def apply_font():
    """按当前语言设置界面字体。"""
    family = 'Microsoft YaHei' if current_language() == LANG_ZH else 'Segoe UI'
    app = QApplication.instance()
    if app:
        app.setFont(QFont(family, 9))


def file_filter():
    """本地化的文件选择过滤器。"""
    exts = ('*.pdf *.doc *.docx *.docm *.rtf *.png *.jpg *.jpeg '
            '*.bmp *.gif *.tif *.tiff *.webp')
    return (
        f'{tr("filter_all")} ({exts});;'
        f'{tr("filter_pdf")} (*.pdf);;'
        f'{tr("filter_word")} (*.doc *.docx *.docm *.rtf);;'
        f'{tr("filter_image")} (*.png *.jpg *.jpeg *.bmp *.gif *.tif *.tiff *.webp)'
    )


def pdf_filter():
    return f'{tr("filter_pdf")} (*.pdf)'


# ---------------------------------------------------------------- 格式转换
def word_to_pdf_bytes(path):
    """借助本机 Microsoft Word 将 Word 文档转为 PDF 字节。"""
    import pythoncom
    import win32com.client.dynamic as com_dynamic
    pythoncom.CoInitialize()
    tmpdir = tempfile.mkdtemp(prefix='z24pdf_word_')
    try:
        out = os.path.join(tmpdir, 'converted.pdf')
        # 纯动态调度，避免打包后 gen_py 缓存写入失败
        dispatch = pythoncom.CoCreateInstanceEx(
            'Word.Application', None, pythoncom.CLSCTX_SERVER,
            None, (pythoncom.IID_IDispatch,)
        )[0]
        word = com_dynamic.Dispatch(dispatch)
        word.Visible = False
        try:
            word.DisplayAlerts = 0
        except Exception:
            pass
        try:
            doc = word.Documents.Open(
                os.path.abspath(path), ReadOnly=True,
                AddToRecentFiles=False, ConfirmConversions=False
            )
            try:
                doc.SaveAs2(out, FileFormat=17)  # wdFormatPDF
            finally:
                doc.Close(False)
        finally:
            word.Quit()
        with open(out, 'rb') as f:
            return f.read()
    finally:
        pythoncom.CoUninitialize()
        shutil.rmtree(tmpdir, ignore_errors=True)


def image_to_doc(path):
    """图片（含多帧 TIFF/GIF）逐页放入 PDF。"""
    doc = fitz.open()
    im = Image.open(path)
    for i in range(getattr(im, 'n_frames', 1)):
        im.seek(i)
        frame = im.convert('RGB')
        bio = io.BytesIO()
        frame.save(bio, format='PNG')
        data = bio.getvalue()
        w, h = frame.size
        scale = min(1.0, 1400.0 / max(w, h))
        page = doc.new_page(width=max(w * scale, 72), height=max(h * scale, 72))
        page.insert_image(page.rect, stream=data)
    return doc


def file_to_doc(path):
    ext = Path(path).suffix.lower()
    if ext not in SUPPORTED:
        raise ValueError(tr('err_unsupported_format', ext=ext))
    if ext == '.pdf':
        return fitz.open(stream=Path(path).read_bytes(), filetype='pdf')
    if ext in WORD_EXTS:
        return fitz.open(stream=word_to_pdf_bytes(path), filetype='pdf')
    return image_to_doc(path)


def merge_docs(docs):
    out = fitz.open()
    for doc in docs:
        out.insert_pdf(doc)
        doc.close()
    return out


def qpix(pix):
    img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
    return QPixmap.fromImage(img.copy())


def bordered_thumb(pix):
    """给缩略图绘制 1px 边框，不改变图像尺寸。"""
    out = QPixmap(pix)
    p = QPainter(out)
    p.setPen(QColor('#b9bec7'))
    p.drawRect(out.rect().adjusted(0, 0, -1, -1))
    p.end()
    return out


# ---------------------------------------------------------------- 自定义控件
class ThumbList(QListWidget):
    """拖动时在插入位置两页之间显示深灰色高亮条。"""

    dropReorder = Signal(int, list)  # 插入行号、被拖动的原始行号
    SELECT_COLOR = QColor('#999999')  # 选中区与插入提示条的灰色

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setDropIndicatorShown(False)
        self._drop_row = -1
        self._drag_rows = []  # 拖动开始时记录的选中行，避免 drop 时选中态丢失

    def _row_from_pos(self, pos):
        best, best_d = -1, float('inf')
        for i in range(self.count()):
            c = self.visualRect(self.model().index(i, 0)).center()
            d = (pos.x() - c.x()) ** 2 + (pos.y() - c.y()) ** 2
            if d < best_d:
                best_d, best = d, i
        if best < 0:
            return 0
        rect = self.visualRect(self.model().index(best, 0))
        c = rect.center()
        dx = abs(pos.x() - c.x()) / max(rect.width(), 1)
        dy = abs(pos.y() - c.y()) / max(rect.height(), 1)
        if dx >= dy:
            return best if pos.x() < c.x() else best + 1
        return best if pos.y() < c.y() else best + 1

    def startDrag(self, supportedActions):
        # 拖动开始时锁定选中行：Qt 在 InternalMove 拖动过程中可能改变选中态，
        # 若等到 dropEvent 再取 selectedItems() 会拿到空列表。
        self._drag_rows = sorted(self.row(i) for i in self.selectedItems())
        super().startDrag(supportedActions)

    def _is_internal_drag(self, event):
        """仅处理列表内部的缩略图排序；外部文件拖入交给主窗口。"""
        md = event.mimeData()
        return (bool(self._drag_rows) and
                md.hasFormat('application/x-qabstractitemmodeldatalist'))

    def dragEnterEvent(self, event):
        if not self._is_internal_drag(event):
            event.ignore()
            return
        # 必须显式接受，否则 Qt 在两页间隙位置会忽略放置，dropEvent 不触发
        event.acceptProposedAction()
        self._set_drop_row(event.position().toPoint())

    def dragMoveEvent(self, event):
        if not self._is_internal_drag(event):
            event.ignore()
            return
        event.acceptProposedAction()
        self._set_drop_row(event.position().toPoint())

    def dragLeaveEvent(self, event):
        self._clear_drop()
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        if not self._is_internal_drag(event):
            event.ignore()
            return
        event.acceptProposedAction()
        row = self._row_from_pos(event.position().toPoint())
        selected = self._drag_rows
        self._clear_drop()
        self._drag_rows = []
        if selected:
            self.dropReorder.emit(row, selected)

    def _set_drop_row(self, pos):
        row = self._row_from_pos(pos)
        if row != self._drop_row:
            self._drop_row = row
            self.viewport().update()

    def _clear_drop(self):
        if self._drop_row != -1:
            self._drop_row = -1
            self.viewport().update()

    def paintEvent(self, event):
        super().paintEvent(event)
        if self._drop_row < 0 or not self.count():
            return
        r = self._drop_row
        p = QPainter(self.viewport())
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)

        def bar(horizontal, a, b, c, d):
            # horizontal: y, x1, x2；vertical: x, y1, y2
            a, b = min(a, b), max(a, b)
            if b - a < 12:
                a, b = a - 10, b + 10
            # 半透明底色层：与提示条同为 5px 宽（无描边）
            p.setBrush(QColor(153, 153, 153, 90))
            p.drawRoundedRect(*((int(a), int(c) - 2.5, int(b - a), 5) if horizontal
                                else (int(c) - 2.5, int(a), 5, int(b - a))), 2, 2)
            # 提示条总宽 5px（含描边）：3px 填充矩形 + 2px 描边（两侧各 1px）
            p.setPen(QPen(ThumbList.SELECT_COLOR, 2))
            p.setBrush(ThumbList.SELECT_COLOR)
            p.drawRoundedRect(*((int(a + 3), int(c) - 1.5, int(b - a - 6), 3) if horizontal
                                else (int(c) - 1.5, int(a + 3), 3, int(b - a - 6))), 1, 1)
            p.setPen(Qt.NoPen)

        if r <= 0:
            rect = self.visualRect(self.model().index(0, 0))
            bar(True, rect.left() + 8, rect.right() - 8, rect.top() - 3, 0)
        elif r >= self.count():
            rect = self.visualRect(self.model().index(self.count() - 1, 0))
            bar(True, rect.left() + 8, rect.right() - 8, rect.bottom() + 3, 0)
        else:
            a = self.visualRect(self.model().index(r - 1, 0))
            b = self.visualRect(self.model().index(r, 0))
            if abs(a.center().y() - b.center().y()) < max(a.height(), b.height()) * 0.5:
                bar(False, min(a.top(), b.top()) + 8, max(a.bottom(), b.bottom()) - 8,
                    (a.right() + b.left()) // 2, 0)
            else:
                bar(True, min(a.left(), b.left()) + 8, max(a.right(), b.right()) - 8,
                    (a.bottom() + b.top()) // 2, 0)
        p.end()


class ThumbDelegate(QStyledItemDelegate):
    """缩略图条目委托：宽度统一，条目总高度随各自缩略图高度自适应。"""

    THUMB_W = 120          # 统一缩略图宽度
    GRID_W = 150           # 条目总宽度
    LABEL_H = 22           # 页码文字行高
    V_GAP = 6              # 缩略图与文字间距
    PAD = 4                # 上下内边距

    @staticmethod
    def _pixmap(index):
        pm = index.data(Qt.UserRole + 2)
        return pm if isinstance(pm, QPixmap) and not pm.isNull() else None

    @classmethod
    def item_size(cls, pm):
        """按缩略图实际比例计算条目尺寸（宽度统一，高度自适应）。"""
        h = 0 if pm is None else max(1, int(cls.THUMB_W * pm.height() / max(pm.width(), 1)))
        return QSize(cls.GRID_W, cls.PAD * 2 + h + cls.V_GAP + cls.LABEL_H)

    def _thumb_height(self, index):
        pm = self._pixmap(index)
        return self.item_size(pm).height() - self.PAD * 2 - self.V_GAP - self.LABEL_H

    def sizeHint(self, option, index):
        return self.item_size(self._pixmap(index))

    def paint(self, painter, option, index):
        selected = bool(option.state & QStyle.State_Selected)
        if selected:
            painter.fillRect(option.rect, ThumbList.SELECT_COLOR)
        elif option.state & QStyle.State_MouseOver:
            painter.fillRect(option.rect, option.palette.alternateBase())

        pm = self._pixmap(index)
        h = self._thumb_height(index)
        if pm is not None:
            x = option.rect.center().x() - self.THUMB_W // 2
            y = option.rect.top() + self.PAD
            target = pm.scaled(self.THUMB_W, h, Qt.IgnoreAspectRatio,
                               Qt.SmoothTransformation)
            painter.drawPixmap(x, y, target)
            painter.setPen(QColor('#b9bec7'))
            painter.drawRect(x, y, self.THUMB_W - 1, h - 1)
            text_rect = QRect(option.rect.left(), y + h + self.V_GAP,
                              option.rect.width(), self.LABEL_H)
        else:
            text_rect = option.rect

        text = index.data(Qt.DisplayRole) or ''
        # 选中底色是浅灰 #999999，用深色文字保证可读
        painter.setPen(QColor('#202124') if selected
                       else option.palette.color(QPalette.Text))
        painter.drawText(text_rect, Qt.AlignHCenter | Qt.AlignVCenter, text)


def draw_watermark(widget, painter):
    """在给定控件上绘制自适应铺满整个区域的红色 Z24.TOP 水印。"""
    rect = widget.rect()
    painter.fillRect(rect, QColor('#e4e6e9'))

    # 先用基准字号测量文字宽高，再反推出让文字宽度铺满区域 92% 的字号
    probe = QFont(QApplication.font())
    probe.setPointSize(50)
    probe.setBold(True)
    fm = QFontMetrics(probe)
    tw = max(fm.horizontalAdvance('Z24.TOP'), 1)
    th = max(fm.height(), 1)

    point_size = max(6, int(50 * rect.width() * 0.92 / tw))
    font = QFont(QApplication.font())
    font.setPointSize(point_size)
    font.setBold(True)
    painter.setFont(font)
    painter.setPen(QColor('#e53935'))

    # 单行高度：按对应字号重新测量
    line_h = max(QFontMetrics(font).height(), 1)
    # 垂直方向重复绘制，使水印铺满整个区域；行数随窗口高度自适应
    rows = max(1, int(rect.height() / (line_h * 1.25)))
    for i in range(rows):
        top = int((rect.height() - rows * line_h * 1.25) / 2) + int(i * line_h * 1.25)
        painter.drawText(QRect(rect.left(), top, rect.width(), line_h),
                         Qt.AlignCenter, 'Z24.TOP')


class WatermarkLabel(QLabel):
    """页面图像标签：无图像时绘制铺满的红色水印，有图像时显示页面。"""

    def paintEvent(self, event):
        pm = self.pixmap()
        if pm is None or pm.isNull():
            p = QPainter(self)
            draw_watermark(self, p)
            p.end()
        else:
            super().paintEvent(event)


class PageViewport(QWidget):
    """页面显示区背景：Z24.TOP 红色水印自适应缩放铺满整个区域。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName('pageViewport')

    def paintEvent(self, event):
        draw_watermark(self, QPainter(self))


# ---------------------------------------------------------------- 对话框
class MergeDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(tr('merge_title'))
        self.resize(620, 420)
        self.paths = []
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr('merge_hint')))
        self.list = QListWidget()
        lay.addWidget(self.list)
        row = QHBoxLayout()
        for key, slot in [('add_files', self.add_files), ('remove', self.remove),
                          ('move_up', self.move_up), ('move_down', self.move_down),
                          ('clear', self.clear)]:
            btn = QPushButton(tr(key))
            btn.clicked.connect(slot)
            row.addWidget(btn)
        lay.addLayout(row)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText(tr('start_merge'))
        bb.button(QDialogButtonBox.Cancel).setText(tr('cancel'))
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def refresh(self):
        self.list.clear()
        for i, path in enumerate(self.paths, 1):
            self.list.addItem(f'{i}.  {Path(path).name}    [{path}]')

    def add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(self, tr('select_merge_files'), '', file_filter())
        if paths:
            self.paths.extend(paths)
            self.refresh()

    def remove(self):
        for item in self.list.selectedItems():
            self.paths.pop(self.list.row(item))
        self.refresh()

    def move_up(self):
        row = self.list.currentRow()
        if row > 0:
            self.paths[row - 1], self.paths[row] = self.paths[row], self.paths[row - 1]
            self.refresh()
            self.list.setCurrentRow(row - 1)

    def move_down(self):
        row = self.list.currentRow()
        if 0 <= row < len(self.paths) - 1:
            self.paths[row + 1], self.paths[row] = self.paths[row], self.paths[row + 1]
            self.refresh()
            self.list.setCurrentRow(row + 1)

    def clear(self):
        self.paths = []
        self.refresh()

    def accept(self):
        if not self.paths:
            QMessageBox.warning(self, tr('warn'), tr('no_merge_files'))
            return
        super().accept()


class ExportDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(tr('export_title'))
        form = QFormLayout(self)
        self.fmt = QComboBox()
        self.fmt.addItems(['PNG', 'JPG'])
        self.dpi = QSpinBox()
        self.dpi.setRange(72, 600)
        self.dpi.setValue(150)
        self.dpi.setSuffix(' DPI')
        form.addRow(tr('image_format'), self.fmt)
        form.addRow(tr('resolution'), self.dpi)
        form.addRow(QLabel(tr('export_hint')))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText(tr('ok'))
        bb.button(QDialogButtonBox.Cancel).setText(tr('cancel'))
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        form.addRow(bb)


# ---------------------------------------------------------------- 主窗口
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(tr('app_title', version=VERSION))
        self.resize(1440, 900)
        self.doc = fitz.open()
        self.save_path = None
        self.dirty = False  # 是否有未保存的改动
        self.current = -1
        self.zoom = 1.0
        self.zoom_mode = 'free'
        self._toolbar_actions = []
        self._panning = False
        self._pan_last = None
        self.setAcceptDrops(True)  # 接受从资源管理器拖入的 PDF
        self._build_ui()
        self.installEventFilter(self)
        self.scroll.viewport().installEventFilter(self)
        self.page_label.installEventFilter(self)
        self.set_document(fitz.open())

    def _build_ui(self):
        bar = QToolBar(tr('main_toolbar'))
        bar.setToolButtonStyle(Qt.ToolButtonTextOnly)
        self.addToolBar(bar)

        def add_action(key, slot, shortcut=None):
            action = QAction(tr(key), self)
            action.triggered.connect(slot)
            if shortcut:
                action.setShortcut(QKeySequence(shortcut))
            bar.addAction(action)
            self._toolbar_actions.append((action, key))

        for key, slot, shortcut in [
            ('act_open', self.open_file, 'Ctrl+O'), ('act_merge', self.merge_files, None),
            ('act_insert', self.insert_files, None), (None, None, None),
            ('act_save', self.save_file, 'Ctrl+S'),
            ('act_save_as', lambda: self.save_file(True), 'Ctrl+Shift+S'), (None, None, None),
            ('act_rotate_left', self.rotate_left, None), ('act_rotate_right', self.rotate_right, None),
            ('act_delete', self.delete_pages, 'Del'), (None, None, None),
            ('act_print', self.print_pages, 'Ctrl+P'),
            ('act_export', self.export_images, None), (None, None, None),
            ('act_language', self.toggle_language, None),
        ]:
            if key is None:
                bar.addSeparator()
            else:
                add_action(key, slot, shortcut)

        split = QSplitter(Qt.Horizontal)
        self.setCentralWidget(split)

        left = QWidget()
        lv = QVBoxLayout(left)
        lv.setContentsMargins(6, 6, 6, 6)
        self.thumb_label = QLabel(tr('thumb_hint'))
        lv.addWidget(self.thumb_label)
        self.thumb = ThumbList()
        self.thumb.setViewMode(QListWidget.IconMode)
        self.thumb.setItemDelegate(ThumbDelegate())
        self.thumb.setIconSize(QSize(ThumbDelegate.THUMB_W, 400))
        self.thumb.setResizeMode(QListWidget.Adjust)
        self.thumb.setMovement(QListWidget.Free)
        self.thumb.setDragDropMode(QAbstractItemView.InternalMove)
        self.thumb.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.thumb.itemSelectionChanged.connect(self.on_selection_changed)
        self.thumb.dropReorder.connect(self.reorder_pages)
        lv.addWidget(self.thumb)
        row = QHBoxLayout()
        self.select_all_btn = QPushButton(tr('select_all'))
        self.select_all_btn.setObjectName('compact')
        self.select_all_btn.clicked.connect(self.select_all)
        row.addWidget(self.select_all_btn)
        self.invert_btn = QPushButton(tr('invert_selection'))
        self.invert_btn.setObjectName('compact')
        self.invert_btn.clicked.connect(self.invert_selection)
        row.addWidget(self.invert_btn)
        lv.addLayout(row)
        split.addWidget(left)

        right = QWidget()
        rv = QVBoxLayout(right)
        rv.setContentsMargins(6, 6, 6, 6)
        nav = QHBoxLayout()
        self.prev_btn = QPushButton(tr('prev_page'))
        self.prev_btn.clicked.connect(self.prev_page)
        nav.addWidget(self.prev_btn)
        self.next_btn = QPushButton(tr('next_page'))
        self.next_btn.clicked.connect(self.next_page)
        nav.addWidget(self.next_btn)
        self.page_spin = QSpinBox()
        self.page_spin.setButtonSymbols(QAbstractSpinBox.NoButtons)
        self.page_spin.valueChanged.connect(self.goto_page)
        nav.addWidget(self.page_spin)
        self.total_label = QLabel()
        nav.addWidget(self.total_label)
        nav.addStretch(1)
        minus = QPushButton('－')
        minus.setFixedWidth(34)
        minus.clicked.connect(lambda: self.set_zoom(int(self.zoom * 100) - 20))
        nav.addWidget(minus)
        self.zoom_slider = QSlider(Qt.Horizontal)
        self.zoom_slider.setRange(10, 600)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(180)
        self.zoom_slider.valueChanged.connect(self.set_zoom)
        nav.addWidget(self.zoom_slider)
        plus = QPushButton('＋')
        plus.setFixedWidth(34)
        plus.clicked.connect(lambda: self.set_zoom(int(self.zoom * 100) + 20))
        nav.addWidget(plus)
        self.zoom_label = QLabel('100%')
        nav.addWidget(self.zoom_label)
        self.fit_width_btn = QPushButton(tr('fit_width'))
        self.fit_width_btn.clicked.connect(lambda checked=False: self.fit('width'))
        nav.addWidget(self.fit_width_btn)
        self.fit_page_btn = QPushButton(tr('fit_page'))
        self.fit_page_btn.clicked.connect(lambda checked=False: self.fit('page'))
        nav.addWidget(self.fit_page_btn)
        rv.addLayout(nav)

        self.scroll = QScrollArea()
        self.scroll.setViewport(PageViewport())
        self.scroll.setWidgetResizable(False)
        self.scroll.setAlignment(Qt.AlignCenter)
        self.page_label = WatermarkLabel()
        self.page_label.setAlignment(Qt.AlignCenter)
        self.page_label.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.scroll.setWidget(self.page_label)
        rv.addWidget(self.scroll)
        split.addWidget(right)
        split.setStretchFactor(0, 0)
        split.setStretchFactor(1, 1)
        self.split = split  # 保存引用，用于首次显示时匹配缩略图宽度

        self.status = self.statusBar()
        self.setStyleSheet("""
            QWidget { background:#f5f6f8; color:#202124; }
            QWidget#pageViewport { background:transparent; }
            QToolBar { background:#fff; border-bottom:1px solid #d8dbe0; spacing:4px; padding:5px; }
            QToolBar QToolButton { padding:5px 10px; border-radius:4px; }
            QToolBar QToolButton:hover { background:#e8f0fe; }
            QListWidget { background:#fff; border:1px solid #d8dbe0; border-radius:4px; }
            QLabel { color:#202124; }
            QPushButton { padding:5px 10px; border:1px solid #c8ccd2; border-radius:4px; background:#fff; }
            QPushButton#compact { padding:4px 3px; }
            QPushButton:hover { background:#e8f0fe; }
            QSpinBox, QComboBox { border:1px solid #c8ccd2; border-radius:4px; padding:3px; background:#fff; }
        """)

    # ---------- 多语言 ----------
    def retranslate_ui(self):
        """运行时刷新所有界面文本。"""
        self.setWindowTitle(tr('app_title', version=VERSION))
        for action, key in self._toolbar_actions:
            action.setText(tr(key))
        self.thumb_label.setText(tr('thumb_hint'))
        self.select_all_btn.setText(tr('select_all'))
        self.invert_btn.setText(tr('invert_selection'))
        self.prev_btn.setText(tr('prev_page'))
        self.next_btn.setText(tr('next_page'))
        self.fit_width_btn.setText(tr('fit_width'))
        self.fit_page_btn.setText(tr('fit_page'))
        app = QApplication.instance()
        if app:
            app.setApplicationName(tr('app_name'))
        apply_font()
        self.refresh_thumbs()
        self.render_current()
        self.update_status()

    def toggle_language(self):
        """在中文 / 英文之间切换，并保存偏好。"""
        new_lang = LANG_EN if current_language() == LANG_ZH else LANG_ZH
        set_language(new_lang)
        self.retranslate_ui()

    # ---------- 文档与渲染 ----------
    def set_document(self, doc):
        old, self.doc = self.doc, doc
        old.close()
        self.dirty = False
        self.current = 0 if doc.page_count else -1
        self.refresh_thumbs()
        self.render_current()
        self.update_status()

    def refresh_thumbs(self):
        selected = sorted(self.thumb.row(i) for i in self.thumb.selectedItems())
        self.thumb.blockSignals(True)
        self.thumb.clear()
        for i in range(self.doc.page_count):
            zoom = 115.0 / max(self.doc.load_page(i).rect.width, 1)
            pix = self.render_page(i, zoom)
            item = QListWidgetItem(tr('page_item', n=i + 1))
            item.setData(Qt.UserRole, i)
            item.setData(Qt.UserRole + 2, pix)
            item.setSizeHint(ThumbDelegate.item_size(pix))
            item.setToolTip(tr('page_item_tip', n=i + 1))
            self.thumb.addItem(item)
        for row in selected:
            if row < self.thumb.count():
                self.thumb.item(row).setSelected(True)
        self.thumb.blockSignals(False)
        self.page_spin.blockSignals(True)
        self.page_spin.setRange(0, max(self.doc.page_count, 1))
        self.page_spin.setValue(self.current + 1 if self.current >= 0 else 0)
        self.page_spin.blockSignals(False)
        self.total_label.setText(tr('total_pages', n=self.doc.page_count))

    def render_page(self, index, zoom):
        pix = self.doc.load_page(index).get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        return qpix(pix)

    def render_current(self):
        if not 0 <= self.current < self.doc.page_count:
            self.page_label.clear()
            # 无文档时让标签撑满视口，水印才能铺满整个显示区
            vp = self.scroll.viewport()
            self.page_label.resize(vp.size())
            self._panning = False
            vp.setCursor(Qt.ArrowCursor)
            return
        if self.zoom_mode == 'width':
            vp = self.scroll.viewport()
            self.zoom = max(0.1, min((vp.width() - 40) / max(self.doc.load_page(self.current).rect.width, 1), 6.0))
        elif self.zoom_mode == 'page':
            vp = self.scroll.viewport()
            rect = self.doc.load_page(self.current).rect
            self.zoom = max(0.1, min(min((vp.width() - 40) / max(rect.width, 1),
                                         (vp.height() - 40) / max(rect.height, 1)), 6.0))
        pix = self.render_page(self.current, self.zoom)
        # 连续视图：当前页与下一页拼接，滚动时可在展示区同时看到两页的部分内容
        if self.current + 1 < self.doc.page_count:
            nxt = self.render_page(self.current + 1, self.zoom)
            gap = 14
            width = max(pix.width(), nxt.width())
            height = pix.height() + gap + nxt.height()
            combined = QPixmap(width, height)
            combined.fill(Qt.transparent)
            painter = QPainter(combined)
            painter.drawPixmap((width - pix.width()) // 2, 0, pix)
            painter.drawPixmap((width - nxt.width()) // 2, pix.height() + gap, nxt)
            painter.setPen(QPen(QColor('#c8ccd2'), 1))
            painter.drawLine(0, pix.height() + gap // 2, width, pix.height() + gap // 2)
            painter.end()
            pix = combined
        self.page_label.setPixmap(pix)
        self.page_label.resize(pix.size())
        self.zoom_slider.blockSignals(True)
        self.zoom_slider.setValue(int(round(self.zoom * 100)))
        self.zoom_slider.blockSignals(False)
        self.zoom_label.setText(f'{int(round(self.zoom * 100))}%')
        self.page_spin.blockSignals(True)
        self.page_spin.setValue(self.current + 1)
        self.page_spin.blockSignals(False)
        self._update_pan_cursor()
        self.update_status()

    def _can_pan(self):
        """页面超出可视区域时才允许平移。"""
        vp = self.scroll.viewport()
        return (self.page_label.width() > vp.width() or
                self.page_label.height() > vp.height())

    def _update_pan_cursor(self):
        if self._panning:
            return
        self.scroll.viewport().setCursor(
            Qt.OpenHandCursor if self._can_pan() else Qt.ArrowCursor)

    def update_status(self):
        name = Path(self.save_path).name if self.save_path else tr('unsaved_doc')
        self.status.showMessage(tr('status', name=name, n=self.doc.page_count,
                                   sel=len(self.thumb.selectedItems()),
                                   tip=tr('thumb_tip'),
                                   zoom=int(round(self.zoom * 100))))

    def selected_rows(self):
        return sorted(self.thumb.row(i) for i in self.thumb.selectedItems())

    # ---------- 导航与缩放 ----------
    def on_selection_changed(self):
        rows = self.selected_rows()
        if rows:
            self.current = rows[-1]
            self.render_current()
        else:
            self.update_status()

    def goto_page(self, value):
        if 1 <= value <= self.doc.page_count:
            self.current = value - 1
            self.thumb.blockSignals(True)
            self.thumb.setCurrentRow(self.current)
            self.thumb.blockSignals(False)
            self.render_current()

    def prev_page(self):
        if self.current > 0:
            self.goto_page(self.current)

    def next_page(self):
        if self.current < self.doc.page_count - 1:
            self.goto_page(self.current + 2)

    def set_zoom(self, value):
        self.zoom_mode = 'free'
        self.zoom = max(0.1, min(value / 100.0, 6.0))
        self.render_current()

    def fit(self, mode):
        self.zoom_mode = mode
        self.render_current()

    def _follow_page(self, page, to_top):
        """切换连续视图的起始页，并把滚动条置于新视图的顶端/底端。"""
        self.current = page
        self.render_current()
        self.thumb.blockSignals(True)
        if 0 <= page < self.thumb.count():
            self.thumb.setCurrentRow(page)
        self.thumb.blockSignals(False)
        vbar = self.scroll.verticalScrollBar()
        vbar.setValue(vbar.minimum() if to_top else vbar.maximum())

    def _wheel_pages(self, event):
        """普通滚轮连续滚动：到当前视图边界后自动接续上一页/下一页。"""
        if self.doc.page_count <= 0:
            return False
        delta = event.angleDelta().y()
        if delta == 0:
            return False
        vbar = self.scroll.verticalScrollBar()
        step = max(24, int(abs(delta) / 120 * 90))
        if delta < 0:  # 滚轮向下：页面内容向上移动
            space = vbar.maximum() - vbar.value()
            if space > 0:
                vbar.setValue(vbar.value() + min(space, step))
                return True
            if self.current + 1 < self.doc.page_count:
                self._follow_page(self.current + 1, to_top=True)
            return True
        # 滚轮向上：页面内容向下移动
        space = vbar.value() - vbar.minimum()
        if space > 0:
            vbar.setValue(vbar.value() - min(space, step))
            return True
        if self.current > 0:
            self._follow_page(self.current - 1, to_top=False)
        return True

    def eventFilter(self, obj, event):
        # 视口尺寸变化（含首次 show 布局完成、窗口缩放、分隔条拖动）时，
        # 无文档则让水印标签同步铺满整个视口。
        if obj is self.scroll.viewport() and event.type() == QEvent.Resize:
            if self.doc.page_count == 0:
                vp_size = self.scroll.viewport().size()
                if self.page_label.size() != vp_size:
                    self.page_label.resize(vp_size)
            return False
        watched = obj in (self.scroll.viewport(), self.page_label)
        if watched and event.type() == QEvent.Wheel and event.modifiers() & Qt.ControlModifier:
            self.zoom = max(0.1, min(self.zoom * (1.15 if event.angleDelta().y() > 0 else 1 / 1.15), 6.0))
            self.zoom_mode = 'free'
            self.render_current()
            return True
        if watched and event.type() == QEvent.Wheel:
            return self._wheel_pages(event)
        if watched and event.type() == QEvent.MouseButtonPress and event.button() == Qt.LeftButton and self._can_pan():
            self._panning = True
            self._pan_last = event.globalPosition().toPoint()
            self.scroll.viewport().setCursor(Qt.ClosedHandCursor)
            return True
        if event.type() == QEvent.MouseMove and self._panning:
            pos = event.globalPosition().toPoint()
            dx, dy = pos.x() - self._pan_last.x(), pos.y() - self._pan_last.y()
            self._pan_last = pos
            hbar = self.scroll.horizontalScrollBar()
            hbar.setValue(hbar.value() - dx)
            vbar = self.scroll.verticalScrollBar()
            vbar.setValue(vbar.value() - dy)
            return True
        if event.type() == QEvent.MouseButtonRelease and self._panning:
            self._panning = False
            self._update_pan_cursor()
            return True
        return super().eventFilter(obj, event)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        # 首次拿到有效宽度时，让缩略图面板宽度贴合单列缩略图
        if not getattr(self, '_split_sized', False) and self.split.width() > 0:
            left_w = (ThumbDelegate.GRID_W + 12 + 18)  # 网格宽 + 布局边距 + 滚动条余量
            self.split.setSizes([left_w, max(1, self.split.width() - left_w)])
            self._split_sized = True
        if self.doc.page_count == 0:
            self.page_label.resize(self.scroll.viewport().size())
        elif self.zoom_mode in ('width', 'page'):
            self.render_current()

    def select_all(self):
        self.thumb.selectAll()

    def invert_selection(self):
        for i in range(self.thumb.count()):
            item = self.thumb.item(i)
            item.setSelected(not item.isSelected())

    def reorder_pages(self, row, selected):
        moving = sorted(set(i for i in selected if 0 <= i < self.doc.page_count))
        if not moving:
            return
        remain = [i for i in range(self.doc.page_count) if i not in moving]
        at = max(0, min(row - sum(i < row for i in moving), len(remain)))
        try:
            new_doc = fitz.open()
            for idx in remain[:at] + moving + remain[at:]:
                new_doc.insert_pdf(self.doc, from_page=idx, to_page=idx)
            self.doc, old = new_doc, self.doc
            old.close()
            self.save_path = None
            self.dirty = True
            self.refresh_thumbs()
            self.thumb.blockSignals(True)
            self.thumb.clearSelection()
            for i in range(at, min(at + len(moving), self.thumb.count())):
                self.thumb.item(i).setSelected(True)
            self.thumb.blockSignals(False)
            self.current = min(at, self.doc.page_count - 1)
            self.render_current()
            self.update_status()
        except Exception as exc:
            QMessageBox.warning(self, tr('reorder_failed'), str(exc))
            self.refresh_thumbs()

    # ---------- 文件操作 ----------
    def confirm_discard(self):
        """有未保存改动时询问用户；返回 True 表示可继续打开新文件。"""
        if not self.dirty:
            return True
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Warning)
        box.setWindowTitle(tr('unsaved_title'))
        box.setText(tr('unsaved_text'))
        save_btn = box.addButton(tr('act_save'), QMessageBox.AcceptRole)
        cancel_btn = box.addButton(tr('cancel'), QMessageBox.RejectRole)
        discard_btn = box.addButton(tr('discard'), QMessageBox.DestructiveRole)
        box.setDefaultButton(save_btn)
        box.exec()
        clicked = box.clickedButton()
        if clicked is save_btn:
            self.save_file()
            return not self.dirty
        if clicked is cancel_btn:
            return False
        return True  # 不保存，丢弃改动继续打开

    def open_paths(self, paths):
        """打开一个或多个 PDF 路径；单个直接打开，多个按序合并。
        供文件对话框、命令行参数、拖放入口共用，统一做未保存检查。"""
        paths = [p for p in paths
                 if os.path.isfile(p) and Path(p).suffix.lower() == '.pdf']
        if not paths or not self.confirm_discard():
            return
        if len(paths) == 1:
            self.open_path(paths[0])
            return
        docs = []
        try:
            for p in paths:
                docs.append(fitz.open(stream=Path(p).read_bytes(), filetype='pdf'))
            total = sum(d.page_count for d in docs)
            self.set_document(merge_docs(docs))
            docs = []
            self.save_path = None
            self.dirty = True
            self.update_status()
            QMessageBox.information(self, tr('done'), tr('merged', n=len(paths), m=total))
        except Exception as exc:
            QMessageBox.critical(self, tr('open_failed'), str(exc))
        finally:
            for d in docs:
                d.close()

    def open_path(self, path):
        """打开指定路径的 PDF（已通过 open_paths 的未保存检查）。"""
        try:
            self.set_document(fitz.open(stream=Path(path).read_bytes(), filetype='pdf'))
            self.save_path = path
            self.update_status()
        except Exception as exc:
            QMessageBox.critical(self, tr('open_failed'), str(exc))

    def open_file(self):
        path, _ = QFileDialog.getOpenFileName(self, tr('open_pdf'), '', pdf_filter())
        if path:
            self.open_paths([path])

    # ---------- 拖放 ----------
    def _dropped_pdf_paths(self, event):
        paths = []
        md = event.mimeData()
        if not md.hasUrls():
            return paths
        for url in md.urls():
            if url.isLocalFile():
                p = url.toLocalFile()
                if os.path.isfile(p) and Path(p).suffix.lower() == '.pdf':
                    paths.append(p)
        return paths

    def dragEnterEvent(self, event):
        if self._dropped_pdf_paths(event):
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if self._dropped_pdf_paths(event):
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event):
        paths = self._dropped_pdf_paths(event)
        if paths:
            event.acceptProposedAction()
            self.open_paths(paths)
        else:
            super().dropEvent(event)

    def merge_files(self):
        dialog = MergeDialog(self)
        if dialog.exec() != QDialog.Accepted:
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        docs = []
        try:
            for path in dialog.paths:
                docs.append(file_to_doc(path))
            result = merge_docs(docs)
            docs = []
            self.set_document(result)
            self.save_path = None
            self.dirty = True
            self.update_status()
            QMessageBox.information(self, tr('done'), tr('merged', n=len(dialog.paths), m=result.page_count))
        except Exception as exc:
            QMessageBox.critical(self, tr('merge_failed'), f'{exc}\n\n{traceback.format_exc(limit=2)}')
        finally:
            for doc in docs:
                doc.close()
            QApplication.restoreOverrideCursor()

    def insert_files(self):
        if not self.doc.page_count:
            QMessageBox.information(self, tr('warn'), tr('need_doc'))
            return
        paths, _ = QFileDialog.getOpenFileNames(self, tr('select_insert_files'), '', file_filter())
        if not paths:
            return
        options = [tr('pos_after'), tr('pos_before'), tr('pos_end')]
        position, ok = QInputDialog.getItem(self, tr('insert_position'), tr('insert_to'), options, 0, False)
        if not ok:
            return
        base = max(self.current, 0)
        if position == options[2]:
            at = self.doc.page_count
        elif position == options[0]:
            at = base + 1
        else:
            at = base
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            added = 0
            for path in paths:
                doc = file_to_doc(path)
                self.doc.insert_pdf(doc, start_at=at)
                added += doc.page_count
                at += doc.page_count
                doc.close()
            self.dirty = True
            self.refresh_thumbs()
            self.current = min(at - 1, self.doc.page_count - 1)
            self.render_current()
            self.update_status()
            QMessageBox.information(self, tr('done'), tr('inserted', n=len(paths), m=added))
        except Exception as exc:
            QMessageBox.critical(self, tr('insert_failed'), f'{exc}\n\n{traceback.format_exc(limit=2)}')
        finally:
            QApplication.restoreOverrideCursor()

    def save_file(self, save_as=False):
        if not self.doc.page_count:
            QMessageBox.information(self, tr('warn'), tr('empty_doc'))
            return
        path = None if save_as else self.save_path
        if not path:
            path, _ = QFileDialog.getSaveFileName(self, tr('save_pdf'), '', pdf_filter())
        if not path:
            return
        path = path if path.lower().endswith('.pdf') else path + '.pdf'
        tmp = path + '.saving.pdf'
        try:
            self.doc.save(tmp, garbage=3, deflate=True)
            os.replace(tmp, path)
            self.save_path = path
            self.dirty = False
            self.update_status()
            QMessageBox.information(self, tr('done'), tr('saved', path=path))
        except Exception as exc:
            if os.path.exists(tmp):
                os.remove(tmp)
            QMessageBox.critical(self, tr('save_failed'), str(exc))

    # ---------- 编辑 ----------
    def rotate_pages(self, delta):
        rows = self.selected_rows()
        if not rows:
            QMessageBox.information(self, tr('warn'), tr('need_select_rotate'))
            return
        for row in rows:
            page = self.doc.load_page(row)
            page.set_rotation((page.rotation + delta) % 360)
        self.dirty = True
        self.refresh_thumbs()
        self.render_current()

    def rotate_left(self):
        self.rotate_pages(-90)

    def rotate_right(self):
        self.rotate_pages(90)

    def delete_pages(self):
        rows = self.selected_rows()
        if not rows:
            QMessageBox.information(self, tr('warn'), tr('need_select_delete'))
            return
        if QMessageBox.question(self, tr('confirm_delete'), tr('delete_question', n=len(rows)),
                                QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        for row in reversed(rows):
            self.doc.delete_page(row)
        self.dirty = True
        self.current = min(rows[0], self.doc.page_count - 1) if self.doc.page_count else -1
        self.refresh_thumbs()
        self.render_current()
        self.update_status()

    # ---------- 打印 / 导出 ----------
    def print_pages(self):
        rows = self.selected_rows() or ([self.current] if self.current >= 0 else [])
        if not rows:
            QMessageBox.information(self, tr('warn'), tr('need_select_print'))
            return
        printer = QPrinter(QPrinter.HighResolution)
        dialog = QPrintDialog(printer, self)
        dialog.setWindowTitle(tr('print_title', n=len(rows)))
        if dialog.exec() != QDialog.Accepted:
            return
        try:
            rect = printer.pageRect(QPrinter.DevicePixel)
            zoom = max(printer.resolution() / 72.0, 1.0)
            painter = QPainter(printer)
            for n, index in enumerate(rows):
                if n:
                    printer.newPage()
                pix = self.render_page(index, zoom)
                scale = min(rect.width() / pix.width(), rect.height() / pix.height())
                target = pix.scaled(max(int(pix.width() * scale), 1), max(int(pix.height() * scale), 1),
                                    Qt.KeepAspectRatio, Qt.SmoothTransformation)
                painter.drawPixmap(int(rect.x() + (rect.width() - target.width()) / 2),
                                   int(rect.y() + (rect.height() - target.height()) / 2), target)
            painter.end()
        except Exception as exc:
            QMessageBox.critical(self, tr('print_failed'), str(exc))

    def export_images(self):
        rows = self.selected_rows()
        if not rows:
            QMessageBox.information(self, tr('warn'), tr('need_select_export'))
            return
        dialog = ExportDialog(self)
        if dialog.exec() != QDialog.Accepted:
            return
        folder = QFileDialog.getExistingDirectory(self, tr('select_folder'))
        if not folder:
            return
        fmt, zoom = dialog.fmt.currentText(), dialog.dpi.value() / 72.0
        try:
            for index in rows:
                pix = self.doc.load_page(index).get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                pix.save(os.path.join(folder, f'{tr("page_filename", n=index + 1)}.{fmt.lower()}'))
            QMessageBox.information(self, tr('done'), tr('exported', n=len(rows), folder=folder))
        except Exception as exc:
            QMessageBox.critical(self, tr('export_failed'), str(exc))


def open_initial_files(window, args):
    """处理「右键 → 打开方式」或拖到 exe 上传入的 PDF 路径。"""
    paths = [arg.strip('"').strip("'") for arg in args]
    window.open_paths(paths)


def main():
    # 显式声明应用身份，避免 Windows 在拖入文件后按“文档窗口”分组，
    # 导致任务栏显示系统通用图标而不是 Z24 图标。
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            'Z24PDF.Workbench.1')
    except Exception:
        pass
    app = QApplication(sys.argv)
    apply_font()
    app.setApplicationName(tr('app_name'))
    icon_path = resource('z24.ico')
    icon = QIcon(icon_path) if os.path.exists(icon_path) else QIcon()
    if not icon.isNull():
        app.setWindowIcon(icon)
    window = MainWindow()
    if not icon.isNull():
        window.setWindowIcon(icon)
    window.show()
    # 窗口真正映射后再设置一次，确保任务栏按钮拿到正确的图标
    if not icon.isNull():
        QTimer.singleShot(0, lambda: window.setWindowIcon(QIcon(icon_path)))
    # 事件循环启动后再加载，确保窗口布局完成
    QTimer.singleShot(0, lambda: open_initial_files(window, sys.argv[1:]))
    sys.exit(app.exec())


if __name__ == '__main__':
    main()
