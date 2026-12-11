# -*- coding: utf-8 -*-
"""Z24PDF工作台：合并 / 查看编辑 / 打印 / 导出图片。"""
import csv
import io
import os
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
import traceback
import ctypes
from pathlib import Path

try:
    import winreg
except ImportError:  # 非 Windows 环境下静默降级，不影响其他功能
    winreg = None

import pymupdf as fitz
from PIL import Image

from PySide6.QtCore import Qt, QSize, QRect, QEvent, Signal, QTimer, QThread
from PySide6.QtGui import QPixmap, QImage, QPainter, QAction, QIcon, QKeySequence, QFont, QColor, QFontMetrics, QPalette, QPen, QShortcut
from PySide6.QtPrintSupport import QPrinter, QPrintDialog
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QDialog, QVBoxLayout, QHBoxLayout,
    QToolBar, QListWidget, QListWidgetItem, QScrollArea, QLabel, QSplitter,
    QPushButton, QFileDialog, QMessageBox, QInputDialog, QComboBox,
    QSpinBox, QFormLayout, QDialogButtonBox, QAbstractItemView, QSlider, QSizePolicy,
    QAbstractSpinBox, QStyledItemDelegate, QStyle, QMenu, QCheckBox
)

from i18n import tr, current_language, set_language, LANG_ZH, LANG_EN

VERSION = '1.21'  # 应用版本号，显示在窗口标题中

IMAGE_EXTS = {'.png', '.jpg', '.jpeg', '.bmp', '.gif', '.tif', '.tiff', '.webp'}
WORD_EXTS = {'.doc', '.docx', '.docm', '.rtf'}
SUPPORTED = IMAGE_EXTS | WORD_EXTS | {'.pdf'}

# ---------- 资源管理器右键菜单 ----------
_MERGE_VERB = 'Z24PDFMerge'
_MERGE_MAX_ARGS = 15  # 单进程一次调用可接收的上限

# 多进程聚合兜底：万一 Explorer 仍按"每文件一进程"启动（各自只有一个 %1），
# 各进程把路径写入共享队列，收集者等队列"安静"后一次性取走全部。
_MERGE_POLL_MS = 300       # 队列轮询间隔
_MERGE_QUIET_MS = 1800     # 连续这么久无新增，认定收齐
_MERGE_MAX_WAIT_MS = 12000 # 最长等待（覆盖 onefile 多进程解压时间差）


def _merge_shell_command(exe_path):
    """Player 模型 + %1：Explorer 每个选中文件各起一个进程，%1 是该文件路径。

    关键：Shell verb 命令里 %* 不展开（实测 argv 只有 --merge、无路径），
    必须用 %1。多文件靠文件锁 + 共享队列聚合成一个合并窗口，非主实例在
    初始化 Qt 之前静默退出，用户只看到一个窗口。
    """
    return '"{}" --merge %1'.format(exe_path)


def _merge_reg_paths():
    """返回需要写入 / 清理的注册表键路径（相对 HKCU）。"""
    paths = [r'Software\Classes\*\shell\%s' % _MERGE_VERB]
    for ext in sorted(SUPPORTED):
        key = ext.lstrip('.')
        paths.append(r'Software\Classes\SystemFileAssociations\%s\shell\%s'
                     % (key, _MERGE_VERB))
    return paths


def context_menu_registered(exe=None):
    """检测右键菜单是否已注册；exe 传入时同时要求命令指向该 exe。"""
    if not sys.platform.startswith('win'):
        return False
    try:
        import winreg
        base = r'Software\Classes\*\shell\%s\command' % _MERGE_VERB
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, base) as key:
            cmd, _ = winreg.QueryValueEx(key, '')
        if '--merge' not in cmd:
            return False
        if exe:
            expected = '"%s"' % exe
            return cmd.lower().startswith(expected.lower())
        return True
    except OSError:
        return False


def register_context_menu(exe=None):
    """注册右键菜单（精准注册各格式 + 通用兜底），返回 (成功, 错误)。"""
    if not sys.platform.startswith('win'):
        return False, 'Windows only'
    exe = exe or sys.executable
    try:
        import winreg
        # 精准注册：仅支持格式显示；再加 * 兜底，保证混合格式选中时一定出现
        # 注意 SystemFileAssociations 下的扩展名不带点（.pdf 要写成 pdf）
        paths = _merge_reg_paths()
        cmd = _merge_shell_command(exe)
        for path in paths:
            parent = path.rsplit('\\', 1)[0]
            winreg.CreateKey(winreg.HKEY_CURRENT_USER, parent)
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, path) as key:
                winreg.SetValueEx(key, '', 0, winreg.REG_SZ, tr('context_menu_title'))
                winreg.SetValueEx(key, 'Icon', 0, winreg.REG_SZ, exe)
                # Player 模型：每个选中文件各起一个进程，%1 是该文件路径。
                # 必须用 %1（Shell verb 中 %* 不展开，实测 argv 无任何路径）。
                # 多文件由文件锁 + 共享队列聚合成一个窗口，非主实例静默退出。
                winreg.SetValueEx(key, 'MultiSelectModel', 0, winreg.REG_SZ, 'Player')
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, path + '\\command') as key:
                winreg.SetValueEx(key, '', 0, winreg.REG_SZ, cmd)
        return True, ''
    except OSError as exc:
        return False, str(exc)


def unregister_context_menu():
    """注销右键菜单，返回 (成功, 错误)。"""
    if not sys.platform.startswith('win'):
        return True, ''
    try:
        import winreg
        paths = _merge_reg_paths()
        # 兼容旧版误写的带点键（.pdf 等），一并清理
        paths += [r'Software\Classes\SystemFileAssociations\%s\shell\%s' % (e, _MERGE_VERB)
                  for e in sorted(SUPPORTED)]
        # 用 RegDeleteTree 递归删除，避免 Shell 键被系统临时占用时 DeleteKey 拒绝访问
        try:
            import ctypes
            from ctypes import wintypes
            advapi = ctypes.WinDLL('advapi32', use_last_error=True)
            advapi.RegDeleteTreeW.argtypes = [wintypes.HKEY, wintypes.LPCWSTR]
            advapi.RegDeleteTreeW.restype = wintypes.LONG
        except Exception:
            advapi = None
        errors = []
        for path in paths:
            if advapi is not None:
                rc = advapi.RegDeleteTreeW(winreg.HKEY_CURRENT_USER, path)
                if rc not in (0, 2):  # 0 成功；2 键不存在
                    errors.append('RegDeleteTree %s: %d' % (path, rc))
            else:
                for sub in (path + '\\command', path):
                    try:
                        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, sub)
                    except FileNotFoundError:
                        pass
                    except OSError as exc:
                        errors.append(str(exc))
        return (not errors), '；'.join(errors[:2])
    except OSError as exc:
        return False, str(exc)


def _merge_queue_dir():
    """右键合并的跨进程共享队列目录（按用户隔离）。

    不能用内置 hash()——字符串哈希在进程间随机化，各进程会算出不同目录，
    导致聚合失效。这里用 md5 保证跨进程一致。
    """
    try:
        import getpass
        user = getpass.getuser()
    except Exception:
        user = 'user'
    import hashlib
    uid = hashlib.md5(user.encode('utf-8')).hexdigest()[:12]
    return os.path.join(tempfile.gettempdir(), 'z24pdf_merge_%s' % uid)


def _merge_queue_add(paths):
    """把本进程收到的文件写入共享队列；每个文件一个带时间戳的条目。"""
    try:
        d = _merge_queue_dir()
        os.makedirs(d, exist_ok=True)
        stamp = '%d_%s' % (int(time.time() * 1000), uuid.uuid4().hex[:8])
        for i, path in enumerate(paths):
            entry = os.path.join(d, '%s_%d' % (stamp, i))
            with open(entry, 'w', encoding='utf-8') as f:
                f.write(path)
        return True
    except OSError:
        return False


def _merge_queue_take(window_ms=None):
    """读取并清空队列，返回窗口期内全部文件（去重、按文件名保序、仅支持格式）。

    只有"收集者"进程调用。window_ms 为要回溯的时间窗（毫秒）；None 表示取全部。
    """
    d = _merge_queue_dir()
    result = []
    if not os.path.isdir(d):
        return result
    cutoff = None
    if window_ms is not None:
        cutoff = time.time() - window_ms / 1000.0 - 3  # 容忍进程启动时间差
    for name in sorted(os.listdir(d)):
        if name.startswith('collector.'):
            continue
        full = os.path.join(d, name)
        try:
            if cutoff is not None and os.path.getmtime(full) < cutoff:
                continue
            with open(full, encoding='utf-8') as f:
                path = f.read().strip()
            if path and is_supported_file(path) and path not in result:
                result.append(path)
        except OSError:
            continue
        finally:
            try:
                os.remove(full)
            except OSError:
                pass
    return result


def _merge_queue_count():
    """返回当前队列中的文件条目数（不含收集者标记）。"""
    d = _merge_queue_dir()
    if not os.path.isdir(d):
        return 0
    return sum(1 for n in os.listdir(d) if not n.startswith('collector.'))


def _merge_wait_quiet_then(done):
    """轮询队列，等"安静期"内条目数不再增长后调用 done(paths)。

    覆盖多进程解压启动时间差：直到连续 _MERGE_QUIET_MS 无新增，或超过
    _MERGE_MAX_WAIT_MS 才收齐。done 在主线程执行，可直接弹对话框。
    """
    state = {'last': -1, 'quiet': 0, 'elapsed': 0}

    def poll():
        count = _merge_queue_count()
        if count == state['last'] and count > 0:
            state['quiet'] += _MERGE_POLL_MS
        else:
            state['quiet'] = 0
        state['last'] = count
        state['elapsed'] += _MERGE_POLL_MS
        if state['quiet'] >= _MERGE_QUIET_MS or state['elapsed'] >= _MERGE_MAX_WAIT_MS:
            final_paths = _merge_queue_take()
            _dbg('QUIET done, collected %d: %r' % (len(final_paths), final_paths))
            done(final_paths)
        else:
            QTimer.singleShot(_MERGE_POLL_MS, poll)

    QTimer.singleShot(_MERGE_POLL_MS, poll)


def _merge_queue_clear():
    """清理队列目录中所有遗留条目。"""
    d = _merge_queue_dir()
    if not os.path.isdir(d):
        return
    for name in os.listdir(d):
        try:
            os.remove(os.path.join(d, name))
        except OSError:
            pass


def _dbg(msg):
    """右键合并诊断日志：仅当设置 Z24PDF_DEBUG=1 时写入，平时完全静默。"""
    if os.environ.get('Z24PDF_DEBUG') != '1':
        return
    try:
        import getpass
        uid = __import__('hashlib').md5(getpass.getuser().encode()).hexdigest()[:12]
        p = os.path.join(tempfile.gettempdir(), 'z24pdf_merge_debug_%s.log' % uid)
        with open(p, 'a', encoding='utf-8') as f:
            f.write('%s pid=%s %s\n' % (time.strftime('%H:%M:%S'), os.getpid(), msg))
    except Exception:
        pass


_MERGE_MASTER_LOCK = None  # 持有锁的文件对象；随进程退出由 OS 自动释放


def _merge_acquire_master():
    """用进程级文件锁选出唯一"主实例"（收集者）。

    与旧的 marker 文件相比，文件锁随进程退出自动释放，进程崩溃也不会
    留下"陈旧标记"导致后续右键收齐失败或被误判成新收集者。
    返回 True 表示本进程负责创建窗口并弹出合并对话框；False 表示已有
    主实例，本进程只需把文件入队后立即退出。
    """
    global _MERGE_MASTER_LOCK
    if _MERGE_MASTER_LOCK is not None:
        return True
    try:
        import msvcrt  # Windows 专有；非 Windows 时每个进程各自弹窗
    except ImportError:
        return True
    try:
        d = _merge_queue_dir()
        os.makedirs(d, exist_ok=True)
        lock_path = os.path.join(d, 'master.lock')
        f = open(lock_path, 'a+b')
        try:
            f.seek(0)
            if not f.read(1):
                f.write(b'0')
                f.flush()
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError:
            f.close()
            return False  # 已有主实例持有锁
        f.seek(0)
        f.truncate()
        f.write(str(os.getpid()).encode())
        f.flush()
        _MERGE_MASTER_LOCK = f
        return True
    except OSError:
        return True  # 无法确定时宁可自己收集，也不丢文件


# 兼容旧调用名
def _merge_ipc_try_collect():
    return _merge_acquire_master()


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


# ---------------------------------------------------------------- OCR
# 全自动：只识别 Z24PDF.exe 同目录的 tesseract.exe；不存在则不启用识别。
# 无任何用户设置项，固定使用中文+英文语言包。
_OCR_LANG = 'chi_sim+eng'
_NO_WINDOW = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
# 只保留有效文本的置信度下限；低于该值的多为噪点误识别
_OCR_MIN_CONF = 25


def _ocr_exe():
    """返回 exe 同目录的 tesseract.exe 路径；不存在返回空字符串。"""
    if getattr(sys, 'frozen', False):
        base = os.path.dirname(sys.executable)
    else:
        base = str(Path(__file__).parent)
    local = os.path.join(base, 'tesseract.exe')
    return local if os.path.isfile(local) else ''


def _ocr_words(exe, image, base, lang, psm, timeout=300):
    """运行一次 Tesseract 并返回 level 5 的词 TSV 行；失败抛异常。"""
    tsv_path = base + '.tsv'
    if os.path.exists(tsv_path):
        os.remove(tsv_path)
    cmd = [exe, image, base, '-l', lang, '--oem', '1', '--psm', str(psm),
           '-c', 'preserve_interword_spaces=1', 'tsv']
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8',
                          errors='replace', timeout=timeout, creationflags=_NO_WINDOW)
    if proc.returncode != 0:
        raise RuntimeError((proc.stderr or proc.stdout or '').strip()[:300])
    if not os.path.exists(tsv_path):
        raise RuntimeError('Tesseract did not produce TSV output.')
    rows = []
    with open(tsv_path, encoding='utf-8-sig', newline='') as f:
        for r in csv.DictReader(f, delimiter='\t'):
            if r.get('level') != '5':
                continue
            text = (r.get('text') or '').strip()
            if not text:
                continue
            try:
                conf = float(r.get('conf', '0'))
            except ValueError:
                continue
            if conf < _OCR_MIN_CONF:
                continue
            try:
                left, top, w, h = (float(r[k]) for k in
                                   ('left', 'top', 'width', 'height'))
            except (ValueError, KeyError):
                continue
            rows.append((text, left, top, w, h, conf))
    return rows


def _is_cjk(ch):
    """中文汉字或中文标点：这些字符之间不应插入空格。"""
    if not ch:
        return False
    o = ord(ch)
    return (0x3400 <= o <= 0x9FFF or 0x3000 <= o <= 0x303F or
            0xFF00 <= o <= 0xFFEF)


def _join_line_words(items):
    """拼接同一视觉行的词；只有明显间距且两侧非中文时才补空格。"""
    out = ''
    prev = None
    for x0, y0, x1, y1, text in items:
        if prev is not None:
            px1, ptext = prev
            gap = x0 - px1
            h = max(1.0, y1 - y0)
            if gap > h * 0.30 and not (_is_cjk(ptext[-1]) and _is_cjk(text[0])):
                out += ' '
        out += text
        prev = (x1, text)
    return out


def _join_selected_words(words):
    """按页与视觉行拼接选中词，避免 OCR 分词造成断行或多余空格。

    words: [(page_index, x0, y0, x1, y1, text), ...]
    """
    if not words:
        return ''
    pages = {}
    for w in words:
        pages.setdefault(w[0], []).append(w)
    lines = []
    for pidx in sorted(pages):
        items = sorted(pages[pidx], key=lambda t: (t[2], t[1]))
        groups, cur, cur_y = [], [], None
        for item in items:
            y0 = item[2]
            h = max(1.0, item[4] - item[2])
            if cur_y is None or abs(y0 - cur_y) <= h * 0.8:
                cur.append(item)
                cur_y = y0 if cur_y is None else (cur_y * (len(cur) - 1) + y0) / len(cur)
            else:
                groups.append(cur)
                cur, cur_y = [item], y0
        if cur:
            groups.append(cur)
        for group in groups:
            group = sorted(group, key=lambda t: t[1])  # 行内按横坐标排序
            lines.append(_join_line_words(
                [(t[1], t[2], t[3], t[4], t[5]) for t in group]))
    return '\n'.join(lines)


def _merge_selection_boxes(rects):
    """合并同一视觉行上相邻词的选中框，让连续文字高亮成一段。"""
    if not rects:
        return []
    merged = []
    for r in sorted(rects, key=lambda q: (q.y(), q.x())):
        for m in merged:
            gap = r.left() - m.right()
            same_line = (abs((m.top() + m.bottom()) / 2 -
                             (r.top() + r.bottom()) / 2) <= max(3, m.height() * 0.5))
            if same_line and 0 <= gap <= max(6, max(m.height(), r.height()) * 0.8):
                m.setLeft(min(m.left(), r.left()))
                m.setTop(min(m.top(), r.top()))
                m.setRight(max(m.right(), r.right()))
                m.setBottom(max(m.bottom(), r.bottom()))
                break
        else:
            merged.append(QRect(r))
    return merged


def ocr_page(page, exe, lang, dpi=300):
    """对单页做 OCR，把识别结果作为不可见文字层写回该页，返回写入词数。

    自适应版面：先用默认自动分页（psm 3，密集合同页表现最佳）；若识别词数
    很少（截图/短文本），再用整块模式（psm 6，短文本识别更准）复识别并择优。
    """
    scale = dpi / 72.0
    tmpdir = tempfile.mkdtemp(prefix='z24pdf_ocr_')
    try:
        pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
        img_path = os.path.join(tmpdir, 'page.png')
        pix.save(img_path)
        base = os.path.join(tmpdir, 'out')
        words = _ocr_words(exe, img_path, base, lang, 3)
        # 稀疏页/截图在 psm 3 下容易漏字或错字，改用整块模式（psm 6）
        if len(words) < 40:
            try:
                alt = _ocr_words(exe, img_path, base + '_b', lang, 6)
                # 整块模式明显丢字时沿用首次结果，否则采用它
                if alt and len(alt) >= len(words) * 0.5:
                    words = alt
            except Exception:
                pass  # 复识别失败时沿用首次结果
        count = 0
        for text, left, top, w, h, conf in words:
            x0 = left / scale
            y_baseline = (top + h * 0.85) / scale
            fontsize = max(6.0, h * 0.78 / scale)
            try:
                page.insert_text((x0, y_baseline), text,
                                 fontname='china-s', fontsize=fontsize,
                                 render_mode=3)
                count += 1
            except Exception:
                continue  # 个别字形不受支持时跳过，不影响整页
        return count
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


class OcrWorker(QThread):
    """后台对 PDF 逐页 OCR，避免阻塞界面。识别结果通过信号回传。"""
    done = Signal(str, int, int, int)  # (latin-1 编码的 PDF bytes, 词数, 页数, 文档代次)
    failed = Signal(str, int)

    def __init__(self, doc_bytes, targets, exe, lang, generation, parent=None):
        super().__init__(parent)
        self.doc_bytes = doc_bytes
        self.targets = list(targets)
        self.exe = exe
        self.lang = lang
        self.generation = generation

    def run(self):
        try:
            doc = fitz.open(stream=self.doc_bytes, filetype='pdf')
            words = 0
            for i in self.targets:
                if self.isInterruptionRequested():
                    return
                words += ocr_page(doc.load_page(i), self.exe, self.lang)
            data = doc.tobytes(garbage=3, deflate=True)
            doc.close()
            # QThread 信号跨线程传 bytes 有时编码异常，用 latin-1 字符串安全传递
            self.done.emit(data.decode('latin-1'), words, len(self.targets), self.generation)
        except Exception as exc:
            self.failed.emit(str(exc), self.generation)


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

    def __init__(self, parent=None):
        super().__init__(parent)
        self.redact_boxes = []   # 已确认的涂黑框，PDF 点坐标 (x0,y0,x1,y1)
        self.redact_drag = None  # 拖拽中的框，PDF 点坐标
        self.text_sel_boxes = []  # 文字选中高亮，标签坐标 QRect
        self.pdf_zoom = 1.0      # 像素 / PDF点 比例

    def _label_rect(self, box):
        x0, y0, x1, y1 = box
        z = self.pdf_zoom
        return QRect(int(x0 * z), int(y0 * z),
                     max(1, int((x1 - x0) * z)), max(1, int((y1 - y0) * z)))

    def paintEvent(self, event):
        pm = self.pixmap()
        if pm is None or pm.isNull():
            p = QPainter(self)
            draw_watermark(self, p)
            p.end()
        else:
            super().paintEvent(event)
            if self.text_sel_boxes or self.redact_boxes or self.redact_drag:
                p = QPainter(self)
                for r in self.text_sel_boxes:
                    p.fillRect(r, QColor(46, 140, 255, 95))  # 文字选中高亮
                for box in self.redact_boxes:
                    r = self._label_rect(box)
                    p.fillRect(r, QColor(0, 0, 0, 190))
                    p.setPen(QPen(QColor('#e53935'), 2))
                    p.drawRect(r)
                if self.redact_drag:
                    r = self._label_rect(self.redact_drag)
                    p.fillRect(r, QColor(0, 0, 0, 130))
                    p.setPen(QPen(QColor('#ff5252'), 2, Qt.DashLine))
                    p.drawRect(r)
                p.end()


class PageViewport(QWidget):
    """页面显示区背景：Z24.TOP 红色水印自适应缩放铺满整个区域。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName('pageViewport')

    def paintEvent(self, event):
        draw_watermark(self, QPainter(self))


# ---------------------------------------------------------------- 对话框
class MergeDialog(QDialog):
    def __init__(self, parent=None, initial_paths=None):
        super().__init__(parent)
        self.setWindowTitle(tr('merge_title'))
        self.resize(620, 420)
        # 右键 --merge 传入的文件预填；不支持的类型已由调用方过滤
        self.paths = list(dict.fromkeys(initial_paths or []))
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
        if self.paths:
            self.refresh()

    def refresh(self):
        self.list.clear()
        for i, path in enumerate(self.paths, 1):
            self.list.addItem(f'{i}.  {Path(path).name}    [{path}]')

    def append_late_files(self, paths):
        """右键多选时晚到进程投递的文件：动态追加进当前列表并去重。"""
        added = False
        for p in paths:
            if p not in self.paths:
                self.paths.append(p)
                added = True
        if added:
            self.refresh()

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
        # 文字选择：水平拖拽进入 I 型光标并框选文字，单击回到手形平移
        self._text_mode = False
        self._press_global = None
        self._press_local = None
        self._moved = False
        self._sel_anchor = None
        self._sel_end = None
        self._sel_words = []       # [(页, block, line, word_no, text), ...]
        # 页面渲染缓存：跨页滚动时复用已渲染页，避免重复栅格化造成卡顿
        self._pix_cache = {}
        # 当前拼接视图的页面高度，供跨页时保持视口内容视觉连续
        self._view_h0 = 0
        self._view_h1 = 0
        self._view_gap = 0
        self._view_offsets = []  # [(页索引, 视图内起点Y, 页高)]
        # 滚轮逐帧平滑滚动：累积滚轮增量后由定时器分帧推进
        self._wheel_accum = 0.0
        self._wheel_timer = QTimer(self)
        self._wheel_timer.setInterval(8)
        self._wheel_timer.timeout.connect(self._wheel_tick)
        # 涂黑模式状态
        self.redact_mode = False
        self.redact_boxes = {}       # {页索引: [(x0,y0,x1,y1), ...]} PDF 点坐标
        self._redact_start = None    # 框选起点（PDF 点坐标）
        self._redact_action = None
        # 自动 OCR 状态
        self._ocr_generation = 0     # 文档代次，防止旧识别结果覆盖新打开的文档
        self._ocr_worker = None
        self.setAcceptDrops(True)  # 接受从资源管理器拖入的 PDF
        self._build_ui()
        self.installEventFilter(self)
        self.scroll.viewport().installEventFilter(self)
        self.page_label.installEventFilter(self)
        # 文字选择模式下 Ctrl+C 复制选中内容（仅窗口级，不影响输入框自身复制）
        self._copy_shortcut = QShortcut(QKeySequence.Copy, self)
        self._copy_shortcut.setContext(Qt.WindowShortcut)
        self._copy_shortcut.activated.connect(self.copy_selection)
        self.set_document(fitz.open())

    def _build_ui(self):
        bar = QToolBar(tr('main_toolbar'))
        bar.setToolButtonStyle(Qt.ToolButtonTextOnly)
        self.addToolBar(bar)

        def add_action(key, slot, shortcut=None, checkable=False):
            action = QAction(tr(key), self)
            action.triggered.connect(slot)
            action.setCheckable(checkable)
            if shortcut:
                action.setShortcut(QKeySequence(shortcut))
            bar.addAction(action)
            self._toolbar_actions.append((action, key))
            return action

        for key, slot, shortcut, checkable in [
            ('act_open', self.open_file, 'Ctrl+O', False), ('act_merge', self.merge_files, None, False),
            ('act_insert', self.insert_files, None, False), (None, None, None, False),
            ('act_save', self.save_file, 'Ctrl+S', False),
            ('act_save_as', lambda: self.save_file(True), 'Ctrl+Shift+S', False), (None, None, None, False),
            ('act_rotate_left', self.rotate_left, None, False), ('act_rotate_right', self.rotate_right, None, False),
            ('act_delete', self.delete_pages, 'Del', False), (None, None, None, False),
            ('act_redact', self.toggle_redact, None, True), (None, None, None, False),
            ('act_print', self.print_pages, 'Ctrl+P', False),
            ('act_export', self.export_images, None, False),
            (None, None, None, False),
            ('act_language', self.toggle_language, None, False),
        ]:
            if key is None:
                bar.addSeparator()
            else:
                action = add_action(key, slot, shortcut, checkable)
                if key == 'act_redact':
                    self._redact_action = action

        # 右键合并菜单注册状态：仅反映并控制注册，不在启动时询问
        registered = context_menu_registered()
        # 已注册但 exe 路径变化、或命令/模型是旧格式（如 Document+%*，实测 %*
        # 在 Shell verb 中不展开、argv 无路径导致右键无反应），静默升级注册项。
        # 正确配置是 Player + %1，多文件由文件锁 + 队列聚合为一个窗口。
        if registered:
            expected = _merge_shell_command(sys.executable)
            current_cmd = ''
            current_model = ''
            try:
                import winreg as _wr
                with _wr.OpenKey(_wr.HKEY_CURRENT_USER,
                                 r'Software\Classes\*\shell\%s\command' % _MERGE_VERB) as k:
                    current_cmd = _wr.QueryValueEx(k, '')[0]
                with _wr.OpenKey(_wr.HKEY_CURRENT_USER,
                                 r'Software\Classes\*\shell\%s' % _MERGE_VERB) as k:
                    current_model = _wr.QueryValueEx(k, 'MultiSelectModel')[0]
            except OSError:
                pass
            if (not context_menu_registered(sys.executable)
                    or current_cmd != expected or current_model != 'Player'):
                register_context_menu()
                registered = context_menu_registered()
        self.context_check = QCheckBox(tr('context_menu_check'), self)
        self.context_check.setToolTip(tr('context_menu_tip'))
        self.context_check.setChecked(registered)
        self.context_check.toggled.connect(self.on_context_menu_toggled)
        bar.addWidget(self.context_check)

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

        # 涂黑模式的专用工具行（默认隐藏）
        self.redact_bar = QHBoxLayout()
        self.redact_hint = QLabel(tr('redact_hint'))
        self.redact_bar.addWidget(self.redact_hint)
        self.redact_bar.addStretch(1)
        self.redact_undo_btn = QPushButton(tr('redact_undo'))
        self.redact_undo_btn.clicked.connect(self.undo_redact_box)
        self.redact_bar.addWidget(self.redact_undo_btn)
        self.redact_clear_btn = QPushButton(tr('redact_clear'))
        self.redact_clear_btn.clicked.connect(self.clear_redact_boxes)
        self.redact_bar.addWidget(self.redact_clear_btn)
        self.redact_apply_btn = QPushButton(tr('redact_apply'))
        self.redact_apply_btn.clicked.connect(self.apply_redact)
        self.redact_bar.addWidget(self.redact_apply_btn)
        self.redact_done_btn = QPushButton(tr('redact_exit'))
        self.redact_done_btn.clicked.connect(self.toggle_redact)
        self.redact_bar.addWidget(self.redact_done_btn)
        for w in (self.redact_hint, self.redact_undo_btn, self.redact_clear_btn,
                  self.redact_apply_btn, self.redact_done_btn):
            w.setVisible(False)
        rv.addLayout(self.redact_bar)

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
        self.context_check.setText(tr('context_menu_check'))
        self.context_check.setToolTip(tr('context_menu_tip'))
        self.thumb_label.setText(tr('thumb_hint'))
        self.select_all_btn.setText(tr('select_all'))
        self.invert_btn.setText(tr('invert_selection'))
        self.prev_btn.setText(tr('prev_page'))
        self.next_btn.setText(tr('next_page'))
        self.fit_width_btn.setText(tr('fit_width'))
        self.fit_page_btn.setText(tr('fit_page'))
        self.redact_hint.setText(tr('redact_hint'))
        self.redact_undo_btn.setText(tr('redact_undo'))
        self.redact_clear_btn.setText(tr('redact_clear'))
        self.redact_apply_btn.setText(tr('redact_apply'))
        self.redact_done_btn.setText(tr('redact_exit'))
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

    def on_context_menu_toggled(self, checked):
        """复选框改变时注册 / 注销右键菜单；失败则回滚勾选状态。"""
        if checked:
            ok, err = register_context_menu()
        else:
            ok, err = unregister_context_menu()
        if not ok:
            self.context_check.blockSignals(True)
            self.context_check.setChecked(not checked)
            self.context_check.blockSignals(False)
            QMessageBox.warning(self, tr('warn'), tr('context_menu_failed', err=err))

    # ---------- 文档与渲染 ----------
    def set_document(self, doc):
        old, self.doc = self.doc, doc
        old.close()
        self._pix_cache.clear()  # 换文档后旧页缓存失效
        self.dirty = False
        self.current = 0 if doc.page_count else -1
        self.refresh_thumbs()
        self.render_current()
        self.update_status()
        self._auto_ocr()

    def _auto_ocr(self):
        """打开文档后，若 exe 同目录有 tesseract.exe 则自动识别无文字层的页。"""
        exe = _ocr_exe()
        if not exe or not os.path.isfile(exe) or not self.doc.page_count:
            return
        targets = [i for i in range(self.doc.page_count)
                   if not self.doc.load_page(i).get_text('text').strip()]
        if not targets:
            return
        # 取消尚未完成的旧识别，避免旧文档结果覆盖新文档
        if self._ocr_worker is not None and self._ocr_worker.isRunning():
            self._ocr_worker.requestInterruption()
            self._ocr_worker.wait(2000)
        self._ocr_generation += 1
        gen = self._ocr_generation
        lang = _OCR_LANG
        doc_bytes = self.doc.tobytes()
        worker = OcrWorker(doc_bytes, targets, exe, lang, gen, self)
        worker.done.connect(self._on_auto_ocr_done)
        worker.failed.connect(self._on_auto_ocr_failed)
        self._ocr_worker = worker
        worker.start()
        self.status.showMessage(tr('ocr_auto_start', n=len(targets)))

    def _on_auto_ocr_done(self, text, words, page_count, gen):
        if gen != self._ocr_generation:
            return  # 用户已打开其它文档，丢弃过期结果
        if not words:
            self.status.showMessage(tr('ocr_auto_none'))
            return
        data = text.encode('latin-1')
        new_doc = fitz.open(stream=data, filetype='pdf')
        old, self.doc = self.doc, new_doc
        old.close()
        self._pix_cache.clear()
        self.dirty = True
        self.refresh_thumbs()
        self.render_current()
        self.update_status()
        self.status.showMessage(tr('ocr_auto_done', n=page_count, m=words))

    def _on_auto_ocr_failed(self, err, gen):
        if gen != self._ocr_generation:
            return
        self.status.showMessage(tr('ocr_failed', err=err))

    def refresh_thumbs(self):
        # 旋转/删除/插入/重排都会改变页内容或“页号→内容”映射，按 (页号,缩放)
        # 缓存的 pixmap 会指向旧内容。必须先失效，否则缩略图与展示区仍显示旧页。
        self._pix_cache.clear()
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
        # 缓存键含页号与缩放，命中则直接复用 QPixmap（跨页滚动的常见情形）
        key = (index, round(zoom, 3))
        cached = self._pix_cache.get(key)
        if cached is not None:
            return cached
        pix = qpix(self.doc.load_page(index).get_pixmap(
            matrix=fitz.Matrix(zoom, zoom), alpha=False))
        # 限制缓存规模，避免大文档长时间浏览占用过多内存
        if len(self._pix_cache) >= 24:
            self._pix_cache.pop(next(iter(self._pix_cache)))
        self._pix_cache[key] = pix
        return pix

    def render_current(self):
        # 页面内容或缩放变了，旧选区坐标失效
        self._clear_text_selection()
        if not 0 <= self.current < self.doc.page_count:
            self.page_label.clear()
            # 无文档时让标签撑满视口，水印才能铺满整个显示区
            vp = self.scroll.viewport()
            self.page_label.resize(vp.size())
            self._panning = False
            self._update_pan_cursor()
            return
        if self.zoom_mode == 'width':
            vp = self.scroll.viewport()
            self.zoom = max(0.1, min((vp.width() - 40) / max(self.doc.load_page(self.current).rect.width, 1), 6.0))
        elif self.zoom_mode == 'page':
            vp = self.scroll.viewport()
            rect = self.doc.load_page(self.current).rect
            self.zoom = max(0.1, min(min((vp.width() - 40) / max(rect.width, 1),
                                         (vp.height() - 40) / max(rect.height, 1)), 6.0))
        # 连续视图：从当前页起拼接若干页，直到总高度超过视口一页以上。
        # 这样滚动条始终有行程，滚轮可平滑推进；若只拼两页且总高小于视口，
        # 滚动条行程为 0，跨页只能整块切换内容，会产生明显跳变感。
        # 涂黑模式必须单页显示，否则框选坐标无法正确映射到 PDF 页。
        if not self.redact_mode:
            vp_h = self.scroll.viewport().height()
            gap = 14
            pages = []
            offsets = []   # [(页索引, 该页在视图中的起点Y, 页高)]
            idx = self.current
            y = 0
            first_h = None
            while idx < self.doc.page_count:
                p = self.render_page(idx, self.zoom)
                if first_h is None:
                    first_h = p.height()
                offsets.append((idx, y, p.height()))
                pages.append(p)
                y += p.height() + gap
                idx += 1
                # 视图总高须 >= 视口 + 第一页 + gap，保证滚动行程至少一页；
                # 否则滚到底时视口顶部可能仍在第一页内，跨页定位会被 clamp 而跳变
                if len(pages) >= 2 and y >= vp_h + first_h + gap:
                    break
            total_h = sum(h for _, _, h in offsets) + gap * (len(offsets) - 1)
            width = max(p.width() for p in pages)
            combined = QPixmap(width, total_h)
            combined.fill(Qt.transparent)
            painter = QPainter(combined)
            for j, (_, oy, ph) in enumerate(offsets):
                painter.drawPixmap((width - pages[j].width()) // 2, oy, pages[j])
                if j < len(offsets) - 1:
                    painter.setPen(QPen(QColor('#c8ccd2'), 1))
                    painter.drawLine(0, oy + ph + gap // 2, width, oy + ph + gap // 2)
            painter.end()
            pix = combined
            self._view_offsets = offsets
            self._view_h0 = first_h
            self._view_h1 = offsets[1][2] if len(offsets) > 1 else 0
            self._view_gap = gap if len(offsets) > 1 else 0
        else:
            pix = self.render_page(self.current, self.zoom)
            self._view_offsets = [(self.current, 0, pix.height())]
            self._view_h0 = pix.height()
            self._view_h1 = 0
            self._view_gap = 0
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
        self._sync_redact_overlay()
        self.update_status()

    def _can_pan(self):
        """视图超出视口，或前后仍有相邻页可跨页时允许平移。

        连续视图停在文档最后一页时只会渲染这一页，若该页完整落在视口内，
        仅按尺寸判断会误判为不可平移：光标变回箭头，且拖拽无法跨回上一页。
        """
        vp = self.scroll.viewport()
        oversized = (self.page_label.width() > vp.width() or
                     self.page_label.height() > vp.height())
        has_neighbor = (self.doc.page_count > 1 and
                        (self.current > 0 or self.current < self.doc.page_count - 1))
        return oversized or has_neighbor

    def _update_pan_cursor(self):
        if self._panning:
            return
        # 涂黑模式是框选操作，用十字准星，不再显示平移手掌
        if self.redact_mode:
            self.scroll.viewport().setCursor(Qt.CrossCursor)
            return
        # 文字选择模式：I 型光标，提示可拖选文字
        if self._text_mode:
            self.scroll.viewport().setCursor(Qt.IBeamCursor)
            return
        self.scroll.viewport().setCursor(
            Qt.OpenHandCursor if self._can_pan() else Qt.ArrowCursor)

    # ---------- 文字选择 ----------
    def _clear_text_selection(self):
        self._sel_words = []
        self._sel_anchor = None
        self._sel_end = None
        if self.page_label.text_sel_boxes:
            self.page_label.text_sel_boxes = []
            self.page_label.update()

    def _update_text_selection(self):
        """按标签坐标的选区矩形高亮命中文字，并暂存待复制的词。"""
        if self._sel_anchor is None or self._sel_end is None or not self._view_offsets:
            return
        a, b = self._sel_anchor, self._sel_end
        dw, dh = abs(a.x() - b.x()), abs(a.y() - b.y())
        # 水平拖选时 dh 可能恰为 0；给一个行高容差，才能命中这一行文字
        top = min(a.y(), b.y())
        if dh < 8:
            top -= (8 - dh) // 2
            dh = 8
        sel = QRect(min(a.x(), b.x()), top, max(1, dw), max(1, dh))
        boxes, words = [], []
        label_w = self.page_label.width()
        for pidx, oy, ph in self._view_offsets:
            page = self.doc.load_page(pidx)
            pw = max(1.0, page.rect.width * self.zoom)
            xoff = (label_w - pw) / 2.0
            clip = sel.intersected(QRect(int(xoff), int(oy), int(pw), int(ph)))
            if clip.isEmpty():
                continue
            rx0 = (clip.left() - xoff) / self.zoom
            ry0 = (clip.top() - oy) / self.zoom
            rx1 = (clip.right() - xoff) / self.zoom
            ry1 = (clip.bottom() - oy) / self.zoom
            for w in page.get_text('words'):
                wx0, wy0, wx1, wy1, text = w[:5]
                if wx1 < rx0 or wx0 > rx1 or wy1 < ry0 or wy0 > ry1:
                    continue
                boxes.append(QRect(int(xoff + wx0 * self.zoom),
                                   int(oy + wy0 * self.zoom),
                                   max(1, int((wx1 - wx0) * self.zoom)),
                                   max(1, int((wy1 - wy0) * self.zoom))))
                # 保留几何坐标：复制时按视觉行拼接，不再依赖 PDF 的 block/line 编号
                words.append((pidx, wx0, wy0, wx1, wy1, text))
        self.page_label.text_sel_boxes = _merge_selection_boxes(boxes)
        self._sel_words = words
        self.page_label.update()

    def _selected_text(self):
        """按页与视觉行拼接选中文字，中文连续词不插空格、不换行。"""
        return _join_selected_words(self._sel_words)

    def _finish_text_selection(self):
        """拖选完成：只提示可选文字数量，由用户自行决定何时复制。"""
        text = self._selected_text()
        if text:
            self.status.showMessage(tr('text_selected', n=len(text)))

    def _text_context_menu(self):
        menu = QMenu(self)
        menu.addAction(tr('text_copy_menu'), self.copy_selection)
        return menu

    def copy_selection(self):
        """复制当前选中的文字（Ctrl+C / 右键菜单调用）。无选中时静默返回。"""
        text = self._selected_text()
        if not text:
            return
        QApplication.clipboard().setText(text)
        self.status.showMessage(tr('text_copied', n=len(text)))

    def update_status(self):
        name = Path(self.save_path).name if self.save_path else tr('unsaved_doc')
        if self.redact_mode:
            count = sum(len(v) for v in self.redact_boxes.values())
            self.status.showMessage(tr('redact_status', n=count, page=self.current + 1))
            return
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

    def _follow_page(self, page, keep=None):
        """切换连续视图起始页，保持视口顶部对应的文档位置连续。
        keep = {'vbar': 跨页前滚动值, 'page': 视口顶部所在页,
                'in_page': 视口顶部在该页内的偏移}，三者由 _scroll_by 在跨页前算出。
        传入 None 时退化为置顶（供跳转页等调用）。
        """
        # 跨页瞬间先冻结视口重绘，等滚动条定位完成后再一次性刷新，避免闪一下
        self.scroll.setUpdatesEnabled(False)
        try:
            self.current = page
            self.render_current()
            self.thumb.blockSignals(True)
            if 0 <= page < self.thumb.count():
                self.thumb.setCurrentRow(page)
            self.thumb.blockSignals(False)
            vbar = self.scroll.verticalScrollBar()
            if keep:
                # 新视图从 page 页开始，视口顶部页就是 page：
                # 该页在新视图中从第 0 行起，视口顶部 = 之前在该页内的偏移
                target = keep['in_page']
                vbar.setValue(max(vbar.minimum(), min(int(target), vbar.maximum())))
            else:
                vbar.setValue(vbar.minimum())
        finally:
            self.scroll.setUpdatesEnabled(True)

    def _wheel_pages(self, event):
        """滚轮滚动：累积增量后由定时器逐帧推进，到边界自动跨页。"""
        delta = event.angleDelta().y()
        if delta == 0 or self.doc.page_count <= 0:
            return False
        # 120 度映射约 60px；滚轮向下(delta<0)内容上移，故取负号使滚动条增加
        self._wheel_accum -= delta / 120.0 * 60.0
        # 限制累积量，避免快速连滚后惯性过长
        self._wheel_accum = max(-600.0, min(600.0, self._wheel_accum))
        if not self._wheel_timer.isActive():
            self._wheel_timer.start()
        return True

    def _wheel_tick(self):
        """每帧推进一小段滚动，直到累积量耗尽。"""
        if self.doc.page_count <= 0 or abs(self._wheel_accum) < 0.5:
            self._wheel_accum = 0.0
            self._wheel_timer.stop()
            return
        frame = max(-8.0, min(8.0, self._wheel_accum))
        self._wheel_accum -= frame
        self._scroll_by(frame)

    def _scroll_by(self, amount):
        """按像素滚动（amount>0 向下）；到边界后把余量带到相邻页，避免顿挫。"""
        vbar = self.scroll.verticalScrollBar()
        direction = 1 if amount > 0 else -1
        remaining = abs(amount)
        # 一帧内最多连续跨 2 页，避免单次滚轮跳页过多
        for _ in range(3):
            if remaining <= 0.5:
                break
            if direction > 0:
                space = vbar.maximum() - vbar.value()
            else:
                space = vbar.value() - vbar.minimum()
            used = min(space, remaining)
            if used > 0:
                vbar.setValue(int(round(vbar.value() + direction * used)))
                remaining -= used
            if remaining <= 0.5:
                break
            # 到达边界，需要切换视图继续滚动。
            # 先算出视口顶部当前落在哪一页、在该页内的偏移，作为跨页锚点：
            top_y = vbar.value()
            top_page = self.current
            in_page = 0
            for pi, oy, ph in self._view_offsets:
                if oy <= top_y:
                    top_page = pi
                    in_page = top_y - oy
                else:
                    break
            if direction > 0:
                # 向下：新视图从视口顶部所在页开始，该页在新视图中从第 0 行起。
                # 若视口顶部还在当前视图第一页（页很高），则前进到下一页。
                new_start = top_page if top_page > self.current else self.current + 1
                if new_start >= self.doc.page_count:
                    break
                if new_start == top_page:
                    keep = {'in_page': in_page}
                else:
                    keep = {'in_page': 0}
                self._follow_page(new_start, keep=keep)
            else:
                # 向上：新视图从视口顶部所在页的前一页开始。
                # 视口顶部原停在 top_page 页顶(in_page≈0)，跨页后 top_page
                # 在新视图中是第二页，其起点 = 前一页高度 + gap。
                if top_page <= 0:
                    break
                new_start = top_page - 1
                prev_h = self.render_page(new_start, self.zoom).height()
                self._follow_page(new_start, keep={'in_page': prev_h + self._view_gap + in_page})
            vbar = self.scroll.verticalScrollBar()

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
        # 文字选择模式下右键弹出“复制选中文字”菜单
        if (watched and event.type() == QEvent.ContextMenu and
                self._text_mode and self._selected_text()):
            self._text_context_menu().exec(event.globalPosition().toPoint())
            return True
        # 涂黑模式：在页面标签上接管左键框选，禁用平移
        if self.redact_mode and obj is self.page_label:
            if event.type() == QEvent.MouseButtonPress and event.button() == Qt.LeftButton:
                self._redact_press(event)
                return True
            if event.type() == QEvent.MouseMove and self._redact_start is not None:
                self._redact_move(event)
                return True
            if event.type() == QEvent.MouseButtonRelease and event.button() == Qt.LeftButton:
                self._redact_release(event)
                return True
        if watched and event.type() == QEvent.Wheel and event.modifiers() & Qt.ControlModifier:
            self.zoom = max(0.1, min(self.zoom * (1.15 if event.angleDelta().y() > 0 else 1 / 1.15), 6.0))
            self.zoom_mode = 'free'
            self.render_current()
            return True
        if watched and event.type() == QEvent.Wheel:
            return self._wheel_pages(event)
        if (watched and not self.redact_mode and
                event.type() == QEvent.MouseButtonDblClick and event.button() == Qt.LeftButton):
            # 双击切换：文字选择 <-> 手形平移
            self._text_mode = not self._text_mode
            self._panning = False
            self._press_global = None
            self._moved = False
            self._sel_anchor = None
            self._sel_end = None
            if not self._text_mode:
                self._clear_text_selection()
            self._update_pan_cursor()
            return True
        if (watched and not self.redact_mode and
                event.type() == QEvent.MouseButtonPress and event.button() == Qt.LeftButton):
            # 文字模式下开始框选，手形模式下开始平移
            self._press_global = event.globalPosition().toPoint()
            self._press_local = self.page_label.mapFromGlobal(self._press_global)
            self._moved = False
            if self._text_mode:
                self._sel_anchor = self._press_local
                self._sel_end = None
            elif self._can_pan():
                self._panning = True
                self._pan_last = self._press_global
                self.scroll.viewport().setCursor(Qt.ClosedHandCursor)
            return True
        if (event.type() == QEvent.MouseMove and
                (self._panning or self._press_global is not None)):
            pos = event.globalPosition().toPoint()
            if not self._moved and self._press_global is not None:
                dx0 = pos.x() - self._press_global.x()
                dy0 = pos.y() - self._press_global.y()
                if abs(dx0) >= 6 or abs(dy0) >= 6:
                    self._moved = True
            if self._text_mode:
                self._sel_end = self.page_label.mapFromGlobal(pos)
                self._update_text_selection()
                return True
            if self._panning and self._pan_last is not None:
                dx, dy = pos.x() - self._pan_last.x(), pos.y() - self._pan_last.y()
                self._pan_last = pos
                hbar = self.scroll.horizontalScrollBar()
                hbar.setValue(hbar.value() - dx)
                # 竖向拖拽复用滚轮的滚动路径：到边界自动跨页、位置连续，效果一致。
                # 拖拽应“内容跟手”：鼠标下移(dy>0)时页面内容向下走、滚动条减小，
                # 而 _scroll_by 正值表示向下滚动（滚动条增大），故取负号。
                if dy:
                    self._scroll_by(-dy)
                return True
        if (event.type() == QEvent.MouseButtonRelease and
                (self._panning or self._press_global is not None)):
            if self._moved and self._text_mode:
                self._update_text_selection()
                self._finish_text_selection()
            self._panning = False
            self._press_global = None
            self._press_local = None
            self._moved = False
            self._sel_anchor = None
            self._sel_end = None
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

    def closeEvent(self, event):
        """关闭窗口时若有未保存改动，先询问（保存 / 取消 / 不保存）。"""
        if self.confirm_discard('unsaved_close_text'):
            event.accept()
        else:
            event.ignore()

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
    def confirm_discard(self, text_key='unsaved_text'):
        """有未保存改动时询问用户；返回 True 表示可继续（打开新文件 / 退出）。

        text_key 用于区分场景：打开新文件用 unsaved_text，关闭窗口用 unsaved_close_text。
        """
        if not self.dirty:
            return True
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Warning)
        box.setWindowTitle(tr('unsaved_title'))
        box.setText(tr(text_key))
        save_btn = box.addButton(tr('act_save'), QMessageBox.AcceptRole)
        cancel_btn = box.addButton(tr('cancel'), QMessageBox.RejectRole)
        discard_btn = box.addButton(tr('discard'), QMessageBox.DestructiveRole)
        box.setDefaultButton(save_btn)
        box.exec()
        clicked = box.clickedButton()
        if clicked is save_btn:
            self.save_file()
            return not self.dirty  # 保存被取消/失败则阻断后续操作
        if clicked is cancel_btn:
            return False
        return True  # 不保存，丢弃改动继续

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
        self._do_merge(dialog.paths)

    def merge_files_with(self, paths, collect_late=True):
        """右键 --merge 入口：文件已在排序列表中，等待用户确认。

        collect_late=True 时，在对话框打开的整个期间持续收集晚到进程投递
        的文件并动态追加，确保 Explorer 每文件一进程时所有文件都进入同一
        个列表，且不会弹出第二个合并窗口。
        """
        if not paths:
            return
        dialog = MergeDialog(self, paths)
        timer = None
        if collect_late:
            timer = QTimer(dialog)

            def poll_late():
                late = _merge_queue_take()
                if late:
                    _dbg('LATE append: %r' % (late,))
                    dialog.append_late_files(late)
            timer.timeout.connect(poll_late)
            timer.start(_MERGE_POLL_MS)
        try:
            if dialog.exec() != QDialog.Accepted:
                return
        finally:
            if timer is not None:
                timer.stop()
        self._do_merge(dialog.paths)

    def _do_merge(self, paths):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        docs = []
        try:
            for path in paths:
                docs.append(file_to_doc(path))
            result = merge_docs(docs)
            docs = []
            self.set_document(result)
            self.save_path = None
            self.dirty = True
            self.update_status()
            QMessageBox.information(self, tr('done'), tr('merged', n=len(paths), m=result.page_count))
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
            insert_start = at  # 插入块的起始页号，用于插入后同步选中
            for path in paths:
                doc = file_to_doc(path)
                self.doc.insert_pdf(doc, start_at=at)
                added += doc.page_count
                at += doc.page_count
                doc.close()
            self.dirty = True
            self.refresh_thumbs()
            # 同步选中到刚插入的页，这样插入后可直接旋转/删除这些页；
            # 展示区也定位到最后插入的一页（与 reorder_pages 的处理一致）。
            self.thumb.blockSignals(True)
            self.thumb.clearSelection()
            for i in range(insert_start, min(insert_start + added, self.thumb.count())):
                self.thumb.item(i).setSelected(True)
            self.thumb.blockSignals(False)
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
        # 删除后旧行号已失效，同步选中到当前页，避免后续旋转/删除作用到错误页
        self.thumb.blockSignals(True)
        self.thumb.clearSelection()
        if 0 <= self.current < self.thumb.count():
            self.thumb.item(self.current).setSelected(True)
        self.thumb.blockSignals(False)
        self.render_current()
        self.update_status()

    # ---------- 永久涂黑 ----------
    def toggle_redact(self):
        """开关涂黑模式：进入时清空框选并切回单页显示，退出时丢弃未应用的框。"""
        if not self.doc.page_count:
            QMessageBox.information(self, tr('warn'), tr('need_doc'))
            if self._redact_action:
                self._redact_action.setChecked(False)
            return
        self.redact_mode = not self.redact_mode
        self._panning = False  # 切换模式时退出平移态，确保光标立即更新
        self._text_mode = False
        self._clear_text_selection()
        if self._redact_action:
            self._redact_action.setChecked(self.redact_mode)
        for w in (self.redact_hint, self.redact_undo_btn, self.redact_clear_btn,
                  self.redact_apply_btn, self.redact_done_btn):
            w.setVisible(self.redact_mode)
        self.redact_boxes.clear()
        self._redact_start = None
        self.page_label.redact_boxes = []
        self.page_label.redact_drag = None
        if self.redact_mode:
            self.zoom_mode = 'free'
        self.render_current()
        self.update_status()

    def _label_to_pdf(self, point):
        """页面标签坐标 → PDF 点坐标（含边界夹取）。"""
        rect = self.doc.load_page(self.current).rect
        x = max(0.0, min(point.x() / self.zoom, rect.width))
        y = max(0.0, min(point.y() / self.zoom, rect.height))
        return x, y

    def _sync_redact_overlay(self):
        """把当前页已确认的框同步到标签并重绘。"""
        self.page_label.pdf_zoom = self.zoom
        self.page_label.redact_boxes = list(self.redact_boxes.get(self.current, []))
        self.page_label.update()

    def _redact_press(self, event):
        pos = event.position().toPoint()
        self._redact_start = self._label_to_pdf(pos)
        self.page_label.redact_drag = (self._redact_start[0], self._redact_start[1],
                                       self._redact_start[0], self._redact_start[1])
        self.page_label.update()

    def _redact_move(self, event):
        if self._redact_start is None:
            return
        x, y = self._label_to_pdf(event.position().toPoint())
        self.page_label.redact_drag = (self._redact_start[0], self._redact_start[1], x, y)
        self.page_label.update()

    def _redact_release(self, event):
        if self._redact_start is None:
            return
        x, y = self._label_to_pdf(event.position().toPoint())
        x0, y0 = self._redact_start
        # 过小的误触忽略
        if abs(x - x0) >= 2 and abs(y - y0) >= 2:
            box = (min(x0, x), min(y0, y), max(x0, x), max(y0, y))
            self.redact_boxes.setdefault(self.current, []).append(box)
        self._redact_start = None
        self.page_label.redact_drag = None
        self._sync_redact_overlay()
        self.update_status()

    def undo_redact_box(self):
        """撤销当前页最后一个框。"""
        boxes = self.redact_boxes.get(self.current, [])
        if boxes:
            boxes.pop()
            self._sync_redact_overlay()
            self.update_status()

    def clear_redact_boxes(self):
        """清空所有页的框选。"""
        self.redact_boxes.clear()
        self._sync_redact_overlay()
        self.update_status()

    def apply_redact(self):
        """把框选区域永久涂黑：栅格化目标页并替换，底层文字彻底移除。"""
        if not self.redact_boxes:
            QMessageBox.information(self, tr('warn'), tr('redact_no_box'))
            return
        total = sum(len(v) for v in self.redact_boxes.values())
        reply = QMessageBox.question(
            self, tr('redact_title'),
            tr('redact_confirm', n=len(self.redact_boxes), m=total),
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if reply != QMessageBox.Yes:
            return
        temp_dir = None
        stage = 'prepare'
        try:
            import redact as redact_mod
            # 每次使用独立临时目录：固定文件名在 Windows 上可能被上一次的
            # 文档句柄占用，导致覆盖时抛出 [WinError 5] 拒绝访问。
            temp_dir = tempfile.mkdtemp(prefix='z24_redact_')
            # 始终以内存中的当前文档为源，确保未保存的旋转/插入等改动也纳入涂黑
            tmp_src = os.path.join(temp_dir, 'src.pdf')
            tmp_out = os.path.join(temp_dir, 'out.pdf')
            stage = 'save_source'
            self.doc.save(tmp_src)
            stage = 'redact'
            done = redact_mod.redact_pages(tmp_src, dict(self.redact_boxes), tmp_out)
            stage = 'load_result'
            # 从字节流加载，避免 PyMuPDF 持有临时文件句柄阻碍清理
            with open(tmp_out, 'rb') as fh:
                new_doc = fitz.open(stream=fh.read(), filetype='pdf')
            stage = 'apply_result'
            self.set_document(new_doc)
            self.save_path = None  # 内容已变，需另存为新文件
            self.dirty = True
            self.redact_mode = False
            if self._redact_action:
                self._redact_action.setChecked(False)
            for w in (self.redact_hint, self.redact_undo_btn, self.redact_clear_btn,
                      self.redact_apply_btn, self.redact_done_btn):
                w.setVisible(False)
            self.redact_boxes.clear()
            self.page_label.redact_boxes = []
            self.page_label.redact_drag = None
            self.render_current()
            QMessageBox.information(self, tr('done'), tr('redact_done', n=done, m=total))
        except Exception as exc:
            QMessageBox.critical(self, tr('redact_failed'), f'[{stage}] {exc}')
        finally:
            if temp_dir:
                shutil.rmtree(temp_dir, ignore_errors=True)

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


def is_supported_file(path):
    """仅图片 / Word / PDF 视为可合并文件。"""
    return os.path.isfile(path) and Path(path).suffix.lower() in SUPPORTED


def merge_args_to_paths(args):
    """从 --merge 参数中提取有效文件：不支持的类型、空参数一律忽略。"""
    return [p for p in (a.strip('"').strip("'") for a in args)
            if is_supported_file(p)]


def open_initial_files(window, args):
    """处理右键菜单 --merge、右键打开方式或拖到 exe 传入的路径。"""
    args = [a for a in args if a]  # 未使用的占位符是空串
    if args and args[0] == '--merge':
        paths = merge_args_to_paths(args[1:])
        if not paths:  # 全部不支持时静默返回，不弹窗
            return
        # %* 一次调用传入多个文件：直接弹窗，无需聚合
        if len(paths) > 1:
            window.merge_files_with(paths)
            return
        # 只有一个文件：可能是"每文件一进程"，走队列等安静期汇总全部
        _merge_queue_add(paths)
        if _merge_ipc_try_collect():
            _merge_wait_quiet_then(window.merge_files_with)
        # 非收集者：路径已入队，静默退出（由收集者统一弹窗）
        return
    paths = [a.strip('"').strip("'") for a in args]
    window.open_paths(paths)


def main():
    # 显式声明应用身份，避免 Windows 在拖入文件后按“文档窗口”分组，
    # 导致任务栏显示系统通用图标而不是 Z24 图标。
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            'Z24PDF.Workbench.1')
    except Exception:
        pass

    argv = [a for a in sys.argv[1:] if a]
    # 隐藏自检：验证冻结 exe 内涂黑依赖是否可用（正常用户不会触发）
    if argv and argv[0] == '--selftest-redact':
        try:
            import redact as _rt
            import pypdfium2, img2pdf, pikepdf  # noqa: F401
            result = 'OK: redact deps import fine'
        except Exception as _e:
            result = 'FAIL: %r' % (_e,)
        out = os.path.join(tempfile.gettempdir(), 'z24_redact_selftest.txt')
        try:
            with open(out, 'w', encoding='utf-8') as _f:
                _f.write(result)
        except Exception:
            pass
        sys.exit(0)
    is_merge = bool(argv and argv[0] == '--merge')
    merge_is_master = False
    merge_direct = False       # %* 一次传入多个文件，直接弹窗
    merge_paths = []
    if is_merge:
        _dbg('MERGE argv=%r' % (argv,))
        merge_paths = merge_args_to_paths(argv[1:])
        _dbg('valid paths=%d %r' % (len(merge_paths), merge_paths))
        if merge_paths:
            if len(merge_paths) > 1:
                merge_direct = True  # 单进程已拿到全部，无需聚合
                _dbg('-> DIRECT (multi-file in one process)')
            else:
                # 每文件一进程场景：入队，仅一个主实例等安静期后弹窗。
                _merge_queue_add(merge_paths)
                merge_is_master = _merge_acquire_master()
                _dbg('-> QUEUED, master=%s, queue=%d' % (merge_is_master, _merge_queue_count()))
        else:
            # --merge 带了参数但没有一个是支持的文件：静默退出。
            # 绝不打开空主窗口，否则每个无效文件都会多出一个"空实例"。
            _dbg('-> NO VALID PATHS, silent exit')
            sys.exit(0)

    # 非主实例的右键进程：文件已入队，在初始化 Qt 之前就退出。
    # 这样 Explorer 即使按"每文件一进程"启动多次，也只有唯一一个进程
    # 会创建窗口 / 任务栏图标，用户只会看到一个 Z24PDF 实例。
    if is_merge and not merge_direct and not merge_is_master:
        _dbg('-> NON-MASTER, exit before Qt')
        sys.exit(0)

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

    if is_merge:
        if merge_direct:
            # %* 生效：本进程已收到全部文件，直接弹出（同时兜底收集晚到文件）
            _dbg('SHOW merge dialog (direct): %r' % (merge_paths,))
            window.merge_files_with(merge_paths)
        else:
            # 主实例：等队列安静后一次性弹出全部文件
            _dbg('MASTER waiting quiet')
            _merge_wait_quiet_then(window.merge_files_with)
    else:
        # 事件循环启动后再加载，确保窗口布局完成
        QTimer.singleShot(0, lambda: open_initial_files(window, sys.argv[1:]))
    sys.exit(app.exec())


if __name__ == '__main__':
    main()
