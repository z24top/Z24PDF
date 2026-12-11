# -*- coding: utf-8 -*-
"""Z24PDF工作台 多语言字典与语言偏好存储。"""
from PySide6.QtCore import QSettings

LANG_ZH = 'zh_CN'
LANG_EN = 'en_US'
LANGS = (LANG_ZH, LANG_EN)

_SETTINGS = QSettings('Z24', 'Z24PDF')
_CURRENT = None

TRANSLATIONS = {
    LANG_ZH: {
        'app_name': 'Z24PDF工作台',
        'app_title': 'Z24PDF工作台 v{version}',
        'main_toolbar': '主工具栏',
        'act_open': '打开',
        'act_merge': '合并文件…',
        'act_insert': '插入文件…',
        'act_save': '保存',
        'act_save_as': '另存为…',
        'act_rotate_left': '左转 90°',
        'act_rotate_right': '右转 90°',
        'act_delete': '删除选中页',
        'act_redact': '涂黑敏感信息',
        'act_print': '打印选中页…',
        'act_export': '导出选中页为图片…',
        'act_language': '中 / EN',
        'context_menu_title': '合并到 Z24PDF工作台',
        'context_menu_check': '右键合并菜单',
        'context_menu_tip': '勾选后，可在资源管理器中多选图片/Word/PDF 右键合并',
        'context_menu_failed': '右键菜单操作失败：{err}',

        'thumb_hint': '页面缩略图',
        'thumb_tip': '（拖动排序，Ctrl / Shift 多选）',
        'page_item': '第 {n} 页',
        'page_item_tip': '第 {n} 页（拖动可调整顺序）',
        'select_all': '全选',
        'invert_selection': '反选',
        'prev_page': '◀ 上一页',
        'next_page': '下一页 ▶',
        'total_pages': '/ {n} 页',
        'fit_width': '适应宽度',
        'fit_page': '适应页面',
        'unsaved_doc': '未保存文档',
        'status': '{name}   |   共 {n} 页   |   已选 {sel} 页   |   {tip}   |   缩放 {zoom}%   |   Ctrl + 滚轮可缩放',

        'merge_title': '合并文件为 PDF',
        'merge_hint': '按列表顺序合并，可用“上移 / 下移”调整顺序：',
        'add_files': '添加文件…',
        'remove': '移除',
        'move_up': '上移',
        'move_down': '下移',
        'clear': '清空',
        'start_merge': '开始合并',
        'cancel': '取消',
        'ok': '确定',
        'unsaved_title': '有未保存的改动',
        'unsaved_text': '当前文件有改动尚未保存。\n是否先保存再打开新文件？',
        'unsaved_close_text': '当前文件有改动尚未保存。\n是否先保存再退出？',
        'discard': '不保存',
        'warn': '提示',
        'no_merge_files': '请先添加要合并的文件。',
        'select_merge_files': '选择要合并的文件',

        'export_title': '导出选定页为图片',
        'image_format': '图片格式：',
        'resolution': '分辨率：',
        'export_hint': '每页导出一张图片，文件名按页码命名。',

        'filter_all': '所有支持的文件',
        'filter_pdf': 'PDF 文件',
        'filter_word': 'Word 文档',
        'filter_image': '图片文件',

        'err_unsupported_format': '不支持的文件格式：{ext}',
        'reorder_failed': '排序失败',
        'open_pdf': '打开 PDF',
        'open_failed': '打开失败',
        'done': '完成',
        'merged': '已将 {n} 个文件合并为 {m} 页。',
        'merge_failed': '合并失败',
        'need_doc': '请先打开或合并一个 PDF。',
        'select_insert_files': '选择要插入的文件',
        'insert_position': '插入位置',
        'insert_to': '插入到：',
        'pos_after': '当前选中页之后',
        'pos_before': '当前选中页之前',
        'pos_end': '文档末尾',
        'inserted': '已插入 {n} 个文件，共 {m} 页。',
        'insert_failed': '插入失败',
        'empty_doc': '当前文档为空。',
        'save_pdf': '保存 PDF',
        'saved': '已保存到：\n{path}',
        'save_failed': '保存失败',
        'need_select_rotate': '请先在左侧选中要旋转的页面。',
        'need_select_delete': '请先在左侧选中要删除的页面。',
        'confirm_delete': '确认删除',
        'delete_question': '确定删除选中的 {n} 页吗？',
        'need_select_print': '请先选中要打印的页面。',
        'print_title': '打印选中的 {n} 页',
        'print_failed': '打印失败',
        'need_select_export': '请先选中要导出的页面。',
        'select_folder': '选择保存文件夹',
        'page_filename': '第{n}页',
        'exported': '已导出 {n} 张图片到：\n{folder}',
        'export_failed': '导出失败',

        'redact_hint': '在页面上拖拽框选要涂黑的区域：',
        'redact_undo': '撤销上一框',
        'redact_clear': '清空',
        'redact_apply': '应用永久涂黑',
        'redact_exit': '退出',
        'redact_status': '涂黑模式：当前第 {page} 页，已框选 {n} 个区域（拖拽框选，Ctrl+滚轮缩放）',
        'redact_no_box': '请先在页面上框选要涂黑的区域。',
        'redact_title': '永久涂黑确认',
        'redact_confirm': '即将永久涂黑 {n} 页上的 {m} 个区域。\n这些区域的底层内容将被彻底移除且无法恢复，确定继续吗？',
        'redact_done': '已永久涂黑 {n} 页、共 {m} 个区域。\n涂黑后的文档请另存为新文件。',
        'redact_failed': '涂黑失败',

        'ocr_failed': 'OCR 失败：{err}',
        'ocr_auto_start': '已自动开始 OCR 识别，共有 {n} 页需要识别…',
        'ocr_auto_done': '自动 OCR 完成：识别 {n} 页、{m} 个词，文字已可复制。',
        'ocr_auto_none': '自动 OCR：未识别到文字（检查语言包或图片清晰度）。',
        'text_selected': '已选中 {n} 个字符，按 Ctrl+C 或右键复制。',
        'text_copied': '已复制 {n} 个字符到剪贴板。',
        'text_copy_menu': '复制选中文字',
    },
    LANG_EN: {
        'app_name': 'Z24PDF Studio',
        'app_title': 'Z24PDF Studio v{version}',
        'main_toolbar': 'Main Toolbar',
        'act_open': 'Open',
        'act_merge': 'Merge Files…',
        'act_insert': 'Insert Files…',
        'act_save': 'Save',
        'act_save_as': 'Save As…',
        'act_rotate_left': 'Rotate Left 90°',
        'act_rotate_right': 'Rotate Right 90°',
        'act_delete': 'Delete Selected Pages',
        'act_redact': 'Redact Sensitive Info',
        'act_print': 'Print Selected…',
        'act_export': 'Export Selected as Images…',
        'act_language': '中 / EN',
        'context_menu_title': 'Merge into Z24PDF Studio',
        'context_menu_check': 'Right-click merge menu',
        'context_menu_tip': 'When enabled, right-click multiple images/Word/PDF files in Explorer to merge',
        'context_menu_failed': 'Right-click menu operation failed: {err}',

        'thumb_hint': 'Page thumbnails',
        'thumb_tip': '(drag to reorder, Ctrl / Shift for multi-select)',
        'page_item': 'Page {n}',
        'page_item_tip': 'Page {n} (drag to reorder)',
        'select_all': 'Select All',
        'invert_selection': 'Invert',
        'prev_page': '◀ Previous',
        'next_page': 'Next ▶',
        'total_pages': '/ {n} pages',
        'fit_width': 'Fit Width',
        'fit_page': 'Fit Page',
        'unsaved_doc': 'Untitled document',
        'status': '{name}   |   {n} pages   |   {sel} selected   |   {tip}   |   Zoom {zoom}%   |   Ctrl + Wheel to zoom',

        'merge_title': 'Merge Files into PDF',
        'merge_hint': 'Files are merged in list order; use "Up / Down" to rearrange:',
        'add_files': 'Add Files…',
        'remove': 'Remove',
        'move_up': 'Up',
        'move_down': 'Down',
        'clear': 'Clear',
        'start_merge': 'Start Merge',
        'cancel': 'Cancel',
        'ok': 'OK',
        'unsaved_title': 'Unsaved Changes',
        'unsaved_text': 'The current file has unsaved changes.\nSave it before opening the new file?',
        'unsaved_close_text': 'The current file has unsaved changes.\nSave it before quitting?',
        'discard': "Don't Save",
        'warn': 'Notice',
        'no_merge_files': 'Please add files to merge first.',
        'select_merge_files': 'Select files to merge',

        'export_title': 'Export Selected Pages as Images',
        'image_format': 'Image format:',
        'resolution': 'Resolution:',
        'export_hint': 'One image per page, named by page number.',

        'filter_all': 'All supported files',
        'filter_pdf': 'PDF files',
        'filter_word': 'Word documents',
        'filter_image': 'Image files',

        'err_unsupported_format': 'Unsupported file format: {ext}',
        'reorder_failed': 'Reorder failed',
        'open_pdf': 'Open PDF',
        'open_failed': 'Failed to open',
        'done': 'Done',
        'merged': 'Merged {n} files into {m} pages.',
        'merge_failed': 'Merge failed',
        'need_doc': 'Please open or merge a PDF first.',
        'select_insert_files': 'Select files to insert',
        'insert_position': 'Insert Position',
        'insert_to': 'Insert:',
        'pos_after': 'After current page',
        'pos_before': 'Before current page',
        'pos_end': 'End of document',
        'inserted': 'Inserted {n} files, {m} pages in total.',
        'insert_failed': 'Insert failed',
        'empty_doc': 'The document is empty.',
        'save_pdf': 'Save PDF',
        'saved': 'Saved to:\n{path}',
        'save_failed': 'Save failed',
        'need_select_rotate': 'Please select pages to rotate in the left panel.',
        'need_select_delete': 'Please select pages to delete in the left panel.',
        'confirm_delete': 'Confirm Delete',
        'delete_question': 'Delete the selected {n} pages?',
        'need_select_print': 'Please select pages to print first.',
        'print_title': 'Print {n} selected pages',
        'print_failed': 'Print failed',
        'need_select_export': 'Please select pages to export first.',
        'select_folder': 'Select output folder',
        'page_filename': 'page{n}',
        'exported': 'Exported {n} images to:\n{folder}',
        'export_failed': 'Export failed',

        'redact_hint': 'Drag on the page to select areas to redact:',
        'redact_undo': 'Undo Last',
        'redact_clear': 'Clear',
        'redact_apply': 'Apply Redaction',
        'redact_exit': 'Exit',
        'redact_status': 'Redact mode: page {page}, {n} area(s) selected (drag to select, Ctrl+Wheel to zoom)',
        'redact_no_box': 'Please select an area on the page to redact first.',
        'redact_title': 'Confirm Permanent Redaction',
        'redact_confirm': 'This will permanently redact {m} area(s) on {n} page(s).\nThe underlying content will be removed irreversibly. Continue?',
        'redact_done': 'Permanently redacted {m} area(s) on {n} page(s).\nPlease save the result as a new file.',
        'redact_failed': 'Redaction failed',

        'ocr_failed': 'OCR failed: {err}',
        'ocr_auto_start': 'Auto OCR started: {n} page(s) to recognize…',
        'ocr_auto_done': 'Auto OCR done: {n} page(s), {m} words. Text is now copyable.',
        'ocr_auto_none': 'Auto OCR: no text recognized (check language pack or image quality).',
        'text_selected': 'Selected {n} characters. Press Ctrl+C or right-click to copy.',
        'text_copied': 'Copied {n} characters to clipboard.',
        'text_copy_menu': 'Copy Selected Text',
    },
}


def current_language():
    """返回当前语言代码，首次运行默认中文。"""
    global _CURRENT
    if _CURRENT is None:
        _CURRENT = _SETTINGS.value('language', LANG_ZH)
        if _CURRENT not in LANGS:
            _CURRENT = LANG_ZH
    return _CURRENT


def set_language(lang):
    """切换语言并持久化偏好。"""
    global _CURRENT
    if lang not in LANGS:
        return
    _CURRENT = lang
    _SETTINGS.setValue('language', lang)
    _SETTINGS.sync()


def tr(key, **kwargs):
    """按当前语言取文本，支持 {name} 占位符格式化。"""
    text = TRANSLATIONS[current_language()].get(key, key)
    if kwargs:
        try:
            return text.format(**kwargs)
        except (KeyError, IndexError, ValueError):
            return text
    return text
