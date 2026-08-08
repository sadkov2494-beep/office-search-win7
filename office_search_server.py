# -*- coding: utf-8 -*-
"""
Офисный поисковик v5.0
Настольное приложение для Windows 7+ (Python 3.8 + PyInstaller).
Окно tkinter, без браузера. База file_index.db совместима с v4.3+.

Запуск:
  OfficeSearch.exe                 — окно + трей
  OfficeSearch.exe --background    — только трей (автозагрузка)
  OfficeSearch.exe --web           — старый режим Flask (браузер)
  OfficeSearch.exe --install-autostart
  OfficeSearch.exe --uninstall-autostart
  OfficeSearch.exe --reindex
  OfficeSearch.exe --reindex-full
"""
from __future__ import print_function

import sys
import os
import sqlite3
import hashlib
import threading
import time
import json
import re
import subprocess
import argparse
import traceback
import webbrowser
from datetime import datetime, timedelta

# ---- Консоль Windows (cp1251 / Win7) ----
def _fix_stdio():
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass


_fix_stdio()

# ========== ПУТИ ==========
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
    IS_FROZEN = True
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    IS_FROZEN = False

DB_PATH = os.path.join(BASE_DIR, "file_index.db")
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
LOG_PATH = os.path.join(BASE_DIR, "office_search.log")
SHOW_SIGNAL = os.path.join(BASE_DIR, ".office_search_show")
TASK_NAME = "OfficeSearchAutoStart"
AUTOSTART_REG_NAME = "OfficeSearch"
MUTEX_NAME = "Local\\OfficeSearchSingleton"
VERSION = "5.0.0"

# Популярные форматы для полнотекстового поиска
INDEXED_EXTS = {
    '.txt', '.csv', '.log', '.md',
    '.docx', '.doc', '.rtf',
    '.xlsx', '.xls',
    '.pdf',
    '.pptx', '.ppt',
    '.odt', '.ods', '.odp',
    '.html', '.htm', '.xml',
}
EXT_ALIASES = {
    'txt': '.txt', 'csv': '.csv', 'log': '.log', 'md': '.md',
    'docx': '.docx', 'doc': '.doc', 'rtf': '.rtf', 'word': '.docx',
    'xlsx': '.xlsx', 'xls': '.xls', 'excel': '.xlsx',
    'pdf': '.pdf',
    'pptx': '.pptx', 'ppt': '.ppt', 'powerpoint': '.pptx',
    'odt': '.odt', 'ods': '.ods', 'odp': '.odp',
    'html': '.html', 'htm': '.htm', 'xml': '.xml',
}
NGRAM_N = 3
# Лимиты под длинные OCR-PDF (350 стр.): текст в индекс полный,
# n-граммы — выборка начало/середина/конец, чтобы не раздувать RAM
NGRAM_MAX_CHARS = 120000
CONTENT_MAX_CHARS = 1200000          # ~350 стр. OCR по ~3 тыс. символов
MAX_FILE_BYTES = 40 * 1024 * 1024    # прочие форматы > 40 МБ: только имя
MAX_PDF_BYTES = 150 * 1024 * 1024    # OCR-PDF 70–120+ МБ
MAX_PDF_PAGES = 350
MAX_XLS_ROWS = 5000
COMMIT_EVERY = 8                     # чаще flush на диск при тяжёлых PDF
PROGRESS_EVERY_WALKED = 500

# Служебные папки (не заходим, даже на диске C:\)
SKIP_DIR_NAMES = {
    '$recycle.bin', 'system volume information', 'recovery',
    'windows', 'winsxs', 'syswow64', 'system32',
    'program files', 'program files (x86)', 'programdata',
    'msocache', 'perflogs', 'config.msi',
    'node_modules', '.git', '.svn', '__pycache__',
    'appdata',  # кэши браузеров — гигабайты мусора
}

DEFAULT_CONFIG = {
    'folders': [],
    'port': 7777,
    'bind': '0.0.0.0',
    'index_time': '03:00',
    'reindex_token': '',
    'exclude': ['~$', '.tmp', '.temp'],
    'max_file_mb': 40,
    'max_pdf_mb': 150,
    'max_pdf_pages': 350,
    'skip_system_dirs': True,
}

# Глобальные настройки (заполняются load_config)
CONFIG = dict(DEFAULT_CONFIG)
FOLDERS_TO_INDEX = []
PORT = 7777
BIND_HOST = '0.0.0.0'
INDEX_TIME = '03:00'
REINDEX_TOKEN = ''
EXCLUDE_PATTERNS = ['~$', '.tmp']

INDEX_STATE = {
    'running': False,
    'phase': '',
    'done': 0,
    'added': 0,
    'updated': 0,
    'skipped': 0,
    'removed': 0,
    'errors': 0,
    'walked': 0,
    'current': '',
    'db_mb': 0,
    'ram_mb': 0,
    'started': '',
    'finished': '',
}

_suggest_words = []
_suggest_lock = threading.Lock()
_index_lock = threading.Lock()
SKIP_SYSTEM_DIRS = True
MAX_FILE_MB_CFG = 40
MAX_PDF_MB_CFG = 150
MAX_PDF_PAGES_CFG = 350
MAX_PDF_BYTES = 150 * 1024 * 1024


def log(msg):
    line = "[%s] %s" % (datetime.now().strftime('%Y-%m-%d %H:%M:%S'), msg)
    try:
        print(line)
        sys.stdout.flush()
    except Exception:
        pass
    try:
        with open(LOG_PATH, 'a', encoding='utf-8') as f:
            f.write(line + '\n')
    except Exception:
        pass


def get_ram_mb():
    """Рабочий набор текущего процесса (МБ), Windows."""
    try:
        import ctypes
        from ctypes import wintypes

        class PROCESS_MEMORY_COUNTERS(ctypes.Structure):
            _fields_ = [
                ('cb', wintypes.DWORD),
                ('PageFaultCount', wintypes.DWORD),
                ('PeakWorkingSetSize', ctypes.c_size_t),
                ('WorkingSetSize', ctypes.c_size_t),
                ('QuotaPeakPagedPoolUsage', ctypes.c_size_t),
                ('QuotaPagedPoolUsage', ctypes.c_size_t),
                ('QuotaPeakNonPagedPoolUsage', ctypes.c_size_t),
                ('QuotaNonPagedPoolUsage', ctypes.c_size_t),
                ('PagefileUsage', ctypes.c_size_t),
                ('PeakPagefileUsage', ctypes.c_size_t),
            ]

        counters = PROCESS_MEMORY_COUNTERS()
        counters.cb = ctypes.sizeof(counters)
        handle = ctypes.windll.kernel32.GetCurrentProcess()
        if ctypes.windll.psapi.GetProcessMemoryInfo(handle, ctypes.byref(counters), counters.cb):
            return int(counters.WorkingSetSize / (1024 * 1024))
    except Exception:
        pass
    return 0


def db_size_mb():
    try:
        if os.path.exists(DB_PATH):
            return round(os.path.getsize(DB_PATH) / (1024 * 1024), 2)
    except Exception:
        pass
    return 0.0


def progress_line(extra=''):
    INDEX_STATE['db_mb'] = db_size_mb()
    INDEX_STATE['ram_mb'] = get_ram_mb()
    cur = INDEX_STATE.get('current') or ''
    if len(cur) > 90:
        cur = '...' + cur[-87:]
    msg = (
        "просмотрено:%s | в индекс:+%s ~%s =%s err:%s | БД:%.2f МБ | RAM:%s МБ | %s%s"
        % (
            INDEX_STATE.get('walked', 0),
            INDEX_STATE['added'],
            INDEX_STATE['updated'],
            INDEX_STATE['skipped'],
            INDEX_STATE['errors'],
            INDEX_STATE['db_mb'],
            INDEX_STATE['ram_mb'],
            cur,
            (' | ' + extra) if extra else '',
        )
    )
    log(msg)


def default_folders():
    home = os.path.expanduser('~')
    candidates = [
        os.path.join(home, 'Documents'),
        os.path.join(home, 'Документы'),
        os.path.join(home, 'Desktop'),
        os.path.join(home, 'Рабочий стол'),
    ]
    out = []
    for p in candidates:
        if os.path.isdir(p) and p not in out:
            out.append(p)
    return out[:2]


def load_config():
    global CONFIG, FOLDERS_TO_INDEX, PORT, BIND_HOST, INDEX_TIME, REINDEX_TOKEN
    global EXCLUDE_PATTERNS, SKIP_SYSTEM_DIRS, MAX_FILE_MB_CFG, MAX_FILE_BYTES
    global MAX_PDF_MB_CFG, MAX_PDF_BYTES, MAX_PDF_PAGES, MAX_PDF_PAGES_CFG
    cfg = dict(DEFAULT_CONFIG)
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
                data = json.load(f)
            if isinstance(data, dict):
                cfg.update(data)
        except Exception as e:
            log("Ошибка чтения config.json: %s" % e)
    else:
        cfg['folders'] = default_folders()
        save_config(cfg)
        log("Создан config.json рядом с программой")

    if not cfg.get('folders'):
        cfg['folders'] = default_folders()
        save_config(cfg)

    CONFIG = cfg
    FOLDERS_TO_INDEX = list(cfg.get('folders') or [])
    PORT = int(cfg.get('port') or 7777)
    BIND_HOST = str(cfg.get('bind') or '0.0.0.0')
    INDEX_TIME = str(cfg.get('index_time') or '03:00')
    REINDEX_TOKEN = str(cfg.get('reindex_token') or '')
    EXCLUDE_PATTERNS = list(cfg.get('exclude') or ['~$', '.tmp'])
    SKIP_SYSTEM_DIRS = bool(cfg.get('skip_system_dirs', True))
    MAX_FILE_MB_CFG = int(cfg.get('max_file_mb') or 40)
    MAX_PDF_MB_CFG = int(cfg.get('max_pdf_mb') or 150)
    MAX_PDF_PAGES_CFG = int(cfg.get('max_pdf_pages') or 350)
    MAX_FILE_BYTES = MAX_FILE_MB_CFG * 1024 * 1024
    MAX_PDF_BYTES = MAX_PDF_MB_CFG * 1024 * 1024
    MAX_PDF_PAGES = MAX_PDF_PAGES_CFG


def save_config(cfg=None):
    if cfg is None:
        cfg = {
            'folders': FOLDERS_TO_INDEX,
            'port': PORT,
            'bind': BIND_HOST,
            'index_time': INDEX_TIME,
            'reindex_token': REINDEX_TOKEN,
            'exclude': EXCLUDE_PATTERNS,
            'max_file_mb': MAX_FILE_MB_CFG,
            'max_pdf_mb': MAX_PDF_MB_CFG,
            'max_pdf_pages': MAX_PDF_PAGES_CFG,
            'skip_system_dirs': SKIP_SYSTEM_DIRS,
        }
    with open(CONFIG_PATH, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, ensure_ascii=False, indent=4)


# ---------- Зависимости ----------
from flask import Flask, request, jsonify, render_template_string

try:
    from docx import Document
except Exception:
    Document = None
try:
    from openpyxl import load_workbook
except Exception:
    load_workbook = None
try:
    import PyPDF2
except Exception:
    PyPDF2 = None
try:
    import schedule
except Exception:
    schedule = None
try:
    import xlrd
except Exception:
    xlrd = None
try:
    import olefile
except Exception:
    olefile = None

app = Flask(__name__)


# ---------- Индексация ----------
def get_file_hash(filepath):
    try:
        size = os.path.getsize(filepath)
        h = hashlib.md5()
        h.update(str(size).encode('ascii'))
        with open(filepath, 'rb') as f:
            # первые + последние 512 КБ — быстро и достаточно для «изменился ли файл»
            chunk = f.read(512 * 1024)
            h.update(chunk)
            if size > 1024 * 1024:
                f.seek(max(0, size - 512 * 1024))
                h.update(f.read(512 * 1024))
        return h.hexdigest()
    except Exception:
        return ""


def get_file_times(filepath):
    try:
        st = os.stat(filepath)
        return float(st.st_mtime), float(st.st_ctime)
    except Exception:
        return 0.0, 0.0


def should_skip(filename):
    low = filename.lower()
    for pat in EXCLUDE_PATTERNS:
        if pat.lower() in low:
            return True
    return False


def filter_walk_dirs(dirs):
    if not SKIP_SYSTEM_DIRS:
        return
    keep = []
    for d in dirs:
        if d.lower() in SKIP_DIR_NAMES:
            continue
        if d.startswith('.'):
            continue
        keep.append(d)
    dirs[:] = keep


def _limit_text(text):
    if not text:
        return ""
    text = text.strip()
    if len(text) > CONTENT_MAX_CHARS:
        text = text[:CONTENT_MAX_CHARS]
    return text


def _extract_strings_from_binary(data, min_len=4):
    """Грубое извлечение текста из бинарных .doc/.ppt (без MS Office)."""
    if not data:
        return ""
    # UTF-16LE куски
    try:
        u = data.decode('utf-16-le', errors='ignore')
        u = re.sub(r'[^\w\sа-яА-ЯёЁ.,;:!?()\-/№«»\"]+', ' ', u, flags=re.UNICODE)
    except Exception:
        u = ''
    # ASCII/ANSI
    parts = re.findall(rb'[\x20-\x7e\xc0-\xff]{%d,}' % min_len, data)
    a = ' '.join(p.decode('latin-1', errors='ignore') for p in parts[:5000])
    return _limit_text((u + ' ' + a)[:CONTENT_MAX_CHARS])


def extract_text_doc_ole(filepath):
    if not olefile or not olefile.isOleFile(filepath):
        return ""
    ole = None
    try:
        ole = olefile.OleFileIO(filepath)
        chunks = []
        for stream in ('WordDocument', 'BodyText', '1Table', '0Table'):
            if ole.exists(stream):
                chunks.append(ole.openstream(stream).read())
        return _extract_strings_from_binary(b''.join(chunks))
    except Exception:
        return ""
    finally:
        if ole is not None:
            try:
                ole.close()
            except Exception:
                pass


def extract_text_ppt_ole(filepath):
    if not olefile or not olefile.isOleFile(filepath):
        return ""
    ole = None
    try:
        ole = olefile.OleFileIO(filepath)
        chunks = []
        for entry in ole.listdir():
            name = '/'.join(entry)
            if 'PowerPoint' in name or name.endswith('Document') or 'Pictures' in name:
                try:
                    chunks.append(ole.openstream(entry).read())
                except Exception:
                    pass
        return _extract_strings_from_binary(b''.join(chunks)[:8 * 1024 * 1024])
    except Exception:
        return ""
    finally:
        if ole is not None:
            try:
                ole.close()
            except Exception:
                pass


def extract_text_xls(filepath):
    if not xlrd:
        return ""
    book = None
    try:
        book = xlrd.open_workbook(filepath, formatting_info=False)
        parts = []
        rows_done = 0
        for sheet in book.sheets():
            for r in range(sheet.nrows):
                row_vals = []
                for c in range(sheet.ncols):
                    v = sheet.cell_value(r, c)
                    if v is None or v == '':
                        continue
                    row_vals.append(str(v))
                if row_vals:
                    parts.append(' '.join(row_vals))
                rows_done += 1
                if rows_done >= MAX_XLS_ROWS:
                    break
            if rows_done >= MAX_XLS_ROWS:
                break
        return _limit_text(' '.join(parts))
    except Exception:
        return ""
    finally:
        book = None


def extract_text_xlsx(filepath):
    if not load_workbook:
        return ""
    wb = None
    try:
        wb = load_workbook(filepath, read_only=True, data_only=True)
        parts = []
        rows_done = 0
        for sheet in wb.worksheets:
            for row in sheet.iter_rows(values_only=True):
                cells = [str(c) for c in row if c is not None and str(c).strip()]
                if cells:
                    parts.append(' '.join(cells))
                rows_done += 1
                if rows_done >= MAX_XLS_ROWS:
                    break
            if rows_done >= MAX_XLS_ROWS:
                break
        return _limit_text(' '.join(parts))
    except Exception:
        return ""
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def extract_text_pdf(filepath):
    """Постранично: большие OCR-PDF (~70 МБ, до 350 стр.) без выжирания RAM."""
    if not PyPDF2:
        return ""
    import gc
    reader = None
    try:
        with open(filepath, 'rb') as f:
            reader = PyPDF2.PdfReader(f)
            # PDF с паролем (пустой пароль у многих «защищённых» сканов)
            if getattr(reader, 'is_encrypted', False):
                try:
                    ok = reader.decrypt('')
                    if ok == 0:
                        log("PDF защищён паролем, пропуск текста: %s" % filepath)
                        extract_text_pdf._last_author = ''
                        return ""
                except Exception:
                    log("PDF не удалось открыть (пароль/шифрование): %s" % filepath)
                    extract_text_pdf._last_author = ''
                    return ""

            author = ''
            try:
                meta = reader.metadata
                if meta:
                    author = getattr(meta, 'author', None) or meta.get('/Author') or ''
                    author = str(author).strip()[:200]
            except Exception:
                author = ''

            total_pages = len(reader.pages)
            n = min(total_pages, MAX_PDF_PAGES)
            if total_pages > MAX_PDF_PAGES:
                log("  PDF %s стр., берём первые %s: %s" % (
                    total_pages, MAX_PDF_PAGES, os.path.basename(filepath)))

            parts = []
            chars = 0
            empty_pages = 0
            for i in range(n):
                try:
                    t = reader.pages[i].extract_text() or ''
                except Exception:
                    t = ''
                if t.strip():
                    parts.append(t)
                    chars += len(t)
                else:
                    empty_pages += 1
                if chars >= CONTENT_MAX_CHARS:
                    log("  PDF: лимит текста %s символов на стр. %s" % (
                        CONTENT_MAX_CHARS, i + 1))
                    break
                if i > 0 and i % 50 == 0:
                    log("  PDF стр. %s/%s, текста ~%s символов..." % (i, n, chars))

            text = _limit_text(' '.join(parts))
            if n >= 5 and empty_pages >= int(n * 0.8) and chars < 100:
                log("  PDF почти без текстового слоя (скан без OCR?): %s" % filepath)
            extract_text_pdf._last_author = author
            return text
    except Exception as e:
        log("PDF ошибка %s: %s" % (filepath, e))
        extract_text_pdf._last_author = ''
        return ""
    finally:
        reader = None
        gc.collect()


extract_text_pdf._last_author = ''


def make_ngrams(text, n=NGRAM_N):
    """N-граммы: для длинных текстов — начало + середина + конец."""
    if not text:
        return ""
    text = text.lower()
    if len(text) > NGRAM_MAX_CHARS:
        chunk = max(1000, NGRAM_MAX_CHARS // 3)
        mid = len(text) // 2
        text = (
            text[:chunk]
            + ' '
            + text[max(0, mid - chunk // 2): mid + chunk // 2]
            + ' '
            + text[-chunk:]
        )
    grams = []
    count = 0
    max_grams = 100000
    for word in re.findall(r'[a-zа-яё0-9]+', text, flags=re.IGNORECASE):
        word = word.lower()
        if len(word) < n:
            if len(word) >= 2:
                grams.append(word)
                count += 1
            continue
        for i in range(0, len(word) - n + 1):
            grams.append(word[i:i + n])
            count += 1
            if count >= max_grams:
                return ' '.join(grams)
    return ' '.join(grams)

def extract_text_docx(filepath):
    if not Document:
        return ""
    try:
        doc = Document(filepath)
        return _limit_text(' '.join(p.text for p in doc.paragraphs if p.text))
    except Exception:
        return ""


def extract_text_zip_xml(filepath, inner_paths):
    """ODT / PPTX / ODS — текст из XML внутри ZIP."""
    import zipfile
    try:
        from xml.etree import ElementTree as ET
    except Exception:
        return ""
    try:
        parts = []
        with zipfile.ZipFile(filepath, 'r') as z:
            names = z.namelist()
            targets = []
            for pattern in inner_paths:
                for n in names:
                    if n == pattern or n.startswith(pattern):
                        targets.append(n)
            for name in targets[:80]:
                try:
                    raw = z.read(name)
                    root = ET.fromstring(raw)
                    for el in root.iter():
                        if el.text and el.text.strip():
                            parts.append(el.text.strip())
                        if el.tail and el.tail.strip():
                            parts.append(el.tail.strip())
                except Exception:
                    continue
                if sum(len(x) for x in parts) > CONTENT_MAX_CHARS:
                    break
        return _limit_text(' '.join(parts))
    except Exception:
        return ""


def extract_text_rtf(filepath):
    try:
        with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
            raw = f.read(CONTENT_MAX_CHARS * 2)
        raw = re.sub(r'\\\'[0-9a-fA-F]{2}', ' ', raw)
        raw = re.sub(r'\\[a-zA-Z]+-?\d* ?', ' ', raw)
        raw = re.sub(r'[{}]', ' ', raw)
        raw = re.sub(r'\s+', ' ', raw)
        return _limit_text(raw)
    except Exception:
        return ""


def extract_text_html(filepath):
    try:
        with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
            raw = f.read(CONTENT_MAX_CHARS * 2)
        raw = re.sub(r'(?is)<script[^>]*>.*?</script>', ' ', raw)
        raw = re.sub(r'(?is)<style[^>]*>.*?</style>', ' ', raw)
        raw = re.sub(r'(?s)<[^>]+>', ' ', raw)
        raw = re.sub(r'&nbsp;|&#\d+;|&amp;|&lt;|&gt;|&quot;', ' ', raw)
        raw = re.sub(r'\s+', ' ', raw)
        return _limit_text(raw)
    except Exception:
        return ""


def extract_author(filepath):
    ext = os.path.splitext(filepath)[1].lower()
    try:
        if ext == '.docx' and Document:
            doc = Document(filepath)
            props = doc.core_properties
            parts = [props.author or '', props.last_modified_by or '']
            return ' '.join(p for p in parts if p).strip()[:200]
        if ext == '.xlsx' and load_workbook:
            wb = load_workbook(filepath, read_only=True, data_only=True)
            try:
                creator = ''
                if wb.properties is not None:
                    creator = wb.properties.creator or ''
                return (creator or '').strip()[:200]
            finally:
                wb.close()
        if ext == '.pdf' and PyPDF2:
            with open(filepath, 'rb') as f:
                reader = PyPDF2.PdfReader(f)
                meta = reader.metadata
                if meta:
                    author = getattr(meta, 'author', None) or meta.get('/Author')
                    if author:
                        return str(author).strip()[:200]
    except Exception:
        return ""
    return ""


def extract_text_and_meta(filepath):
    """Текст + автор за один проход (важно для тяжёлых PDF)."""
    ext = os.path.splitext(filepath)[1].lower()
    if ext == '.pdf':
        text = extract_text_pdf(filepath)
        author = getattr(extract_text_pdf, '_last_author', '') or ''
        return text, author
    text = extract_text(filepath)
    author = extract_author(filepath)
    return text, author


def extract_text(filepath):
    """Извлекает текст; всегда с лимитом размера. Рекурсия папок — в update_index."""
    ext = os.path.splitext(filepath)[1].lower()
    try:
        size = os.path.getsize(filepath)
    except Exception:
        return ""

    # Лимит размера: у PDF отдельный (OCR часто 50–100 МБ)
    limit = MAX_PDF_BYTES if ext == '.pdf' else MAX_FILE_BYTES
    if size > limit:
        return ""

    try:
        if ext in ('.txt', '.csv', '.log', '.md', '.xml'):
            with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
                return _limit_text(f.read(CONTENT_MAX_CHARS))
        if ext == '.docx':
            return extract_text_docx(filepath)
        if ext == '.doc':
            return extract_text_doc_ole(filepath)
        if ext == '.rtf':
            return extract_text_rtf(filepath)
        if ext == '.xlsx':
            return extract_text_xlsx(filepath)
        if ext == '.xls':
            return extract_text_xls(filepath)
        if ext == '.pdf':
            return extract_text_pdf(filepath)
        if ext == '.pptx':
            return extract_text_zip_xml(filepath, ['ppt/slides/slide'])
        if ext == '.ppt':
            return extract_text_ppt_ole(filepath)
        if ext == '.odt':
            return extract_text_zip_xml(filepath, ['content.xml'])
        if ext == '.ods':
            return extract_text_zip_xml(filepath, ['content.xml'])
        if ext == '.odp':
            return extract_text_zip_xml(filepath, ['content.xml'])
        if ext in ('.html', '.htm'):
            return extract_text_html(filepath)
    except Exception:
        return ""
    return ""


def schema_ok(cursor):
    try:
        cursor.execute(
            "SELECT path, filename, content, ngrams, author, file_hash, mtime, ctime, ext, size "
            "FROM files_fts LIMIT 0"
        )
        return True
    except Exception:
        return False


def create_schema(cursor):
    cursor.execute('DROP TABLE IF EXISTS files_fts')
    cursor.execute('''
        CREATE VIRTUAL TABLE files_fts USING fts5(
            path,
            filename,
            content,
            ngrams,
            author,
            file_hash UNINDEXED,
            mtime UNINDEXED,
            ctime UNINDEXED,
            ext UNINDEXED,
            size UNINDEXED
        )
    ''')


def ensure_schema(conn, force_rebuild=False):
    cursor = conn.cursor()
    if force_rebuild or not schema_ok(cursor):
        log("Создаю схему индекса v4.3 (ngrams + author + size)...")
        create_schema(cursor)
        conn.commit()
        return True
    return False


def upsert_file(cursor, path, filename, content, ngrams, author, file_hash, mtime, ctime, ext, size):
    cursor.execute('DELETE FROM files_fts WHERE path = ?', (path,))
    cursor.execute('''
        INSERT INTO files_fts
            (path, filename, content, ngrams, author, file_hash, mtime, ctime, ext, size)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (path, filename, content, ngrams, author, file_hash, mtime, ctime, ext, size))


def refresh_suggest_cache(conn=None):
    global _suggest_words
    close = False
    if conn is None:
        if not os.path.exists(DB_PATH):
            return
        conn = sqlite3.connect(DB_PATH)
        close = True
    words = set()
    try:
        for filename, author in conn.execute('SELECT filename, author FROM files_fts'):
            base = os.path.splitext(filename)[0]
            for w in re.findall(r'[a-zA-Zа-яА-ЯёЁ0-9]{3,}', base):
                words.add(w.lower())
            words.add(filename.lower())
            if author:
                for w in re.findall(r'[a-zA-Zа-яА-ЯёЁ0-9]{3,}', author):
                    words.add(w.lower())
    except Exception:
        pass
    if close:
        conn.close()
    with _suggest_lock:
        _suggest_words = sorted(words)


def update_index(full_rebuild=False):
    import gc

    if not _index_lock.acquire(blocking=False):
        log("Индексация уже выполняется")
        return False

    INDEX_STATE['running'] = True
    INDEX_STATE['phase'] = 'start'
    INDEX_STATE['done'] = 0
    INDEX_STATE['added'] = 0
    INDEX_STATE['updated'] = 0
    INDEX_STATE['skipped'] = 0
    INDEX_STATE['removed'] = 0
    INDEX_STATE['errors'] = 0
    INDEX_STATE['walked'] = 0
    INDEX_STATE['current'] = ''
    INDEX_STATE['started'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    INDEX_STATE['finished'] = ''

    pending_commit = 0

    try:
        log("=" * 60)
        log("ИНДЕКСАЦИЯ v%s | full=%s" % (VERSION, full_rebuild))
        log("База сохраняется сюда: %s" % DB_PATH)
        log("Рекурсивный обход: ДА (os.walk по всем подпапкам)")
        log("Лимит файла: %s МБ | PDF до %s МБ / %s стр. | контент до %s символов" % (
            MAX_FILE_MB_CFG, MAX_PDF_MB_CFG, MAX_PDF_PAGES, CONTENT_MAX_CHARS))
        log("Форматы: %s" % ', '.join(sorted(INDEXED_EXTS)))
        log("=" * 60)

        if not FOLDERS_TO_INDEX:
            log("Нет папок в config.json — укажите в Настройках")
            return False

        conn = sqlite3.connect(DB_PATH, timeout=60)
        # быстрее запись, безопаснее при сбоях чем полный OFF
        conn.execute('PRAGMA journal_mode=WAL')
        conn.execute('PRAGMA synchronous=NORMAL')
        cursor = conn.cursor()
        rebuilt = ensure_schema(conn, force_rebuild=full_rebuild)

        existing = {}
        if not rebuilt:
            try:
                for row in cursor.execute('SELECT path, file_hash FROM files_fts'):
                    existing[row[0]] = row[1]
                log("Уже в индексе записей: %s" % len(existing))
            except Exception:
                ensure_schema(conn, force_rebuild=True)
                existing = {}

        seen = set()
        INDEX_STATE['phase'] = 'scan'
        t0 = time.time()

        for folder in FOLDERS_TO_INDEX:
            if not os.path.exists(folder):
                log("Папка не найдена: %s" % folder)
                continue
            log(">>> Сканирую корень: %s" % folder)

            for root, dirs, files in os.walk(folder):
                filter_walk_dirs(dirs)
                INDEX_STATE['current'] = root

                for file in files:
                    INDEX_STATE['walked'] += 1
                    if INDEX_STATE['walked'] % PROGRESS_EVERY_WALKED == 0:
                        progress_line('обход...')

                    if should_skip(file):
                        continue

                    full_path = os.path.join(root, file)
                    ext = os.path.splitext(file)[1].lower()
                    if ext not in INDEXED_EXTS:
                        continue

                    seen.add(full_path)
                    INDEX_STATE['current'] = full_path

                    try:
                        fsize = os.path.getsize(full_path)
                    except Exception:
                        INDEX_STATE['errors'] += 1
                        continue

                    file_hash = get_file_hash(full_path)
                    if not file_hash:
                        INDEX_STATE['errors'] += 1
                        continue

                    if full_path in existing and existing[full_path] == file_hash:
                        INDEX_STATE['skipped'] += 1
                        INDEX_STATE['done'] += 1
                        continue

                    # Лимит: у PDF выше (OCR ~70 МБ), остальные — max_file_mb
                    size_limit = MAX_PDF_BYTES if ext == '.pdf' else MAX_FILE_BYTES
                    if fsize > size_limit:
                        content = file
                        author = ''
                        log("СЛИШКОМ БОЛЬШОЙ (%.1f МБ > лимит), только имя: %s" % (
                            fsize / (1024 * 1024), full_path))
                    else:
                        if ext == '.pdf' and fsize > 20 * 1024 * 1024:
                            log("OCR-PDF %.1f МБ, читаю постранично: %s" % (
                                fsize / (1024 * 1024), full_path))
                        else:
                            log("Читаю: %s (%.1f МБ)" % (full_path, fsize / (1024 * 1024)))
                        content, author = extract_text_and_meta(full_path)
                        if len(content) < 1:
                            content = file

                    ngrams = make_ngrams(file + ' ' + author + ' ' + content)
                    mtime, ctime = get_file_times(full_path)
                    try:
                        upsert_file(
                            cursor, full_path, file, content, ngrams, author,
                            file_hash, mtime, ctime, ext, float(fsize)
                        )
                        if full_path in existing:
                            INDEX_STATE['updated'] += 1
                        else:
                            INDEX_STATE['added'] += 1
                        INDEX_STATE['done'] += 1
                        pending_commit += 1

                        # Сразу пишем на диск — чтобы не потерять час работы
                        if pending_commit >= COMMIT_EVERY:
                            conn.commit()
                            pending_commit = 0
                            progress_line('сохранено на диск')
                            gc.collect()
                    except Exception as e:
                        INDEX_STATE['errors'] += 1
                        log("Ошибка файла %s: %s" % (full_path, e))

                    # освобождаем ссылки
                    content = None
                    ngrams = None
                    author = None
                    if ext == '.pdf':
                        gc.collect()

        INDEX_STATE['phase'] = 'cleanup'
        for path in list(existing.keys()):
            if path not in seen:
                try:
                    cursor.execute('DELETE FROM files_fts WHERE path = ?', (path,))
                    INDEX_STATE['removed'] += 1
                except Exception:
                    INDEX_STATE['errors'] += 1

        conn.commit()
        total = cursor.execute('SELECT COUNT(*) FROM files_fts').fetchone()[0]
        refresh_suggest_cache(conn)
        conn.close()
        gc.collect()

        elapsed = int(time.time() - t0)
        log("=" * 60)
        log("ГОТОВО за %s сек (~%s мин)" % (elapsed, max(1, elapsed // 60)))
        log("База: %s (%.2f МБ)" % (DB_PATH, db_size_mb()))
        log("В индексе: %s | +%s ~%s без изм:%s удалено:%s ошибок:%s" % (
            total, INDEX_STATE['added'], INDEX_STATE['updated'],
            INDEX_STATE['skipped'], INDEX_STATE['removed'], INDEX_STATE['errors']))
        log("Просмотрено файлов всего: %s" % INDEX_STATE['walked'])
        log("=" * 60)
        return True
    except Exception as e:
        log("Ошибка индексации: %s" % e)
        traceback.print_exc()
        return False
    finally:
        INDEX_STATE['running'] = False
        INDEX_STATE['phase'] = 'idle'
        INDEX_STATE['current'] = ''
        INDEX_STATE['finished'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        INDEX_STATE['db_mb'] = db_size_mb()
        INDEX_STATE['ram_mb'] = get_ram_mb()
        _index_lock.release()


def rebuild_index():
    return update_index(full_rebuild=True)


def scheduled_indexing():
    log("Плановое обновление индекса")
    update_index(full_rebuild=False)


def background_scheduler():
    if not schedule:
        log("schedule не установлен — автообновление выключено")
        return
    schedule.every().day.at(INDEX_TIME).do(scheduled_indexing)
    log("Плановое обновление каждый день в %s" % INDEX_TIME)
    while True:
        schedule.run_pending()
        time.sleep(60)


# ---------- Автозапуск (реестр HKCU\\...\\Run — без окна, без прав админа) ----------
def exe_path():
    if IS_FROZEN:
        return sys.executable
    return os.path.abspath(__file__)


def autostart_command():
    target = exe_path()
    if IS_FROZEN:
        return '"%s" --background' % target
    return '"%s" "%s" --background' % (sys.executable, target)


def _run_reg_key(access):
    import winreg
    return winreg.OpenKey(
        winreg.HKEY_CURRENT_USER,
        r'Software\Microsoft\Windows\CurrentVersion\Run',
        0, access
    )


def install_autostart():
    """Пишет в автозагрузку текущего пользователя (трей, без окна)."""
    if sys.platform != 'win32':
        return False, 'Автозагрузка только на Windows'
    try:
        import winreg
        key = _run_reg_key(winreg.KEY_SET_VALUE)
        winreg.SetValueEx(key, AUTOSTART_REG_NAME, 0, winreg.REG_SZ, autostart_command())
        winreg.CloseKey(key)
        # Убрать старую задачу планировщика, если была
        try:
            subprocess.run(
                ['schtasks', '/Delete', '/F', '/TN', TASK_NAME],
                capture_output=True, text=True, encoding='cp866', errors='replace'
            )
        except Exception:
            pass
        log("Автозагрузка включена (реестр Run)")
        return True, 'Автозагрузка включена: при входе в Windows — в трее, без окна'
    except Exception as e:
        log("install-autostart: %s" % e)
        return False, str(e)


def uninstall_autostart():
    if sys.platform != 'win32':
        return False, 'Автозагрузка только на Windows'
    ok = False
    msgs = []
    try:
        import winreg
        key = _run_reg_key(winreg.KEY_SET_VALUE)
        try:
            winreg.DeleteValue(key, AUTOSTART_REG_NAME)
            ok = True
            msgs.append('удалено из автозагрузки')
        except FileNotFoundError:
            msgs.append('в реестре не было')
        except OSError:
            msgs.append('в реестре не было')
        winreg.CloseKey(key)
    except Exception as e:
        msgs.append(str(e))
    try:
        r = subprocess.run(
            ['schtasks', '/Delete', '/F', '/TN', TASK_NAME],
            capture_output=True, text=True, encoding='cp866', errors='replace'
        )
        if r.returncode == 0:
            ok = True
            msgs.append('старая задача планировщика удалена')
    except Exception:
        pass
    log("uninstall-autostart: %s" % '; '.join(msgs))
    return ok or True, '; '.join(msgs) if msgs else 'OK'


def autostart_status():
    if sys.platform != 'win32':
        return False
    try:
        import winreg
        key = _run_reg_key(winreg.KEY_READ)
        try:
            winreg.QueryValueEx(key, AUTOSTART_REG_NAME)
            winreg.CloseKey(key)
            return True
        except FileNotFoundError:
            winreg.CloseKey(key)
        except OSError:
            winreg.CloseKey(key)
    except Exception:
        pass
    # Совместимость со старой установкой через schtasks
    try:
        r = subprocess.run(
            ['schtasks', '/Query', '/TN', TASK_NAME],
            capture_output=True, text=True, encoding='cp866', errors='replace'
        )
        return r.returncode == 0
    except Exception:
        return False


# ---------- Трей / без окна (Windows) ----------
def setup_quiet_mode():
    """Логи в файл, спрятать консоль если она есть."""
    try:
        log_f = open(LOG_PATH, 'a', encoding='utf-8')
        sys.stdout = log_f
        sys.stderr = log_f
    except Exception:
        pass
    if sys.platform == 'win32':
        try:
            import ctypes
            hwnd = ctypes.windll.kernel32.GetConsoleWindow()
            if hwnd:
                ctypes.windll.user32.ShowWindow(hwnd, 0)  # SW_HIDE
        except Exception:
            pass


def search_url():
    return 'http://127.0.0.1:%s/' % PORT


def open_search_in_browser():
    url = search_url()
    try:
        webbrowser.open(url)
        log("Открыт браузер: %s" % url)
    except Exception as e:
        log("Не удалось открыть браузер: %s" % e)


def request_show_window():
    """Сигнал уже запущенному экземпляру: показать окно."""
    try:
        with open(SHOW_SIGNAL, 'w', encoding='utf-8') as f:
            f.write(str(time.time()))
    except Exception as e:
        log("show signal: %s" % e)


def consume_show_signal():
    if not os.path.exists(SHOW_SIGNAL):
        return False
    try:
        os.remove(SHOW_SIGNAL)
        return True
    except Exception:
        return False


def acquire_single_instance():
    """Один экземпляр. False — уже запущен."""
    if sys.platform != 'win32':
        return True, None
    try:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.CreateMutexW(None, False, MUTEX_NAME)
        last = kernel32.GetLastError()
        # ERROR_ALREADY_EXISTS = 183
        if last == 183:
            return False, handle
        return True, handle
    except Exception as e:
        log("mutex: %s" % e)
        return True, None


def _load_tray_icon(user32, shell32):
    """HICON для трея: из EXE / icon.ico / shell32."""
    import ctypes
    IMAGE_ICON = 1
    LR_LOADFROMFILE = 0x0010
    LR_DEFAULTSIZE = 0x0040
    user32.LoadImageW.restype = ctypes.c_void_p
    shell32.ExtractIconW.restype = ctypes.c_void_p
    user32.LoadIconW.restype = ctypes.c_void_p
    candidates = []
    if IS_FROZEN:
        candidates.append(sys.executable)
    meipass = getattr(sys, '_MEIPASS', None)
    if meipass:
        candidates.append(os.path.join(meipass, 'icon.ico'))
    candidates.append(os.path.join(BASE_DIR, 'icon.ico'))
    for path in candidates:
        if not path or not os.path.exists(path):
            continue
        try:
            hicon = user32.LoadImageW(
                None, path, IMAGE_ICON, 16, 16, LR_LOADFROMFILE | LR_DEFAULTSIZE
            )
            if hicon:
                return hicon
        except Exception:
            pass
        try:
            hicon = shell32.ExtractIconW(0, path, 0)
            if hicon and int(hicon) not in (0, -1):
                return hicon
        except Exception:
            pass
    try:
        hicon = shell32.ExtractIconW(0, 'shell32.dll', 1)
        if hicon and int(hicon) not in (0, -1):
            return hicon
    except Exception:
        pass
    return user32.LoadIconW(None, ctypes.c_void_p(32512))  # IDI_APPLICATION


class TrayController(object):
    """Иконка в системном трее + меню (Win7+)."""

    def __init__(self, on_open=None, on_exit=None):
        self._stop = threading.Event()
        self._thread = None
        self._hwnd = None
        self.on_open = on_open or request_show_window
        self.on_exit = on_exit

    def start(self):
        if sys.platform != 'win32':
            return False
        self._thread = threading.Thread(target=self._run, name='tray', daemon=True)
        self._thread.start()
        return True

    def stop(self):
        self._stop.set()
        if sys.platform == 'win32' and self._hwnd:
            try:
                import ctypes
                ctypes.windll.user32.PostMessageW(self._hwnd, 0x0010, 0, 0)  # WM_CLOSE
            except Exception:
                pass

    def wait(self):
        while not self._stop.wait(0.5):
            pass

    def _run(self):
        try:
            self._message_loop()
        except Exception as e:
            log("tray error: %s" % e)
            traceback.print_exc()
        finally:
            self._stop.set()

    def _message_loop(self):
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        shell32 = ctypes.windll.shell32
        kernel32 = ctypes.windll.kernel32

        WM_DESTROY = 0x0002
        WM_COMMAND = 0x0111
        WM_LBUTTONUP = 0x0202
        WM_RBUTTONUP = 0x0205
        WM_TRAY = 0x0400 + 20
        NIM_ADD, NIM_MODIFY, NIM_DELETE = 0, 1, 2
        NIF_MESSAGE, NIF_ICON, NIF_TIP = 1, 2, 4
        ID_OPEN, ID_LOG, ID_EXIT = 1001, 1002, 1003

        class NOTIFYICONDATA(ctypes.Structure):
            _fields_ = [
                ('cbSize', wintypes.DWORD),
                ('hWnd', wintypes.HWND),
                ('uID', wintypes.UINT),
                ('uFlags', wintypes.UINT),
                ('uCallbackMessage', wintypes.UINT),
                ('hIcon', wintypes.HANDLE),
                ('szTip', wintypes.WCHAR * 128),
            ]

        WNDPROC = ctypes.WINFUNCTYPE(
            ctypes.c_ssize_t, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
        )

        self._nid = None
        self._hicon = None

        def show_menu(hwnd):
            pt = wintypes.POINT()
            user32.GetCursorPos(ctypes.byref(pt))
            menu = user32.CreatePopupMenu()
            user32.AppendMenuW(menu, 0, ID_OPEN, 'Открыть поиск')
            user32.AppendMenuW(menu, 0, ID_LOG, 'Открыть журнал')
            user32.AppendMenuW(menu, 0x0800, 0, None)  # MF_SEPARATOR
            user32.AppendMenuW(menu, 0, ID_EXIT, 'Выход')
            user32.SetForegroundWindow(hwnd)
            cmd = user32.TrackPopupMenu(
                menu, 0x0100 | 0x0002, pt.x, pt.y, 0, hwnd, None
            )  # TPM_RETURNCMD | TPM_RIGHTBUTTON
            user32.DestroyMenu(menu)
            user32.PostMessageW(hwnd, 0, 0, 0)
            if cmd == ID_OPEN:
                try:
                    self.on_open()
                except Exception:
                    pass
            elif cmd == ID_LOG:
                try:
                    os.startfile(LOG_PATH)
                except Exception:
                    try:
                        self.on_open()
                    except Exception:
                        pass
            elif cmd == ID_EXIT:
                if self.on_exit:
                    try:
                        self.on_exit()
                    except Exception:
                        pass
                user32.PostMessageW(hwnd, 0x0010, 0, 0)  # WM_CLOSE

        def wnd_proc(hwnd, msg, wparam, lparam):
            if msg == WM_TRAY:
                if lparam in (WM_LBUTTONUP, 0x0203):  # click / dblclick
                    try:
                        self.on_open()
                    except Exception:
                        pass
                elif lparam == WM_RBUTTONUP:
                    show_menu(hwnd)
                return 0
            if msg == WM_DESTROY:
                if self._nid is not None:
                    shell32.Shell_NotifyIconW(NIM_DELETE, ctypes.byref(self._nid))
                    self._nid = None
                user32.PostQuitMessage(0)
                return 0
            return user32.DefWindowProcW(hwnd, msg, wparam, lparam)

        self._wndproc = WNDPROC(wnd_proc)

        class WNDCLASS(ctypes.Structure):
            _fields_ = [
                ('style', wintypes.UINT),
                ('lpfnWndProc', WNDPROC),
                ('cbClsExtra', ctypes.c_int),
                ('cbWndExtra', ctypes.c_int),
                ('hInstance', wintypes.HINSTANCE),
                ('hIcon', wintypes.HANDLE),
                ('hCursor', wintypes.HANDLE),
                ('hbrBackground', wintypes.HANDLE),
                ('lpszMenuName', wintypes.LPCWSTR),
                ('lpszClassName', wintypes.LPCWSTR),
            ]

        hinst = kernel32.GetModuleHandleW(None)
        class_name = 'OfficeSearchTrayClass'
        wcx = WNDCLASS()
        wcx.style = 0
        wcx.lpfnWndProc = self._wndproc
        wcx.cbClsExtra = 0
        wcx.cbWndExtra = 0
        wcx.hInstance = hinst
        wcx.hIcon = None
        wcx.hCursor = None
        wcx.hbrBackground = None
        wcx.lpszMenuName = None
        wcx.lpszClassName = class_name
        atom = user32.RegisterClassW(ctypes.byref(wcx))
        if not atom:
            err = kernel32.GetLastError()
            if err != 1410:  # already registered
                raise ctypes.WinError(err)

        hwnd = user32.CreateWindowExW(
            0, class_name, 'OfficeSearch', 0,
            0, 0, 0, 0, None, None, hinst, None
        )
        if not hwnd:
            raise ctypes.WinError()
        self._hwnd = hwnd

        hicon = _load_tray_icon(user32, shell32)
        self._hicon = hicon
        nid = NOTIFYICONDATA()
        nid.cbSize = ctypes.sizeof(NOTIFYICONDATA)
        nid.hWnd = hwnd
        nid.uID = 1
        nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP
        nid.uCallbackMessage = WM_TRAY
        nid.hIcon = hicon
        tip = 'Офисный поисковик v%s' % VERSION
        nid.szTip = tip[:127]
        if not shell32.Shell_NotifyIconW(NIM_ADD, ctypes.byref(nid)):
            log("Shell_NotifyIcon ADD failed")
        self._nid = nid
        log("Иконка в трее")

        msg = wintypes.MSG()
        while not self._stop.is_set():
            ret = user32.GetMessageW(ctypes.byref(msg), None, 0, 0)
            if ret == 0 or ret == -1:
                break
            user32.TranslateMessage(ctypes.byref(msg))
            user32.DispatchMessageW(ctypes.byref(msg))
        self._stop.set()


# ---------- Парсинг запроса ----------
def start_of_day(dt):
    return datetime(dt.year, dt.month, dt.day)


def parse_date_token(token):
    token = token.lower().strip()
    now = datetime.now()
    today = start_of_day(now)

    if token in ('сегодня', 'today'):
        return today.timestamp(), (today + timedelta(days=1)).timestamp()
    if token in ('вчера', 'yesterday'):
        start = today - timedelta(days=1)
        return start.timestamp(), today.timestamp()
    if token in ('неделя', 'неделе', 'week'):
        start = today - timedelta(days=7)
        return start.timestamp(), (today + timedelta(days=1)).timestamp()
    if token in ('месяц', 'month'):
        start = today - timedelta(days=30)
        return start.timestamp(), (today + timedelta(days=1)).timestamp()
    if token in ('год', 'year'):
        start = today - timedelta(days=365)
        return start.timestamp(), (today + timedelta(days=1)).timestamp()

    m = re.match(r'^(\d{4})-(\d{2})-(\d{2})$', token)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        start = datetime(y, mo, d)
        return start.timestamp(), (start + timedelta(days=1)).timestamp()

    m = re.match(r'^(\d{4})-(\d{2})$', token)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        start = datetime(y, mo, 1)
        end = datetime(y + 1, 1, 1) if mo == 12 else datetime(y, mo + 1, 1)
        return start.timestamp(), end.timestamp()

    m = re.match(r'^(\d{4})$', token)
    if m:
        y = int(m.group(1))
        return datetime(y, 1, 1).timestamp(), datetime(y + 1, 1, 1).timestamp()
    return None


def parse_search_query(raw_query):
    query = re.sub(r'[\\/*?<>|]', ' ', raw_query)
    query = ' '.join(query.split())

    mtime_range = None
    ctime_range = None
    ext_filter = None
    author_filter = None
    text_parts = []

    op_re = re.compile(
        r'(?i)\b(изменен|изменён|modified|mtime|создан|created|ctime|'
        r'тип|type|ext|автор|author):([^\s]+)'
    )

    def op_replacer(match):
        nonlocal mtime_range, ctime_range, ext_filter, author_filter
        key = match.group(1).lower()
        val = match.group(2)
        if key in ('изменен', 'изменён', 'modified', 'mtime'):
            rng = parse_date_token(val)
            if rng:
                mtime_range = rng
            return ' '
        if key in ('создан', 'created', 'ctime'):
            rng = parse_date_token(val)
            if rng:
                ctime_range = rng
            return ' '
        if key in ('тип', 'type', 'ext'):
            ext = EXT_ALIASES.get(val.lower().lstrip('.'))
            if ext:
                ext_filter = ext
            return ' '
        if key in ('автор', 'author'):
            author_filter = re.sub(r'["\(\)\+\-\:\^\*]', '', val.lower())
            return ' '
        return ' '

    cleaned = op_re.sub(op_replacer, query)

    for word in cleaned.split():
        low = word.lower().lstrip('.')
        if low in EXT_ALIASES:
            ext_filter = EXT_ALIASES[low]
            continue
        text_parts.append(word)

    return {
        'text': ' '.join(text_parts).strip(),
        'mtime_range': mtime_range,
        'ctime_range': ctime_range,
        'ext': ext_filter,
        'author': author_filter,
    }


def tokenize_query_words(text_query):
    """Слова запроса без операторов FTS (для AND-поиска)."""
    words = []
    if not text_query:
        return words
    for word in text_query.split():
        cleaned = re.sub(r'["\(\)\+\-\:\^\*]', ' ', word).strip()
        if not cleaned:
            continue
        for part in cleaned.split():
            part_l = part.lower()
            part_l = re.sub(r'[^a-zа-яё0-9]', '', part_l, flags=re.IGNORECASE)
            if len(part_l) >= 2:
                words.append(part_l)
    return words


def build_fts_match(text_query, author_filter=None, simple=False):
    """
    Без кавычек: все слова обязательны (AND), порядок не важен.
    В кавычках: точная фраза.
    simple=True — только prefix* без n-грамм (fallback при ошибке FTS).
    """
    parts = []
    if text_query:
        if text_query.startswith('"') and text_query.endswith('"') and len(text_query) >= 3:
            inner = re.sub(r'\s+', ' ', text_query[1:-1].replace('"', ' ')).strip()
            if inner:
                parts.append('"%s"' % inner)
        else:
            words = tokenize_query_words(text_query)
            if len(words) >= 2 or simple:
                # Несколько слов: только prefix AND — надёжно для FTS5
                # (середина слова для фраз из 2+ слов — через каждое слово*)
                for w in words:
                    parts.append(w + '*')
            elif len(words) == 1:
                w = words[0]
                if len(w) < NGRAM_N:
                    parts.append(w + '*')
                else:
                    grams = [w[i:i + NGRAM_N] for i in range(0, len(w) - NGRAM_N + 1)][:14]
                    # Одно слово: prefix ИЛИ все n-граммы (поиск по середине)
                    ngram_and = ' AND '.join('ngrams:%s' % g for g in grams)
                    parts.append('(%s* OR (%s))' % (w, ngram_and))

    if author_filter and len(author_filter) >= 2:
        author_clean = re.sub(r'[^a-zа-яё0-9]', '', author_filter, flags=re.IGNORECASE)
        if len(author_clean) >= 2:
            parts.append('author:%s*' % author_clean)

    if not parts:
        return None
    return ' AND '.join(parts)


def format_ts(ts):
    try:
        return datetime.fromtimestamp(float(ts)).strftime('%d.%m.%Y %H:%M')
    except Exception:
        return ''


def format_size(n):
    try:
        n = float(n or 0)
    except Exception:
        return ''
    if n < 1024:
        return '%s Б' % int(n)
    if n < 1024 * 1024:
        return '%.1f КБ' % (n / 1024.0)
    return '%.1f МБ' % (n / (1024.0 * 1024.0))


def sort_sql_clause(sort_key):
    """ORDER BY для выдачи."""
    key = (sort_key or 'rank').lower().strip()
    if key in ('mtime', 'date', 'modified'):
        return 'CAST(mtime AS REAL) DESC'
    if key in ('mtime_asc',):
        return 'CAST(mtime AS REAL) ASC'
    if key in ('ctime', 'created'):
        return 'CAST(ctime AS REAL) DESC'
    if key in ('size', 'size_desc'):
        return 'CAST(size AS REAL) DESC'
    if key in ('size_asc',):
        return 'CAST(size AS REAL) ASC'
    if key in ('name',):
        return 'filename COLLATE NOCASE ASC'
    # релевантность FTS
    return 'rank'


def check_reindex_access():
    if not REINDEX_TOKEN:
        # без токена — только с localhost
        addr = request.remote_addr or ''
        return addr in ('127.0.0.1', '::1', 'localhost')
    token = request.args.get('token') or request.headers.get('X-Token') or ''
    return token == REINDEX_TOKEN


# ---------- HTML ----------
HTML_TEMPLATE = r"""
<!DOCTYPE html>
<html lang="ru" data-theme="light">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Офисный поисковик</title>
<style>
:root {
  --bg:#eef2f7; --card:#ffffff; --text:#152033; --muted:#5a6578; --hint:#8a93a6;
  --border:#d8dee8; --accent:#2f6fed; --accent2:#1f54c9; --path:#0f9d6e;
  --snippet:#445066; --badge:#e8f0ff; --badgefg:#2f6fed; --hl:#ffe566;
  --shadow:rgba(21,32,51,.08); --btn:#f4f6fa; --toast:#152033; --hover:#eef4ff;
  --err:#c62828; --ok:#1b7f4e; --panel:#f7f9fc; --chip:#fff; --chipb:#cfd7e6;
}
[data-theme="dark"] {
  --bg:#0f1219; --card:#1a2030; --text:#e9eef8; --muted:#9aa6bc; --hint:#7a869c;
  --border:#2c3548; --accent:#6b93ff; --accent2:#8aadff; --path:#3dd68c;
  --snippet:#c2cbd9; --badge:#243152; --badgefg:#9bb6ff; --hl:#d4a017;
  --shadow:rgba(0,0,0,.4); --btn:#242b3c; --toast:#07090e; --hover:#243049;
  --err:#ff6b6b; --ok:#3dd68c; --panel:#141a27; --chip:#1e2638; --chipb:#3a455c;
}
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Segoe UI',Tahoma,Arial,sans-serif;background:var(--bg);color:var(--text);min-height:100vh;
  background-image:radial-gradient(ellipse at top, rgba(47,111,237,.08), transparent 55%)}
.wrap{max-width:980px;margin:0 auto;padding:24px 16px 48px}
.topbar{display:flex;justify-content:space-between;align-items:flex-start;gap:12px;flex-wrap:wrap;margin-bottom:8px}
.brand h1{font-size:28px;letter-spacing:-.02em;line-height:1.2}
.brand .tag{display:inline-block;margin-top:6px;font-size:12px;color:var(--accent);background:var(--badge);padding:3px 10px;border-radius:999px;font-weight:600}
.top-actions{display:flex;flex-wrap:wrap}
.top-actions button,.ghost{border:1px solid var(--border);background:var(--card);color:var(--text);border-radius:10px;padding:8px 12px;cursor:pointer;font-size:13px;margin:0 0 6px 6px}
.top-actions button:hover,.ghost:hover{border-color:var(--accent);color:var(--accent)}
.subtitle{color:var(--muted);font-size:14px;margin:10px 0 18px;line-height:1.45;max-width:640px}
.search-card{background:var(--card);border-radius:16px;padding:16px;box-shadow:0 8px 28px var(--shadow);border:1px solid var(--border);margin-bottom:14px}
.search-wrap{position:relative}
.search-row{display:flex;flex-wrap:wrap;gap:10px}
.search-row input{flex:1;min-width:200px;padding:14px 16px;font-size:17px;border:2px solid var(--border);border-radius:12px;outline:none;background:var(--panel);color:var(--text)}
.search-row input:focus{border-color:var(--accent);background:var(--card)}
.search-row .primary{padding:14px 26px;font-size:16px;background:var(--accent);color:#fff;border:none;border-radius:12px;cursor:pointer;font-weight:700}
.search-row .primary:hover{background:var(--accent2)}
.suggest{display:none;position:absolute;left:0;right:0;top:100%;margin-top:4px;background:var(--card);border:1px solid var(--border);border-radius:12px;box-shadow:0 10px 28px var(--shadow);z-index:50;max-height:320px;overflow-y:auto}
.suggest.open{display:block}
.suggest div{padding:10px 14px;cursor:pointer;font-size:14px;border-top:1px solid var(--border)}
.suggest div:first-child{border-top:none}
.suggest div:hover,.suggest div.active{background:var(--hover);color:var(--accent)}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin-top:12px}
.chip{border:1px solid var(--chipb);background:var(--chip);color:var(--muted);border-radius:999px;padding:6px 12px;font-size:12px;cursor:pointer;line-height:1.2}
.chip:hover{border-color:var(--accent);color:var(--accent);background:var(--badge)}
.chip b{color:var(--text);font-weight:600}
.help-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:10px;margin:14px 0 18px}
.help-card{background:var(--card);border:1px solid var(--border);border-radius:12px;padding:12px 14px;box-shadow:0 2px 8px var(--shadow)}
.help-card h3{font-size:13px;margin-bottom:6px;color:var(--text)}
.help-card p{font-size:12px;color:var(--muted);line-height:1.55}
.help-card kbd{display:inline-block;background:var(--panel);border:1px solid var(--border);border-radius:4px;padding:1px 6px;font-size:11px;margin:1px 2px;white-space:nowrap}
.status-bar{display:flex;flex-wrap:wrap;gap:8px 14px;align-items:center;font-size:13px;color:var(--hint);margin-bottom:12px;min-height:20px}
.pill{background:var(--badge);color:var(--badgefg);padding:2px 8px;border-radius:999px;font-size:12px;font-weight:600}
.stats{color:var(--hint);font-size:13px;margin-bottom:10px}
.toolbar{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:10px;margin-bottom:10px}
.toolbar label{font-size:13px;color:var(--muted)}
.toolbar select{padding:6px 10px;border-radius:8px;border:1px solid var(--border);background:var(--card);color:var(--text);font-size:13px}
.suggest div.hint-line{font-size:11px;color:var(--hint);padding:6px 14px;border-top:none;cursor:default}
.suggest div.hint-line:hover{background:transparent;color:var(--hint)}
.result-item{background:var(--card);border-radius:12px;padding:14px 16px;margin-bottom:10px;border:1px solid var(--border);box-shadow:0 2px 8px var(--shadow)}
.filename{font-size:16px;font-weight:650;color:var(--text);text-decoration:none;cursor:pointer}
.filename:hover{color:var(--accent);text-decoration:underline}
.meta{font-size:12px;color:var(--hint);margin:7px 0 4px}
.meta span{margin-right:12px;display:inline-block;margin-bottom:3px}
.ext-badge{background:var(--badge);color:var(--badgefg);padding:1px 8px;border-radius:4px;font-weight:700;text-transform:uppercase}
.path{font-size:12px;color:var(--path);margin-bottom:6px;word-break:break-all}
.snippet{font-size:13px;color:var(--snippet);line-height:1.5}
.snippet b{background:var(--hl);color:#111;padding:0 2px;border-radius:2px}
.actions button{font-size:12px;padding:6px 11px;border:1px solid var(--border);background:var(--btn);border-radius:8px;cursor:pointer;color:var(--text);margin:8px 6px 0 0}
.actions button:hover{border-color:var(--accent);color:var(--accent)}
.toast{position:fixed;bottom:22px;left:50%;transform:translateX(-50%);background:var(--toast);color:#fff;padding:11px 18px;border-radius:10px;font-size:13px;opacity:0;pointer-events:none;transition:opacity .2s;z-index:200;max-width:90%}
.toast.show{opacity:1}
.empty,.loading{text-align:center;color:var(--hint);padding:36px 16px;font-size:15px;background:var(--card);border:1px dashed var(--border);border-radius:12px}
.error{text-align:center;color:var(--err);padding:36px 16px;background:var(--card);border-radius:12px}
.welcome li{margin:6px 0 6px 18px;text-align:left;color:var(--muted);font-size:13px;line-height:1.45}
.welcome .title{font-size:16px;color:var(--text);margin-bottom:10px;font-weight:650}
.modal-bg{display:none;position:fixed;inset:0;background:rgba(10,14,24,.5);z-index:150;padding:16px;overflow:auto}
.modal-bg.open{display:block}
.modal{background:var(--card);max-width:720px;margin:28px auto;border-radius:16px;padding:22px;box-shadow:0 16px 48px rgba(0,0,0,.28);border:1px solid var(--border)}
.modal h2{font-size:20px;margin-bottom:6px}
.modal .lead{font-size:13px;color:var(--muted);margin-bottom:12px;line-height:1.45}
.modal label{display:block;font-size:13px;color:var(--muted);margin:12px 0 4px}
.modal input,.modal textarea{width:100%;padding:10px 12px;border:1px solid var(--border);border-radius:10px;background:var(--panel);color:var(--text);font-size:14px;font-family:inherit}
.modal textarea{min-height:100px;resize:vertical}
.modal .row{display:flex;gap:10px;flex-wrap:wrap}
.modal .row > div{flex:1;min-width:150px}
.modal .btns{margin-top:18px;display:flex;flex-wrap:wrap;justify-content:flex-end;gap:8px}
.modal .btns button{padding:9px 14px;border-radius:10px;border:1px solid var(--border);background:var(--btn);color:var(--text);cursor:pointer}
.modal .btns button.save{background:var(--accent);color:#fff;border:none;font-weight:650}
.modal .note{font-size:12px;color:var(--hint);margin-top:10px;line-height:1.55;background:var(--panel);border-radius:10px;padding:10px 12px;border:1px solid var(--border)}
.status-line{font-size:12px;color:var(--hint);margin-top:10px}
.footer{margin-top:28px;font-size:12px;color:var(--hint);text-align:center;line-height:1.5}
@media(max-width:600px){.search-row .primary{width:100%}.brand h1{font-size:22px}.top-actions button{margin-left:0;margin-right:6px}}
</style>
</head>
<body>
<div class="wrap">
  <div class="topbar">
    <div class="brand">
      <h1>Офисный поисковик</h1>
      <span class="tag">v5.0.0 · окно / web · Windows 7+</span>
    </div>
    <div class="top-actions">
      <button type="button" onclick="openHelp()">Справка</button>
      <button type="button" id="themeBtn" onclick="toggleTheme()">Тёмная тема</button>
      <button type="button" onclick="openSettings()">Настройки</button>
    </div>
  </div>
  <p class="subtitle">Ищет по Word, Excel, PDF (в т.ч. OCR до 350 стр.), TXT и другим документам на этом компьютере. Интернет не нужен.</p>

  <div class="search-card">
    <div class="search-wrap">
      <div class="search-row">
        <input type="text" id="query" placeholder="Введите слово, часть слова или оператор…" autocomplete="off" autofocus>
        <button type="button" class="primary" onclick="doSearch(true)">Найти</button>
      </div>
      <div id="suggest" class="suggest"></div>
    </div>
    <div class="chips" id="chips">
      <button type="button" class="chip" data-q="акт сверки"><b>акт сверки</b> — все слова, любой порядок</button>
      <button type="button" class="chip" data-q="догов"><b>догов</b> — начало слова</button>
      <button type="button" class="chip" data-q="вир"><b>вир</b> — внутри слова</button>
      <button type="button" class="chip" data-q="тип:pdf">только <b>PDF</b></button>
      <button type="button" class="chip" data-q="xlsx">только <b>Excel</b></button>
      <button type="button" class="chip" data-q="автор:">автор:</button>
      <button type="button" class="chip" data-q="изменен:вчера">изменён:вчера</button>
      <button type="button" class="chip" data-q="создан:2026">создан:2026</button>
      <button type="button" class="chip" data-q='"точная фраза"'>"точная фраза"</button>
    </div>
  </div>

  <div class="help-grid">
    <div class="help-card">
      <h3>Как искать</h3>
      <p><kbd>акт сверки</kbd> — все слова (порядок не важен).<br>
      <kbd>догов</kbd> — начало слова; <kbd>вир</kbd> — внутри слова.<br>
      <kbd>"акт сверки"</kbd> — точная фраза целиком.</p>
    </div>
    <div class="help-card">
      <h3>Фильтры</h3>
      <p><kbd>тип:pdf</kbd> или просто <kbd>xlsx</kbd><br>
      <kbd>автор:Иванов</kbd><br>
      <kbd>изменен:неделя</kbd> · <kbd>создан:2024-08</kbd></p>
    </div>
    <div class="help-card">
      <h3>Первый запуск</h3>
      <p>1. Откройте <b>Настройки</b><br>
      2. Укажите папки с документами<br>
      3. Нажмите <b>Полная переиндексация</b><br>
      Следите за консолью / <kbd>office_search.log</kbd></p>
    </div>
    <div class="help-card">
      <h3>Трей и автозапуск</h3>
      <p>Программа работает в трее (возле часов), без чёрного окна.<br>
      ЛКМ по иконке — открыть поиск.<br>
      Автозапуск: Настройки → «Включить автозапуск».</p>
    </div>
  </div>

  <div class="status-bar" id="statusBar">
    <span class="pill" id="idxPill">индекс…</span>
    <span id="idxInfo">загрузка статуса</span>
  </div>
  <div class="toolbar" id="toolbar" style="display:none">
    <div id="stats" class="stats" style="margin:0"></div>
    <div>
      <label for="sortSel">Сортировка:</label>
      <select id="sortSel">
        <option value="rank">по релевантности</option>
        <option value="mtime">сначала новые</option>
        <option value="mtime_asc">сначала старые</option>
        <option value="size">сначала большие</option>
        <option value="size_asc">сначала маленькие</option>
        <option value="name">по имени</option>
      </select>
    </div>
  </div>
  <div id="results">
    <div class="empty welcome">
      <div class="title">Готов к поиску</div>
      <ul>
        <li>Введите от 2 символов — поиск начнётся сам</li>
        <li>Нажмите подсказку-чип выше, чтобы подставить пример</li>
        <li>Если результатов нет — сначала проиндексируйте папки в Настройках</li>
        <li>«Копировать путь» и «В проводнике» — под результатами</li>
      </ul>
    </div>
  </div>

  <div class="footer">Работает в трее · Chrome/Firefox · автозагрузка в Настройках</div>
</div>

<div id="helpBg" class="modal-bg">
  <div class="modal">
    <h2>Справка по запросам</h2>
    <p class="lead">Операторы можно комбинировать в одной строке.</p>
    <div class="note">
      <b>Текст:</b> акт сверки = все слова (AND), порядок не важен<br>догов = начало слова · вир = середина (одно слово) · "фраза" = точное совпадение<br><br>
      <b>Тип:</b> тип:pdf · тип:docx · xlsx · word · excel<br><br>
      <b>Автор:</b> автор:Петров<br><br>
      <b>Даты:</b> изменен:сегодня | вчера | неделя | месяц | год | 2026 | 2026-08 | 2026-08-01<br>
      то же для создан:<br><br>
      <b>Пример:</b> акт тип:pdf изменен:2025 автор:Иванов
    </div>
    <div class="btns"><button type="button" class="save" onclick="closeHelp()">Понятно</button></div>
  </div>
</div>

<div id="settingsBg" class="modal-bg">
  <div class="modal">
    <h2>Настройки</h2>
    <p class="lead">Папки сканируются рекурсивно. Служебные каталоги Windows пропускаются.</p>
    <label>Папки для индексации (по одной на строку)</label>
    <textarea id="cfgFolders" placeholder="D:\Документы&#10;\\\\SERVER\\Общая"></textarea>
    <div class="row">
      <div>
        <label>Порт</label>
        <input id="cfgPort" type="number" min="1" max="65535">
      </div>
      <div>
        <label>Ночная индексация (ЧЧ:ММ)</label>
        <input id="cfgIndexTime" type="text" placeholder="03:00">
      </div>
    </div>
    <div class="row">
      <div>
        <label>Адрес (0.0.0.0 = сеть, 127.0.0.1 = только этот ПК)</label>
        <input id="cfgBind" type="text">
      </div>
      <div>
        <label>Токен /reindex (пусто = только localhost)</label>
        <input id="cfgToken" type="text">
      </div>
    </div>
    <div class="row">
      <div>
        <label>Макс. размер PDF, МБ</label>
        <input id="cfgPdfMb" type="number" min="10" max="500">
      </div>
      <div>
        <label>Макс. страниц PDF</label>
        <input id="cfgPdfPages" type="number" min="10" max="2000">
      </div>
    </div>
    <div class="status-line" id="cfgStatus"></div>
    <div class="note">«Обновить индекс» — только новые/изменённые файлы.<br>
    «Полная переиндексация» — пересобрать всё (нужно после обновления версии и смены лимитов PDF).<br>
    «Автозапуск» — при входе в Windows программа стартует в трее <b>без окна</b>.<br>
    После смены порта/адреса перезапустите программу (Выход в трее → снова запустить).</div>
    <div class="btns">
      <button type="button" onclick="doReindex(false)">Обновить индекс</button>
      <button type="button" onclick="doReindex(true)">Полная переиндексация</button>
      <button type="button" id="autoBtn" onclick="toggleAutostart()">Автозапуск</button>
      <button type="button" onclick="closeSettings()">Закрыть</button>
      <button type="button" class="save" onclick="saveSettings()">Сохранить</button>
    </div>
  </div>
</div>

<div id="toast" class="toast"></div>

<script>
(function(){
  var queryInput=document.getElementById('query');
  var resultsDiv=document.getElementById('results');
  var statsDiv=document.getElementById('stats');
  var toastEl=document.getElementById('toast');
  var suggestEl=document.getElementById('suggest');
  var themeBtn=document.getElementById('themeBtn');
  var sortSel=document.getElementById('sortSel');
  var toolbar=document.getElementById('toolbar');
  var autoEnabled=false;
  var toastTimer=null,searchTimer=null,suggestTimer=null,statusTimer=null;
  var suggestItems=[],suggestIndex=-1,lastQuery='',searchSeq=0,suggestOpen=false;

  function currentSort(){ return (sortSel && sortSel.value) ? sortSel.value : 'rank'; }
  if(sortSel){
    try{ var ss=localStorage.getItem('office_search_sort'); if(ss) sortSel.value=ss; }catch(e){}
    sortSel.onchange=function(){
      try{localStorage.setItem('office_search_sort', sortSel.value);}catch(e){}
      if(queryInput.value.trim().length>=2) doSearch(true, true);
    };
  }

  function applyTheme(theme){
    document.documentElement.setAttribute('data-theme',theme);
    try{localStorage.setItem('office_search_theme',theme);}catch(e){}
    themeBtn.textContent=theme==='dark'?'Светлая тема':'Тёмная тема';
  }
  window.toggleTheme=function(){
    var cur=document.documentElement.getAttribute('data-theme')||'light';
    applyTheme(cur==='dark'?'light':'dark');
  };
  try{var s=localStorage.getItem('office_search_theme'); if(s==='dark'||s==='light')applyTheme(s);}catch(e){}

  function showToast(msg){
    toastEl.textContent=msg; toastEl.className='toast show';
    clearTimeout(toastTimer);
    toastTimer=setTimeout(function(){toastEl.className='toast';},2200);
  }
  function escapeHtml(t){
    var d=document.createElement('div');
    d.appendChild(document.createTextNode(t==null?'':String(t)));
    return d.innerHTML;
  }
  function escapeAttr(t){
    return String(t==null?'':t)
      .replace(/&/g,'&amp;').replace(/"/g,'&quot;')
      .replace(/'/g,'&#39;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
  }
  function httpGet(url,ok,err){
    if(window.fetch){
      fetch(url).then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r.json();}).then(ok).catch(err);
      return;
    }
    var x=new XMLHttpRequest(); x.open('GET',url,true);
    x.onreadystatechange=function(){
      if(x.readyState!==4)return;
      if(x.status>=200&&x.status<300){try{ok(JSON.parse(x.responseText));}catch(e){err(e);}}
      else err(new Error('HTTP '+x.status));
    };
    x.onerror=function(){err(new Error('Нет связи'));}; x.send();
  }
  function httpJson(method,url,body,ok,err){
    if(window.fetch){
      fetch(url,{method:method,headers:{'Content-Type':'application/json'},body:JSON.stringify(body||{})})
        .then(function(r){return r.json().then(function(d){if(!r.ok)throw new Error(d.error||('HTTP '+r.status));return d;});})
        .then(ok).catch(err);
      return;
    }
    var x=new XMLHttpRequest(); x.open(method,url,true);
    x.setRequestHeader('Content-Type','application/json');
    x.onreadystatechange=function(){
      if(x.readyState!==4)return;
      try{
        var d=JSON.parse(x.responseText||'{}');
        if(x.status>=200&&x.status<300)ok(d); else err(new Error(d.error||('HTTP '+x.status)));
      }catch(e){err(e);}
    };
    x.onerror=function(){err(new Error('Нет связи'));};
    x.send(JSON.stringify(body||{}));
  }

  function fallbackCopy(path){
    var ta=document.createElement('textarea'); ta.value=path; document.body.appendChild(ta); ta.select();
    try{document.execCommand('copy');showToast('Путь скопирован');}catch(e){showToast('Не удалось скопировать');}
    document.body.removeChild(ta);
  }
  window.copyPath=function(path){
    if(navigator.clipboard&&navigator.clipboard.writeText){
      navigator.clipboard.writeText(path).then(function(){showToast('Путь скопирован');}).catch(function(){fallbackCopy(path);});
    } else fallbackCopy(path);
  };
  window.openInExplorer=function(path){
    httpGet('/open?path='+encodeURIComponent(path),function(d){
      showToast(d.ok?'Открыто в проводнике':(d.error||'Ошибка'));
    },function(){showToast('Ошибка открытия');});
  };

  function hideSuggest(){
    suggestEl.className='suggest';
    suggestItems=[];
    suggestIndex=-1;
    suggestOpen=false;
  }
  function highlightSuggest(){
    var nodes=suggestEl.querySelectorAll('.sug-item');
    for(var i=0;i<nodes.length;i++) nodes[i].className=(i===suggestIndex)?'sug-item active':'sug-item';
    if(suggestIndex>=0&&nodes[suggestIndex]&&nodes[suggestIndex].scrollIntoView){
      try{nodes[suggestIndex].scrollIntoView({block:'nearest'});}catch(e){nodes[suggestIndex].scrollIntoView(false);}
    }
  }
  function renderSuggest(items){
    suggestItems=items||[];
    suggestIndex=-1;
    if(!suggestItems.length){hideSuggest();return;}
    var html='<div class="hint-line">↑↓ выбрать · Enter подставить · Esc закрыть</div>';
    for(var i=0;i<suggestItems.length;i++){
      html+='<div data-i="'+i+'" class="sug-item">'+escapeHtml(suggestItems[i])+'</div>';
    }
    suggestEl.innerHTML=html;
    suggestEl.className='suggest open';
    suggestOpen=true;
    var nodes=suggestEl.querySelectorAll('.sug-item');
    for(var j=0;j<nodes.length;j++){
      (function(idx){
        nodes[idx].onmousedown=function(ev){ if(ev.preventDefault) ev.preventDefault(); };
        nodes[idx].onmouseenter=function(){ suggestIndex=idx; highlightSuggest(); };
        nodes[idx].onclick=function(){ applySuggest(idx); };
      })(j);
    }
  }
  function applySuggest(idx){
    if(idx<0||idx>=suggestItems.length)return;
    var parts=queryInput.value.split(/\s+/);
    parts[parts.length-1]=suggestItems[idx];
    queryInput.value=parts.join(' ').replace(/\s+$/,'')+' ';
    hideSuggest();
    queryInput.focus();
    doSearch(true, true);
  }
  function loadSuggest(){
    var q=queryInput.value.trim();
    if(q.length<2){hideSuggest();return;}
    httpGet('/suggest?q='+encodeURIComponent(q),function(d){
      renderSuggest(d.suggestions||[]);
    },function(){});
  }

  var chips=document.getElementById('chips');
  if(chips){
    chips.onclick=function(e){
      e=e||window.event; var t=e.target||e.srcElement;
      while(t&&t!==chips&&!(t.getAttribute&&t.getAttribute('data-q'))) t=t.parentNode;
      if(!t||!t.getAttribute) return;
      var q=t.getAttribute('data-q');
      if(!q) return;
      queryInput.value=q;
      queryInput.focus();
      if(q==='автор:'){ hideSuggest(); return; }
      doSearch(true, true);
    };
  }

  function doSearch(immediate, keepSuggest){
    var query=queryInput.value.trim();
    if(query.length<2){
      resultsDiv.innerHTML='<div class="empty">Введите минимум 2 символа</div>';
      if(statsDiv) statsDiv.textContent='';
      if(toolbar) toolbar.style.display='none';
      return;
    }
    if(!immediate&&query===lastQuery) return;
    lastQuery=query;
    // Не закрываем подсказки при автопоиске — только по Esc / выборе / клику снаружи
    if(!keepSuggest && immediate) hideSuggest();
    var seq=++searchSeq;
    resultsDiv.innerHTML='<div class="loading">Поиск…</div>';
    var url='/search?q='+encodeURIComponent(query)+'&sort='+encodeURIComponent(currentSort());
    httpGet(url,function(data){
      if(seq!==searchSeq)return;
      if(data.error){
        resultsDiv.innerHTML='<div class="error">'+escapeHtml(data.error)+'</div>';
        if(toolbar) toolbar.style.display='none';
        return;
      }
      if(!data.total){
        resultsDiv.innerHTML='<div class="empty">Ничего не найдено<br><span style="font-size:13px">Без кавычек — все слова (порядок не важен). В кавычках — точная фраза.</span></div>';
        if(statsDiv) statsDiv.textContent='';
        if(toolbar) toolbar.style.display='none';
        return;
      }
      var bits=[];
      if(data.filters){
        if(data.filters.ext)bits.push('тип '+data.filters.ext);
        if(data.filters.author)bits.push('автор');
        if(data.filters.mtime)bits.push('изменён');
        if(data.filters.ctime)bits.push('создан');
      }
      if(toolbar) toolbar.style.display='flex';
      if(statsDiv) statsDiv.textContent='Найдено: '+data.total+' · '+data.time+' сек'+(bits.length?' · '+bits.join(', '):'');
      var html='';
      for(var i=0;i<data.results.length;i++){
        var item=data.results[i];
        var pathAttr=escapeAttr(item.path);
        var extLabel=(item.ext||'').replace('.','')||'?';
        html+='<div class="result-item" data-path="'+pathAttr+'">';
        html+='<a class="filename js-copy" href="#">'+escapeHtml(item.filename)+'</a>';
        html+='<div class="meta"><span class="ext-badge">'+escapeHtml(extLabel)+'</span>';
        if(item.size)html+='<span>'+escapeHtml(item.size)+'</span>';
        if(item.author)html+='<span>Автор: '+escapeHtml(item.author)+'</span>';
        if(item.mtime)html+='<span>Изменён: '+escapeHtml(item.mtime)+'</span>';
        if(item.ctime)html+='<span>Создан: '+escapeHtml(item.ctime)+'</span>';
        html+='</div><div class="path">'+escapeHtml(item.path)+'</div>';
        html+='<div class="snippet">'+(item.snippet||'...')+'</div>';
        html+='<div class="actions">';
        html+='<button type="button" class="js-copy">Копировать путь</button>';
        html+='<button type="button" class="js-open">В проводнике</button>';
        html+='</div></div>';
      }
      resultsDiv.innerHTML=html;
    },function(error){
      if(seq!==searchSeq)return;
      resultsDiv.innerHTML='<div class="error">Нет связи с сервером<br><span style="font-size:13px">'+escapeHtml(error.message||error)+'</span></div>';
    });
  }
  window.doSearch=doSearch;

  queryInput.onkeydown=function(e){
    e=e||window.event; var key=e.key||e.keyCode;
    if(suggestOpen&&suggestItems.length){
      if(key==='ArrowDown'||key===40){
        if(suggestIndex<0) suggestIndex=0;
        else suggestIndex=(suggestIndex+1)%suggestItems.length;
        highlightSuggest();
        if(e.preventDefault) e.preventDefault();
        return;
      }
      if(key==='ArrowUp'||key===38){
        if(suggestIndex<0) suggestIndex=suggestItems.length-1;
        else suggestIndex=(suggestIndex-1+suggestItems.length)%suggestItems.length;
        highlightSuggest();
        if(e.preventDefault) e.preventDefault();
        return;
      }
      if((key==='Enter'||key===13)&&suggestIndex>=0){
        applySuggest(suggestIndex);
        if(e.preventDefault) e.preventDefault();
        return;
      }
      if(key==='Escape'||key===27){
        hideSuggest();
        if(e.preventDefault) e.preventDefault();
        return;
      }
    }
    if(key==='Enter'||key===13){
      if(e.preventDefault) e.preventDefault();
      hideSuggest();
      doSearch(true, true);
    }
  };

  queryInput.oninput=function(){
    clearTimeout(searchTimer); clearTimeout(suggestTimer);
    // Подсказки живут отдельно и не гасятся автопоиском
    suggestTimer=setTimeout(loadSuggest,180);
    searchTimer=setTimeout(function(){ doSearch(false, true); },450);
  };

  document.onmousedown=function(e){
    e=e||window.event; var t=e.target||e.srcElement;
    var inside=false;
    var n=t;
    while(n){
      if(n===suggestEl||n===queryInput){ inside=true; break; }
      n=n.parentNode;
    }
    if(!inside) hideSuggest();
  };

  resultsDiv.onclick=function(e){
    e=e||window.event;
    var t=e.target||e.srcElement;
    var action=null;
    var el=t;
    while(el&&el!==resultsDiv){
      var cn=el.className?String(el.className):'';
      if(cn.indexOf('js-copy')>=0){ action='copy'; break; }
      if(cn.indexOf('js-open')>=0){ action='open'; break; }
      el=el.parentNode;
    }
    if(!action) return;
    var row=el;
    while(row&&row!==resultsDiv){
      if(row.getAttribute&&row.getAttribute('data-path')) break;
      row=row.parentNode;
    }
    if(!row||!row.getAttribute) return;
    var path=row.getAttribute('data-path');
    if(!path) return;
    if(e.preventDefault) e.preventDefault();
    if(action==='copy') copyPath(path);
    else openInExplorer(path);
  };

  function refreshStatus(){
    httpGet('/status',function(d){
      var pill=document.getElementById('idxPill');
      var info=document.getElementById('idxInfo');
      var st=d.index||{};
      if(st.running){
        pill.textContent='индексация…';
        info.textContent='просмотрено '+(st.walked||0)+' · +'+(st.added||0)+' · БД '+(st.db_mb||d.db_size_mb||0)+' МБ';
      } else {
        pill.textContent='готово';
        info.textContent='в индексе: '+(d.files_count||0)+' файлов'+(d.db_size_mb!=null?' · БД '+d.db_size_mb+' МБ':'')+' · порт '+d.port;
      }
    },function(){});
  }
  refreshStatus();
  statusTimer=setInterval(refreshStatus,4000);

  window.openHelp=function(){document.getElementById('helpBg').className='modal-bg open';};
  window.closeHelp=function(){document.getElementById('helpBg').className='modal-bg';};

  window.openSettings=function(){
    httpGet('/api/config',function(d){
      document.getElementById('cfgFolders').value=(d.folders||[]).join('\n');
      document.getElementById('cfgPort').value=d.port||7777;
      document.getElementById('cfgBind').value=d.bind||'0.0.0.0';
      document.getElementById('cfgIndexTime').value=d.index_time||'03:00';
      document.getElementById('cfgToken').value=d.reindex_token||'';
      document.getElementById('cfgPdfMb').value=(d.max_pdf_mb!=null?d.max_pdf_mb:150);
      document.getElementById('cfgPdfPages').value=(d.max_pdf_pages!=null?d.max_pdf_pages:350);
      autoEnabled=!!d.autostart;
      document.getElementById('autoBtn').textContent=autoEnabled?'Отключить автозапуск':'Включить автозапуск (в трей)';
      var st=d.index||{};
      document.getElementById('cfgStatus').textContent=
        'Файлов в индексе: '+(d.files_count||0)+
        (st.running?' · идёт индексация…':'')+
        (d.db_size_mb!=null?' · БД '+d.db_size_mb+' МБ':'');
      document.getElementById('settingsBg').className='modal-bg open';
    },function(e){showToast(e.message||'Ошибка');});
  };
  window.closeSettings=function(){document.getElementById('settingsBg').className='modal-bg';};
  window.saveSettings=function(){
    var folders=document.getElementById('cfgFolders').value.split(/\r?\n/);
    var clean=[];
    for(var i=0;i<folders.length;i++){var f=folders[i].replace(/^\s+|\s+$/g,''); if(f)clean.push(f);}
    var body={
      folders:clean,
      port:parseInt(document.getElementById('cfgPort').value,10)||7777,
      bind:document.getElementById('cfgBind').value||'0.0.0.0',
      index_time:document.getElementById('cfgIndexTime').value||'03:00',
      reindex_token:document.getElementById('cfgToken').value||'',
      max_pdf_mb:parseInt(document.getElementById('cfgPdfMb').value,10)||150,
      max_pdf_pages:parseInt(document.getElementById('cfgPdfPages').value,10)||350
    };
    httpJson('POST','/api/config',body,function(d){
      showToast(d.message||'Сохранено');
      if(d.need_restart) showToast('Сохранено. Перезапустите программу');
      refreshStatus();
    },function(e){showToast(e.message||'Ошибка');});
  };
  window.doReindex=function(full){
    showToast(full?'Полная переиндексация…':'Обновление индекса…');
    httpGet('/reindex?full='+(full?'1':'0'),function(d){
      showToast(d.message||'Запущено');
      refreshStatus();
    },function(e){showToast(e.message||'Ошибка');});
  };
  window.toggleAutostart=function(){
    var url=autoEnabled?'/api/autostart/off':'/api/autostart/on';
    httpGet(url,function(d){
      showToast(d.message||'OK');
      openSettings();
    },function(e){showToast(e.message||'Ошибка');});
  };
})();
</script>
</body>
</html>
"""


@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)


@app.route('/favicon.ico')
def favicon():
    return '', 204


@app.route('/api/config', methods=['GET', 'POST'])
def api_config():
    global FOLDERS_TO_INDEX, PORT, BIND_HOST, INDEX_TIME, REINDEX_TOKEN, EXCLUDE_PATTERNS, CONFIG
    global MAX_PDF_MB_CFG, MAX_PDF_PAGES_CFG, MAX_PDF_BYTES, MAX_PDF_PAGES

    if request.method == 'GET':
        files_count = 0
        db_size = None
        schema = False
        if os.path.exists(DB_PATH):
            db_size = round(os.path.getsize(DB_PATH) / (1024 * 1024), 1)
            try:
                conn = sqlite3.connect(DB_PATH)
                files_count = conn.execute('SELECT COUNT(*) FROM files_fts').fetchone()[0]
                schema = schema_ok(conn.cursor())
                conn.close()
            except Exception:
                pass
        return jsonify({
            'folders': FOLDERS_TO_INDEX,
            'port': PORT,
            'bind': BIND_HOST,
            'index_time': INDEX_TIME,
            'reindex_token': REINDEX_TOKEN,
            'exclude': EXCLUDE_PATTERNS,
            'max_pdf_mb': MAX_PDF_MB_CFG,
            'max_pdf_pages': MAX_PDF_PAGES_CFG,
            'autostart': autostart_status(),
            'files_count': files_count,
            'db_size_mb': db_size,
            'schema_ok': schema,
            'version': VERSION,
            'index': dict(INDEX_STATE),
        })

    data = request.get_json(force=True, silent=True) or {}
    folders = data.get('folders')
    if not isinstance(folders, list):
        return jsonify({'error': 'folders должен быть списком'}), 400

    old_port, old_bind = PORT, BIND_HOST

    FOLDERS_TO_INDEX = [str(x).strip() for x in folders if str(x).strip()]
    if 'port' in data:
        PORT = int(data.get('port') or 7777)
    if 'bind' in data:
        BIND_HOST = str(data.get('bind') or '0.0.0.0').strip()
    if 'index_time' in data:
        INDEX_TIME = str(data.get('index_time') or '03:00').strip()
    if 'reindex_token' in data:
        REINDEX_TOKEN = str(data.get('reindex_token') or '')
    if isinstance(data.get('exclude'), list):
        EXCLUDE_PATTERNS = [str(x) for x in data['exclude']]
    if 'max_pdf_mb' in data:
        MAX_PDF_MB_CFG = int(data.get('max_pdf_mb') or 150)
        MAX_PDF_BYTES = MAX_PDF_MB_CFG * 1024 * 1024
    if 'max_pdf_pages' in data:
        MAX_PDF_PAGES_CFG = int(data.get('max_pdf_pages') or 350)
        MAX_PDF_PAGES = MAX_PDF_PAGES_CFG

    save_config()
    need_restart = (PORT != old_port) or (BIND_HOST != old_bind)
    return jsonify({
        'ok': True,
        'message': 'Сохранено',
        'need_restart': need_restart,
    })


@app.route('/api/autostart/on')
def api_autostart_on():
    ok, msg = install_autostart()
    return jsonify({'ok': ok, 'message': 'Автозапуск включён' if ok else msg})


@app.route('/api/autostart/off')
def api_autostart_off():
    ok, msg = uninstall_autostart()
    return jsonify({'ok': ok, 'message': 'Автозапуск отключён' if ok else msg})



def strip_snippet_html(snippet):
    """Убрать теги <b> из snippet для нативного UI."""
    if not snippet:
        return ''
    s = snippet.replace('<b>', '').replace('</b>', '')
    s = s.replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&')
    return s


def get_suggestions_list(raw_query, limit=12):
    parsed = parse_search_query(raw_query)
    text = parsed['text'] or raw_query
    if not text:
        return []
    word = text.split()[-1].lower()
    word = re.sub(r'["\(\)\+\-\:\^\*]', '', word)
    if len(word) < 2:
        return []
    with _suggest_lock:
        words = list(_suggest_words)
    out = []
    for w in words:
        if w.startswith(word) and w != word:
            out.append(w)
        if len(out) >= limit:
            break
    if len(out) < limit:
        for w in words:
            if word in w and w not in out and w != word:
                out.append(w)
            if len(out) >= limit:
                break
    return out


def run_search(raw_query, sort_key='rank'):
    """
    Поиск по текущей file_index.db (схема v4.3+).
    Возвращает dict: results, total, time, error, filters, sort.
    """
    start = time.time()
    raw_query = (raw_query or '').strip()
    sort_key = (sort_key or 'rank').strip()
    parsed = parse_search_query(raw_query)
    fts_match = build_fts_match(parsed['text'], parsed.get('author'))
    has_filter = bool(
        parsed['mtime_range'] or parsed['ctime_range'] or parsed['ext'] or parsed.get('author')
    )
    empty = {
        'results': [], 'total': 0, 'time': 0, 'sort': sort_key,
        'filters': {
            'ext': parsed['ext'],
            'author': parsed.get('author'),
            'mtime': bool(parsed['mtime_range']),
            'ctime': bool(parsed['ctime_range']),
        },
        'error': None,
    }
    if not fts_match and not has_filter:
        empty['time'] = round(time.time() - start, 3)
        return empty

    if not os.path.exists(DB_PATH):
        empty['error'] = 'База не найдена. Откройте Настройки и обновите индекс'
        return empty

    try:
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        if not schema_ok(cursor):
            conn.close()
            empty['error'] = 'Схема индекса устарела — нужна полная переиндексация'
            return empty

        order_by = sort_sql_clause(sort_key)

        def run_match(match_expr):
            where = ['files_fts MATCH ?']
            params = [match_expr]
            if parsed['ext']:
                where.append('ext = ?')
                params.append(parsed['ext'])
            if parsed['mtime_range']:
                where.append('CAST(mtime AS REAL) >= ? AND CAST(mtime AS REAL) < ?')
                params.extend(parsed['mtime_range'])
            if parsed['ctime_range']:
                where.append('CAST(ctime AS REAL) >= ? AND CAST(ctime AS REAL) < ?')
                params.extend(parsed['ctime_range'])
            order = order_by if order_by != 'rank' else 'rank'
            sql = (
                "SELECT path, filename, "
                "snippet(files_fts, 2, '<b>', '</b>', '...', 40) as snippet, "
                "mtime, ctime, ext, author, size "
                "FROM files_fts WHERE %s ORDER BY %s LIMIT 100"
            ) % (' AND '.join(where), order)
            cursor.execute(sql, params)
            return cursor.fetchall()

        if fts_match:
            try:
                rows = run_match(fts_match)
            except sqlite3.OperationalError:
                simple = build_fts_match(parsed['text'], parsed.get('author'), simple=True)
                if not simple:
                    raise
                log("FTS fallback simple: %s" % simple)
                rows = run_match(simple)
        else:
            sql = (
                "SELECT path, filename, '' as snippet, mtime, ctime, ext, author, size "
                "FROM files_fts WHERE 1=1"
            )
            params = []
            if parsed['ext']:
                sql += ' AND ext = ?'
                params.append(parsed['ext'])
            if parsed.get('author'):
                sql += ' AND lower(author) LIKE ?'
                params.append('%' + parsed['author'] + '%')
            if parsed['mtime_range']:
                sql += ' AND CAST(mtime AS REAL) >= ? AND CAST(mtime AS REAL) < ?'
                params.extend(parsed['mtime_range'])
            if parsed['ctime_range']:
                sql += ' AND CAST(ctime AS REAL) >= ? AND CAST(ctime AS REAL) < ?'
                params.extend(parsed['ctime_range'])
            order = order_by if order_by != 'rank' else 'CAST(mtime AS REAL) DESC'
            sql += ' ORDER BY %s LIMIT 100' % order
            cursor.execute(sql, params)
            rows = cursor.fetchall()

        results = []
        for row in rows:
            results.append({
                'path': row[0],
                'filename': row[1],
                'snippet': row[2] if row[2] else '',
                'mtime': format_ts(row[3]),
                'ctime': format_ts(row[4]),
                'ext': row[5] or '',
                'author': row[6] or '',
                'size': format_size(row[7]),
                'size_bytes': float(row[7] or 0),
            })
        conn.close()
        return {
            'results': results,
            'total': len(results),
            'time': round(time.time() - start, 3),
            'sort': sort_key,
            'filters': empty['filters'],
            'error': None,
        }
    except Exception as e:
        traceback.print_exc()
        empty['error'] = str(e)
        empty['time'] = round(time.time() - start, 3)
        return empty


def get_app_status():
    info = {
        'version': VERSION,
        'port': PORT,
        'bind': BIND_HOST,
        'db_exists': os.path.exists(DB_PATH),
        'folders': list(FOLDERS_TO_INDEX),
        'index_time': INDEX_TIME,
        'autostart': autostart_status(),
        'index': dict(INDEX_STATE),
        'files_count': 0,
        'db_size_mb': 0,
        'schema_ok': False,
        'max_pdf_mb': MAX_PDF_MB_CFG,
        'max_pdf_pages': MAX_PDF_PAGES_CFG,
    }
    if os.path.exists(DB_PATH):
        info['db_size_mb'] = round(os.path.getsize(DB_PATH) / (1024 * 1024), 1)
        try:
            conn = sqlite3.connect(DB_PATH)
            info['files_count'] = conn.execute('SELECT COUNT(*) FROM files_fts').fetchone()[0]
            info['schema_ok'] = schema_ok(conn.cursor())
            conn.close()
        except Exception:
            info['schema_ok'] = False
    return info


def reveal_in_explorer(path):
    path = (path or '').strip()
    if not path or not os.path.isfile(path):
        return False, 'Файл не найден'
    try:
        if sys.platform == 'win32':
            subprocess.Popen(['explorer', '/select,', os.path.normpath(path)])
        else:
            subprocess.Popen(['xdg-open', os.path.dirname(path)])
        return True, 'OK'
    except Exception as e:
        return False, str(e)


def open_file_path(path):
    path = (path or '').strip()
    if not path or not os.path.isfile(path):
        return False, 'Файл не найден'
    try:
        if sys.platform == 'win32':
            os.startfile(path)
        else:
            subprocess.Popen(['xdg-open', path])
        return True, 'OK'
    except Exception as e:
        return False, str(e)


def start_reindex_async(full=False):
    def job():
        update_index(full_rebuild=full)
    threading.Thread(target=job, daemon=True).start()
    return True


@app.route('/suggest')
def suggest():
    raw = request.args.get('q', '').strip()
    return jsonify({'suggestions': get_suggestions_list(raw)})


@app.route('/search')
def search():
    raw_query = request.args.get('q', '').strip()
    sort_key = request.args.get('sort', 'rank').strip()
    data = run_search(raw_query, sort_key)
    out = {
        'results': data['results'],
        'total': data['total'],
        'time': data['time'],
        'sort': data.get('sort', sort_key),
        'filters': data.get('filters') or {},
    }
    if data.get('error'):
        out['error'] = data['error']
    return jsonify(out)


@app.route('/open')
def open_in_explorer():
    path = request.args.get('path', '').strip()
    ok, msg = reveal_in_explorer(path)
    return jsonify({'ok': ok, 'error': None if ok else msg})


@app.route('/reindex')
def reindex_route():
    if not check_reindex_access():
        return jsonify({'ok': False, 'error': 'Доступ запрещён (нужен token или localhost)'}), 403
    full = request.args.get('full', '0') == '1'
    start_reindex_async(full=full)
    return jsonify({
        'ok': True,
        'message': 'Индексация запущена' + (' (полная)' if full else ''),
    })


@app.route('/status')
def status():
    info = {
        'status': 'running',
        'version': VERSION,
        'port': PORT,
        'bind': BIND_HOST,
        'db_exists': os.path.exists(DB_PATH),
        'folders': FOLDERS_TO_INDEX,
        'index_time': INDEX_TIME,
        'python': sys.version.split()[0],
        'sqlite': sqlite3.sqlite_version,
        'frozen': IS_FROZEN,
        'autostart': autostart_status(),
        'index': dict(INDEX_STATE),
    }
    if os.path.exists(DB_PATH):
        info['db_size_mb'] = round(os.path.getsize(DB_PATH) / (1024 * 1024), 1)
        try:
            conn = sqlite3.connect(DB_PATH)
            info['files_count'] = conn.execute('SELECT COUNT(*) FROM files_fts').fetchone()[0]
            info['schema_ok'] = schema_ok(conn.cursor())
            conn.close()
        except Exception:
            info['schema_ok'] = False
    return jsonify(info)


def setup_background_mode():
    """Режим автозапуска: без окна, логи в файл."""
    setup_quiet_mode()
    log("Запуск в фоне (--background)")


def wait_port_ready(timeout=12.0):
    """Ждём, пока Flask начнёт принимать соединения."""
    import socket
    deadline = time.time() + timeout
    host = '127.0.0.1'
    while time.time() < deadline:
        try:
            s = socket.create_connection((host, PORT), timeout=0.4)
            s.close()
            return True
        except Exception:
            time.sleep(0.2)
    return False


def parse_args(argv):
    p = argparse.ArgumentParser(add_help=True)
    p.add_argument('--background', action='store_true', help='Только трей (автозагрузка, без окна)')
    p.add_argument('--web', action='store_true', help='Старый режим: Flask + браузер')
    p.add_argument('--install-autostart', action='store_true')
    p.add_argument('--uninstall-autostart', action='store_true')
    p.add_argument('--reindex', action='store_true')
    p.add_argument('--reindex-full', action='store_true')
    p.add_argument('--no-tray', action='store_true', help='Без трея')
    p.add_argument('--port', type=int, default=None)
    return p.parse_args(argv)


def prepare_index_if_needed(quiet=False):
    """Подключить существующую БД или создать при отсутствии. Схема v4.3+ без пересборки."""
    need_index = False
    if not os.path.exists(DB_PATH):
        need_index = True
    else:
        conn = sqlite3.connect(DB_PATH)
        if not schema_ok(conn.cursor()):
            need_index = True
            log("Схема индекса не подходит — нужна полная переиндексация")
        else:
            refresh_suggest_cache(conn)
            n = conn.execute('SELECT COUNT(*) FROM files_fts').fetchone()[0]
            log("В индексе файлов: %s (существующая база)" % n)
            if not quiet:
                print("\nВ индексе файлов:", n)
        conn.close()

    if need_index:
        log("Первичная / миграционная индексация...")
        if not quiet:
            print("\nПервичная / миграционная индексация...")
        update_index(full_rebuild=True)


def main(argv=None):
    global PORT
    if argv is None:
        argv = sys.argv[1:]
    args = parse_args(argv)

    use_tray = False
    if IS_FROZEN and not args.no_tray and sys.platform == 'win32':
        use_tray = True
        setup_quiet_mode()
    if args.background:
        setup_background_mode()
        use_tray = (sys.platform == 'win32' and not args.no_tray)

    load_config()
    if args.port:
        PORT = args.port

    if args.install_autostart:
        ok, msg = install_autostart()
        print("OK" if ok else "FAIL", msg)
        return 0 if ok else 1
    if args.uninstall_autostart:
        ok, msg = uninstall_autostart()
        print("OK" if ok else "FAIL", msg)
        return 0 if ok else 1

    # Второй запуск — показать уже открытое окно
    primary, _mutex = acquire_single_instance()
    if not primary:
        log("Уже запущен — сигнал показать окно")
        request_show_window()
        # Для --web дополнительно открыть браузер
        if args.web:
            open_search_in_browser()
        return 0

    quiet = bool(IS_FROZEN or args.background or use_tray)
    log("=" * 50)
    log("ОФИСНЫЙ ПОИСКОВИК v%s | GUI | каталог %s" % (VERSION, BASE_DIR))
    if not quiet or args.web:
        print("")
        print("=" * 60)
        print("ОФИСНЫЙ ПОИСКОВИК v%s  |  Windows 7+  |  офлайн" % VERSION)
        print("=" * 60)
        print("  Каталог:", BASE_DIR)
        print("  Режим:", "web" if args.web else "окно (без браузера)")
        print("  Python:", sys.version.split()[0], "| SQLite:", sqlite3.sqlite_version)
        print("=" * 60)

    if args.reindex_full:
        update_index(full_rebuild=True)
        return 0
    if args.reindex:
        update_index(full_rebuild=False)
        return 0

    prepare_index_if_needed(quiet=quiet)

    if schedule:
        threading.Thread(target=background_scheduler, daemon=True).start()

    # ---- Режим Flask/браузер (по желанию) ----
    if args.web:
        def run_flask():
            app.run(host=BIND_HOST, port=PORT, debug=False, threaded=True, use_reloader=False)

        if use_tray:
            flask_thread = threading.Thread(target=run_flask, name='flask', daemon=True)
            flask_thread.start()
            wait_port_ready()
            tray = TrayController(
                on_open=open_search_in_browser,
                on_exit=lambda: os._exit(0),
            )
            tray.start()
            if not args.background:
                open_search_in_browser()
            try:
                while flask_thread.is_alive() and not tray._stop.is_set():
                    time.sleep(0.4)
            except KeyboardInterrupt:
                pass
            tray.stop()
            os._exit(0)

        print("\nОткройте в браузере: http://127.0.0.1:%s" % PORT)
        run_flask()
        return 0

    # ---- Основной режим: нативное окно ----
    # Чтобы GUI не импортировал модуль повторно (PyInstaller entry = __main__)
    sys.modules['office_search_server'] = sys.modules[__name__]
    try:
        import office_search_gui
    except Exception as e:
        log("GUI недоступен (%s), fallback --web" % e)
        print("Не удалось запустить окно:", e)
        print("Запуск в режиме браузера...")
        args.web = True
        def run_flask():
            app.run(host=BIND_HOST, port=PORT, debug=False, threaded=True, use_reloader=False)
        if use_tray:
            flask_thread = threading.Thread(target=run_flask, name='flask', daemon=True)
            flask_thread.start()
            wait_port_ready()
            tray = TrayController(on_open=open_search_in_browser, on_exit=lambda: os._exit(0))
            tray.start()
            if not args.background:
                open_search_in_browser()
            try:
                while flask_thread.is_alive() and not tray._stop.is_set():
                    time.sleep(0.4)
            except KeyboardInterrupt:
                pass
            tray.stop()
            os._exit(0)
        run_flask()
        return 0

    return office_search_gui.run_gui(
        start_hidden=bool(args.background),
        use_tray=use_tray,
    )


if __name__ == '__main__':
    sys.exit(main() or 0)
