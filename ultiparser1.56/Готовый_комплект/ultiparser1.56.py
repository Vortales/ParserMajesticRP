import io
import os
import functools
import copy
import base64
import re
import sys
import json
import time
import shutil
import webbrowser
import hashlib
import html as html_lib
import logging
import zipfile
import xml.etree.ElementTree as ET
import difflib
import platform
import subprocess
import threading
import queue
import uuid
import random
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
from pathlib import Path
from urllib.parse import urljoin, urlparse
from concurrent.futures import ThreadPoolExecutor
from importlib import import_module

PARSER_NAME = "ultiparser"
PARSER_VERSION = "1.56"

def _pip(pkg: str) -> bool:
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--upgrade", "-q", pkg])
        return True
    except Exception:
        return False

def _ensure(module: str, pkg: str, required=True) -> bool:
    module = module.strip()
    pkg = pkg.strip()

    try:
        import_module(module)
        return True
    except ImportError:
        print(f"  📦 Устанавливаю {pkg} ...")
        if _pip(pkg):
            try:
                import_module(module)
                return True
            except ImportError:
                pass
        if required:
            print(f"  ❌ Не удалось установить {pkg}")
            return False


print("=" * 60)
print(f"  🚀 ФОРУМ-МЕНЕДЖЕР v{PARSER_VERSION}")
print("=" * 60)
print("\n🔧 Проверка зависимостей...")

HAS_REQUESTS = _ensure("requests", "requests")
HAS_BS4 = _ensure("bs4", "beautifulsoup4")
HAS_DOCX = _ensure("docx", "python-docx")
HAS_LXML = _ensure("lxml", "lxml", required=False)
HAS_SELENIUM = _ensure("selenium", "selenium", required=False)
HAS_PIL = _ensure("PIL", "pillow", required=False)
HAS_EASYOCR = _ensure("easyocr", "easyocr", required=False)
HAS_CRYPTOGRAPHY = _ensure("cryptography", "cryptography", required=False)
# v1.53: встроенный движок PDF (встраивает TTF и делает верный текстовый слой)
# v1.54: склейка заголовков, аудит целостности текста, проверка текстового слоя PDF
HAS_REPORTLAB = _ensure("reportlab", "reportlab", required=False)
# v1.56: 7z-архив prompts (если модуль недоступен, архив собирается как ZIP)
HAS_PY7ZR = _ensure("py7zr", "py7zr", required=False)
if not (HAS_REQUESTS and HAS_BS4 and HAS_DOCX):
    print("\n❌ pip install requests beautifulsoup4 python-docx lxml selenium pillow easyocr")
    sys.exit(1)

import requests
from bs4 import BeautifulSoup, NavigableString, Tag
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_LINE_SPACING

BS_PARSER = "lxml" if HAS_LXML else "html.parser"
print(f"✅ Готово (парсер: {BS_PARSER})")

# v1.35: Проверка доступности аппаратного ускорения CUDA для OCR
def _check_cuda_status():
    try:
        import torch
        if torch.cuda.is_available():
            device_name = torch.cuda.get_device_name(0)
            print(f"  ⚡ CUDA: доступна ({device_name}) — EasyOCR будет работать на GPU")
            return True, device_name
        else:
            print("  ℹ CUDA: не найдена / недоступна — EasyOCR будет работать на процессоре (CPU)")
            return False, ""
    except Exception as e:
        print(f"  ℹ CUDA: не определена ({e}) — EasyOCR будет работать на процессоре (CPU)")
        return False, ""

_CUDA_AVAILABLE, _CUDA_DEVICE_NAME = _check_cuda_status()
print()


# v1.16: папка парсера = папка данных.
# Скрипт лежит в ultiparser1.16/ultiparser1.16.py, все рабочие файлы
# (structure.json, config.json, checks.json, Результаты, _cache, images, logs)
# создаются рядом со скриптом, внутри ultiparser1.16/.
SERVERS_ROOT = Path(__file__).resolve().parent
STRUCTURE_FILE = "structure.json"
CONFIG_FILE = "config.json"
COOKIES_FILE = "cookies.json"
OUTPUT_SUBDIR = "Результаты"
COMMON_OUTPUT_SUBDIR = "Общие правила"
SERVERS_OUTPUT_SUBDIR = "Серверы"
TOPICS_SUBDIR = "Темы"
STAGE3_MODE_WEB = "web"
STAGE3_MODE_JSON = "json"
STAGE3_MODE_LABELS = {
    STAGE3_MODE_WEB: "Парсер сайта",
    STAGE3_MODE_JSON: "Парсер уже имеющихся .json файлов",
}
CACHE_SUBDIR = "_cache"
CHECKS_FILE = "checks.json"
IMAGES_SUBDIR = "images"

OCR_IMAGE_MAX_BYTES = 20 * 1024 * 1024
OCR_MAX_IMAGES_PER_POST = 50
IMAGE_DOWNLOAD_DEADLINE = 8
IMAGE_LOCK_WAIT = 2
IMAGE_FALLBACK_TIMEOUT = 4
IMAGE_DEAD_TTL_DAYS = 5
OCR_MIN_BYTES = 1500
OCR_MIN_DIM = 40
OCR_MIN_AREA = 2500
HISTORY_FILE = "history.json"
HISTORY_MAX_EVENTS = 100
HISTORY_MAX_DIFF_LINES = 200
HISTORY_MAX_LINE_LEN = 500
MAX_DEPTH = 8

PAGE_DELAY_MIN = 3.5
PAGE_DELAY_MAX = 7.0
DDOS_WAIT = 120
MAX_WORKERS = 1
DEFAULT_FIRST_POST_ONLY = False
DEBUG_LINKS = True

# ── v1.45: режим страниц выборочного парсинга ──
# "single"     — только указанная страница
# "full"       — вся тема целиком (все страницы)   ← по умолчанию
# "from_page"  — с указанной страницы и до конца
# Раньше по умолчанию стоял "single", из-за чего тема с /page-2, /page-3...
# парсилась только со первой страницы (жалоба по теме 3367869).
SEL_PAGE_MODES = ("single", "full", "from_page")
SEL_DEFAULT_PAGE_MODE = "full"
SEL_PAGE_MODE_TITLES = {
    "single": "только указанная страница",
    "full": "вся тема целиком",
    "from_page": "с указанной страницы до конца",
}

# ── v1.16: гибридный транспорт (requests+cookies → браузер-фолбэк) ──
# Быстрый путь идёт ПЕРВЫМ: обычные HTTP-запросы с сохранёнными cookies,
# keep-alive сессиями и браузерными заголовками. Браузер поднимается только
# при блокировках — лениво, по требованию. Сайт чувствителен к темпу:
# глобальный рейт-лимитер держит паузу между ЛЮБЫМИ запросами независимо
# от числа потоков, при сериях блокировок включается режим «только браузер».
FAST_PATH_ENABLED_DEFAULT = True
FAST_DELAY_MIN = 1.2          # пауза перед быстрым запросом (+ джиттер лимитера)
FAST_DELAY_MAX = 2.8
FAST_TIMEOUT = 25             # таймаут одного быстрого запроса, сек
FAST_MAX_ATTEMPTS = 2         # попыток быстрым путём перед уходом в браузер
FAST_BLOCK_THRESHOLD = 3      # блокировок подряд → временный «только браузер»
FAST_BROWSER_ONLY_BASE = 300.0    # стартовое окно «только браузер», сек
FAST_BROWSER_ONLY_MAX = 1800.0    # потолок адаптивного окна, сек
FAST_MIN_INTERVAL = 1.2       # базовый минимальный интервал между запросами, сек
# ── v1.52: единые настройки скорости (окно «⏱ Скорость») ────────────────
SPEED_DEFAULTS = {
    "request_min": 1.2, "request_max": 2.8,   # пауза перед каждым запросом, сек
    "page_min": 1.2, "page_max": 2.8,         # пауза между страницами раздела
    "topic_min": 0.0, "topic_max": 0.0,       # пауза между разделами в Этапе 2
    "adaptive": True,                         # искать максимальный безопасный темп
    "adaptive_step": 0.05,                    # ускорение за серию успехов (доля)
    "adaptive_backoff": 0.15,                 # откат при блокировке (доля)
    "adaptive_ok_run": 10,                    # успехов подряд до ускорения
}
SPEED = dict(SPEED_DEFAULTS)


def normalize_speed(raw: dict) -> dict:
    """Приводит настройки скорости к безопасным диапазонам."""
    out = dict(SPEED_DEFAULTS)
    raw = raw if isinstance(raw, dict) else {}

    def num(key, lo, hi):
        try:
            v = float(raw.get(key, out[key]))
        except (TypeError, ValueError):
            v = out[key]
        v = max(lo, min(hi, v))
        return round(v, 2)

    out["request_min"] = num("request_min", 0.2, 60.0)
    out["request_max"] = num("request_max", 0.2, 180.0)
    if out["request_max"] < out["request_min"]:
        out["request_min"], out["request_max"] = out["request_max"], out["request_min"]
    out["page_min"] = num("page_min", 0.0, 180.0)
    out["page_max"] = num("page_max", 0.0, 180.0)
    if out["page_max"] < out["page_min"]:
        out["page_min"], out["page_max"] = out["page_max"], out["page_min"]
    out["topic_min"] = num("topic_min", 0.0, 180.0)
    out["topic_max"] = num("topic_max", 0.0, 180.0)
    if out["topic_max"] < out["topic_min"]:
        out["topic_min"], out["topic_max"] = out["topic_max"], out["topic_min"]
    out["adaptive"] = bool(raw.get("adaptive", out["adaptive"]))
    out["adaptive_step"] = num("adaptive_step", 0.01, 0.5)
    out["adaptive_backoff"] = num("adaptive_backoff", 0.01, 1.0)
    try:
        out["adaptive_ok_run"] = int(max(1, min(200, int(raw.get("adaptive_ok_run",
                                                                  out["adaptive_ok_run"])))))
    except (TypeError, ValueError):
        out["adaptive_ok_run"] = SPEED_DEFAULTS["adaptive_ok_run"]
    return out


def apply_speed_raw(raw: dict) -> dict:
    """Обновляет глобальные SPEED (их читают HTTP-клиент и сканер)."""
    SPEED.clear()
    SPEED.update(normalize_speed(raw))
    return dict(SPEED)
BREAK_STREAK_TRIGGER = 2      # v1.21: блок-сигналов подряд → общая пауза всех потоков
BREAK_LEVELS = (60.0, 120.0, 300.0, 600.0)  # v1.21: эскалация общих пауз, сек
BREAK_RESET_SUCCESSES = 15    # v1.21: чистых хитов подряд → сброс эскалации
BREAK_WAIT_CHUNK = 2.0        # v1.21: квант ожидания (проверка кнопки «Стоп»)
SAFE_WORKERS_FAST = 2         # v1.21: мягкий предел «Потоков» (4 потока палились)

# Маркеры «тема загрузилась нормально» (для проверки быстрых ответов)
THREAD_POST_MARKERS = (
    'article class="message', "message--post", "js-post", "bbwrapper", "message-body",
)
# Маркеры «страница ошибки/нет прав» — такой ответ принимаем как есть, без ретрая
THREAD_ERROR_MARKERS = (
    "недостаточно прав", "no permission", "you do not have permission",
    "у вас нет прав", "oops! we ran into", "oops, we ran into",
    "запрошенная страница не найдена", "страница не найдена",
    "thread not found", "тема не найдена", "an error occurred",
)

# ── v1.53: типографика итогового документа ───────────────────────────────
# 4 pt остаётся кеглем по умолчанию (компактный промт), но гарнитура меняется
# на sans с большим x-height: при том же кегле глифы визуально крупнее.
DOC_FONT = "Arial"          # x-height ≈ 0.52 em против 0.45 em у Times New Roman
DOC_SIZE = 4
DOC_LS = 1.06               # было 1.0 — строки не слипаются
DOC_MARGIN = 0.7            # см; 0.4 см попадает в непечатаемую зону принтера
DOC_TRACKING = 0.08         # pt межбуквенного интервала (не даёт буквам слипаться)

# Готовые профили PDF: кегль / колонки / поля / интерлиньяж.
PDF_PRESETS = {
    "compact": {
        "label": "Компактный — 4 pt, 1 колонка",
        "size": 4.0, "columns": 1, "margin": 0.7, "leading": 1.06,
    },
    "readable": {
        "label": "Читаемый — 5 pt, 1 колонка",
        "size": 5.0, "columns": 1, "margin": 0.8, "leading": 1.08,
    },
    "ocr": {
        "label": "Для OCR/сканирования — 6 pt, 2 колонки",
        "size": 6.0, "columns": 2, "margin": 0.8, "leading": 1.12,
    },
}
PDF_PRESET_DEFAULT = "compact"
PDF_SECOND_LARGE_SIZE = 8.0      # «крупный» PDF для чтения (не шифруется)
PDF_ENGINE_DEFAULT = "builtin"   # builtin | word | libreoffice | auto

# v1.55: гибкий кегль (в т.ч. дробный) и лимит страниц под ИИ.
PDF_SIZE_MIN = 2.0
PDF_SIZE_MAX = 12.0
PDF_AI_PAGE_HINT = 40            # типичный лимит ИИ на один файл

# v1.56: отдельные документы (уставы/регламенты) вместо одного серверного файла.
DOCUMENTS_MODE_SINGLE = "single"   # один общий документ на сервер (как раньше)
DOCUMENTS_MODE_SPLIT = "split"     # отдельный .docx/.pdf/.enc на каждый документ
DOCUMENTS_DIRNAME = "Документы"
DOCUMENT_PLAN_DEFAULT = {
    "items": [
        {"name": "Устав LSPD",
         "match": ["устав департамента полиции"]},
        {"name": "Устав LSCSD",
         "match": ["устав", "sheriff"]},
        {"name": "Регламент ОГП",
         "match": ["регламент подачи обращений"],
         "section": ["прокуратура"], "exclude": ["отменен"]},
        {"name": "Устав FIB",
         "match": ["устав", "federal investigation bureau"]},
        {"name": "Законодательная база", "prompt": True,
         "section": ["законодательная база"], "exclude": ["отменен"]},
    ],
    "rest_name": "",
}
PDF_LIMIT_MODES = {
    "shrink": "уменьшать кегль",
    "split": "разбивать на части",
    "none": "ничего не делать",
}

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
      "AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/131.0.0.0 Safari/537.36")  # используется ТОЛЬКО для requests-сессии (HttpClient)

def build_real_ua(chrome_version: str) -> str:
    """
    Строит UA под реально установленную версию Chrome,
    чтобы избежать рассинхрона fingerprint ↔ заявленный UA,
    который триггерит бесконечную проверку DDoS-Guard/Cloudflare.
    """
    if not chrome_version:
        return UA
    return (f"Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            f"AppleWebKit/537.36 (KHTML, like Gecko) "
            f"Chrome/{chrome_version} Safari/537.36")


FORUM_BASE_URL  = "https://forum.majestic-rp.ru/"
FORUM_LOGIN_URL = "https://forum.majestic-rp.ru/login/"
FORUM_HOST      = "forum.majestic-rp.ru"

BAD_URL_SUFFIXES = (
    "/mark-read", "/mark-unread", "/unread", "/latest", "/latest-activity",
    "/whats-new", "/post-thread", "/create-thread", "/preview", "/watch",
    "/watchers", "/participants", "/prefixes", "/apply-filter", "/reset-filter",
    "/edit", "/delete", "/report", "/react", "/rss", "/index.rss",
    "/subscribe", "/unsubscribe", "/hide", "/move",
)

BAD_URL_CONTAINS = (
    "?direction=", "?order=", "&order=", "?prefix_id=", "&prefix_id=",
    "?starter_id=", "&starter_id=", "?last_days=", "&last_days=",
    "?_xfResponseType=", "&_xfResponseType=", "/page-", "/goto/",
)


def is_bad_url(url: str):
    if not url:
        return True, "пустой URL"
    low = url.lower()
    for suf in BAD_URL_SUFFIXES:
        if low.endswith(suf) or low.endswith(suf + "/"):
            return True, f"суффикс '{suf}'"
        if suf + "/" in low or suf + "?" in low:
            return True, f"содержит '{suf}'"
    for c in BAD_URL_CONTAINS:
        if c in low:
            return True, f"содержит '{c}'"
    return False, ""


_logger = None
LOG_PATH = None


def get_logger() -> logging.Logger:
    global _logger, LOG_PATH

    if _logger:
        return _logger

    SERVERS_ROOT.mkdir(parents=True, exist_ok=True)

    ld = SERVERS_ROOT / "logs"
    ld.mkdir(exist_ok=True)

    # v1.36: Единый лог текущей сессии с фиксацией времени и постоянный latest_unified_run.log
    run_ts = time.strftime("%Y%m%d_%H%M%S")
    LOG_PATH = ld / f"run_{run_ts}.log"
    latest_log_path = ld / "latest_unified_run.log"

    _logger = logging.getLogger("fm")
    _logger.setLevel(logging.DEBUG)

    fmt = logging.Formatter("%(asctime)s | %(levelname)-7s | %(message)s", "%H:%M:%S")

    fh = logging.FileHandler(LOG_PATH, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)
    _logger.addHandler(fh)

    try:
        fh_latest = logging.FileHandler(latest_log_path, mode="w", encoding="utf-8")
        fh_latest.setLevel(logging.DEBUG)
        fh_latest.setFormatter(fmt)
        _logger.addHandler(fh_latest)
    except Exception:
        pass

    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(fmt)
    _logger.addHandler(ch)

    return _logger


def unified_telemetry_event(category: str, event: str, **kwargs):
    """v1.36: Запись структурированных событий телеметрии в единый jsonl-файл."""
    try:
        ld = SERVERS_ROOT / "logs"
        ld.mkdir(exist_ok=True)
        t_path = ld / "unified_telemetry.jsonl"
        record = {
            "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3],
            "epoch": time.time(),
            "category": category,
            "event": event,
            **kwargs
        }
        with open(t_path, "a", encoding="utf-8") as f:
            f.write(json.dumps(record, ensure_ascii=False) + "\n")
    except Exception:
        pass


BLOCK_MARKERS = (
    "please turn javascript", "checking your browser", "just a moment",
    "ddos-guard", "cf-browser-verification", "enable javascript and cookies",
    "page could not be loaded", "attention required", "verify you are human",
)

def html_ok(html: str) -> bool:
    if not html or len(html) < 500:
        return False
    low = html[:120000].lower()
    if "page could not be loaded" in low:
        return False
    return not any(m in low for m in BLOCK_MARKERS)


LOGGED_IN_MARKERS = (
    'data-visitor-menu', 'href="/logout', "href='/logout",
    'account-menu', 'p-navgroup--member', 'class="p-navgroup p-account',
    'p-navgroup--user', 'data-logged-in="true"', 'js-logIn"',
    'accountmenu', 'p-navgroup-link--user',
)


def _login_markers_found(html: str) -> list:
    """Какие маркеры входа есть в HTML (v1.19, для диагностики)."""
    if not html:
        return []
    low = html.lower()
    return [m for m in LOGGED_IN_MARKERS if m in low]


STRONG_LOGIN_MARKERS = (
    'data-visitor-menu', 'href="/logout', "href='/logout",
    'p-navgroup--member', 'class="p-navgroup p-account',
)


def _strong_login_markers_found(html: str) -> list:
    """Сильные маркеры входа — почти невозможны у гостя (v1.20)."""
    if not html:
        return []
    low = html.lower()
    return [m for m in STRONG_LOGIN_MARKERS if m in low]


def _page_has_expected_content(url: str, html: str) -> bool:
    """Есть ли на странице ожидаемый контент (v1.20, чистая функция)."""
    low = (html or "")[:200000].lower()
    u = (url or "").lower()
    if "/threads/" in u:
        return any(m in low for m in THREAD_POST_MARKERS)
    if "/forums/" in u or "/categories/" in u:
        return ("structitem" in low) or any(m in low for m in THREAD_POST_MARKERS)
    return True


def analyze_login_refusal(html: str, url: str = "") -> dict:
    """Разбор страницы с формой входа для диагностики (v1.20, чистая функция)."""
    low = (html or "")[:200000].lower()
    has_action = ('action="/login/login"' in low or 'action="login/login"' in low)
    has_inputs = ('name="login"' in low and 'name="password"' in low)
    markers = _login_markers_found(html)
    strong = [m for m in markers if m in STRONG_LOGIN_MARKERS]
    title = ""
    try:
        m = re.search(r"<title[^>]*>(.*?)</title>", (html or "")[:200000], re.I | re.S)
        if m:
            title = re.sub(r"\s+", " ", m.group(1)).strip()[:120]
    except Exception:
        title = ""
    content_ok = _page_has_expected_content(url, html)
    if not markers:
        mstate = "нет"
    elif not strong:
        mstate = "только слабые"
    elif not content_ok:
        mstate = "есть, но нет контента"
    else:
        mstate = "есть"
    if has_action:
        form_bit = "форма входа: action"
    elif has_inputs:
        form_bit = "форма входа: inputs"
    else:
        form_bit = "форма входа: ?"
    hint = f"{form_bit}; маркеры входа: {mstate}"
    if title:
        hint += f"; title: «{title}»"
    return {"form_action": has_action, "form_inputs": has_inputs, "markers": markers,
            "strong": strong, "title": title, "content_ok": content_ok,
            "mstate": mstate, "hint": hint}


def is_logged_in_html(html: str) -> bool:
    if not html:
        return False
    low = html.lower()
    # Расширенный список — разные темы XenForo называют блоки по-разному
    if _login_markers_found(html):
        if 'name="login"' in low and 'name="password"' in low and 'action="/login/login"' in low:
            return False
        return True
    return False


def has_xf_session_cookie(cookies: list) -> bool:
    """
    Основной куки авторизации XenForo 2 — 'xf_user'.
    Он появляется ТОЛЬКО после реального входа и не зависит
    от того, как названа тема/разметка форума.
    Это более надёжный признак входа, чем парсинг HTML.
    """
    for c in cookies or []:
        name = (c.get("name") or "").lower()
        val = c.get("value") or ""
        if name == "xf_user" and val and val not in ("", "0", "deleted"):
            return True
    return False


def find_chrome():
    cands = []
    if sys.platform == "win32":
        pf = os.environ.get("PROGRAMFILES", r"C:\Program Files")
        pf86 = os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")
        loc = os.environ.get("LOCALAPPDATA", "")
        cands = [
            rf"{pf}\Google\Chrome\Application\chrome.exe",
            rf"{pf86}\Google\Chrome\Application\chrome.exe",
            rf"{loc}\Google\Chrome\Application\chrome.exe",
            rf"{pf}\BraveSoftware\Brave-Browser\Application\brave.exe",
            rf"{pf86}\Microsoft\Edge\Application\msedge.exe",
        ]
    elif sys.platform == "darwin":
        cands = [
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Chromium.app/Contents/MacOS/Chromium",
        ]
    else:
        for n in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser"):
            p = shutil.which(n)
            if p:
                cands.append(p)
        cands += ["/usr/bin/google-chrome", "/usr/bin/chromium", "/snap/bin/chromium"]
    for c in cands:
        if c and Path(c).exists():
            return c
    return None

def kill_stray_automation_processes():
    """
    Убивает зависшие процессы chromedriver и chrome, запущенные
    с нашим автоматизированным профилем. НЕ трогает обычный Chrome
    пользователя (фильтруем по --user-data-dir=...fm_chrome_profile).
    """
    try:
        if sys.platform == "win32":
            # chromedriver.exe безопасно гасить всегда — это не браузер пользователя
            subprocess.run(
                ["taskkill", "/F", "/IM", "chromedriver.exe"],
                capture_output=True, timeout=10,
            )
            # chrome.exe гасим точечно — только процессы с нашим профилем
            try:
                out = subprocess.check_output(
                    ["wmic", "process", "where",
                     "name='chrome.exe'", "get", "ProcessId,CommandLine"],
                    timeout=10, stderr=subprocess.DEVNULL,
                ).decode(errors="ignore")
                marker = str(PERSISTENT_PROFILE).lower()
                for line in out.splitlines():
                    if marker in line.lower():
                        m = re.search(r"(\d+)\s*$", line.strip())
                        if m:
                            subprocess.run(
                                ["taskkill", "/F", "/PID", m.group(1)],
                                capture_output=True, timeout=5,
                            )
            except Exception:
                pass
        else:
            subprocess.run(["pkill", "-f", "chromedriver"], capture_output=True, timeout=10)
            subprocess.run(["pkill", "-f", str(PERSISTENT_PROFILE)], capture_output=True, timeout=10)
    except Exception:
        pass

def chrome_ver(binary: str):
    if sys.platform == "win32":
        try:
            import winreg
            for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
                try:
                    k = winreg.OpenKey(hive, r"SOFTWARE\Google\Chrome\BLBeacon")
                    v, _ = winreg.QueryValueEx(k, "version")
                    return v
                except OSError:
                    continue
        except Exception:
            pass
        try:
            d = Path(binary).parent
            vs = [x.name for x in d.iterdir() if x.is_dir() and re.fullmatch(r"\d+\.\d+\.\d+\.\d+", x.name)]
            if vs:
                return sorted(vs, key=lambda s: [int(x) for x in s.split(".")])[-1]
        except Exception:
            pass
        return None
    try:
        out = subprocess.check_output([binary, "--version"], timeout=10).decode()
        m = re.search(r"(\d+\.\d+\.\d+\.\d+)", out)
        return m.group(1) if m else None
    except Exception:
        return None


def drv_platform() -> str:
    if sys.platform == "win32":
        return "win64" if platform.machine().endswith("64") else "win32"
    if sys.platform == "darwin":
        return "mac-arm64" if platform.machine() == "arm64" else "mac-x64"
    return "linux64"


DRV_CACHE = Path.home() / ".fm_drivers"


def get_chromedriver(version):
    DRV_CACHE.mkdir(exist_ok=True)
    plat = drv_platform()
    exe = "chromedriver.exe" if sys.platform == "win32" else "chromedriver"
    major = version.split(".")[0] if version else None
    if major:
        cached = DRV_CACHE / f"{major}_{plat}" / exe
        if cached.exists():
            return str(cached)
    urls = []
    if version:
        urls.append(f"https://storage.googleapis.com/chrome-for-testing-public/{version}/{plat}/chromedriver-{plat}.zip")
    if major:
        for ep in (
            f"https://googlechromelabs.github.io/chrome-for-testing/LATEST_RELEASE_{major}",
            f"https://chromedriver.storage.googleapis.com/LATEST_RELEASE_{major}",
        ):
            try:
                r = requests.get(ep, timeout=12)
                if r.ok and re.fullmatch(r"[\d.]+", r.text.strip()):
                    v = r.text.strip()
                    urls.append(f"https://storage.googleapis.com/chrome-for-testing-public/{v}/{plat}/chromedriver-{plat}.zip")
            except Exception:
                pass
    try:
        r = requests.get("https://googlechromelabs.github.io/chrome-for-testing/last-known-good-versions.json", timeout=12)
        if r.ok:
            v = r.json()["channels"]["Stable"]["version"]
            urls.append(f"https://storage.googleapis.com/chrome-for-testing-public/{v}/{plat}/chromedriver-{plat}.zip")
    except Exception:
        pass
    seen, uniq = set(), []
    for u in urls:
        if u not in seen:
            seen.add(u)
            uniq.append(u)
    for u in uniq:
        try:
            r = requests.get(u, timeout=90)
            if not r.ok:
                continue
            target = DRV_CACHE / f"{major or 'latest'}_{plat}"
            target.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(io.BytesIO(r.content)) as z:
                for m in z.namelist():
                    if m.endswith(exe):
                        with z.open(m) as src, open(target / exe, "wb") as dst:
                            shutil.copyfileobj(src, dst)
                        break
            p = target / exe
            if p.exists():
                if sys.platform != "win32":
                    os.chmod(p, 0o755)
                return str(p)
        except Exception:
            pass
    return None

PERSISTENT_PROFILE = Path.home() / ".fm_chrome_profile"

def make_options(cls, chrome_bin, chrome_version=None, use_profile=True):
    o = cls()

    if use_profile:
        PERSISTENT_PROFILE.mkdir(parents=True, exist_ok=True)
        o.add_argument(f"--user-data-dir={PERSISTENT_PROFILE}")
    else:
        import tempfile
        tmp_dir = tempfile.mkdtemp(prefix="fm_chrome_tmp_")
        o.add_argument(f"--user-data-dir={tmp_dir}")

    args = [
        "--no-sandbox",
        "--disable-dev-shm-usage",
        "--window-size=1400,900",
        "--lang=ru-RU,ru",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-extensions",
        "--disable-blink-features=AutomationControlled",
        "--disable-popup-blocking",
        "--remote-allow-origins=*",
        "--disable-infobars",
        "--disable-features=IsolateOrigins,site-per-process,TranslateUI,AutomationControllerForContentScripts,MediaRouter,OptimizationHints,InterestFeedContentSuggestions",
        "--disable-site-isolation-trials",
        "--disable-hang-monitor",
        "--disable-background-networking",
        "--disable-sync",
        "--metrics-recording-only",
        "--enable-features=NetworkService,NetworkServiceInProcess",
        "--disable-backgrounding-occluded-windows",
        "--disable-renderer-backgrounding",
        "--mute-audio",
        "--hide-scrollbars",
        "--disable-component-update",
        "--disable-domain-reliability",
        "--disable-client-side-phishing-detection",
    ]

    if chrome_version:
        args.append(f"--user-agent={build_real_ua(chrome_version)}")

    for a in args:
        o.add_argument(a)

    try:
        o.add_experimental_option("excludeSwitches", ["enable-automation"])
        o.add_experimental_option("useAutomationExtension", False)
        o.add_experimental_option("prefs", {
            "credentials_enable_service": False,
            "profile.password_manager_enabled": False,
            "download.prompt_for_download": True,
            "safebrowsing.enabled": True,
        })
    except Exception:
        pass

    if chrome_bin:
        o.binary_location = chrome_bin

    return o

def build_real_ua(chrome_version: str) -> str:
    if not chrome_version:
        return UA
    return (f"Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            f"AppleWebKit/537.36 (KHTML, like Gecko) "
            f"Chrome/{chrome_version} Safari/537.36")

class ProcessEmitter:
    def __init__(self):
        self.q = queue.Queue()
        self._process_id = None

    def _id(self):
        return uuid.uuid4().hex[:12]

    def process_started(self, label, total=0):
        pid = self._id()
        self._process_id = pid
        self.q.put({"type": "process_started", "id": pid, "label": label, "total": total})
        return pid

    def step_added(self, parent_id, label, icon=""):
        sid = self._id()
        self.q.put({"type": "step_added", "id": sid, "parent": parent_id, "label": label, "icon": icon})
        return sid

    def step_state(self, step_id, state, detail=""):
        self.q.put({"type": "step_state", "id": step_id, "state": state, "detail": detail})

    def step_metric(self, step_id, key, value):
        self.q.put({"type": "step_metric", "id": step_id, "key": key, "value": value})

    def step_progress(self, step_id, current, total):
        if total > 0:
            # v1.17: кламп — проценты и полоса никогда не вылезают за 100%.
            ratio = min(1.0, max(0.0, current / total))
            pct = int(ratio * 100)
            bar_len = 10
            filled = int(bar_len * ratio)
            bar = "▓" * filled + "░" * (bar_len - filled)
            self.q.put({"type": "step_metric", "id": step_id, "key": "progress", "value": f"[{bar}] {pct}%"})
        else:
            self.q.put({"type": "step_metric", "id": step_id, "key": "progress", "value": f"{current}/{total}"})

    def process_finished(self, state="done", elapsed=0):
        self.q.put({"type": "process_finished", "id": self._process_id, "state": state, "elapsed": elapsed})

class Browser:
    def __init__(self):
        self.driver = None

    def start(self, log_cb=None, emitter=None, parent_id=None) -> bool:
        if not HAS_SELENIUM:
            if log_cb:
                log_cb("❌ selenium не установлен")
            return False
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
        cb = log_cb or print
        em = emitter
        pid = parent_id

        s_find = None
        if em and pid:
            s_find = em.step_added(pid, "Поиск Chrome", "🔍")
            em.step_state(s_find, "running")
        bin_ = find_chrome()
        if not bin_:
            cb("❌ Google Chrome не найден")
            if em and s_find:
                em.step_state(s_find, "error", "Chrome не найден")
            return False
        if em and s_find:
            em.step_state(s_find, "done", bin_[-40:])

        s_ver = None
        if em and pid:
            s_ver = em.step_added(pid, "Определение версии", "🔢")
            em.step_state(s_ver, "running")
        ver = chrome_ver(bin_)
        cb(f"🌐 Chrome: {bin_}  ({ver or '?'})")
        if em and s_ver:
            em.step_state(s_ver, "done", ver or "?")

        s_kill = None
        if em and pid:
            s_kill = em.step_added(pid, "Убийство зависших процессов", "🧹")
            em.step_state(s_kill, "running")
        kill_stray_automation_processes()
        time.sleep(0.5)
        if em and s_kill:
            em.step_state(s_kill, "done")

        s_drv = None
        if em and pid:
            s_drv = em.step_added(pid, "Получение chromedriver", "⬇")
            em.step_state(s_drv, "running")
        STEALTH_JS = """
        Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
        Object.defineProperty(navigator, 'languages', {get: () => ['ru-RU', 'ru', 'en-US', 'en']});
        Object.defineProperty(navigator, 'plugins', {get: () => [1, 2, 3, 4, 5]});
        Object.defineProperty(navigator, 'hardwareConcurrency', {get: () => 8});
        Object.defineProperty(navigator, 'deviceMemory', {get: () => 8});
        Object.defineProperty(navigator, 'maxTouchPoints', {get: () => 0});
        Object.defineProperty(navigator, 'platform', {get: () => 'Win32'});
        Object.defineProperty(navigator, 'vendor', {get: () => 'Google Inc.'});
        Object.defineProperty(navigator, 'doNotTrack', {get: () => null});
        window.chrome = {runtime: {}, loadTimes: function(){}, csi: function(){}, app: {}};
        const originalQuery = window.navigator.permissions.query;
        window.navigator.permissions.query = (parameters) => (
            parameters.name === 'notifications' ?
                Promise.resolve({state: Notification.permission}) :
                originalQuery(parameters)
        );
        const getParameter = WebGLRenderingContext.prototype.getParameter;
        WebGLRenderingContext.prototype.getParameter = function(parameter) {
            if (parameter === 37445) return 'Intel Inc.';
            if (parameter === 37446) return 'Intel Iris OpenGL Engine';
            return getParameter.call(this, parameter);
        };
        """

        def try_svc(label, make, use_profile=True, headless=False, crash_log_path=None):
            s_try = None
            if em and pid:
                s_try = em.step_added(pid, f"Попытка: {label}", "🔌")
                em.step_state(s_try, "running")
            try:
                svc = make()
                if svc is None:
                    if em and s_try:
                        em.step_state(s_try, "skipped")
                    return False
                cb(f"  🔌 {label}")
                opts = make_options(Options, bin_, chrome_version=ver, use_profile=use_profile)
                if headless:
                    opts.add_argument("--headless=new")
                if crash_log_path:
                    opts.add_argument("--enable-logging")
                    opts.add_argument("--v=1")
                    opts.add_argument(f"--log-file={crash_log_path}")
                self.driver = webdriver.Chrome(service=svc, options=opts)
                self.driver.set_page_load_timeout(60)
                try:
                    self.driver.execute_cdp_cmd(
                        "Page.addScriptToEvaluateOnNewDocument",
                        {"source": STEALTH_JS},
                    )
                except Exception:
                    pass
                cb(f"  ✅ Браузер запущен ({label})")
                if em and s_try:
                    em.step_state(s_try, "done")
                return True
            except Exception as e:
                err = str(e).strip()
                cb(f"  ✖ {label}:")
                for line in err.splitlines()[:8]:
                    cb(f"      {line}")
                get_logger().error(f"{label} full error:\n{err}")
                if crash_log_path and Path(crash_log_path).exists():
                    try:
                        tail = Path(crash_log_path).read_text(errors="ignore").splitlines()[-25:]
                        cb("  📋 Хвост chrome_debug.log:")
                        for line in tail:
                            cb(f"      {line}")
                    except Exception:
                        pass
                if em and s_try:
                    em.step_state(s_try, "error", err[:80])
                return False

        crash_log = str(SERVERS_ROOT / "_logs" / "chrome_debug.log")
        Path(crash_log).parent.mkdir(parents=True, exist_ok=True)
        p = get_chromedriver(ver)
        if em and s_drv:
            if p:
                em.step_state(s_drv, "done", "из кэша")
            else:
                em.step_state(s_drv, "warn", "не найден")
        if p and try_svc("Авто-драйвер (профиль)",
                         lambda: Service(executable_path=p),
                         use_profile=True, crash_log_path=crash_log):
            return True
        if try_svc("Selenium Manager (профиль)",
                   lambda: Service(),
                   use_profile=True, crash_log_path=crash_log):
            return True
        cb("  ℹ Пробую с временным чистым профилем...")
        if try_svc("Selenium Manager (временный профиль)",
                   lambda: Service(),
                   use_profile=False, crash_log_path=crash_log):
            cb("  ⚠ Постоянный профиль несовместим — сессия НЕ будет сохраняться "
               "между запусками, пока не пересоздан персистентный профиль.")
            return True
        cb("  ℹ Пробую headless-режим для диагностики...")
        if try_svc("Selenium Manager (headless, диагностика)",
                   lambda: Service(),
                   use_profile=False, headless=True, crash_log_path=crash_log):
            cb("  ⚠ Headless запустился, а обычный режим — нет. "
               "Похоже, проблема в GPU/видеодрайвере или антивирусе, "
               "блокирующем отрисовку окна Chrome.")
            return True
        wp = shutil.which("chromedriver")
        if wp and try_svc("PATH chromedriver", lambda: Service(executable_path=wp),
                          use_profile=False, crash_log_path=crash_log):
            return True
        cb("❌ Не удалось запустить Chrome ни одним из способов.")
        cb(f"   Полный лог диагностики Chrome: {crash_log}")
        cb("   Проверьте антивирус/EDR — часто именно он блокирует автоматизацию.")
        return False

    def get(self, url: str, emitter=None, parent_id=None):
        if not self.driver:
            return None
        em = emitter
        s_get = None
        if em and parent_id:
            s_get = em.step_added(parent_id, f"GET → {url[:60]}", "📡")
            em.step_state(s_get, "running")
        try:
            self.driver.get(url)
        except Exception as e:
            get_logger().warning(f"browser.get: {e}")
            if em and s_get:
                em.step_state(s_get, "error", str(e)[:60])
            return None
        try:
            time.sleep(random.uniform(0.5, 1.5))
            self.driver.execute_script(
                "window.scrollBy({top: Math.floor(Math.random() * 300) + 100, behavior: 'smooth'});"
            )
            time.sleep(random.uniform(0.3, 1.0))
        except Exception:
            pass
        result = self._wait(url_for_retry=url, emitter=em, parent_id=s_get)
        if em and s_get:
            if result:
                size_kb = len(result) // 1024
                em.step_state(s_get, "done", f"{size_kb} КБ")
            else:
                em.step_state(s_get, "error", "не загружено")
        return result

    def _wait(self, url_for_retry: str = None, emitter=None, parent_id=None):
        if not self.driver:
            return None

        em = emitter
        s_ddos = None
        if em and parent_id:
            s_ddos = em.step_added(parent_id, "Ожидание DDoS-проверки", "⏳")
            em.step_state(s_ddos, "running")

        limit = max(DDOS_WAIT, 180)
        t0 = time.monotonic()
        html = ""

        while time.monotonic() - t0 < limit:
            try:
                html = self.driver.page_source
            except Exception:
                html = ""

            if html_ok(html):
                time.sleep(random.uniform(0.8, 2.0))
                try:
                    result = self.driver.page_source
                except Exception:
                    result = html

                if result and html_ok(result):
                    if em and s_ddos:
                        em.step_state(s_ddos, "done", f"{time.monotonic() - t0:.1f}с")
                    return result

            low = (html or "").lower()
            if "page could not be loaded" in low or any(m in low for m in BLOCK_MARKERS):
                time.sleep(random.uniform(3.0, 7.0))
            else:
                time.sleep(random.uniform(1.0, 2.5))

        if url_for_retry:
            if em and s_ddos:
                em.step_state(s_ddos, "warn", "не прошла, пробую reload")

            s_reload = None
            if em and parent_id:
                s_reload = em.step_added(parent_id, "Мягкий reload + повтор", "🔄")
                em.step_state(s_reload, "running")

            try:
                try:
                    self.driver.execute_script("window.location.reload();")
                except Exception:
                    self.driver.get(url_for_retry)

                time.sleep(3)

                t1 = time.monotonic()
                while time.monotonic() - t1 < limit:
                    html = self.driver.page_source
                    if html_ok(html):
                        if em and s_reload:
                            em.step_state(s_reload, "done", f"{time.monotonic() - t1:.1f}с")
                        if em and s_ddos:
                            em.step_state(s_ddos, "done", f"{time.monotonic() - t0:.1f}с")
                        return html
                    time.sleep(random.uniform(2.0, 5.0))

            except Exception as e:
                get_logger().warning(f"retry reload failed: {e}")
                if em and s_reload:
                    em.step_state(s_reload, "error", str(e)[:60])

            if em and s_reload:
                em.step_state(s_reload, "error", "не прошла")

        if em and s_ddos:
            em.step_state(s_ddos, "error", f"не прошла за {limit}с")

        return html or None

    def export_cookies(self):
        if not self.driver:
            return []
        try:
            return self.driver.get_cookies()
        except Exception as e:
            get_logger().warning(f"export_cookies: {e}")
            return []

    def check_logged_in(self, base_url: str, log_cb=None) -> bool:
        cb = log_cb or (lambda s: None)
        if not self.driver:
            return False
        try:
            cookies = self.export_cookies()
            names = sorted(set(c.get("name", "") for c in cookies))
            get_logger().debug(f"Экспортировано cookies: {len(cookies)} — {names}")

            # 1) Самый надёжный признак — cookie xf_user не зависит от темы форума
            if has_xf_session_cookie(cookies):
                cb("  🍪 Найден cookie xf_user — вход подтверждён по cookie")
                return True

            # 2) Фолбэк — парсим HTML, даём странице больше времени прогрузиться
            self.driver.get(base_url)
            time.sleep(3)
            html = self.driver.page_source
            ok = is_logged_in_html(html)
            if not ok:
                cb("  ⚠ Не найден ни cookie xf_user, ни маркеры входа в HTML")
            return ok
        except Exception as e:
            get_logger().warning(f"check_logged_in: {e}")
            return False

    def close(self):
        try:
            if self.driver:
                self.driver.quit()
        except Exception:
            pass
        finally:
            self.driver = None

BROWSER_FALLBACK_THRESHOLD = 3   # после стольких блокировок подряд — сразу браузер, без повторных попыток requests

class _RateLimiter:
    """Глобальный ограничитель темпа запросов.

    Пауза берётся из окна «⏱ Скорость». Адаптивный режим плавно уменьшает
    её, пока форум отвечает без блокировок, и слегка откатывает при
    блокировке — так находится максимальный безопасный темп. Ручной режим
    держит ровно заданный минимум.
    """

    def __init__(self):
        self._min = float(SPEED["request_min"])
        self._max = max(self._min, float(SPEED["request_max"]))
        self._adaptive = bool(SPEED["adaptive"])
        self._step = float(SPEED["adaptive_step"])
        self._backoff = float(SPEED["adaptive_backoff"])
        self._ok_run_need = int(SPEED["adaptive_ok_run"])
        # Адаптив стартует с самой осторожной паузы и постепенно ускоряется.
        self._interval = self._max if self._adaptive else self._min
        self._ok_run = 0
        self._next_allowed = 0.0
        self._lock = threading.Lock()
        self.last_block_at = 0.0

    def configure(self):
        """Перечитать SPEED (после «Применить» в окне скорости)."""
        with self._lock:
            self._min = float(SPEED["request_min"])
            self._max = max(self._min, float(SPEED["request_max"]))
            self._adaptive = bool(SPEED["adaptive"])
            self._step = float(SPEED["adaptive_step"])
            self._backoff = float(SPEED["adaptive_backoff"])
            self._ok_run_need = int(SPEED["adaptive_ok_run"])
            self._interval = self._max if self._adaptive else self._min
            self._ok_run = 0

    def interval(self) -> float:
        return self._interval

    def multiplier(self) -> float:
        """Во сколько раз текущая пауза больше минимума — для окна."""
        return (self._interval / self._min) if self._min else 1.0

    def wait(self):
        with self._lock:
            now = time.monotonic()
            delay = self._next_allowed - now
            jitter = random.uniform(0.0, max(0.0, min(0.5, self._max - self._min)))
            interval = min(self._max, self._interval + jitter)
            self._next_allowed = max(now, self._next_allowed) + interval
        if delay > 0:
            time.sleep(delay)

    def report(self, ok: bool):
        """Успех → ускоряемся; блокировка → слегка откатываемся."""
        if not self._adaptive:
            return
        with self._lock:
            if ok:
                self._ok_run += 1
                if self._ok_run >= self._ok_run_need:
                    self._ok_run = 0
                    self._interval = max(self._min,
                                         self._interval * (1.0 - self._step))
            else:
                self._ok_run = 0
                self._interval = min(self._max,
                                     self._interval * (1.0 + self._backoff))
                self.last_block_at = time.monotonic()


def _is_login_url(url: str) -> bool:
    try:
        path = urlparse(url or "").path.lower()
    except Exception:
        return False
    return "/login" in path


def _looks_like_login_page(html: str) -> bool:
    if not html:
        return False
    low = html[:200000].lower()
    has_form = ('action="/login/login"' in low or 'action="login/login"' in low
                or ('name="login"' in low and 'name="password"' in low))
    if not has_form:
        return False
    return not is_logged_in_html(html)


def _suspicious_thread_html(url: str, html: str) -> bool:
    """Тема без постов и без признаков ошибки — возможно, битый/урезанный ответ."""
    if "/threads/" not in (url or "").lower():
        return False
    if not html or not html_ok(html):
        return False
    low = html[:200000].lower()
    if any(m in low for m in THREAD_POST_MARKERS):
        return False
    if any(m in low for m in THREAD_ERROR_MARKERS):
        return False
    return True


class HttpClient:
    """Гибридный транспорт v1.16: быстрый путь requests+cookies, браузер — фолбэк.

    Порядок попытки для каждого URL форума:
      1) быстрый путь — requests-сессия с сохранёнными cookies (keep-alive,
         браузерные заголовки, глобальный рейт-лимитер);
      2) при блокировке/подозрительном ответе — существующий путь через браузер
         (логика 1.15 без изменений);
      3) после серии блокировок — временный режим «только браузер».
    Публичный API get()/set_cookies()/get_cookies()/browser_fallback сохранён.
    """

    def __init__(self):
        self._lock = threading.Lock()
        self._cookies = []
        self._cookie_rev = 0
        self.browser_fallback = None
        self.browser_ensurer = None      # callable() -> bool: ленивый старт браузера
        self.cookie_harvester = None     # callable() -> list|None: свежие cookies из браузера
        self.cookies_persister = None    # v1.19: callable(list) — сохранить свежие cookies в файл
        self._fallback_lock = threading.Lock()
        self.no_browser_errors = 0
        # v1.21: общий рубильник — при блок-сигналах ВСЕ потоки и ОБА канала ждут.
        self._break_lock = threading.Lock()
        self._break_until = 0.0
        self._break_level = 0
        self._break_streak = 0
        self._break_ok_run = 0
        self.abort_event = None      # threading.Event «Стоп» от приложения
        # v1.46.1: настраиваемая пауза перед запросом к форуму.
        # Именно она даёт «промежуток» между страницами/темами.
        self.page_delay_min = PAGE_DELAY_MIN
        self.page_delay_max = PAGE_DELAY_MAX
        self.fast_delay_min = FAST_DELAY_MIN
        self.fast_delay_max = FAST_DELAY_MAX
        self.fast_enabled = FAST_PATH_ENABLED_DEFAULT
        self._tls = threading.local()
        self._rate = _RateLimiter()
        self._block_count = 0
        self._block_lock = threading.Lock()
        self._cooldown_until = 0.0
        self._fast_block_count = 0
        self._fast_lock = threading.Lock()
        self._fast_browser_only_until = 0.0
        self._fast_only_cycles = 0
        self._refusals = {}
        self._last_refusal = None
        self._forensics_dumped = 0
        self._ua_override = ""
        self._ua_detected = False
        self._last_ensure_attempt = 0.0
        self._auth_warn_at = 0.0
        self._stats_lock = threading.Lock()
        self.fast_hits = 0
        self.fast_trusted = 0    # v1.20: принято по маркерам входа (форма проигнорирована)
        self.fast_blocks = 0
        self.browser_hits = 0

    # ── cookies ──────────────────────────────────────────────
    def apply_request_delays(self, min_s, max_s):
        """v1.46.1: задаёт паузу перед запросом к форуму.

        Возвращает (min, max) после нормализации. Быстрый путь получает
        ~40% от этой паузы (он и так ограничен глобальным рейт-лимитером),
        браузерный — полную. 0 отключает паузу (не рекомендуется: бан).
        """
        try:
            a = float(min_s)
        except Exception:
            a = PAGE_DELAY_MIN
        try:
            b = float(max_s)
        except Exception:
            b = PAGE_DELAY_MAX
        a = max(0.0, min(120.0, a))
        b = max(0.0, min(180.0, b))
        if b < a:
            a, b = b, a
        self.page_delay_min, self.page_delay_max = a, b
        self.fast_delay_min = round(max(0.0, a * 0.4), 2)
        self.fast_delay_max = round(max(0.0, b * 0.4), 2)
        return a, b

    def apply_speed(self, cfg=None):
        """v1.52: паузы и рейт-лимитер из окна «⏱ Скорость»."""
        cfg = cfg or SPEED
        self.page_delay_min = float(cfg["request_min"])
        self.page_delay_max = max(self.page_delay_min, float(cfg["request_max"]))
        self.fast_delay_min = round(self.page_delay_min * 0.4, 2)
        self.fast_delay_max = round(self.page_delay_max * 0.4, 2)
        try:
            self._rate.configure()
        except Exception:
            pass
        return self.page_delay_min, self.page_delay_max

    def set_cookies(self, cookies):
        with self._lock:
            self._cookies = list(cookies or [])
            self._cookie_rev += 1
            self._fast_only_cycles = 0

    def get_cookies(self):
        with self._lock:
            return list(self._cookies)

    def has_cookies(self) -> bool:
        with self._lock:
            return bool(self._cookies)

    def merge_cookies(self, cookies) -> bool:
        """Вливает свежие cookies (из браузера) в общий набор. True, если что-то изменилось."""
        if not cookies:
            return False
        changed = False
        with self._lock:
            cur = {c.get("name"): c for c in self._cookies if (c or {}).get("name")}
            for c in cookies:
                name = (c or {}).get("name")
                if not name:
                    continue
                old = cur.get(name)
                if not old or old.get("value") != c.get("value"):
                    changed = True
                cur[name] = dict(c)
            if changed:
                self._cookies = list(cur.values())
                self._cookie_rev += 1
                self._fast_only_cycles = 0
                to_persist = list(cur.values())
            else:
                to_persist = None
        if to_persist and self.cookies_persister:
            try:
                self.cookies_persister(to_persist)
            except Exception:
                pass
        return changed

    # ── UA ───────────────────────────────────────────────────
    def set_ua(self, ua: str):
        if ua:
            with self._lock:
                self._ua_override = ua

    def ensure_real_ua(self):
        """Однажды определяет версию Chrome и фиксирует UA для сессий (best-effort)."""
        with self._lock:
            if self._ua_detected:
                return
            self._ua_detected = True
        try:
            binary = find_chrome()
            ver = chrome_ver(binary) if binary else None
            if ver:
                self.set_ua(build_real_ua(ver))
        except Exception:
            pass

    # ── v1.21: общий рубильник антиблока ──────────────────────
    def _note_block_signal(self, weight: int = 1) -> float:
        """Блок-сигнал с любого канала. Серия → общая пауза. Возвращает паузу."""
        open_for = 0.0
        with self._break_lock:
            self._break_streak += weight
            self._break_ok_run = 0
            if self._break_streak >= BREAK_STREAK_TRIGGER:
                self._break_streak = 0
                lvl = min(self._break_level, len(BREAK_LEVELS) - 1)
                open_for = BREAK_LEVELS[lvl]
                self._break_level = min(self._break_level + 1, len(BREAK_LEVELS) - 1)
                self._break_until = time.monotonic() + open_for
        if open_for > 0:
            get_logger().warning(
                f"breaker: форум ограничил доступ — общая пауза {open_for:.0f}с "
                f"(все потоки и оба канала ждут, ретраи остановлены)")
        return open_for

    def _note_clean_hit(self):
        """Чистый хит: гасит серию сигналов, серией — сбрасывает эскалацию."""
        with self._break_lock:
            self._break_streak = 0
            self._break_ok_run += 1
            if self._break_ok_run >= BREAK_RESET_SUCCESSES:
                self._break_ok_run = 0
                self._break_level = 0

    def _sleep_abortable(self, seconds: float) -> bool:
        """Сон квантами с проверкой abort (v1.21). False — прервано «Стоп»."""
        left = max(0.0, seconds)
        while left > 0:
            time.sleep(min(BREAK_WAIT_CHUNK, left))
            left -= BREAK_WAIT_CHUNK
            try:
                if self.abort_event is not None and self.abort_event.is_set():
                    return False
            except Exception:
                pass
        return True

    def _wait_breaker(self, emitter=None, parent_id=None) -> bool:
        """Ждёт конца общей паузы (v1.21). False — прервано через abort."""
        with self._break_lock:
            left = self._break_until - time.monotonic()
        if left <= 0:
            return True
        if emitter and parent_id:
            try:
                s_br = emitter.step_added(parent_id, f"⏸ Форум отдыхает {left:.0f}с", "⏸")
                emitter.step_state(s_br, "paused")
            except Exception:
                pass
        # Снимок паузы ждём один раз; если другой поток продлил — дождём
        # остаток при следующем запросе (все запросы идут через эту точку).
        return self._sleep_abortable(left)

    # ── статистика ───────────────────────────────────────────
    def get_stats(self) -> dict:
        with self._stats_lock:
            with self._fast_lock:
                left = max(0.0, self._fast_browser_only_until - time.monotonic())
            with self._break_lock:
                bleft = max(0.0, self._break_until - time.monotonic())
            return {
                "fast": self.fast_hits,
                "fast_trusted": self.fast_trusted,
                "fast_blocks": self.fast_blocks,
                "browser": self.browser_hits,
                "enabled": self.fast_enabled,
                "browser_only_left": left,
                "breaker_left": bleft,
                "refusals": dict(self._refusals),
                "last_refusal": dict(self._last_refusal) if self._last_refusal else None,
            }

    def _bump(self, name: str):
        with self._stats_lock:
            if name == "fast":
                self.fast_hits += 1
            elif name == "fast_trusted":
                self.fast_trusted += 1
            elif name == "fast_block":
                self.fast_blocks += 1
            elif name == "browser":
                self.browser_hits += 1

    def _cookie_diag(self) -> str:
        """Короткая диагностика cookie-jar для логов (v1.19)."""
        try:
            with self._lock:
                cookies = list(self._cookies)
        except Exception:
            cookies = []
        has_user = False
        for c in cookies or []:
            try:
                if (c.get("name") or "") == "xf_user" and (c.get("value") or "") not in ("", "0", "deleted"):
                    has_user = True
                    break
            except Exception:
                continue
        return f"cookies: {len(cookies)}, xf_user: {'есть' if has_user else 'НЕТ'}"

    # ── v1.17: диагностика отказов быстрого пути ─────────────────
    def _record_refusal(self, cause: str, url: str, status: int,
                        final_url: str, html: str):
        """Причина отказа fast + образец HTML для разбора (best-effort)."""
        try:
            with self._stats_lock:
                self._refusals[cause] = self._refusals.get(cause, 0) + 1
                try:
                    with self._lock:
                        _ck = list(self._cookies)
                except Exception:
                    _ck = []
                _has_user = any(((c or {}).get("name") == "xf_user"
                                 and (c or {}).get("value") not in ("", "0", "deleted", None))
                                for c in _ck)
                self._last_refusal = {
                    "ts": time.strftime("%H:%M:%S"),
                    "cause": cause,
                    "url": url or "",
                    "status": int(status or 0),
                    "final": final_url or "",
                    "kb": len(html or "") // 1024,
                    "cookies": len(_ck),
                    "xf_user": bool(_has_user),
                }
            if html and self._forensics_dumped < 3:
                self._forensics_dumped += 1
                d = SERVERS_ROOT / "logs" / "fast_refused"
                d.mkdir(parents=True, exist_ok=True)
                stamp = time.strftime("%Y%m%d_%H%M%S")
                head = (html or "")[:8192] if cause != "login_form" else (html or "")[:524288]
                diag = ""
                if cause == "login_form":
                    try:
                        _a = analyze_login_refusal(html, url)
                        diag = (f" markers={len(_a['markers'])}/{len(_a['strong'])}"
                                f" content={_a['content_ok']} title={_a['title']!r}")
                    except Exception:
                        diag = ""
                (d / f"{stamp}_{cause}_{self._forensics_dumped}.html").write_text(
                    f"<!-- url={url} status={status} final={final_url}{diag} -->\n{head}",
                    encoding="utf-8", errors="replace",
                )
        except Exception:
            pass

    def _try_harvest_merge(self) -> bool:
        """Пытается подлить свежие cookies из уже запущенного браузера."""
        h = self.cookie_harvester
        if not h:
            return False
        try:
            fresh = h()
        except Exception:
            return False
        try:
            return bool(self.merge_cookies(fresh or []))
        except Exception:
            return False

    def _fresh_jar(self):
        """Канонический jar из текущих cookies.

        v1.17: requests.Session сохраняет cookies из ответов, и один ответ
        с протухшей сессией навсегда «отравлял» jar потока (все дальнейшие
        быстрые запросы шли гостем → «требуется вход»). Поэтому перед каждым
        запросом jar пересобирается из эталона self._cookies.
        """
        jar = requests.cookies.RequestsCookieJar()
        with self._lock:
            cookies = list(self._cookies)
        for c in cookies:
            try:
                name = (c or {}).get("name")
                if not name:
                    continue
                jar.set(
                    name, (c or {}).get("value", ""),
                    domain=((c or {}).get("domain") or FORUM_HOST),
                    path=(c or {}).get("path") or "/",
                )
            except Exception:
                continue
        return jar

    # ── сессии (по одной на поток, keep-alive) ───────────────
    def _session(self):
        sess = getattr(self._tls, "sess", None)
        rev = getattr(self._tls, "rev", -1)
        with self._lock:
            cur_rev = self._cookie_rev
            ua = self._ua_override or UA
        if sess is None or rev != cur_rev:
            sess = requests.Session()
            sess.headers.update({
                "User-Agent": ua,
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,"
                          "image/avif,image/webp,*/*;q=0.8",
                "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
                "Referer": FORUM_BASE_URL,
                "Upgrade-Insecure-Requests": "1",
                "Sec-Fetch-Dest": "document",
                "Sec-Fetch-Mode": "navigate",
                "Sec-Fetch-Site": "same-origin",
                "Sec-Fetch-User": "?1",
            })
            sess.cookies = self._fresh_jar()
            self._tls.sess = sess
            self._tls.rev = cur_rev
        return sess

    # ── главная точка входа (сигнатура как в 1.15) ───────────
    def get(self, url: str, retries: int = 5, emitter=None, parent_id=None):
        try:
            host = (urlparse(url).netloc or "").lower()
        except Exception:
            host = ""
        is_forum = bool(host) and host.endswith(FORUM_HOST.lower())

        # v1.21: одна точка входа — во время общей паузы ждут ОБА канала.
        if is_forum and not self._wait_breaker(emitter=emitter, parent_id=parent_id):
            return None

        if self.fast_enabled and is_forum and self.has_cookies():
            with self._fast_lock:
                browser_only = time.monotonic() < self._fast_browser_only_until
            if not browser_only:
                html = self._get_fast(url, emitter=emitter, parent_id=parent_id)
                if html is not None:
                    return html
                # Быстрый путь не справился — идём в браузер (ниже).

        return self._get_via_browser(url, retries=retries, emitter=emitter, parent_id=parent_id)

    # ── быстрый путь ─────────────────────────────────────────
    def _get_fast(self, url: str, emitter=None, parent_id=None):
        em = emitter
        s_fast = None
        if em and parent_id:
            s_fast = em.step_added(parent_id, "⚡ Быстрый запрос (cookies)", "⚡")
            em.step_state(s_fast, "running")

        def _finish(state, detail=""):
            if em and s_fast:
                em.step_state(s_fast, state, detail)

        last_soft = ""
        max_attempts = FAST_MAX_ATTEMPTS
        recovered = False
        for attempt in range(FAST_MAX_ATTEMPTS + 1):
            if attempt >= max_attempts:
                break
            self._rate.wait()
            _fd = random.uniform(self.fast_delay_min, self.fast_delay_max)
            get_logger().debug(f"fast: пауза {_fd:.1f}с перед запросом")
            time.sleep(_fd)
            t0 = time.monotonic()
            try:
                sess = self._session()
                sess.cookies = self._fresh_jar()
                r = sess.get(url, timeout=FAST_TIMEOUT, allow_redirects=True)
            except Exception as e:
                last_soft = type(e).__name__
                get_logger().debug(f"fast: {last_soft} ({attempt + 1}/{max_attempts}): {url}")
                self._record_refusal("error", url, 0, url, "")
                self._rate.report(False)
                self._note_block_signal(weight=1)
                time.sleep(2.0 + random.uniform(0.0, 2.0))
                continue

            elapsed = time.monotonic() - t0
            status = getattr(r, "status_code", 0) or 0
            final_url = getattr(r, "url", url) or url

            if status != 200:
                self._record_refusal(f"http_{status}", url, status, final_url, "")
                self._note_fast_block(f"HTTP {status}")
                if status in (403, 429):
                    self._note_block_signal(weight=2 if status == 429 else 1)
                _finish("error", f"HTTP {status} → браузер")
                return None

            try:
                ctype = ((getattr(r, "headers", {}) or {}).get("Content-Type") or "").lower()
                enc = (getattr(r, "encoding", "") or "").lower().replace("_", "-")
                if (not enc or enc in ("iso-8859-1", "latin-1")) and "charset=" not in ctype:
                    r.encoding = "utf-8"
                html = r.text
            except Exception:
                html = ""

            if _is_login_url(final_url) or _looks_like_login_page(html):
                if _is_login_url(final_url):
                    cause = "redirect_login"
                    detail = "редирект на вход → браузер"
                    analysis = None
                else:
                    cause = "login_form"
                    analysis = analyze_login_refusal(html, url)
                    # v1.20: страница с формой входа, НО с сильными маркерами входа
                    # и ожидаемым контентом — форум отдал СВОЮ страницу, а форма лишь
                    # встроена в тему оформления. Доверяем маркерам, принимаем.
                    if analysis["strong"] and analysis["content_ok"]:
                        self._rate.report(True)
                        with self._fast_lock:
                            self._fast_block_count = 0
                            self._fast_only_cycles = 0
                        self._bump("fast")
                        self._bump("fast_trusted")
                        self._note_clean_hit()
                        _finish("done", f"{len(html) // 1024} КБ (маркеры входа есть, форма проигнорирована)")
                        get_logger().info(
                            f"fast: доверяю маркерам входа ({analysis['strong'][0]}), "
                            f"форма входа проигнорирована: {url}")
                        return html
                    detail = (f"форма входа в HTML ({len(html) // 1024} КБ; "
                              f"{self._cookie_diag()}; маркеры входа: {analysis['mstate']}) → браузер")
                self._record_refusal(cause, url, status, final_url, html)
                if not recovered and self._try_harvest_merge():
                    recovered = True
                    max_attempts += 1
                    _finish("warn", "cookies обновлены, повтор быстрым путём")
                    get_logger().info("fast: cookies обновлены из браузера — повторяю быстрым путём")
                    continue
                self._note_fast_block("требуется вход")
                self._warn_auth_lost(analysis["hint"] if analysis else "")
                _finish("error", detail)
                return None

            if not html_ok(html):
                self._record_refusal("antibot", url, status, final_url, html)
                self._note_fast_block("антибот-маркер")
                self._note_block_signal(weight=1)
                _finish("error", "антибот → браузер")
                return None

            if _suspicious_thread_html(url, html):
                self._record_refusal("suspicious", url, status, final_url, html)
                self._note_fast_block("подозрительный ответ")
                _finish("warn", "проверка через браузер")
                return None

            self._rate.report(True)
            with self._fast_lock:
                self._fast_block_count = 0
                self._fast_only_cycles = 0
            self._bump("fast")
            self._note_clean_hit()
            _finish("done", f"{len(html) // 1024} КБ за {elapsed:.1f}с")
            get_logger().info(f"[HTTP] [FAST_OK] {url} | {len(html) // 1024} КБ за {elapsed:.2f}с")
            unified_telemetry_event("http", "fast_hit", url=url, duration_sec=elapsed, size_bytes=len(html))
            return html

        self._note_fast_block(last_soft or "недоступно")
        _finish("error", "недоступно → браузер")
        return None

    def _note_fast_block(self, reason: str):
        self._bump("fast_block")
        self._rate.report(False)
        window = 0.0
        with self._fast_lock:
            self._fast_block_count += 1
            n = self._fast_block_count
            if n >= FAST_BLOCK_THRESHOLD:
                self._fast_block_count = 0
                # v1.17: адаптивное окно — каждый бесплодный цикл удваивает
                # паузу (до потолка), успех/свежие cookies сбрасывают.
                window = min(FAST_BROWSER_ONLY_BASE * (2 ** self._fast_only_cycles),
                             FAST_BROWSER_ONLY_MAX)
                self._fast_only_cycles += 1
                self._fast_browser_only_until = time.monotonic() + window
        if window > 0:
            get_logger().warning(
                f"fast: серия блокировок ({reason}) — "
                f"только браузер на {window:.0f}с")

    def _warn_auth_lost(self, hint: str = ""):
        now = time.monotonic()
        with self._fast_lock:
            if now - self._auth_warn_at < 300:
                return
            self._auth_warn_at = now
        extra = f"Разбор: {hint}. " if hint else ""
        get_logger().warning(
            f"fast: форум требует вход ({self._cookie_diag()}) — сессия мертва? "
            f"{extra}"
            "Нажмите «🔑 Войти» заново (с галочкой «Запомнить меня») или "
            "«🍪 Проверить cookies» для диагностики.")

    def verify_fast_session(self, probe_url: str = "") -> dict:
        """Проверяет, узнаёт ли форум сохранённые cookies (v1.19).

        Одноразовый GET главной через свежий requests.Session (TLS-кэш не трогаем).
        Возвращает dict: ok / cause / kb / marker / cookies_n / xf_user / status / final.
        Причины: ok | no_cookies | redirect_login | login_form | antibot |
                 no_markers | http_NNN | error:<имя исключения>.
        """
        url = (probe_url or FORUM_BASE_URL).strip() or FORUM_BASE_URL
        try:
            with self._lock:
                cookies = list(self._cookies)
                ua = self._ua_override or UA
        except Exception:
            cookies = []
            ua = "Mozilla/5.0"
        res = {"ok": False, "cause": "", "kb": 0, "marker": "",
               "cookies_n": len(cookies),
               "xf_user": any(((c or {}).get("name") == "xf_user"
                               and (c or {}).get("value") not in ("", "0", "deleted", None))
                              for c in cookies)}
        if not cookies:
            res["cause"] = "no_cookies"
            return res
        try:
            self._rate.wait()
        except Exception:
            pass
        try:
            sess = requests.Session()
            sess.headers.update({
                "User-Agent": ua,
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
                "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
                "Referer": FORUM_BASE_URL,
                "Upgrade-Insecure-Requests": "1",
            })
            sess.cookies = self._fresh_jar()
            r = sess.get(url, timeout=FAST_TIMEOUT, allow_redirects=True)
            status = getattr(r, "status_code", 0) or 0
            final_url = getattr(r, "url", url) or url
            try:
                html = r.text or ""
            except Exception:
                html = ""
        except Exception as e:
            res["cause"] = f"error:{type(e).__name__}"
            return res
        res["kb"] = len(html) // 1024
        res["final"] = final_url
        res["status"] = status
        if status != 200:
            res["cause"] = f"http_{status}"
            return res
        if _is_login_url(final_url):
            res["cause"] = "redirect_login"
            return res
        if _looks_like_login_page(html):
            _a = analyze_login_refusal(html, url)
            res["analysis"] = _a
            if _a["strong"] and _a["content_ok"]:
                res["marker"] = _a["markers"][0] if _a["markers"] else ""
                res["ok"] = True
                res["cause"] = "ok"
                res["note"] = "форма входа проигнорирована: есть маркеры входа"
                return res
            res["cause"] = "login_form"
            return res
        if not html_ok(html):
            res["cause"] = "antibot"
            return res
        found = _login_markers_found(html)
        res["marker"] = found[0] if found else ""
        if found:
            res["ok"] = True
            res["cause"] = "ok"
        else:
            res["cause"] = "no_markers"
        return res

    # ── ленивый старт браузера ───────────────────────────────
    def _ensure_browser(self) -> bool:
        with self._fallback_lock:
            if self.browser_fallback:
                return True
        ensurer = self.browser_ensurer
        if not ensurer:
            return False
        now = time.monotonic()
        with self._fallback_lock:
            if now - self._last_ensure_attempt < 60.0:
                return self.browser_fallback is not None
            self._last_ensure_attempt = now
        try:
            ok = bool(ensurer())
        except Exception as e:
            get_logger().warning(f"browser_ensurer: {e}")
            ok = False
        with self._fallback_lock:
            return bool(self.browser_fallback) or ok

    def _maybe_harvest_cookies(self):
        harvester = self.cookie_harvester
        if not harvester:
            return
        with self._fast_lock:
            need = (self._fast_block_count >= FAST_BLOCK_THRESHOLD
                    or time.monotonic() < self._fast_browser_only_until)
        if not need:
            return
        try:
            fresh = harvester()
        except Exception:
            return
        if self.merge_cookies(fresh or []):
            get_logger().info("cookies обновлены из браузера — быстрый путь восстановлен")
            with self._fast_lock:
                self._fast_block_count = 0
                now = time.monotonic()
                if self._fast_browser_only_until > now + 60.0:
                    self._fast_browser_only_until = now + 60.0

    # ── путь через браузер (логика 1.15 без изменений) ───────
    def _get_via_browser(self, url: str, retries: int = 5, emitter=None, parent_id=None):
        if not self._ensure_browser():
            get_logger().error(f"Нет активного браузера — запрос отклонён: {url}")
            with self._fallback_lock:
                self.no_browser_errors += 1
            return None

        with self._fallback_lock:
            fb = self.browser_fallback

        if not fb:
            get_logger().error(f"Нет активного браузера — запрос отклонён: {url}")
            with self._fallback_lock:
                self.no_browser_errors += 1
            return None

        em = emitter

        while True:
            wait_cooldown = self._cooldown_until - time.monotonic()
            if wait_cooldown <= 0:
                break

            if em and parent_id:
                s_wait = em.step_added(parent_id, f"Пауза антибота {wait_cooldown:.0f}с", "⏸")
                em.step_state(s_wait, "paused")

            time.sleep(min(wait_cooldown, 30.0))

        # v1.46.1: пауза настраивается (см. apply_request_delays)
        _pd = random.uniform(self.page_delay_min, self.page_delay_max)
        get_logger().info(f"[HTTP] [PAUSE] {_pd:.1f}с перед запросом: {url}")
        time.sleep(_pd)

        for attempt in range(retries):
            try:
                html = fb(url)

                if html and html_ok(html):
                    with self._block_lock:
                        self._block_count = 0
                    with self._fallback_lock:
                        self.no_browser_errors = 0
                    self._bump("browser")
                    self._note_clean_hit()
                    self._maybe_harvest_cookies()
                    get_logger().info(f"[HTTP] [BROWSER_OK] {url} | {len(html) // 1024} КБ")
                    unified_telemetry_event("http", "browser_hit", url=url, size_bytes=len(html), attempt=attempt+1)
                    return html

                with self._block_lock:
                    self._block_count += 1
                    block_count = self._block_count

                if block_count >= BROWSER_FALLBACK_THRESHOLD:
                    cooldown = 180.0 + random.uniform(0.0, 120.0)
                    # v1.21: серия в браузере останавливает и быстрый канал тоже.
                    self._note_block_signal(weight=2)
                    with self._block_lock:
                        self._block_count = 0
                        self._cooldown_until = time.monotonic() + cooldown

                    get_logger().warning(
                        f"browser: серия блокировок, пауза {cooldown:.1f}с: {url}")

                    if em and parent_id:
                        s_pause = em.step_added(parent_id, f"Пауза антибота {cooldown:.0f}с", "⏸")
                        em.step_state(s_pause, "paused")

                    if not self._sleep_abortable(cooldown):
                        return None
                    continue

                if html and "page could not be loaded" in html.lower():
                    wait = 8.0 * (attempt + 1) + random.uniform(3.0, 10.0)
                    self._note_block_signal(weight=1)
                    get_logger().warning(
                        f"browser: 'Page could not be loaded' ({attempt + 1}/{retries}), ждём {wait:.1f}с: {url}")

                    if em and parent_id:
                        s_retry = em.step_added(
                            parent_id,
                            f"Антибот-ожидание {attempt + 1}/{retries} ({wait:.0f}с)",
                            "⏸"
                        )
                        em.step_state(s_retry, "paused")

                    if not self._sleep_abortable(wait):
                        return None
                    continue

                get_logger().warning(f"browser: пустой/заблокированный ответ ({attempt + 1}/{retries}): {url}")

                if em and parent_id:
                    s_retry = em.step_added(
                        parent_id,
                        f"Повтор {attempt + 1}/{retries} через {5 * (attempt + 1)}с",
                        "⏸"
                    )
                    em.step_state(s_retry, "paused")

                if not self._sleep_abortable(5.0 * (attempt + 1) + random.uniform(2.0, 8.0)):
                    return None

            except Exception as e:
                with self._block_lock:
                    self._block_count += 1

                get_logger().warning(f"browser_fallback.get {url}: {e}")

                if em and parent_id:
                    s_retry = em.step_added(
                        parent_id,
                        f"Ошибка браузера, повтор через {5 * (attempt + 1)}с",
                        "⏸"
                    )
                    em.step_state(s_retry, "paused")

                if not self._sleep_abortable(5.0 * (attempt + 1) + random.uniform(2.0, 8.0)):
                    return None

        return None

    # ── скачивание файлов общей сессией (картинки форума) ────
    def download_bytes(self, url: str, timeout: int = 15, referer: str = "") -> bytes | None:
        """Скачивание файла keep-alive сессией с cookies. Только forum-хост."""
        try:
            host = (urlparse(url).netloc or "").lower()
        except Exception:
            return None
        if not host.endswith(FORUM_HOST.lower()):
            return None
        if not self.has_cookies():
            return None
        if not self._wait_breaker():
            return None
        try:
            self._rate.wait()
            sess = self._session()
            sess.cookies = self._fresh_jar()
            r = sess.get(url, headers={
                "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
                "Referer": referer or FORUM_BASE_URL,
                "Sec-Fetch-Dest": "image",
                "Sec-Fetch-Mode": "no-cors",
                "Sec-Fetch-Site": "same-origin",
            }, timeout=timeout)
            if not r.ok:
                return None
            if not _valid_image_bytes(r.content):
                return None
            return r.content
        except Exception:
            return None


def base_of(url: str) -> str:
    p = urlparse(url)
    return f"{p.scheme}://{p.netloc}"

def abs_url(href: str, base: str) -> str:
    return urljoin(base, href).split("#")[0].rstrip("/")

def plural(n, one: str, few: str, many: str) -> str:
    """Русская plural-форма: 1 пост, 3 поста, 5 постов (v1.17)."""
    try:
        n = abs(int(n))
    except Exception:
        return many
    if 11 <= (n % 100) <= 14:
        return many
    d = n % 10
    if d == 1:
        return one
    if 2 <= d <= 4:
        return few
    return many


def norm_url(url: str) -> str:
    """Ключ для дедупликации: lower, без слеша, без query/fragment."""
    return url.rstrip("/").lower().split("?")[0].split("#")[0]

def direct_thread_from_url(raw: str, page_from: int = 1):
    """v1.56: «Выборочно» — тема из прямой ссылки и стартовая страница.

    Принимает /threads/<slug>.<id>[/page-N][/post-<id>], относительный путь
    или ссылку без схемы. Возвращает {"url", "title"} или None.
    """
    u = (raw or "").strip()
    if not u:
        return None
    if u.startswith("/"):
        u = urljoin(FORUM_BASE_URL, u)
    elif not re.match(r"^https?://", u, re.I):
        u = "https://" + u
    path = urlparse(u).path or ""
    if "/threads/" not in path.lower():
        return None
    base_url = u.split("#")[0].split("?")[0]
    base_url = re.sub(r"/post-\d+/?$", "", base_url)
    base_url = re.sub(r"/page-\d+/?$", "", base_url).rstrip("/")
    if "/threads/" not in base_url.lower():
        return None
    try:
        page = max(1, int(page_from or 1))
    except Exception:
        page = 1
    url = base_url if page <= 1 else f"{base_url}/page-{page}"
    slug = base_url.rsplit("/", 1)[-1] or "Тема"
    return {"url": url, "title": slug, "direct": True}


def norm_thread_url(url: str) -> str:
    """
    Нормализует URL темы для дедупликации.
    Убирает /post-NNN, /unread, query, fragment, trailing slash.
    Пример:
      /threads/foo.123/post-456  → /threads/foo.123
      /threads/foo.123/unread    → /threads/foo.123
    """
    u = url.split("#")[0].split("?")[0]
    # Убираем /post-NNN в конце
    u = re.sub(r'/post-\d+$', '', u)
    # Убираем /unread, /latest и подобные суффиксы
    u = re.sub(r'/(unread|latest|page-\d+)$', '', u)
    return u.rstrip("/").lower()

def is_forum_href(href: str) -> bool:
    """
    Определяет является ли ссылка разделом/категорией форума.
    Исключает якорные ссылки /#...
    """
    if not href or href.startswith("#") or CATEGORY_ANCHOR_RE.match(href):
        return False
    p = urlparse(href).path if href.startswith("http") else href
    return (
        "/forums/"     in p or
        "/categories/" in p or
        "/nodes/"      in p
    )


def in_nav(el: Tag) -> bool:
    NAV = (
        "breadcrumb", "p-breadcrumbs", "p-navEl", "pageNav", "p-nav",
        "headerMobile", "menu", "navigation", "p-footer", "footer", "sidebar",
        "node-controls", "node-extra", "node-stats",
        "structItem-cell--latest", "structItem-cell--icon",
    )
    cur, d = el.parent, 0
    while cur and d < 8:
        if isinstance(cur, Tag):
            cls = " ".join(cur.get("class", []))
            tag = (cur.name or "").lower()
            if any(n in cls for n in NAV) or tag in ("nav", "header", "footer"):
                return True
        cur = cur.parent
        d += 1
    return False


def page_title(soup: BeautifulSoup) -> str:
    for sel in ("h1.p-title-value", "h1.p-title", "h1", ".p-title-value"):
        t = soup.select_one(sel)
        if t:
            txt = t.get_text(strip=True)
            if txt:
                return txt
    if soup.title:
        return soup.title.get_text(strip=True)
    return ""


def title_from_url(url: str) -> str:
    slug = url.rstrip("/").split("/")[-1]
    slug = re.sub(r"\.\d+$", "", slug)
    return slug.replace("-", " ").replace("_", " ").strip().title() or url


CATEGORY_ANCHOR_RE = re.compile(r'^/#', re.IGNORECASE)

SKIP_TITLES = frozenset((
    "отметить прочитанным", "отметить прочтённым", "mark forum read",
    "mark read", "watch forum", "unwatch forum",
    "смотреть форум", "не смотреть форум", "новые сообщения",
    "whats new", "what's new",
))


def _parse_uix_category_title(anchor_tag: Tag) -> str:
    """
    Извлекает ID категории из href="/#name.97" → возвращает "pravila-proyekta.97"
    или пустую строку если не подходит.
    """
    href = anchor_tag.get("href", "")
    m = re.match(r'^/#(.+)$', href)
    return m.group(1) if m else ""


def find_subforums(soup: BeautifulSoup, base: str, debug_cb=None):
    """
    Парсит страницу XenForo с UIX-темой.

    Структура HTML на главной странице:
        uix_categoryTitle  (href="/#category-slug.ID")  →  РАЗДЕЛ верхнего уровня
            .node-main .node-title a (href="/forums/..." или "/categories/...")
                                                         →  ПОДРАЗДЕЛ этого раздела

    Возвращает:
        Если это ГЛАВНАЯ страница (есть uix_categoryTitle):
            список Node-объектов с заполненными children
        Если это страница РАЗДЕЛА (нет uix_categoryTitle):
            список (url, title) дочерних подразделов
    """

    def make_url(href: str) -> str | None:
        """Абсолютный URL или None если ссылка служебная/якорная."""
        if not href or CATEGORY_ANCHOR_RE.match(href):
            return None
        if not is_forum_href(href):
            return None
        u = abs_url(href, base)
        bad, reason = is_bad_url(u)
        if bad:
            if debug_cb and DEBUG_LINKS:
                debug_cb(f"    ⏭ СЛУЖЕБНАЯ ({reason}): {u}")
            return None
        return u

    def clean_title(tag: Tag) -> str:
        return (tag.get_text(strip=True) or "").strip()

    # ════════════════════════════════════════════════════════════
    #  ВАРИАНТ А: Главная страница с uix_categoryTitle
    # ════════════════════════════════════════════════════════════
    category_anchors = soup.find_all(
        "a",
        class_=lambda c: c and "uix_categoryTitle" in c,
    )

    if category_anchors:
        if debug_cb:
            debug_cb(f"  🗂 Режим: Главная страница ({len(category_anchors)} категорий)")

        result = []  # список Node

        for cat_a in category_anchors:
            cat_title = clean_title(cat_a)
            cat_href  = cat_a.get("href", "")

            if not cat_title:
                continue

            if debug_cb and DEBUG_LINKS:
                debug_cb(f"  📌 Категория: '{cat_title}' ({cat_href})")

            # Создаём узел-категорию (без реального URL — это якорь)
            cat_node = Node(cat_href, cat_title)

            # Ищем все .node-title a которые идут ПОСЛЕ этого якоря
            # и ДО следующего uix_categoryTitle
            # Используем позицию в DOM: берём родительский контейнер категории
            # В UIX структура такая:
            #   <div class="uix_categoryBlock"> или похожий враппер
            #     <a class="uix_categoryTitle" href="/#...">Название</a>
            #     <div class="node ...">
            #       <div class="node-main">
            #         <h3 class="node-title"><a href="/forums/...">...</a></h3>
            #       </div>
            #     </div>
            #     ...следующие .node...
            #   </div>

            # Стратегия: ищем родительский блок категории
            cat_block = _find_category_block(cat_a)

            if cat_block:
                # v1.52: только ссылки «своей» части блока, до следующей
                # категории — иначе сервер получает чужие разделы.
                for node_title_a in _node_titles_after(cat_block, cat_a):
                    href  = node_title_a.get("href", "")
                    title = clean_title(node_title_a)
                    u     = make_url(href)
                    if u and title and title.lower() not in SKIP_TITLES:
                        child = Node(u, title)
                        cat_node.children.append(child)
                        if debug_cb and DEBUG_LINKS:
                            debug_cb(f"    ✅ подраздел '{title}' → {u}")
            else:
                # Fallback: ищем .node после этого якоря до следующего якоря
                for sub_a, sub_title in _collect_siblings_until_next_cat(cat_a, debug_cb):
                    u = make_url(sub_a.get("href", ""))
                    if u and sub_title and sub_title.lower() not in SKIP_TITLES:
                        child = Node(u, sub_title)
                        cat_node.children.append(child)
                        if debug_cb and DEBUG_LINKS:
                            debug_cb(f"    ✅ [sibling] '{sub_title}' → {u}")

            if debug_cb:
                debug_cb(f"    → в категории: {len(cat_node.children)} {plural(len(cat_node.children), 'подраздел', 'подраздела', 'подразделов')}")

            result.append(cat_node)

        return result  # список Node (не tuple!)

    # ════════════════════════════════════════════════════════════
    #  ВАРИАНТ Б: Страница раздела — ищем дочерние подразделы
    # ════════════════════════════════════════════════════════════
    if debug_cb:
        debug_cb(f"  📂 Режим: Страница раздела")

    result, seen = [], set()

    def add(href: str, title: str, source: str = ""):
        u = make_url(href)
        if not u:
            return
        t = title.strip()
        if not t or t.lower() in SKIP_TITLES:
            return
        key = norm_url(u)
        if key in seen:
            return
        seen.add(key)
        result.append((u, t))
        if debug_cb and DEBUG_LINKS:
            debug_cb(f"    ✅ [{source}] '{t}' → {u}")

    # XenForo 2: node-title
    for a in soup.select(".node-title a[href]"):
        add(a.get("href", ""), clean_title(a), "node-title")

    # XenForo 2: structItem
    for a in soup.select(".structItem-title a[href]"):
        add(a.get("href", ""), clean_title(a), "structItem-title")

    # Legacy
    if not result:
        for item in soup.select(".nodeList .node, li.forum, .forum-item"):
            a = item.select_one(".nodeTitle a, h3 a")
            if a:
                add(a.get("href", ""), clean_title(a), "legacy")

    # Fallback
    if not result:
        root = soup.select_one(".p-body-main, .p-body-content") or soup
        for a in root.find_all("a", href=True):
            if in_nav(a):
                continue
            add(a.get("href", ""), clean_title(a), "fallback")

    return result  # список tuple (url, title)


def _find_category_block(cat_anchor: Tag):
    """
    Поднимается вверх по DOM от uix_categoryTitle,
    ищет контейнер который содержит и сам якорь и .node-title ссылки.
    """
    cur = cat_anchor.parent
    depth = 0
    while cur and depth < 6:
        if isinstance(cur, Tag):
            # Проверяем есть ли внутри .node-title ссылки
            if cur.select(".node-title a[href]"):
                # v1.52: блоком может оказаться общий wrapper соседних
                # категорий — границы режет _node_titles_after().
                return cur
        cur = cur.parent
        depth += 1
    return None


def _node_titles_after(block: Tag, anchor: Tag) -> list:
    """v1.52: ссылки `.node-title`, идущие ПОСЛЕ якоря категории и ДО
    следующей категории.

    Даже если контейнер случайно захватил соседние категории, подразделы
    берутся только из «своей» части DOM.
    """
    out = []
    started = False
    try:
        descendants = list(block.descendants)
    except Exception:
        return out
    for el in descendants:
        if el is anchor:
            started = True
            continue
        if not isinstance(el, Tag):
            continue
        if el.name == "a":
            classes = el.get("class") or []
            if "uix_categoryTitle" in classes and el is not anchor:
                if started:
                    break
                continue
            href = (el.get("href") or "").strip()
            if started and href and el.find_parent(class_="node-title"):
                out.append(el)
    return out


def _collect_siblings_until_next_cat(cat_anchor: Tag, debug_cb=None):
    """
    Собирает .node-title ссылки из сиблингов после cat_anchor
    до следующего uix_categoryTitle.
    Используется как fallback если _find_category_block не нашёл контейнер.
    """
    results = []
    # Идём по родителю и его сиблингам
    parent = cat_anchor.parent
    if not parent:
        return results

    found_self = False
    for sibling in parent.parent.children if parent.parent else []:
        if not isinstance(sibling, Tag):
            continue

        # Нашли себя — начинаем собирать следующих
        if sibling is parent:
            found_self = True
            continue

        if not found_self:
            continue

        # Следующая категория — стоп
        if sibling.find("a", class_=lambda c: c and "uix_categoryTitle" in c):
            break

        # Собираем .node-title из этого сиблинга
        for a in sibling.select(".node-title a[href]"):
            title = a.get_text(strip=True)
            if title:
                results.append((a, title))

    return results


def crawl_all_forum_roots(http: HttpClient, base_url: str, debug_cb=None) -> list:
    """
    Загружает главную страницу форума и собирает разделы ВЕРХНЕГО уровня.
    Возвращает список (url, title) — только прямые потомки главной.
    Глубокий обход делает Scanner рекурсивно.
    """
    html = http.get(base_url)
    if not html:
        return []
    soup = BeautifulSoup(html, BS_PARSER)
    base = base_of(base_url)
    return find_subforums(soup, base, debug_cb)

def parse_thread_item(item: Tag, base: str):
    for sel in (
        ".structItem-title a[data-tp-primary]",
        ".structItem-title a[href*='/threads/']",
        "h3 a[href*='/threads/']",
        "a[href*='/threads/']",
    ):
        a = item.select_one(sel)
        if a and "/threads/" in a.get("href", ""):
            t = a.get_text(strip=True)
            if t:
                return {
                    "title": t,
                    "url": urljoin(base, a["href"]).split("?")[0],
                    "sticky": bool(item.select_one(".structItem-status--sticky")),
                }
    return None

def fallback_threads(soup: BeautifulSoup, base: str):
    seen, res = set(), []
    for a in soup.find_all("a", href=True):
        h = a["href"]
        if "/threads/" not in h or "/latest" in h or "/unread" in h:
            continue
        u = urljoin(base, h).split("?")[0].split("#")[0]
        if u in seen:
            continue
        seen.add(u)
        t = a.get_text(strip=True)
        if len(t) > 3:
            res.append({"title": t, "url": u, "sticky": False})
    return res

def extract_threads(soup: BeautifulSoup, base: str):
    items = [it for it in soup.select(".structItem--thread")
             if "structItem--forum" not in " ".join(it.get("class", []))]
    if items:
        res = [r for r in (parse_thread_item(i, base) for i in items) if r]
        if res:
            return res
    return fallback_threads(soup, base)


def _page_number_of(url: str) -> int:
    """Номер страницы из URL XenForo (/page-N), для первой страницы — 1."""
    try:
        m = re.search(r"/page-(\d+)", (url or "").split("?")[0].split("#")[0])
        return int(m.group(1)) if m else 1
    except Exception:
        return 1


def thread_total_pages(soup: BeautifulSoup) -> int:
    """v1.45: Сколько всего страниц у темы (0, если пагинации нет).

    Берём максимум из:
      • номеров в nav.pageNav .pageNav-page a;
      • input.js-pageJumpPage (атрибут max);
      • шаблона data-page-url=".../page-%page%" + max.
    Это нужно, чтобы в лог попадало «страница N из M» и было видно обрыв.
    """
    if soup is None:
        return 0
    pages = []
    for a in soup.select("nav.pageNav .pageNav-page a, .pageNav .pageNav-page a"):
        href = a.get("href") or ""
        pages.append(_page_number_of(href))
        txt = a.get_text(strip=True)
        if txt.isdigit():
            pages.append(int(txt))
    for inp in soup.select("input.js-pageJumpPage, .js-pageJumpPage"):
        try:
            pages.append(int(inp.get("max") or 0))
        except Exception:
            pass
        try:
            pages.append(int(inp.get("value") or 0))
        except Exception:
            pass
    for el in soup.select("[data-page-url]"):
        try:
            pages.append(int(el.get("data-max") or 0))
        except Exception:
            pass
    pages = [x for x in pages if x and x > 0]
    return max(pages) if pages else 0


def next_page_url(soup: BeautifulSoup, current_url: str):
    """v1.52: Следующая страница (темы или раздела) с fallback-ами.

    1. a.pageNav-jump--next / a[rel=next]  — штатный XenForo;
    2. минимальный номер из nav.pageNav, который больше текущего;
    3. data-page-url + шаблон %page% — если разметка нестандартная.

    ВАЖНО: `current_url` — это URL ТЕКУЩЕЙ страницы, а не корень раздела.
    Раньше сюда передавали корень, «текущей» всегда считалась страница 1,
    и на последней странице fallback снова выбирал страницу 2 —
    получался цикл 1→3→1. Возвращает None, если следующей страницы нет.
    """
    if soup is None:
        return None

    current = _page_number_of(current_url)
    total = thread_total_pages(soup)

    def _valid(nxt: str) -> bool:
        """v1.45.1: только ВПЕРЁД и не дальше последней страницы.

        Без этой проверки на последней странице fallback брал минимальный
        номер из пагинации (4) и уходил в бесконечный цикл 4→5→6→4…
        """
        n = _page_number_of(nxt)
        if n <= current:
            return False
        if total and n > total:
            return False
        return True

    for sel in ("a.pageNav-jump--next", 'a[rel="next"]'):
        t = soup.select_one(sel)
        if t and t.get("href"):
            nxt = urljoin(current_url, t["href"])
            if _valid(nxt):
                return nxt

    # Fallback 2: собрать все ссылки пагинации и взять минимальную > текущей
    page_links = []
    for a in soup.select("nav.pageNav a, .pageNav a"):
        href = (a.get("href") or "").strip()
        if not href or "page-" not in href:
            continue
        full = urljoin(current_url, href)
        # v1.52: подходит и тема (/threads/), и раздел (/forums/).
        if urlparse(full).netloc != urlparse(current_url).netloc:
            continue
        n = _page_number_of(full)
        if _valid(full):
            page_links.append((n, full))
    if page_links:
        page_links.sort(key=lambda x: x[0])
        return page_links[0][1]

    # Fallback 3: шаблон перехода на страницу из разметки XenForo
    for el in soup.select("[data-page-url]"):
        tpl = el.get("data-page-url") or ""
        if "%page%" not in tpl:
            continue
        if total > current:
            nxt = urljoin(current_url, tpl.replace("%page%", str(current + 1)))
            if _valid(nxt):
                return nxt

    return None


def collect_threads(http: HttpClient, forum_url: str, max_pages: int = 10000):
    base = base_of(forum_url)
    threads, url, page = [], forum_url, 1
    visited = {norm_url(forum_url)}
    while url and page <= max_pages:
        html = http.get(url)
        if not html:
            break
        soup = BeautifulSoup(html, BS_PARSER)
        threads += extract_threads(soup, base)
        nxt = next_page_url(soup, url)
        if not nxt or norm_url(nxt) in visited:
            break
        visited.add(norm_url(nxt))
        url = nxt
        page += 1
    seen, uniq = set(), []
    for t in threads:
        k = t["url"].rstrip("/")
        if k not in seen:
            seen.add(k)
            uniq.append(t)
    return uniq


def iter_image_blocks(blocks: list, path=()):
    """v1.45: Рекурсивный обход блоков (спойлеры/цитаты/контейнеры).

    Возвращает пары (путь_до_блока, блок-картинка). Путь — список индексов,
    по которому можно добраться до картинки в любой момент (см. ocr_worker).
    """
    for i, b in enumerate(blocks or []):
        if not isinstance(b, dict):
            continue
        if b.get("type") == "image":
            yield list(path) + [i], b
        elif isinstance(b.get("blocks"), list):
            yield from iter_image_blocks(b.get("blocks"), tuple(path) + (i,))


def merge_ocr_into_posts(posts: list, payload: dict) -> int:
    """v1.46: переносит уже распознанный OCR из payload в posts.

    Сопоставление — по (post_id, путь до блока). Нужно при пересохранении
    каркаса JSON: пока шёл обход следующих страниц, OCR-потоки могли уже
    дописать текст в файл, и его нельзя затереть плейсхолдером.
    Возвращает число перенесённых блоков.
    """
    ocr_map = {}
    for _p in (payload or {}).get("posts", []) or []:
        if not isinstance(_p, dict):
            continue
        _pid = _p.get("post_id")
        for _bp, _b in iter_image_blocks(_p.get("blocks", [])):
            if isinstance(_b, dict) and _b.get("ocr_text"):
                ocr_map[(_pid, tuple(_bp))] = _b["ocr_text"]
    if not ocr_map:
        return 0
    moved = 0
    for _p in posts or []:
        if not isinstance(_p, dict):
            continue
        _pid = _p.get("post_id")
        for _bp, _b in iter_image_blocks(_p.get("blocks", [])):
            _t = ocr_map.get((_pid, tuple(_bp)))
            if _t and not _b.get("ocr_text"):
                _b["ocr_text"] = _t
                _b.pop("ocr_pending", None)
                moved += 1
    return moved


def get_block_by_path(blocks: list, path: list):
    """v1.45: Список блоков-контейнеров, в котором лежит block_path[-1]."""
    node_blocks = blocks or []
    for idx in (path or [])[:-1]:
        if 0 <= idx < len(node_blocks) and isinstance(node_blocks[idx], dict):
            node_blocks = node_blocks[idx].get("blocks", []) or []
        else:
            return None
    return node_blocks


def extract_posts(soup: BeautifulSoup, base: str = ""):
    out = []
    for a in soup.select("article.message, .js-post, .message--post"):
        # v1.42: Идентификатор поста (post_id) для дедупликации и слияния
        post_id = ""
        dc = a.get("data-content") or ""
        m_dc = re.search(r'post-(\d+)', dc)
        if m_dc:
            post_id = f"post-{m_dc.group(1)}"
        else:
            aid = a.get("id") or ""
            m_id = re.search(r'post-(\d+)', aid)
            if m_id:
                post_id = f"post-{m_id.group(1)}"
            else:
                a_link = a.select_one(".message-attribution-opposite a, .message-attribution-main a")
                if a_link and a_link.get("href"):
                    m_href = re.search(r'posts?/(\d+)', a_link["href"])
                    if m_href:
                        post_id = f"post-{m_href.group(1)}"

        author = "—"
        for sel in (".message-name .username", ".username", "[itemprop='name']"):
            t = a.select_one(sel)
            if t:
                author = t.get_text(strip=True)
                break

        date = ""
        t = a.select_one("time")
        if t:
            date = t.get("title") or t.get("datetime") or t.get_text(strip=True)

        body = (a.select_one(".message-body .bbWrapper")
                or a.select_one(".bbWrapper")
                or a.select_one(".message-body"))
        if not body:
            continue

        # v1.39: Сбор всех ссылок на темы и посты (/threads/ и /posts/<id>/) из <a> тегов
        raw_thread_links = []
        for tag_a in body.find_all("a"):
            href = (tag_a.get("href") or "").strip()
            if href:
                full_href = urljoin(base, href) if base else href
                low_href = full_href.lower()
                if "/threads/" in low_href or "/posts/" in low_href:
                    raw_thread_links.append(full_href)

        blocks = body_to_blocks(body, base=base)
        if blocks:
            post_dict = {"author": author, "date": date, "blocks": blocks}
            if post_id:
                post_dict["post_id"] = post_id
                # v1.45: постоянная ссылка на пост (для повторного парсинга
                # конкретного сообщения и точной дедупликации)
                permalink = a.select_one('a[href*="/post-"]')
                if permalink and permalink.get("href"):
                    post_dict["post_url"] = urljoin(base, permalink["href"]).split("#")[0]
            if raw_thread_links:
                post_dict["thread_links"] = raw_thread_links
            out.append(post_dict)

    return out

def _extract_real_image_url(src: str, data_url: str, data_src: str, data_original: str, base: str) -> str:
    """
    Извлекает реальный URL изображения, учитывая XenForo-прокси и data-атрибуты.
    Приоритет источников:
      1. data-url        — самый надёжный (прямая ссылка)
      2. data-original   — lazy-load оригинал
      3. data-src        — lazy-load
      4. src с proxy.php — извлекаем параметр image=
      5. обычный src
    """
    from urllib.parse import parse_qs

    candidates = []

    # 1. data-url — прямая ссылка (XenForo всегда её ставит)
    if data_url:
        candidates.append(data_url)

    # 2. data-original / data-src
    if data_original:
        candidates.append(data_original)
    if data_src:
        candidates.append(data_src)

    # 3. src с proxy.php?image=...
    if src and "proxy.php" in src:
        try:
            parsed = urlparse(src)
            qs = parse_qs(parsed.query)
            if "image" in qs and qs["image"]:
                candidates.append(qs["image"][0])
        except Exception:
            pass

    # 4. Обычный src (если не прокси)
    if src and "proxy.php" not in src:
        candidates.append(src)

    # Возвращаем первый валидный абсолютный URL
    for c in candidates:
        if not c:
            continue
        # v1.45: в HTML ссылки приходят как ...&amp;imw=512 — без раскодирования
        # получался битый URL картинки (и OCR/загрузка падали).
        try:
            c = html_lib.unescape(c)
        except Exception:
            pass
        c = c.strip()
        if not c:
            continue
        if base:
            c = urljoin(base, c)
        if c.startswith("http://") or c.startswith("https://") or c.startswith("//"):
            return c
        # Если base не помог — пробуем добавить базовый URL форума
        if c.startswith("/"):
            return urljoin(FORUM_BASE_URL, c)
    return ""


def extract_single_image_block(el, base: str = ""):
    cls = el.get("class", [])
    cls_txt = " ".join(cls).lower()
    if any(x in cls_txt for x in (
        "smilie", "emoji", "bbcode-smiley", "smiley", "mce-emoticon"
    )):
        return None

    try:
        w = int(el.get("width") or 0)
        h = int(el.get("height") or 0)
        if 0 < w <= 40 and 0 < h <= 40:
            return None
    except Exception:
        pass

    src           = (el.get("src")           or "").strip()
    data_url      = (el.get("data-url")      or "").strip()
    data_src      = (el.get("data-src")      or "").strip()
    data_original = (el.get("data-original") or "").strip()
    alt           = (el.get("alt")           or "").strip()

    real_url = _extract_real_image_url(
        src, data_url, data_src, data_original, base
    )

    if real_url:
        if real_url.startswith("//"):
            real_url = "https:" + real_url
        return {
            "type": "image",
            "src": real_url.split("#")[0],
            "alt": alt,
            "original_src": src,
        }

    if alt and 1 < len(alt) < 200:
        return {"type": "paragraph", "text": f"[ALT: {alt}]"}

    return None


# v1.54: теги-контейнеры, которые всегда начинают новый абзац.
# Без этого соседние <div>/<p> сливались в одну строку («…задержанияСтатья 15 …»).
BLOCK_CONTAINER_TAGS = {
    "div", "p", "section", "article", "aside", "main", "header", "footer",
    "figure", "figcaption", "blockquote", "address", "details", "summary",
}


def body_to_blocks(body: Tag, base: str = ""):
    """
    v1.38: Собирает блоки контента сообщения, сохраняя связность инлайн-текста.
    В XenForo абзацы формируются инлайн-потоками (текст, ссылки <a>, форматирование <b>/<i>/<span>),
    разделёнными тегами <br/> и блочными тегами (заголовки, цитаты, спойлеры, таблицы).
    Гиперссылки не разрывают предложение на отдельные строки, а встраиваются непосредственно
    в текст фразы в формате: «текст ссылки (URL)».
    """
    blocks = []
    curr_line_parts = []
    curr_line_links = []
    curr_line_images = []

    def flush_line():
        nonlocal curr_line_parts, curr_line_links, curr_line_images
        text = "".join(curr_line_parts).strip()
        curr_line_parts = []
        links = list(curr_line_links)
        curr_line_links = []
        images = list(curr_line_images)
        curr_line_images = []

        text = re.sub(r"[\u200b\u200c\u200d\u200e\u200f\ufeff]", "", text)
        text = re.sub(r"[ \t]+", " ", text).strip()

        if text:
            b = {"type": "paragraph", "text": text}
            if links:
                b["link_url"] = links[0]
                b["link_text"] = links[0]
                if len(links) > 1:
                    b["links"] = links
            blocks.append(b)

        for img in images:
            blocks.append(img)

    def walk_inline(node):
        if isinstance(node, NavigableString):
            curr_line_parts.append(str(node))
            return
        if not isinstance(node, Tag):
            return
        tag = node.name.lower()
        if tag in ("script", "style", "noscript"):
            return
        if tag == "br":
            flush_line()
            return
        if tag == "img":
            img_b = extract_single_image_block(node, base=base)
            if img_b:
                curr_line_images.append(img_b)
            return
        if tag == "a":
            img_inside = node.find("img")
            if img_inside:
                img_b = extract_single_image_block(img_inside, base=base)
                if img_b:
                    curr_line_images.append(img_b)
                    return
            href = (node.get("href") or "").strip()
            link_text = node.get_text(strip=True)
            if base and href:
                href = urljoin(base, href)
            if href.startswith("//"):
                href = "https:" + href
            if not link_text and not href:
                return
            if not link_text and href.startswith("#"):
                return
            if not link_text:
                curr_line_parts.append(href)
                curr_line_links.append(href)
            elif link_text == href or not href:
                curr_line_parts.append(link_text)
                if href:
                    curr_line_links.append(href)
            else:
                curr_line_parts.append(f"{link_text} ({href})")
                curr_line_links.append(href)
            return

        for ch in node.children:
            walk_inline(ch)

    for ch in body.children:
        if isinstance(ch, Tag):
            tag = ch.name.lower()
            cls = ch.get("class", [])
            cls_txt = " ".join(cls).lower()

            if tag in ("script", "style", "noscript"):
                continue
            if tag == "br":
                flush_line()
                continue
            if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
                flush_line()
                h_text = ch.get_text(strip=True)
                h_text = re.sub(r"[\u200b\u200c\u200d\u200e\u200f\ufeff]", "", h_text).strip()
                if h_text:
                    blocks.append({"type": "heading", "text": h_text})
                continue
            if tag == "hr":
                flush_line()
                blocks.append({"type": "divider"})
                continue
            if tag in ("code", "pre"):
                flush_line()
                c_text = ch.get_text()
                if c_text:
                    blocks.append({"type": "code", "text": c_text})
                continue
            if tag in ("ul", "ol"):
                flush_line()
                for li in ch.select("li"):
                    li_parts = []
                    li_links = []

                    def _walk_li(el):
                        if isinstance(el, NavigableString):
                            li_parts.append(str(el))
                            return
                        if not isinstance(el, Tag):
                            return
                        t_name = el.name.lower()
                        if t_name in ("script", "style", "noscript"):
                            return
                        if t_name == "br":
                            li_parts.append(" ")
                            return
                        if t_name == "a":
                            h = (el.get("href") or "").strip()
                            lt = el.get_text(strip=True)
                            if base and h:
                                h = urljoin(base, h)
                            if h.startswith("//"):
                                h = "https:" + h
                            if not lt and not h:
                                return
                            if not lt and h.startswith("#"):
                                return
                            if not lt:
                                li_parts.append(h)
                                li_links.append(h)
                            elif lt == h or not h:
                                li_parts.append(lt)
                                if h:
                                    li_links.append(h)
                            else:
                                li_parts.append(f"{lt} ({h})")
                                li_links.append(h)
                            return
                        for child in el.children:
                            _walk_li(child)

                    _walk_li(li)
                    li_txt = re.sub(r"[​‌‍‎‏﻿]", "", "".join(li_parts))
                    li_txt = re.sub(r"[ 	]+", " ", li_txt).strip()
                    if li_txt:
                        b_li = {"type": "list_item", "text": li_txt}
                        if li_links:
                            b_li["link_url"] = li_links[0]
                            b_li["link_text"] = li_links[0]
                            if len(li_links) > 1:
                                b_li["links"] = li_links
                        blocks.append(b_li)
                continue
            if tag == "table":
                flush_line()
                rows = []
                for tr in ch.select("tr"):
                    cells = [td.get_text(strip=True) for td in tr.select("td, th")]
                    if any(cells):
                        rows.append(cells)
                if rows:
                    blocks.append({"type": "table", "rows": rows})
                continue
            if any("spoiler" in c.lower() for c in cls):
                flush_line()
                ct = ch.select_one(".bbCodeBlock-title, .bbCodeSpoiler-button")
                cc = ch.select_one(".bbCodeBlock-content, .bbCodeSpoiler-content")
                blocks.append({
                    "type": "spoiler",
                    "title": ct.get_text(strip=True) if ct else "Спойлер",
                    "blocks": body_to_blocks(cc, base=base) if cc else [],
                })
                continue
            if any("quote" in c.lower() for c in cls):
                flush_line()
                ct = ch.select_one(".bbCodeBlock-title")
                cc = ch.select_one(".bbCodeBlock-content")
                blocks.append({
                    "type": "quote",
                    "author": ct.get_text(strip=True) if ct else "",
                    "blocks": body_to_blocks(cc, base=base) if cc else [],
                })
                continue

            has_blocks = bool(ch.find(["h1", "h2", "h3", "h4", "h5", "h6", "table", "hr", "ul", "ol", "code", "pre", "blockquote"]))
            # v1.54: блочные контейнеры — это границы абзаца.
            # Раньше <div>/<p> без вложенных «блочных» тегов уходили в walk_inline(),
            # поэтому соседние абзацы склеивались без разделителя:
            # «Глава III. Процесс задержанияСтатья 15 Задержание».
            if has_blocks or tag in BLOCK_CONTAINER_TAGS:
                flush_line()
                sub = body_to_blocks(ch, base=base)
                blocks.extend(sub)
                continue

        walk_inline(ch)

    flush_line()
    return blocks


def el_to_blocks(el, base: str = ""):
    """Обратная совместимость: преобразует отдельный элемент в список блоков."""
    if isinstance(el, NavigableString):
        t = str(el).strip()
        return {"type": "paragraph", "text": t} if t else None

    if not isinstance(el, Tag):
        return None

    container = Tag(name="div")
    container.append(el)
    return body_to_blocks(container, base=base)





def parse_thread_content(http: HttpClient, thread: dict, first_post_only: bool, max_pages: int = 10000,
                         emitter=None, parent_id=None, initial_html=None, single_page_only: bool = False,
                         on_page=None, end_page=None):
    base = base_of(thread["url"])
    posts, url = [], thread["url"]
    em = emitter
    pid = parent_id
    created_date = ""
    fail_count = 0

    # Определение начального номера страницы из URL (например, /page-50)
    page_m = re.search(r'/page-(\d+)', url.split('?')[0].split('#')[0])
    current_page_num = int(page_m.group(1)) if page_m else 1
    pages_processed = 0
    # v1.45: защита от зацикливания пагинации и учёт общего числа страниц
    visited_pages = set()
    total_pages = 0

    while url and pages_processed < max_pages:
        _t_fetch = time.monotonic()
        # v1.45.1: номер страницы и ключ дедупликации берём из РЕАЛЬНОГО URL.
        # Раньше номер инкрементировался, а next_page_url() звался с корнем
        # сайта — из-за этого на последней странице цикл уходил на page-4.
        current_page_num = _page_number_of(url)
        # v1.56: «Выборочно» — прямая ссылка с диапазоном страниц «с N по M».
        if end_page and current_page_num > int(end_page):
            break
        _page_key = (norm_thread_url(url), current_page_num)
        if _page_key in visited_pages:
            break
        visited_pages.add(_page_key)

        s_page = None
        if em and pid:
            s_page = em.step_added(pid, f"Загрузка страницы {current_page_num}", "🌐")
            em.step_state(s_page, "running")

        if initial_html and pages_processed == 0:
            html = initial_html
            initial_html = None

            if not html or not html_ok(html):
                fail_count += 1

                if em and s_page:
                    em.step_state(s_page, "error", "недоступно")

                if fail_count >= 3:
                    return {
                        "title": thread["title"],
                        "url": thread["url"],
                        "posts": posts,
                        "ok": False,
                        "created_date": created_date
                    }

                time.sleep(8.0 * fail_count + random.uniform(3.0, 10.0))
                continue

            fail_count = 0

            if em and s_page:
                size_kb = len(html) // 1024
                em.step_state(s_page, "done", f"{size_kb} КБ")
        else:
            html = http.get(url, retries=2, emitter=em, parent_id=s_page)

            if not html or not html_ok(html):
                fail_count += 1

                if em and s_page:
                    em.step_state(s_page, "error", "недоступно")

                if fail_count >= 3:
                    return {
                        "title": thread["title"],
                        "url": thread["url"],
                        "posts": posts,
                        "ok": False,
                        "created_date": created_date
                    }

                time.sleep(8.0 * fail_count + random.uniform(3.0, 10.0))
                continue

            fail_count = 0

            if em and s_page:
                size_kb = len(html) // 1024
                em.step_state(s_page, "done", f"{size_kb} КБ")

        # v1.46.1: фактическое время загрузки страницы (без пауз) — видно в логе
        try:
            get_logger().debug(f"page {current_page_num}: получено за {time.monotonic() - _t_fetch:.1f}с")
        except Exception:
            pass

        if current_page_num == 1 and not created_date:
            created_date = extract_thread_creation_date(html)

        soup = BeautifulSoup(html, BS_PARSER)
        if current_page_num == 1 or not thread.get("title") or thread.get("title").startswith("Связанная тема:"):
            try:
                real_h1 = page_title(soup)
                if real_h1:
                    thread["title"] = real_h1
            except Exception:
                pass
        if not total_pages:
            total_pages = thread_total_pages(soup)

        page_posts = extract_posts(soup, base=url)
        posts += page_posts
        pages_processed += 1

        # v1.46: конвейер — отдаём страницу сразу, не дожидаясь конца темы.
        # Колбэк может вернуть True, чтобы остановить обход (например, abort).
        if callable(on_page):
            try:
                _stop = on_page({
                    "url": url,
                    "page_num": current_page_num,
                    "total_pages": total_pages,
                    "page_posts": page_posts,
                    "soup": soup,
                    "thread": thread,
                })
            except Exception as _e:
                get_logger().warning(f"on_page callback error: {_e}")
                _stop = False
            if _stop:
                break

        if em and s_page:
            em.step_state(s_page, "ok",
                          f"{len(page_posts)} пост. · стр. {current_page_num}"
                          + (f"/{total_pages}" if total_pages else ""))

        if em and s_page:
            em.step_metric(s_page, "detail", f"{len(page_posts)} {plural(len(page_posts), 'пост', 'поста', 'постов')}")

        if first_post_only and posts:
            break

        if single_page_only:
            # v1.42: Режим парсинга только указанной страницы темы
            break

        url = next_page_url(soup, url)

    return {
        "title": thread["title"],
        "url": thread["url"],
        "posts": posts,
        "ok": True,
        "created_date": created_date,
        # v1.45: диагностика полноты — сколько страниц реально обработано
        "pages_processed": pages_processed,
        "total_pages": total_pages,
    }


class Node:
    def __init__(self, url: str, title: str):
        self.url = url
        self.title = title
        self.children = []
        self.thread_count = 0
        self.threads = []
        self.mark = None
        self.thread_checks = {}   # {thread_url: bool} — выбор отдельных тем

    def to_dict(self):
        return {
            "url": self.url,
            "title": self.title,
            "thread_count": self.thread_count,
            "threads": self.threads,
            "mark": self.mark,
            "thread_checks": self.thread_checks,
            "children": [c.to_dict() for c in self.children],
        }

    @staticmethod
    def from_dict(d):
        n = Node(d["url"], d["title"])
        n.thread_count = d.get("thread_count", 0)
        n.threads = d.get("threads", [])
        n.mark = d.get("mark")
        n.thread_checks = d.get("thread_checks", {})
        n.children = [Node.from_dict(c) for c in d.get("children", [])]
        return n


def flatten_nodes(roots):
    out = []

    def walk(lst):
        for n in lst:
            out.append(n)
            walk(n.children)

    walk(roots)
    return out


def find_marked_nodes(roots, mark):
    found = []

    def walk(n):
        if n.mark == mark:
            found.append(n)
        for c in n.children:
            walk(c)

    for r in roots or []:
        walk(r)
    return found


def gather_subtree_threads(node: Node, is_checked=None):
    """
    Собирает темы из поддерева узла (включая сам узел).
    Если is_checked передан — темы узла добавляются только если is_checked(n) == True,
    но спуск в дочерние узлы происходит всегда (у вложенного раздела может быть своя галочка).
    """
    result = []
    seen = set()

    def walk(n):
        if is_checked is None or is_checked(n):
            for t in n.threads:
                k = t["url"].rstrip("/")
                if k not in seen:
                    seen.add(k)
                    result.append((n, t))
        for c in n.children:
            walk(c)

    walk(node)
    return result

def _merge_key(u: str) -> str:
    """Ключ слияния: якоря /#... — точным URL, остальное — norm_url.

    v1.16: раньше все якорные категории схлопывались norm_url() в один ключ "/"
    и при слиянии получали пометки одного произвольного якоря.
    """

    u = (u or "").strip()
    if u.startswith("#") or u.startswith("/#"):
        return u.lower().rstrip("/")
    return norm_url(u)


def _index_nodes_by_url(nodes):
    """Плоский индекс url → Node по всему дереву (для быстрого поиска при merge)."""
    idx = {}
    def walk(n):
        idx[_merge_key(n.url)] = n
        for c in n.children:
            walk(c)
    for n in nodes or []:
        walk(n)
    return idx


def merge_thread_posts(existing_posts: list, new_posts: list) -> list:
    """
    v1.42: Слияние списков постов темы с дедупликацией по post_id (или author+date).
    Сохраняет существующий порядок постов и обновляет/добавляет новые посты.
    """
    seen_ids = set()
    post_index_map = {}
    merged = []

    for idx, p in enumerate(existing_posts or []):
        p_id = p.get("post_id") or f"{p.get('author', '')}_{p.get('date', '')}"
        seen_ids.add(p_id)
        post_index_map[p_id] = len(merged)
        merged.append(dict(p))

    for p in new_posts or []:
        p_id = p.get("post_id") or f"{p.get('author', '')}_{p.get('date', '')}"
        if p_id in post_index_map:
            # Обновляем существующий пост новыми данными
            merged[post_index_map[p_id]] = dict(p)
        else:
            merged.append(dict(p))
            post_index_map[p_id] = len(merged) - 1

    return merged


def merge_preserve_state(new_nodes: list, old_nodes: list):
    """
    Переносит mark / thread_checks / threads из старого дерева в новое (по URL).
    Если у нового узла ещё нет детей (Этап 1 их не парсит), а в старом дереве
    у этого узла уже было поддерево (после Этапа 2) — переносим поддерево
    целиком, ничего не теряя.
    """
    old_idx = _index_nodes_by_url(old_nodes)

    def walk(n: Node):
        old = old_idx.get(_merge_key(n.url))
        if old:
            n.mark = old.mark
            n.thread_checks = dict(old.thread_checks)
            if not n.threads and old.threads:
                n.threads = old.threads
                n.thread_count = old.thread_count
            if not n.children and old.children:
                n.children = old.children
                return  # поддерево уже старое и корректное — глубже не лезем
        for c in n.children:
            walk(c)

    for n in new_nodes or []:
        walk(n)


def compute_content_checksum(data: dict) -> str:
    """
    Контрольная сумма по фактическому содержимому темы (посты/блоки),
    а не по сырому HTML. Не зависит от счётчиков просмотров, рекламы,
    времени визита и прочей динамики — только реальный текст постов.
    """
    try:
        payload = json.dumps(data.get("posts", []), ensure_ascii=False, sort_keys=True)
    except Exception:
        payload = str(data.get("posts", []))
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def _diff_meta_fallback(old_posts: list, new_posts: list) -> list:
    """Диагностика, когда посты отличаются, а построчных diff нет (v1.17).

    Такое бывает при смене автора/даты, URL картинок, пробелов: checksum
    видит разницу, а нормализованные строки совпадают. Возвращает поясняющие
    строки, чтобы тема не помечалась загадочным «0 изм.».
    """
    out = []
    if len(old_posts) != len(new_posts):
        out.append(f"    МЕТА: постов: {len(old_posts)} → {len(new_posts)} (текст совпал)")
        return out
    for i, (op, np_) in enumerate(zip(old_posts, new_posts)):
        if not isinstance(op, dict) or not isinstance(np_, dict):
            if op != np_:
                out.append(f"[Пост #{i+1}] МЕТА: техническое изменение (текст совпал)")
            continue
        if op == np_:
            continue
        marks = []
        if (op.get("author") or "") != (np_.get("author") or ""):
            marks.append(f"автор: «{op.get('author', '?')}» → «{np_.get('author', '?')}»")
        if (op.get("date") or "") != (np_.get("date") or ""):
            marks.append(f"дата: «{op.get('date', '?')}» → «{np_.get('date', '?')}»")
        ob, nb = op.get("blocks", []), np_.get("blocks", [])
        if isinstance(ob, list) and isinstance(nb, list) and len(ob) != len(nb):
            marks.append(f"блоков: {len(ob)} → {len(nb)}")
        elif isinstance(ob, list) and isinstance(nb, list):
            osrc = sorted(b.get("src", "") for b in ob
                          if isinstance(b, dict) and b.get("type") == "image")
            nsrc = sorted(b.get("src", "") for b in nb
                          if isinstance(b, dict) and b.get("type") == "image")
            if osrc != nsrc:
                marks.append(f"картинки: состав изменился ({len(osrc)} → {len(nsrc)})")
        if marks:
            out.append(f"[Пост #{i+1}] МЕТА: " + "; ".join(marks))
        else:
            out.append(f"[Пост #{i+1}] МЕТА: техническое изменение (текст совпал)")
    if not out:
        out.append("    МЕТА: техническое изменение структуры (текст совпал)")
    return out


def diff_thread_blocks(old_data: dict, new_data: dict) -> list:
    """Построчный diff двух версий темы. Возвращает список строк для отчёта/docx."""
    old_posts = old_data.get("posts", []) if old_data else []
    new_posts = new_data.get("posts", []) if new_data else []
    out = []
    for i in range(max(len(old_posts), len(new_posts))):
        old_p = old_posts[i] if i < len(old_posts) else None
        new_p = new_posts[i] if i < len(new_posts) else None
        if old_p is None:
            out.append(f"[Пост #{i+1}] ДОБАВЛЕН (автор: {new_p.get('author','?')})")
            continue
        if new_p is None:
            out.append(f"[Пост #{i+1}] УДАЛЁН (был автор: {old_p.get('author','?')})")
            continue
        old_lines = blocks_to_lines(old_p.get("blocks", []))
        new_lines = blocks_to_lines(new_p.get("blocks", []))
        if old_lines == new_lines:
            continue
        chunk = [f"[Пост #{i+1}, автор: {new_p.get('author','?')}] изменения:"]
        sm = difflib.SequenceMatcher(None, old_lines, new_lines)
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                continue
            if tag == "replace":
                chunk.append(f"    БЫЛО:  {' | '.join(old_lines[i1:i2])}")
                chunk.append(f"    СТАЛО: {' | '.join(new_lines[j1:j2])}")
            elif tag == "delete":
                chunk.append(f"    УДАЛЕНО: {' | '.join(old_lines[i1:i2])}")
            elif tag == "insert":
                chunk.append(f"    ДОБАВЛЕНО: {' | '.join(new_lines[j1:j2])}")
        if len(chunk) > 1:
            out.extend(chunk)
    if not out and (old_posts != new_posts):
        # v1.17: checksum различается, а строковых diff нет — поясняем.
        out.extend(_diff_meta_fallback(old_posts, new_posts))
    return out

# ── v1.17: журнал изменений тем ──────────────────────────────────
HISTORY_TS_FMT = "%Y-%m-%d %H:%M:%S"
HISTORY_KIND_ICON = {"new": "🆕", "changed": "♻️", "found": "🔎", "gone": "⚠"}
HISTORY_KIND_LABEL = {
    "new": "Первый парсинг",
    "changed": "Изменилась",
    "found": "Найдена при Этапе 2",
    "gone": "Исчезла из раздела",
}


def history_now_ts() -> str:
    return datetime.now().strftime(HISTORY_TS_FMT)


def history_path(project_dir) -> Path:
    return Path(project_dir) / HISTORY_FILE


def load_history(project_dir) -> dict:
    """Читает history.json. Отсутствует/бит — пустой журнал."""
    try:
        p = history_path(project_dir)
        if not p.exists():
            return {"topics": {}}
        data = json.loads(p.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("topics"), dict):
            return data
        if isinstance(data, dict):
            return {"topics": data}
    except Exception:
        pass
    return {"topics": {}}


def save_history(project_dir, data: dict) -> bool:
    try:
        history_path(project_dir).write_text(
            json.dumps(data or {"topics": {}}, ensure_ascii=False, indent=1),
            encoding="utf-8",
        )
        return True
    except Exception:
        return False


def _history_sig(kind: str, checksum: str) -> str:
    return f"{kind}|{checksum or ''}"


def history_append(data: dict, url: str, kind: str, title: str = "",
                   section: str = "", checksum: str = "", diff=None,
                   ts: str = None, first_url: str = "", scopes=None) -> bool:
    """Добавляет событие в журнал. False — дубль (не добавлено).

    Дедуп: подряд два одинаковых события (вид + checksum) не пишутся.
    Ограничения: событий на тему — HISTORY_MAX_EVENTS (старые вытесняются),
    строк diff — HISTORY_MAX_DIFF_LINES, длина строки — HISTORY_MAX_LINE_LEN.
    """
    try:
        key = norm_thread_url(url or "")
    except Exception:
        key = (url or "").strip().lower()
    if not key:
        return False
    if not isinstance(data, dict):
        return False
    topics = data.setdefault("topics", {})
    t = topics.setdefault(key, {"title": "", "url": "", "updated": "", "events": [], "scopes": []})
    if scopes:
        # v1.27: свежие слои ЗАМЕНЯЮТ накопленные (раньше только добавлялись,
        # и случайно записанный «general» оставался в «Общих» навсегда).
        fresh = []
        for _s in scopes:
            _s = str(_s or "").strip()
            if _s and _s not in fresh:
                fresh.append(_s)
        if fresh:
            t["scopes"] = fresh[:20]
    if title:
        t["title"] = title
    if not t.get("url"):
        t["url"] = first_url or url or ""
    sig = _history_sig(kind, checksum)
    evts = t.setdefault("events", [])
    if evts:
        last = evts[-1] or {}
        if _history_sig(last.get("kind", ""), last.get("checksum", "")) == sig:
            return False
    lines = []
    for ln in (diff or [])[:HISTORY_MAX_DIFF_LINES]:
        s = str(ln)
        if len(s) > HISTORY_MAX_LINE_LEN:
            s = s[:HISTORY_MAX_LINE_LEN] + "…"
        lines.append(s)
    if diff and len(diff) > HISTORY_MAX_DIFF_LINES:
        lines.append(f"… обрезано, всего строк: {len(diff)}")
    stamp = ts or history_now_ts()
    evts.append({
        "ts": stamp, "kind": kind, "title": title or t.get("title", ""),
        "section": section or "", "checksum": checksum or "", "diff": lines,
        "scopes": [str(s) for s in (scopes or []) if str(s or "").strip()],
    })
    if len(evts) > HISTORY_MAX_EVENTS:
        del evts[:len(evts) - HISTORY_MAX_EVENTS]
    t["updated"] = stamp
    return True


def history_sorted_events(topic: dict, newest_first: bool = True) -> list:
    evts = list((topic or {}).get("events", []))
    if newest_first:
        evts.reverse()
    return evts


def history_event_segments(ev: dict) -> list:
    """Событие → [(текст, тег)] для вставки в Text (чистая функция)."""
    kind = (ev or {}).get("kind", "")
    ts = (ev or {}).get("ts", "")
    icon = HISTORY_KIND_ICON.get(kind, "•")
    label = HISTORY_KIND_LABEL.get(kind, kind)
    seg = [(f"{icon} {ts} — {label}", "h_date")]
    section = (ev or {}).get("section", "")
    if section:
        seg.append((f"    Раздел: {section}", "ctx"))
    _scopes = [s for s in ((ev or {}).get("scopes") or []) if s]
    if _scopes:
        _names = []
        for _s in _scopes:
            if _s == "general":
                _names.append("Общие правила")
            elif str(_s).startswith("server:"):
                _names.append(f"Сервер «{str(_s)[7:]}»")
            else:
                _names.append(str(_s))
        seg.append((f"    Слой: {'; '.join(_names)}", "ctx"))
    if kind == "new":
        seg.append(("    Первый парсинг темы, содержимое сохранено в кэш.", "ctx"))
    elif kind == "found":
        seg.append(("    Тема впервые найдена при сканировании (Этап 2).", "ctx"))
    elif kind == "gone":
        seg.append(("    Тема была выбрана, но не найдена при повторном сканировании.", "ctx"))
    for ln in (ev or {}).get("diff", []):
        s = str(ln)
        st = s.strip()
        if st.startswith("БЫЛО:"):
            seg.append((s, "was"))
        elif st.startswith("СТАЛО:"):
            seg.append((s, "became"))
        elif st.startswith("ДОБАВЛЕНО:"):
            seg.append((s, "add"))
        elif st.startswith("УДАЛЕНО:"):
            seg.append((s, "dlt"))
        elif st.startswith("[Пост"):
            seg.append((s, "post"))
        else:
            seg.append((s, "ctx"))
    return seg


class Scanner:
    """
    Этап 1: scan_top_level   — только главная страница, плоский список разделов
    Этап 2: scan_deep        — DFS внутрь переданных узлов, только названия тем
    """

    def __init__(self, http: HttpClient, executor: ThreadPoolExecutor,
                 abort_event: threading.Event,
                 log_cb=None, progress_cb=None, debug_cb=None,
                 emitter=None, parent_id=None, project_dir=None):
        self.http = http
        self.executor = executor
        self.abort = abort_event
        self.log = log_cb or (lambda s: None)
        self.progress = progress_cb or (lambda s: None)
        self.debug = debug_cb or (lambda s: None)
        self.emitter = emitter
        self.emitter_parent = parent_id
        self.project_dir = project_dir or SERVERS_ROOT
        self._visited = set()
        self._vlock = threading.Lock()
        self.disappeared_selected_threads = []
        self.new_threads_found = []
        # v1.52: узлы, которые по крошкам принадлежат чужому серверу —
        # после сканирования вырезаем их из дерева.
        self.foreign_nodes = []

    # ──────────────────────────────────────────────
    #  Внутренние утилиты
    # ──────────────────────────────────────────────

    def _try_visit(self, url: str) -> bool:
        key = norm_url(url)
        with self._vlock:
            if key in self._visited:
                return False
            self._visited.add(key)
            return True

    def _fetch_soup(self, url: str, emitter=None, parent_id=None):
        em = emitter or self.emitter
        pid = parent_id or self.emitter_parent
        attempts = 0
        max_attempts = 5

        while True:
            if self.abort.is_set():
                return None

            attempts += 1
            html = self.http.get(url, retries=2, emitter=em, parent_id=pid)

            if html and html_ok(html):
                return BeautifulSoup(html, BS_PARSER)

            if attempts >= max_attempts:
                self.log(f"    ❌ Страница недоступна после {attempts} попыток: {url}")
                return None

            wait = min(10.0 * attempts + random.uniform(5.0, 20.0), 180.0)
            self.log(f"    ⚠ Страница недоступна, повтор через {wait:.0f}с...: {url}")

            if em and pid:
                s_wait = em.step_added(pid, f"Повтор через {wait:.0f}с", "⏸")
                em.step_state(s_wait, "paused")

            time.sleep(wait)

    def _diagnose_page(self, soup: BeautifulSoup, url: str):
        """Выводит диагностику найденных ссылок на странице."""
        self.debug(f"  🔬 Диагностика страницы: {url}")

        # Считаем все ссылки по типам
        all_links = soup.find_all("a", href=True)
        forum_links   = [a for a in all_links if is_forum_href(a.get("href",""))]
        anchor_links  = [a for a in all_links if CATEGORY_ANCHOR_RE.match(a.get("href",""))]
        thread_links  = [a for a in all_links if "/threads/" in a.get("href","")]

        self.debug(f"    Всего ссылок на странице: {len(all_links)}")
        self.debug(f"    Якоря-категории (/#...):  {len(anchor_links)}")
        self.debug(f"    Форумы/категории:          {len(forum_links)}")
        self.debug(f"    Темы (/threads/):          {len(thread_links)}")

        # Показываем якорные категории — это группировщики
        if anchor_links:
            self.debug("  📌 Найденные группы (якоря):")
            for a in anchor_links[:20]:
                self.debug(f"      [{a.get('class','')}] "
                           f"'{a.get_text(strip=True)}' → {a['href']}")

        # Показываем реальные разделы
        if forum_links:
            self.debug("  📁 Найденные разделы:")
            for a in forum_links[:30]:
                self.debug(f"      '{a.get_text(strip=True)}' → {a['href']}")

        # CSS-классы на странице для отладки
        node_classes = set()
        for tag in soup.find_all(class_=True)[:200]:
            for c in tag.get("class", []):
                if any(k in c.lower() for k in ("node", "forum", "categor", "uix")):
                    node_classes.add(c)
        if node_classes:
            self.debug(f"  🎨 Классы узлов: {sorted(node_classes)}")

    def _emergency_fallback(self, soup: BeautifulSoup, base: str) -> list:
        """
        Аварийный сбор разделов если основной парсер не нашёл ничего.
        Берёт ВСЕ ссылки вида /forums/... и /categories/... с страницы.
        """
        result, seen = [], set()
        for a in soup.find_all("a", href=True):
            href = a.get("href", "")
            if CATEGORY_ANCHOR_RE.match(href):
                continue
            if not is_forum_href(href):
                continue
            u = abs_url(href, base)
            bad, _ = is_bad_url(u)
            if bad:
                continue
            t = a.get_text(strip=True)
            if not t or len(t) < 2:
                continue
            key = norm_url(u)
            if key in seen:
                continue
            seen.add(key)
            result.append((u, t))
        return result

    # ──────────────────────────────────────────────
    #  ЭТАП 1: плоский список разделов верхнего уровня
    # ──────────────────────────────────────────────

    def scan_top_level(self) -> list:
        self._visited = set()
        base = base_of(FORUM_BASE_URL)
        main_url = FORUM_BASE_URL.rstrip("/")
        em = self.emitter
        pid = self.emitter_parent
        self.log("=" * 60)
        self.log("🌐 ЭТАП 1: Загрузка главной страницы")
        self.log(f"   {main_url}")
        self.log("=" * 60)
        self.progress("Загрузка главной страницы...")
        self._try_visit(main_url)
        s_load = None
        if em and pid:
            s_load = em.step_added(pid, "Загрузка главной страницы", "🌐")
            em.step_state(s_load, "running")
        soup = self._fetch_soup(main_url, emitter=em, parent_id=s_load)
        if soup is None:
            self.log("❌ Главная страница недоступна")
            if em and s_load:
                em.step_state(s_load, "error")
            return []
        if em and s_load:
            em.step_state(s_load, "done")
        s_diag = None
        if em and pid:
            s_diag = em.step_added(pid, "Диагностика страницы", "🔬")
            em.step_state(s_diag, "running")
        self._diagnose_page(soup, main_url)
        if em and s_diag:
            em.step_state(s_diag, "done")
        s_parse = None
        if em and pid:
            s_parse = em.step_added(pid, "Парсинг категорий", "🗂")
            em.step_state(s_parse, "running")
        raw = find_subforums(soup, base, self.debug)
        if raw and isinstance(raw[0], Node):
            roots = []
            for cat_node in raw:
                if self.abort.is_set():
                    break
                self._try_visit(cat_node.url)
                for child in cat_node.children:
                    self._try_visit(child.url)
                roots.append(cat_node)
                self.log(f"  🌐 {cat_node.title} ({len(cat_node.children)} {plural(len(cat_node.children), 'подраздел', 'подраздела', 'подразделов')})")
                for child in cat_node.children:
                    self.log(f"      📁 {child.title}")
                if em and s_parse:
                    s_cat = em.step_added(s_parse, f"📌 {cat_node.title}", "📌")
                    em.step_state(s_cat, "done", f"{len(cat_node.children)} {plural(len(cat_node.children), 'подраздел', 'подраздела', 'подразделов')}")
                    for child in cat_node.children:
                        s_sub = em.step_added(s_cat, f"📁 {child.title}", "📁")
                        em.step_state(s_sub, "done")
        else:
            roots = []
            for item in raw:
                if self.abort.is_set():
                    break
                if isinstance(item, tuple):
                    url, title = item
                else:
                    continue
                if not self._try_visit(url):
                    continue
                node = Node(url, title)
                roots.append(node)
                self.log(f"  📁 {title}")
                if em and s_parse:
                    s_node = em.step_added(s_parse, f"📁 {title}", "📁")
                    em.step_state(s_node, "done")
        if em and s_parse:
            em.step_state(s_parse, "done", f"{len(roots)} категорий")
        if not roots:
            self.log("  ⚠ Разделов не найдено! Запускаю аварийный fallback...")
            s_fb = None
            if em and pid:
                s_fb = em.step_added(pid, "Аварийный fallback", "🆘")
                em.step_state(s_fb, "running")
            fallback = self._emergency_fallback(soup, base)
            for url, title in fallback:
                if not self._try_visit(url):
                    continue
                roots.append(Node(url, title))
                self.log(f"  🆘 {title}")
            if em and s_fb:
                em.step_state(s_fb, "done", f"{len(fallback)} {plural(len(fallback), 'раздел', 'раздела', 'разделов')}")
        self.log(f"\n✅ Этап 1 завершён.")
        self.log(f"   Категорий верхнего уровня: {len(roots)}")
        _tot_sub = sum(len(n.children) for n in roots)
        self.log(f"   Всего: {_tot_sub} {plural(_tot_sub, 'подраздел', 'подраздела', 'подразделов')}")
        return roots

    # ──────────────────────────────────────────────
    #  ЭТАП 2: DFS вглубь выбранных разделов
    # ──────────────────────────────────────────────

    def scan_deep(self, selected_nodes: list, owner_map=None, azb_map=None,
                  allowed_prefixes=None, server_prefixes=None) -> None:
        self.log("")
        self.log("=" * 60)
        self.log(f"🔍 ЭТАП 2: Глубокое сканирование {len(selected_nodes)} {plural(len(selected_nodes), 'раздел', 'раздела', 'разделов')}")
        self.log("=" * 60)
        _ex = [str(w) for w in (_autocheck_thread_exclude or []) if str(w or "").strip()]
        if _ex:
            self.log(f"🚫 Активные исключения ({len(_ex)}): {', '.join(_ex[:8])}{' …' if len(_ex) > 8 else ''}")
        else:
            self.log("⚠ Исключений нет — отмечаются все совпадения ключевых слов")
        total_done = [0]
        # v1.17: total — всё известное поддерево (раньше только корни → 1000%+).
        total_nodes = [sum(len(flatten_nodes([n])) for n in selected_nodes)]
        self.foreign_nodes = []
        em = self.emitter
        root_pid = self.emitter_parent

        def dfs(node: Node, depth: int, emitter_pid=None, owner=""):
            _owner = (owner_map or {}).get(id(node), owner) or ""
            _azb_date = ((azb_map or {}).get(_owner, {}) or {}).get("azb", "") or ""
            if self.abort.is_set():
                return
            indent = "  " * depth
            # v1.52: в известный ЧУЖОЙ сервер не заходим. Неизвестный
            # владелец разрешён — значит, узел выбран вручную.
            _owner_url = _owner or owner_server_url(node.url, server_prefixes or [])
            if not server_allowed(_owner_url, allowed_prefixes):
                self.log(f"{indent}⏭ Пропуск «{node.title}»: сервер не выбран для обработки")
                return
            # v1.52: пауза между разделами (окно «⏱ Скорость»)
            _td = random.uniform(SPEED["topic_min"], SPEED["topic_max"])
            if _td > 0:
                _end = time.monotonic() + _td
                while time.monotonic() < _end:
                    if self.abort.is_set():
                        return
                    time.sleep(min(0.2, max(0.0, _end - time.monotonic())))
            icons = ["📁", "📂", "📋", "📄"]
            icon = icons[min(depth, len(icons) - 1)]
            self.log(f"{indent}{icon} {node.title}")
            self.progress(f"Сканирую: {node.title[:50]}")
            s_node = None
            if em and emitter_pid:
                s_node = em.step_added(emitter_pid, f"{icon} {node.title}", "📂")
                em.step_state(s_node, "running")
            soup = self._fetch_soup(node.url, emitter=em, parent_id=s_node)
            if soup is None:
                if em and s_node:
                    em.step_state(s_node, "error", "страница недоступна")
                return
            # v1.52: вторая, надёжная проверка владельца — по крошкам страницы.
            # URL разделов плоские, поэтому дерево/префикс могут соврать;
            # крошки показывают настоящего сервера-родителя.
            _bc_owner = owner_from_page(soup, node.url, server_prefixes or [])
            if _bc_owner and not server_allowed(_bc_owner, allowed_prefixes):
                if node not in self.foreign_nodes:
                    self.foreign_nodes.append(node)
                self.log(
                    f"{indent}⏭ «{node.title}» принадлежит другому серверу "
                    f"({_bc_owner}) — не выбран для обработки, пропуск"
                )
                if em and s_node:
                    em.step_state(s_node, "skipped", "другой сервер")
                return
            if _bc_owner:
                _owner = _bc_owner
                _azb_date = ((azb_map or {}).get(_owner, {}) or {}).get("azb", "") or ""
            real = page_title(soup)
            if real:
                node.title = real
            base = base_of(node.url)
            s_subs = None
            if em and s_node:
                s_subs = em.step_added(s_node, "Поиск подразделов", "📁")
                em.step_state(s_subs, "running")
            raw_subs = find_subforums(soup, base, self.debug)
            sub_pairs = []
            for item in raw_subs:
                if isinstance(item, Node):
                    sub_pairs.append((item.url, item.title))
                elif isinstance(item, tuple):
                    sub_pairs.append(item)
            existing = {norm_url(ch.url): ch for ch in node.children}
            new_children = []
            for sf_url, sf_title in sub_pairs:
                if self.abort.is_set():
                    break
                key = norm_url(sf_url)
                if key in existing:
                    existing[key].title = sf_title
                    continue
                # v1.52: подраздел другого сервера не добавляем и не сканируем.
                if allowed_prefixes:
                    _sf_own = owner_server_url(sf_url, server_prefixes or [])
                    if not server_allowed(_sf_own, allowed_prefixes):
                        self.log(f"    ⏭ Подраздел «{sf_title}»: другой сервер — пропуск")
                        continue
                if not self._try_visit(sf_url):
                    continue
                child = Node(sf_url, sf_title)
                node.children.append(child)
                existing[key] = child
                new_children.append(child)
                total_nodes[0] += 1
            if em and s_subs:
                em.step_state(s_subs, "done", f"{len(sub_pairs)} найдено")
            s_threads = None
            if em and s_node:
                s_threads = em.step_added(s_node, "Сбор тем", "📄")
                em.step_state(s_threads, "running")
            old_threads = node.threads or []
            old_urls = {norm_thread_url(t["url"]) for t in old_threads}
            old_checked_urls = {
                u for u in old_urls
                if node.thread_checks.get(
                    next((t["url"] for t in old_threads if norm_thread_url(t["url"]) == u), ""),
                    False
                )
            }
            threads = self._collect_thread_titles(soup, base, node.url, emitter=em, parent_id=s_threads)
            new_urls = {norm_thread_url(t["url"]) for t in threads}
            thread_dates = load_thread_dates_cached(self.project_dir)
            cfg_kw = _autocheck_thread_keywords
            for t in threads:
                thr_url = t.get("url", "")
                thr_title = t.get("title", "")
                cached_date = thread_dates.get(norm_thread_url(thr_url), '')
                # v1.29: автоотметка с учётом вложенных исключений
                pol = evaluate_thread_check_policy(
                    thr_title, node.title, cached_date,
                    thread_keywords=cfg_kw,
                    exclude_words=_autocheck_thread_exclude,
                    azb_date=_azb_date
                )
                if pol["check"]:
                    node.thread_checks[thr_url] = True
                elif pol["reason"] in ("keyword_outdated", "exception_allowed_outdated"):
                    node.thread_checks[thr_url] = False
            disappeared = old_checked_urls - new_urls
            if disappeared:
                for t in old_threads:
                    if norm_thread_url(t["url"]) not in disappeared:
                        continue
                    title = t["title"]
                    self.log(
                        f"{indent}  ⚠ ВНИМАНИЕ: ранее выбранная тема пропала "
                        f"после повторного сканирования: «{title}»"
                    )
                    self.disappeared_selected_threads.append((node.title, title, t["url"]))
            appeared = new_urls - old_urls
            if appeared:
                appeared_threads = [
                    t for t in threads
                    if norm_thread_url(t["url"]) in appeared
                ]
                self.log(f"{indent}  🆕 {len(appeared_threads)} {plural(len(appeared_threads), 'новая тема', 'новые темы', 'новых тем')}")
                autochecked_count = 0
                thread_dates = load_thread_dates_cached(self.project_dir)
                cfg_kw = _autocheck_thread_keywords
                for t in appeared_threads:
                    title = t.get("title", "")
                    cached_date = thread_dates.get(norm_thread_url(t["url"]), '')
                    # v1.29: автоотметка для новых тем с учётом вложенных исключений
                    pol = evaluate_thread_check_policy(
                        title, node.title, cached_date,
                        thread_keywords=cfg_kw,
                        exclude_words=_autocheck_thread_exclude,
                        azb_date=_azb_date
                    )
                    if pol["check"]:
                        node.thread_checks[t["url"]] = True
                        autochecked_count += 1
                        if pol["reason"] == "exception_allowed":
                            self.log(f"{indent}    ✅ Автоотметка темы (разрешена в исключении): {title}")
                        else:
                            self.log(f"{indent}    ✅ Автоотметка темы: {title}")
                    elif pol["reason"] in ("keyword_outdated", "exception_allowed_outdated"):
                        node.thread_checks[t["url"]] = False
                        self.log(f"{indent}    ⏭ Пропущена (дата до фильтра): {title}")
                    elif pol["reason"] == "excluded":
                        node.thread_checks[t["url"]] = False
                        self.log(f"{indent}    ⏭ Пропущена (слово-исключение): {title}")
                    else:
                        node.thread_checks[t["url"]] = False
                        self.log(f"{indent}    + {title}")
                    self.new_threads_found.append((node.title, title, t["url"]))
                if autochecked_count:
                    self.log(
                        f"{indent}    ✅ Автоматически отмечено новых тем: "
                        f"{autochecked_count}"
                    )
            node.threads = threads
            node.thread_count = len(threads)
            autochecked_existing = 0
            unchecked_by_date = 0
            unchecked_by_exclude = 0
            thread_dates = load_thread_dates_cached(self.project_dir)
            cfg_kw = _autocheck_thread_keywords
            for t in threads:
                thr_url = t.get("url", "")
                thr_title = t.get("title", "")
                cached_date = thread_dates.get(norm_thread_url(thr_url), '')
                # v1.29: автоотметка существующих тем с учётом вложенных исключений
                pol = evaluate_thread_check_policy(
                    thr_title, node.title, cached_date,
                    thread_keywords=cfg_kw,
                    exclude_words=_autocheck_thread_exclude,
                    azb_date=_azb_date
                )
                if pol["reason"] == "excluded":
                    # Исключение бьёт всё — снимаем и старые, и ручные галочки
                    if node.thread_checks.get(thr_url, False):
                        node.thread_checks[thr_url] = False
                        unchecked_by_exclude += 1
                elif pol["reason"] in ("keyword_outdated", "exception_allowed_outdated"):
                    if node.thread_checks.get(thr_url, False):
                        node.thread_checks[thr_url] = False
                        unchecked_by_date += 1
                elif pol["check"]:
                    if not node.thread_checks.get(thr_url, False):
                        node.thread_checks[thr_url] = True
                        autochecked_existing += 1
            if autochecked_existing:
                self.log(f"{indent}    ✅ Автоотметка существующих тем по ключевым словам: {autochecked_existing}")
            if unchecked_by_date:
                self.log(f"{indent}    ⏭ Снято отметок (дата до фильтра): {unchecked_by_date}")
            if unchecked_by_exclude:
                self.log(f"{indent}    ⏭ Снято отметок (исключения): {unchecked_by_exclude}")
            if threads:
                self.log(f"{indent}  📄 Тем: {len(threads)}")
            if em and s_threads:
                em.step_state(s_threads, "done", f"{len(threads)} {plural(len(threads), 'тема', 'темы', 'тем')}")
            total_done[0] += 1
            self.progress(f"Обработано: {total_done[0]}/{total_nodes[0]}")
            if em and root_pid:
                em.step_progress(root_pid, total_done[0], total_nodes[0])
            for child in node.children:
                if self.abort.is_set():
                    break
                dfs(child, depth + 1, emitter_pid=s_node, owner=_owner)
            if em and s_node:
                em.step_state(s_node, "done", f"{len(threads)} {plural(len(threads), 'тема', 'темы', 'тем')}, {len(new_children)} {plural(len(new_children), 'новый подраздел', 'новых подраздела', 'новых подразделов')}")

        for node in selected_nodes:
            if self.abort.is_set():
                break
            self.log(f"\n▶ Начинаю раздел: «{node.title}»")
            dfs(node, depth=0, emitter_pid=root_pid,
                owner=(owner_map or {}).get(id(node), ""))
        # v1.52: вычищаем из дерева разделы чужих серверов, иначе они
        # сохраняются в структуру и «переезжают» в следующие запуски.
        if self.foreign_nodes:
            _foreign_ids = {id(n) for n in self.foreign_nodes}
            _removed = []

            def _prune(node):
                keep = []
                for ch in list(node.children or []):
                    if id(ch) in _foreign_ids:
                        _removed.append(ch)
                        continue
                    _prune(ch)
                    keep.append(ch)
                node.children = keep

            for _root in selected_nodes:
                _prune(_root)
            if _removed:
                self.log(
                    f"🧹 Убрано чужих разделов (другой сервер): {len(_removed)}"
                )
                for _n in _removed[:10]:
                    self.log(f"    ✂ {_n.title}")
        all_nodes = []
        for n in selected_nodes:
            all_nodes.extend(flatten_nodes([n]))
        self.log("")
        self.log(f"✅ Этап 2 завершён.")
        self.log(f"   Обработано: {len(all_nodes)} {plural(len(all_nodes), 'раздел', 'раздела', 'разделов')}")
        self.log(f"   Тем найдено:         {sum(n.thread_count for n in all_nodes)}")
        if self.disappeared_selected_threads:
            self.log(f"   ⚠ {len(self.disappeared_selected_threads)} {plural(len(self.disappeared_selected_threads), 'пропавшая выбранная тема', 'пропавшие выбранные темы', 'пропавших выбранных тем')}")
        if self.new_threads_found:
            self.log(f"   🆕 {len(self.new_threads_found)} {plural(len(self.new_threads_found), 'новая найденная тема', 'новые найденные темы', 'новых найденных тем')}")

    def _collect_thread_titles(self, soup: BeautifulSoup,
                               base: str, forum_url: str,
                               emitter=None, parent_id=None) -> list:
        threads = []
        seen = set()
        visited = {norm_url(forum_url)}
        cur_soup = soup
        url = forum_url
        page = 1
        em = emitter or self.emitter
        pid = parent_id or self.emitter_parent
        while cur_soup and page <= 50:
            s_page = None
            if em and pid:
                s_page = em.step_added(pid, f"Страница {page}", "📄")
                em.step_state(s_page, "running")
            page_threads = extract_threads(cur_soup, base)
            for t in page_threads:
                k = norm_url(t["url"])
                if k not in seen:
                    seen.add(k)
                    threads.append(t)
            if em and s_page:
                em.step_state(s_page, "done", f"{len(page_threads)} {plural(len(page_threads), 'тема', 'темы', 'тем')}")
            # v1.52: передаём URL ТЕКУЩЕЙ страницы (был корень раздела —
            # из-за этого на последней странице цикл возвращался на 1-ю).
            next_url = next_page_url(cur_soup, url)
            key_next = norm_url(next_url or "")
            if not next_url or next_url == url or key_next in visited:
                break
            visited.add(key_next)
            url = next_url
            page += 1
            # v1.52: пауза между страницами — из окна «⏱ Скорость».
            time.sleep(random.uniform(SPEED["page_min"], SPEED["page_max"]))
            html = self.http.get(url, emitter=em, parent_id=pid)
            if not html:
                break
            cur_soup = BeautifulSoup(html, BS_PARSER)
        return threads

def safe_name(s: str, n=90) -> str:
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", s or "")
    s = re.sub(r"\s+", " ", s).strip(" .")
    return (s[:n].rstrip() + "…" if len(s) > n else s) or "untitled"


def blocks_to_lines(blocks, ind=0, skip_text=False, skip_images=False, ocr_min=0):
    """
    Преобразует список блоков поста в список текстовых строк.

    Параметры:
        blocks:
            Список блоков.
        ind:
            Уровень вложенности. Используется только для рекурсии.
        skip_text:
            Если True — текстовые блоки пропускаются.
        skip_images:
            Если True — изображения/OCR-текст пропускаются.
        ocr_min:
            Минимальная длина распознанного текста изображения.
            Если OCR-текст короче — изображение не добавляется.
    """
    lines = []

    # Защита от некорректного формата входных данных
    if isinstance(blocks, dict):
        blocks = [blocks]
    elif not isinstance(blocks, list):
        return lines

    skip_text = bool(skip_text)
    skip_images = bool(skip_images)

    try:
        ocr_min = int(ocr_min or 0)
    except Exception:
        ocr_min = 0

    for b in blocks:
        if not isinstance(b, dict):
            continue

        t = (b.get("type") or "").strip()

        # ─────────────────────────────────────────────
        # Заголовки
        # ─────────────────────────────────────────────
        if t == "heading":
            if skip_text:
                continue

            v = (b.get("text") or "").strip()

            if v:
                _extend_text_lines(lines, v)

        # ─────────────────────────────────────────────
        # Обычные абзацы
        # ─────────────────────────────────────────────
        elif t == "paragraph":
            # Если в будущем OCR-текст будет помечаться отдельным флагом,
            # его можно будет включать даже при skip_text=True,
            # если разрешены изображения.
            is_image_text = bool(b.get("from_image") or b.get("is_ocr"))

            if skip_text and not (is_image_text and not skip_images):
                continue

            v = (b.get("text") or "").strip()

            if v:
                _extend_text_lines(lines, v)

        # ─────────────────────────────────────────────
        # Списки
        # ─────────────────────────────────────────────
        elif t == "list_item":
            if skip_text:
                continue

            v = (b.get("text") or "").strip()

            if v:
                _extend_text_lines(lines, v, prefix="- ")

        # ─────────────────────────────────────────────
        # Цитата
        #
        # Важно:
        # раньше при skip_text=True цитата пропускалась целиком,
        # из-за чего изображения внутри цитаты тоже терялись.
        # Теперь текст цитаты можно пропустить, но рекурсивно
        # обработать вложенные блоки, чтобы найти изображения.
        # ─────────────────────────────────────────────
        elif t == "quote":
            au = (b.get("author") or "").strip()

            if not skip_text:
                label = f"Цитата ({au}):" if au else "Цитата:"

                if not is_garbage_line(label):
                    lines.append(normalize_text(label))

            lines += blocks_to_lines(
                b.get("blocks", []),
                ind + 1,
                skip_text,
                skip_images,
                ocr_min
            )

        # ─────────────────────────────────────────────
        # Спойлер
        #
        # Аналогично цитате:
        # не пропускаем весь спойлер целиком, если включены изображения.
        # ─────────────────────────────────────────────
        elif t == "spoiler":
            lines += blocks_to_lines(
                b.get("blocks", []),
                ind + 1,
                skip_text,
                skip_images,
                ocr_min
            )

        # ─────────────────────────────────────────────
        # Код
        # ─────────────────────────────────────────────
        elif t == "code":
            if skip_text:
                continue

            code_text = b.get("text") or ""

            for ln in code_text.split("\n"):
                ln = ln.strip()

                if ln and not is_garbage_line(ln):
                    lines.append(normalize_text(ln))

        # ─────────────────────────────────────────────
        # Таблицы
        # ─────────────────────────────────────────────
        elif t == "table":
            if skip_text:
                continue

            rows = b.get("rows", [])

            if not isinstance(rows, list):
                continue

            for row in rows:
                if not isinstance(row, list):
                    continue

                cells = []

                for cell in row:
                    if cell is None:
                        cells.append("")
                    else:
                        cells.append(str(cell).strip())

                joined = " | ".join(cells)

                if joined and not is_garbage_line(joined):
                    lines.append(normalize_text(joined))

        # ─────────────────────────────────────────────
        # Изображения / OCR
        # ─────────────────────────────────────────────
        elif t in ("image", "image_ocr", "ocr"):
            if skip_images:
                continue

            ocr_text = (b.get("ocr_text") or "").strip()

            # Если распознавание слишком короткое — пропускаем
            if ocr_min > 0 and len(ocr_text) < ocr_min:
                continue

            if ocr_text:
                for ln in ocr_text.splitlines():
                    ln = ln.strip()

                    if ln and not is_garbage_line(ln):
                        lines.append(normalize_text(ln))

        # ─────────────────────────────────────────────
        # Разделитель
        # ─────────────────────────────────────────────
        elif t == "divider":
            continue

        # ─────────────────────────────────────────────
        # Универсальный fallback для неизвестных блоков
        # ─────────────────────────────────────────────
        else:
            # Если внутри есть вложенные блоки — обрабатываем их рекурсивно.
            # Это позволяет не терять изображения в нестандартных контейнерах.
            if isinstance(b.get("blocks"), list):
                lines += blocks_to_lines(
                    b.get("blocks", []),
                    ind + 1,
                    skip_text,
                    skip_images,
                    ocr_min
                )

            # Если это просто текстовый блок неизвестного типа
            elif not skip_text:
                v = (b.get("text") or "").strip()

                if v:
                    _extend_text_lines(lines, v)

    return lines


# ── v1.54: аудит целостности текста ──────────────────────────────────────
# Ловит то, что не видно глазами при 4 pt: пропуски в нумерации частей
# («ч. 1 → ч. 3») и повторяющиеся заголовки.
_ARTICLE_HEAD_RE = re.compile(r"^Статья\s+(\d+(?:\.\d+)*)\b(.*)$")
_PART_HEAD_RE = re.compile(r"^ч\.\s*(\d+)\b")


def audit_document_lines(lines, title: str = "") -> dict:
    """v1.54: проверяет нумерацию статей и частей в готовом документе.

    Возвращает словарь: title, articles, parts, issues (список строк).
    """
    issues = []
    articles = 0
    parts_total = 0
    seen_heads = {}
    cur_num = None
    cur_parts = []

    def close_article():
        nonlocal cur_num, cur_parts
        if cur_num is None:
            return
        uniq = []
        for n in cur_parts:
            if n not in uniq:
                uniq.append(n)
        for a, b in zip(uniq, uniq[1:]):
            if b - a > 1:
                missing = ", ".join(str(x) for x in range(a + 1, b))
                issues.append(
                    f"Статья {cur_num}: пропущена ч. {missing} (нумерация {a} → {b})")
        cur_num, cur_parts = None, []

    for raw in lines or []:
        s = (raw or "").strip()
        if not s:
            continue

        m = _ARTICLE_HEAD_RE.match(s)
        if m:
            close_article()
            cur_num = m.group(1)
            articles += 1
            head = s[:120]
            seen_heads[head] = seen_heads.get(head, 0) + 1
            if seen_heads[head] == 2:
                issues.append(f"Повтор заголовка: «{head}»")
            continue

        if cur_num is not None:
            pm = _PART_HEAD_RE.match(s)
            if pm:
                parts_total += 1
                cur_parts.append(int(pm.group(1)))

    close_article()

    return {
        "title": title,
        "articles": articles,
        "parts": parts_total,
        "issues": issues,
    }


def report_integrity_issues(title: str, stats: dict, issues: list, path=None) -> bool:
    """v1.54: дописывает замечания аудита в «Ошибки.txt» (append, без перезаписи)."""
    if not issues:
        return False
    p = Path(path) if path else (Path(SERVERS_ROOT) / "Ошибки.txt")
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        stamp = time.strftime("%Y-%m-%d %H:%M:%S")
        buf = [
            "",
            f"=== {stamp} | ЦЕЛОСТНОСТЬ ТЕКСТА v{PARSER_VERSION} ===",
            f"Документ: {title or '—'} | статей: {stats.get('articles', 0)} | "
            f"частей: {stats.get('parts', 0)} | замечаний: {len(issues)}",
        ]
        buf += [f"  • {x}" for x in issues]
        with open(p, "a", encoding="utf-8") as fh:
            fh.write("\n".join(buf) + "\n")
        return True
    except Exception as e:
        get_logger().warning(f"integrity report: {e}")
        return False


def check_and_report_integrity(lines, title: str = "") -> dict:
    """v1.54: аудит + запись в лог и «Ошибки.txt». Возвращает статистику."""
    stats = audit_document_lines(lines, title)
    issues = stats.get("issues") or []
    if issues:
        get_logger().warning(
            f"[INTEGRITY] {title}: статей {stats['articles']}, частей {stats['parts']} — "
            f"замечаний {len(issues)}")
        for x in issues[:50]:
            get_logger().warning(f"[INTEGRITY]   • {x}")
        report_integrity_issues(title, stats, issues)
    else:
        get_logger().info(
            f"[INTEGRITY] {title}: статей {stats['articles']}, частей {stats['parts']} — "
            f"замечаний нет")
    return stats


def threads_to_lines(threads, cache, topic_filters=None, abbreviations=None, telegraph=None,
                     ocr_min_global=0, thread_dates=None):
    lines = []
    first = True

    if thread_dates is None:
        try:
            thread_dates = load_thread_dates_cached(Project(FORUM_BASE_URL).dir)
        except Exception:
            thread_dates = {}

    for t in threads:
        k = norm_thread_url(t["url"])
        data = cache.get(k)

        if not data:
            get_logger().warning(f"threads_to_lines: нет в кэше {t['url']} (key={k})")
            continue

        title = data.get("title", "")
        skip_text = False
        skip_images = False

        if topic_filters:
            normalized_title = normalize_title_for_match(title)
            for f in topic_filters:
                kw = (f.get("keyword") or "").strip()
                normalized_kw = normalize_title_for_match(kw)
                if normalized_kw and normalized_kw in normalized_title:
                    skip_images = not f.get("parse_images", True)
                    skip_text = not f.get("parse_text", True)
                    break

        if not first:
            lines.append("=" * 50)

        first = False

        created_date = (data.get("created_date") or "").strip()
        if not created_date:
            created_date = (thread_dates.get(k, "") or "").strip()

        lines.append(f"тема создана {created_date}")
        lines.append("{")

        title_line = normalize_text(title)
        if abbreviations:
            title_line = apply_abbreviations(title_line, abbreviations)
        if telegraph:
            title_line = apply_telegraph(title_line, telegraph)

        lines.append(title_line)
        lines.append(data.get("url", ""))

        for post in data.get("posts", []):
            for ln in blocks_to_lines(
                post.get("blocks", []),
                skip_text=skip_text,
                skip_images=skip_images,
                ocr_min=ocr_min_global
            ):
                if abbreviations:
                    ln = apply_abbreviations(ln, abbreviations)
                if telegraph:
                    ln = apply_telegraph(ln, telegraph)
                lines.append(ln)

        lines.append("}")

    return lines


from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import lxml.etree as etree


def _remove_rsid_attrs(doc):
    """Удаляет rsid* атрибуты которые создают мусорные символы в некоторых просмотрщиках."""
    nsmap = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    for el in doc.element.body.iter():
        for attr in list(el.attrib.keys()):
            if 'rsid' in attr.lower():
                del el.attrib[attr]


_TOPIC_SECTION_NUM_RE = re.compile(r"^(\d{1,3}(?:\.\d{1,3}){0,4})[.)]?\s+(\S.*)$")
_TOPIC_SECTION_WORD_RE = re.compile(r"^(статья|раздел|глава|пункт|часть)\b\s*(\S.*)?$", re.IGNORECASE)
_TOPIC_SECTION_DATE_RE = re.compile(r"^\d{1,2}\.\d{1,2}\.\d{4}$")


def segment_sections(lines) -> list:
    """Делит строки темы на разделы (v1.27, чистая функция).

    Заголовок: нумерованный («1.», «1.1», «2.3.4 Название», level = глубина
    номера) или именованный («Статья 5 ...», «Раздел II ...», level = 1).
    Даты («14.07.2023 ...») заголовками не считаются. Строки до первого
    заголовка — раздел с пустым названием (level 0). Пустой вход —
    пустой выход.
    Возвращает [{n, title, level, line_start, line_end, text}].
    """
    items = [str(x or "") for x in (lines or [])]
    bounds = []
    for i, raw_ln in enumerate(items):
        s = raw_ln.replace("\u200b", "").replace("\ufeff", "").strip()
        if not s:
            continue
        m = _TOPIC_SECTION_NUM_RE.match(s)
        if m:
            if _TOPIC_SECTION_DATE_RE.match(m.group(1)):
                continue
            bounds.append((i, s, m.group(1).count(".") + 1))
            continue
        if _TOPIC_SECTION_WORD_RE.match(s):
            bounds.append((i, s, 1))
    if not any(x.replace("\u200b", "").replace("\ufeff", "").strip() for x in items):
        return []
    out = []
    starts = [b[0] for b in bounds]
    first = starts[0] if starts else len(items)
    if any(x.strip() for x in items[:first]):
        out.append({"n": 1, "title": "", "level": 0,
                    "line_start": 0, "line_end": first - 1,
                    "text": "\n".join(items[:first]).strip()})
    for k, (li, title, level) in enumerate(bounds):
        end = (starts[k + 1] - 1) if k + 1 < len(starts) else (len(items) - 1)
        out.append({"n": len(out) + 1, "title": title, "level": level,
                    "line_start": li, "line_end": end,
                    "text": "\n".join(items[li:end + 1]).strip()})
    return out


def build_topic_json(thread, data, diff_lines=None, is_new=True, checksum="",
                     layer="", parsed_at=""):
    """Карточка темы в едином JSON-формате (v1.27, чистая функция).

    format «ultiparser-topic/1»: мета + посты (текст/строки/блоки) + sections
    для будущего внешнего поиска. status: new/changed/unchanged.
    """
    thread = thread or {}
    data = data or {}
    title = data.get("title", "") or thread.get("title", "")
    url = data.get("url", "") or thread.get("url", "")
    try:
        norm = norm_thread_url(url or "")
    except Exception:
        norm = ""
    if is_new:
        status = "new"
    elif diff_lines:
        status = "changed"
    else:
        status = "unchanged"
    posts = []
    for i, post in enumerate(data.get("posts", []) or []):
        post = post or {}
        try:
            lines = blocks_to_lines(post.get("blocks", []))
        except Exception:
            lines = []
        lines = [str(x) for x in lines]
        # v1.45: сохраняем post_id и ссылки поста — иначе при повторном
        # парсинге теряется дедупликация (merge_thread_posts) и DFS-ссылки.
        item = {
            "n": i + 1,
            "author": post.get("author", "") or "",
            "date": post.get("date", "") or "",
            "text": "\n".join(lines),
            "lines": lines,
            "blocks": post.get("blocks", []),
        }
        if post.get("post_id"):
            item["post_id"] = post["post_id"]
        if post.get("post_url"):
            item["post_url"] = post["post_url"]
        _tl = post.get("thread_links")
        if _tl:
            item["thread_links"] = list(_tl)
        posts.append(item)
    all_lines = []
    for p in posts:
        all_lines.extend(p["lines"])
    return {
        "format": "ultiparser-topic/1",
        "title": title,
        "url": url,
        "norm_url": norm,
        "parsed_at": parsed_at or "",
        "status": status,
        "checksum": checksum or "",
        "layer": layer or "",
        "created_date": (data.get("created_date", "") or "").strip(),
        "changes": [str(x) for x in (diff_lines or [])] or None,
        "posts": posts,
        "sections": segment_sections(all_lines),
        # v1.46: не теряем скачанные документы при пересохранении каркаса
        **({"downloaded_docs": data["downloaded_docs"]} if data.get("downloaded_docs") else {}),
    }


def load_topic_json_data(path_or_payload):
    """v1.30: Загружает данные темы из .json файла или словаря карточки темы.

    Возвращает dict в формате, совместимом с threads_to_lines:
      {"title": str, "url": str, "created_date": str, "posts": list}
    или None при ошибке/неподходящем формате.
    """
    if isinstance(path_or_payload, dict):
        payload = path_or_payload
    else:
        try:
            p = Path(path_or_payload)
            if not p.is_file():
                return None
            payload = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            return None
    if not isinstance(payload, dict):
        return None

    # Проверка формата ultiparser-topic или общего кэша
    if not (str(payload.get("format", "")).startswith("ultiparser-topic") or "posts" in payload or "data" in payload):
        return None

    # Если передан сырой кэш вида {"data": {...}, "checksum": ...}
    if "data" in payload and isinstance(payload.get("data"), dict) and "posts" not in payload:
        raw_data = payload["data"]
        return {
            "title": str(raw_data.get("title", "") or ""),
            "url": str(raw_data.get("url", "") or ""),
            "created_date": str(raw_data.get("created_date", "") or "").strip(),
            "posts": list(raw_data.get("posts", []) or []),
            "checksum": str(payload.get("checksum", "") or ""),
        }

    title = str(payload.get("title", "") or "")
    url = str(payload.get("url", "") or "")
    created_date = str(payload.get("created_date", "") or "").strip()
    raw_posts = payload.get("posts", []) or []
    posts = []
    for i, p in enumerate(raw_posts):
        if not isinstance(p, dict):
            continue
        blocks = p.get("blocks", [])
        if not blocks and p.get("lines"):
            # Восстанавливаем минимальные текстовые блоки, если blocks отсутствуют
            blocks = [{"type": "text", "text": str(ln)} for ln in (p.get("lines") or [])]
        elif not blocks and p.get("text"):
            blocks = [{"type": "text", "text": str(ln)} for ln in str(p.get("text", "")).split("\n")]
        posts.append({
            "n": p.get("n", i + 1),
            "author": str(p.get("author", "") or ""),
            "date": str(p.get("date", "") or ""),
            "blocks": blocks or [],
        })

    return {
        "title": title,
        "url": url,
        "created_date": created_date,
        "posts": posts,
        "checksum": str(payload.get("checksum", "") or ""),
        "layer": str(payload.get("layer", "") or ""),
        "status": str(payload.get("status", "") or ""),
    }


def find_topic_json_for_thread(topics_dirs, thread_dict):
    """v1.30: Ищет существующий .json файл темы по URL или безопасному имени.

    Возвращает (Path, loaded_data_dict) или (None, None).
    """
    thread = thread_dict or {}
    url = thread.get("url", "") or ""
    norm_u = norm_thread_url(url) if url else ""
    expected_stem = safe_name(thread.get("title", "") or "thread")

    for td in (topics_dirs or []):
        if not td:
            continue
        try:
            td_path = Path(td)
            if not td_path.is_dir():
                continue
            # 1. Сначала проверяем прямой файл по stem
            direct = td_path / (expected_stem + ".json")
            if direct.is_file():
                data = load_topic_json_data(direct)
                if data:
                    f_url = data.get("url", "")
                    if not norm_u or not f_url or norm_thread_url(f_url) == norm_u:
                        return direct, data

            # 2. Поиск по всем .json в папке по norm_url
            for fp in sorted(td_path.glob("*.json")):
                data = load_topic_json_data(fp)
                if not data:
                    continue
                f_url = data.get("url", "")
                if norm_u and f_url and norm_thread_url(f_url) == norm_u:
                    return fp, data
                if not norm_u and fp.stem == expected_stem:
                    return fp, data
        except Exception:
            continue

    return None, None


def _collapse_paragraphs(doc):
    def para_text(p):
        return ''.join(r.text or '' for r in p.runs).strip()

    changed = True
    while changed:
        changed = False
        paras = list(doc.paragraphs)
        i = 0
        while i < len(paras) - 1:
            if para_text(paras[i]) == '' and para_text(paras[i + 1]) == '':
                p_el = paras[i + 1]._element
                p_el.getparent().remove(p_el)
                changed = True
                break
            i += 1


END_ANSWER_MARKER = "===КОНЕЦ ОТВЕТА==="
DOC_TAIL_TEXT = "Действую согласно промта в начале файла и в конце ответа всегда отвечай ===КОНЕЦ ОТВЕТА===."


class DocxGen:
    def __init__(self):
        self.doc = Document()
        sec = self.doc.sections[0]
        from docx.shared import Cm, Mm
        # v1.53: A4 вместо Letter (по умолчанию python-docx ставит Letter).
        sec.page_width = Mm(210)
        sec.page_height = Mm(297)
        m = Cm(DOC_MARGIN)
        sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = m
        st = self.doc.styles["Normal"]
        st.font.name = DOC_FONT
        st.font.size = Pt(DOC_SIZE)
        # v1.53: на мелком кегле кернинг только сжимает глифы — выключаем;
        # межбуквенный интервал задаём в стиле, чтобы он пережил flatten().
        try:
            rpr = st.element.get_or_add_rPr()
            kern = OxmlElement("w:kerning")
            kern.set(qn("w:val"), "0")
            rpr.append(kern)
            sp = OxmlElement("w:spacing")
            sp.set(qn("w:val"), str(max(1, int(round(DOC_TRACKING * 20)))))
            rpr.append(sp)
        except Exception:
            pass
        pf = st.paragraph_format
        pf.space_before = pf.space_after = Pt(0)
        # v1.53: по левому краю — при 4 pt выключка по ширине даёт «реки».
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = DOC_LS

    def add(self, text=""):
        text = normalize_text(text)
        if not text:
            return
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = pf.space_after = Pt(0)
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = DOC_LS
        r = p.add_run(text)
        # v1.53: межбуквенный интервал — буквы не слипаются в 4 pt.
        try:
            rpr = r._element.get_or_add_rPr()
            sp = OxmlElement("w:spacing")
            sp.set(qn("w:val"), str(max(1, int(round(DOC_TRACKING * 20)))))
            rpr.append(sp)
        except Exception:
            pass

    def flatten(self, strip_marks: bool = True):
        """v1.18: аналог Word-замены ^p -> " " (повторять, пока замен > 0).

        Весь документ схлопывается в один абзац: тексты всех абзацев идут
        подряд через одиночные пробелы. Первый абзац переиспользуется,
        остальные удаляются (sectPr не трогаем).
        """
        paras = list(self.doc.paragraphs)
        if not paras:
            return
        # ^p -> " ": склейка текстов через пробел (пустые пропускаем).
        joined = " ".join((p.text or "").strip() for p in paras if (p.text or "").strip())
        # Цикл "пока замен не будет 0": схлопываем кратные пробелы.
        while "  " in joined:
            joined = joined.replace("  ", " ")
        joined = joined.strip()
        # v1.19: вычищаем "=" и "_" — кроме маркера конца ответа.
        # v1.31: гарантированно удаляем все "━" (U+2501)
        if strip_marks:
            _guard = "\u0001END\u0001"
            joined = joined.replace(END_ANSWER_MARKER, _guard)
            joined = joined.replace("=", "").replace("_", "").replace("━", "")
            joined = joined.replace(_guard, END_ANSWER_MARKER)
        else:
            # v1.56: в документах «=» и «_» — часть ссылок, их не вычищаем.
            joined = joined.replace("━", "")
        # Удаление символов могло склеить пробелы — повторяем цикл до нуля замен.
        while "  " in joined:
            joined = joined.replace("  ", " ")
        joined = joined.strip()
        first = paras[0]
        body = self.doc.element.body
        for p in paras[1:]:
            body.remove(p._element)
        # paragraph.text = ... чистит раны; форматирование абзаца остаётся.
        first.text = joined

    def save(self, path, clean=False):
        # Удаляем мусорные rsid
        _remove_rsid_attrs(self.doc)

        # v1.31: удаляем любые оставшиеся символы '━' во всех абзацах и ранах документа
        for p in self.doc.paragraphs:
            if "━" in p.text:
                for r in p.runs:
                    if "━" in r.text:
                        r.text = r.text.replace("━", "")

        if not clean:
            # Схлопываем абзацы (^p^p -> ^p); в clean-режиме — как есть.
            _collapse_paragraphs(self.doc)

        # Сохраняем документ
        self.doc.save(path)

def build_server_docx(prompt_text: str, general_lines: list, server_title: str, server_lines: list,
                      flat: bool = True):
    """
    Порядок слоёв в документе (v1.18, сверху вниз):
      СЛОЙ 1 — ПРОМТ (самый верх);
      СЛОЙ 2 — ОБЩИЕ ПРАВИЛА (правила проекта);
      СЛОЙ 3 — ЗАКОНОДАТЕЛЬНАЯ БАЗА конкретного сервера.
    Добавочный хвостовой шаблон про конец ответа удалён (ещё в v1.15):
    требование о нём уже есть в самом промте.
    Финал: весь документ схлопнут в один абзац — аналог Word-замены
    ^p -> " " (повторять, пока замен не будет 0).
    v1.19: в конце — хвост-приказ; "=" и "_" вычищены,
    кроме маркера ===КОНЕЦ ОТВЕТА===.
    """
    g = DocxGen()
    # ── СЛОЙ 1: промт — САМЫЙ ВЕРХ документа ──
    if prompt_text:
        for ln in prompt_text.split("\n"):
            g.add(ln.rstrip("\r"))
        g.add("=" * 60)
        g.add()
    # ── СЛОЙ 2: общие правила проекта ──
    g.add("ОБЩИЕ ПРАВИЛА")
    g.add()
    for ln in general_lines:
        g.add(ln)
    g.add()
    g.add("=" * 60)
    g.add()
    # ── СЛОЙ 3: законодательная база конкретного сервера ──
    g.add(f"ЗАКОНОДАТЕЛЬНАЯ БАЗА: {server_title}")
    g.add()
    for ln in server_lines:
        g.add(ln)
    # ── v1.19: хвост-приказ в самый конец ──
    g.add(DOC_TAIL_TEXT)
    # ── Финал v1.18: всё в один абзац (v1.27: flat=False — clean-копия) ──
    if flat:
        g.flatten()
    return g


def build_common_docx(prompt_text: str, general_lines: list, flat: bool = True):
    """
    Порядок слоёв в документе (v1.18, сверху вниз):
      СЛОЙ 1 — ПРОМТ (самый верх);
      СЛОЙ 2 — ОБЩИЕ ПРАВИЛА.
    Добавочный хвостовой шаблон про конец ответа удалён (ещё в v1.15):
    требование о нём уже есть в самом промте.
    Финал: весь документ схлопнут в один абзац — аналог Word-замены
    ^p -> " " (повторять, пока замен не будет 0).
    v1.19: в конце — хвост-приказ; "=" и "_" вычищены,
    кроме маркера ===КОНЕЦ ОТВЕТА===.
    """
    g = DocxGen()
    # ── СЛОЙ 1: промт — САМЫЙ ВЕРХ документа ──
    if prompt_text:
        for ln in prompt_text.split("\n"):
            g.add(ln.rstrip("\r"))
        g.add("=" * 60)
        g.add()
    # ── СЛОЙ 2: общие правила проекта ──
    g.add("ОБЩИЕ ПРАВИЛА")
    g.add()
    for ln in general_lines:
        g.add(ln)
    # ── v1.19: хвост-приказ в самый конец ──
    g.add(DOC_TAIL_TEXT)
    # ── Финал v1.18: всё в один абзац (v1.27: flat=False — clean-копия) ──
    if flat:
        g.flatten()
    return g


DOC_MARKUP_LEGEND = (
    "РАЗМЕТКА: === ГЛАВА N === — глава; === СТАТЬЯ N === — статья; "
    "=== ч. N === — часть статьи; === ПРИМЕЧАНИЕ === — примечание; "
    "а)… — пункт списка.")

_MARK_CHAPTER = re.compile(r"^Глава\s+([IVXLCDM]+|\d+)\b\.?\s*(.*)$", re.I)
_MARK_ARTICLE = re.compile(r"^Статья\s+(\d+(?:\.\d+)*)\.?\s*(.*)$", re.I)
_MARK_PART = re.compile(r"^ч\.\s*(\d+(?:\.\d+)*)\.?\s*(.*)$", re.I)
_MARK_NOTE = re.compile(r"^Примечание\s*(\d+)?\s*[:.]?\s*(.*)$", re.I)


def markup_document_lines(lines, legend: bool = True) -> list:
    """v1.56: расставляет границы статей/глав/частей для ИИ.

    === ГЛАВА IV === Иерархия и структура департамента
    === СТАТЬЯ 16 === Запреты на использование имущества и транспорта
    === ч. 1 === Сотрудникам департамента запрещается:
    === ПРИМЕЧАНИЕ 1 === под иными данными ...
    Маркеры — обычный текст, поэтому переживают схлопывание в один абзац.
    """
    out = [DOC_MARKUP_LEGEND] if legend else []
    for ln in lines or []:
        s = (ln or "").strip()
        if not s or s.startswith("==="):
            out.append(ln)
            continue
        m = _MARK_CHAPTER.match(s)
        if m:
            rest = m.group(2).strip()
            out.append(f"=== ГЛАВА {m.group(1).upper()} ===" + (f" {rest}" if rest else ""))
            continue
        m = _MARK_ARTICLE.match(s)
        if m:
            rest = m.group(2).strip()
            out.append(f"=== СТАТЬЯ {m.group(1)} ===" + (f" {rest}" if rest else ""))
            continue
        m = _MARK_PART.match(s)
        if m:
            rest = m.group(2).strip()
            out.append(f"=== ч. {m.group(1)} ===" + (f" {rest}" if rest else ""))
            continue
        m = _MARK_NOTE.match(s)
        if m and (m.group(2).strip() or m.group(1)):
            num = m.group(1) or ""
            rest = m.group(2).strip()
            out.append("=== ПРИМЕЧАНИЕ" + (f" {num}" if num else "") + " ===" +
                       (f" {rest}" if rest else ""))
            continue
        out.append(ln)
    return out


def build_selective_docx(prompt_text: str, lines: list, flat: bool = True):
    """
    v1.56: основная копия схлопывается в один абзац (flat=True) — как в 1.52;
    clean_копия (flat=False) сохраняет абзацы.
    """
    g = DocxGen()
    if prompt_text:
        for ln in prompt_text.split("\n"):
            g.add(ln.rstrip("\r"))
        g.add("=" * 60)
        g.add()
    for ln in lines:
        g.add(ln)
    if flat:
        g.flatten(strip_marks=False)
    return g


def _doc_norm(value) -> str:
    """Нормализация для сравнения названий: регистр, «ё», пробелы."""
    return re.sub(r"\s+", " ", str(value or "")).strip().lower().replace("ё", "е")


def _doc_list(value) -> list:
    """Строка или список -> список непустых строк."""
    if value is None:
        return []
    if isinstance(value, str):
        value = [value]
    return [str(x).strip() for x in value if str(x).strip()]


def normalize_document_plan(raw) -> dict:
    """v1.56: приводит config['document_plan'] к предсказуемому виду."""
    if not isinstance(raw, dict):
        return {"items": [], "rest_name": ""}
    items = []
    for it in (raw.get("items") or []):
        if not isinstance(it, dict):
            continue
        name = str(it.get("name") or "").strip()
        if not name:
            continue
        items.append({
            "name": name,
            "match": _doc_list(it.get("match") or it.get("contains")),
            "section": _doc_list(it.get("section")),
            "exclude": _doc_list(it.get("exclude")),
            "encrypt": bool(it.get("encrypt", True)),
            # v1.56: промт кладём только в документы с prompt=true
            # (по умолчанию — «Законодательная база»).
            "prompt": bool(it.get("prompt", False)),
        })
    return {
        "items": items,
        "rest_name": str(raw.get("rest_name") or "").strip(),
    }


def document_plan_from_config(cfg: dict) -> dict:
    """План документов из конфига; при отсутствии — встроенный (1.txt)."""
    raw = (cfg or {}).get("document_plan")
    plan = normalize_document_plan(raw)
    if not plan["items"]:
        return normalize_document_plan(DOCUMENT_PLAN_DEFAULT)
    # v1.56: если в пользовательском плане нет ключа prompt (старый конфиг),
    # берём флаг из встроенного плана по имени — иначе ЗБ остаётся без промта.
    defaults = {it["name"]: it for it in
                normalize_document_plan(DOCUMENT_PLAN_DEFAULT)["items"]}
    raw_items = {}
    if isinstance(raw, dict):
        for it in raw.get("items") or []:
            if isinstance(it, dict):
                raw_items[str(it.get("name") or "").strip()] = it
    for it in plan["items"]:
        if "prompt" not in raw_items.get(it["name"], {}):
            it["prompt"] = bool(defaults.get(it["name"], {}).get("prompt", False))
    return plan


def thread_matches_document(thread: dict, item: dict, section: str = "") -> bool:
    """Подходит ли тема под пункт плана (match — все подстроки, section — любая)."""
    title = _doc_norm(thread.get("title", ""))
    # v1.56: раздел — это непосредственный родитель темы. Полный путь
    # (section_path) намеренно не используется: иначе «Законодательная база»
    # захватывает вложенные «Отменённые законопроекты» и жалобы.
    sec = _doc_norm(section or thread.get("section", ""))
    if any(_doc_norm(x) in title for x in item.get("exclude", []) if x):
        return False
    wanted = [_doc_norm(x) for x in item.get("match", []) if x]
    sections = [_doc_norm(x) for x in item.get("section", []) if x]
    if wanted and not all(x in title for x in wanted):
        return False
    if sections and not any(x in sec for x in sections):
        return False
    # пункт без единого критерия не должен «съедать» все темы
    return bool(wanted or sections)


def build_section_paths(root_nodes) -> dict:
    """v1.56: id(node) -> заголовки от корня до узла включительно.

    Ключ — именно ``id(node)``: раньше в _collect_checked_threads путь искали
    по iid дерева, из-за чего раздел всегда был пустым и документы, привязанные
    к разделу (Законодательная база, Регламент ОГП), не собирались.
    """
    out = {}
    def walk(node, path):
        title = getattr(node, "title", "") or ""
        titles = path + ((title,) if title else ())
        out[id(node)] = titles
        for child in getattr(node, "children", []) or []:
            walk(child, titles)
    for n in root_nodes or []:
        walk(n, ())
    return out


def group_threads_into_documents(threads, plan, server_title: str = ""):
    """v1.56: раскладывает темы по документам плана.

    Возвращает (groups, rest): groups — [{'name', 'threads', 'encrypt'}],
    rest — темы, не подошедшие ни под один пункт.
    """
    plan = normalize_document_plan(plan)
    groups = [{"name": it["name"], "threads": [], "encrypt": it["encrypt"],
               "prompt": it.get("prompt", False)}
              for it in plan["items"]]
    rest = []
    for t in (threads or []):
        placed = False
        for gi, it in enumerate(plan["items"]):
            if thread_matches_document(t, it, t.get("section", "")):
                groups[gi]["threads"].append(t)
                placed = True
                break
        if not placed:
            rest.append(t)
    result = [g for g in groups if g["threads"]]
    if rest and plan.get("rest_name"):
        name = plan["rest_name"]
        try:
            name = name.format(server=server_title)
        except Exception:
            pass
        result.append({"name": name, "threads": rest, "encrypt": True,
                       "prompt": False})
    return result, rest


def extract_text_from_docx(docx_path: Path) -> str:
    """v1.53: извлекает текст, сохраняя абзацы, разрывы строк и табуляции."""
    with zipfile.ZipFile(docx_path) as z:
        xml_bytes = z.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    paragraphs = []
    for p in root.iter(f"{W}p"):
        parts = []
        for el in p.iter():
            if el.tag == f"{W}t" and el.text:
                parts.append(el.text)
            elif el.tag == f"{W}br":
                parts.append("\n")
            elif el.tag == f"{W}tab":
                parts.append("\t")
        paragraphs.append("".join(parts))
    text = "\n".join(paragraphs)
    # v1.31: вычищаем символ ━
    return text.replace("━", "").replace("\t", " ")


def extract_text_from_any_doc(file_path: Path) -> str:
    """v1.40: Извлекает чистый текст из скачанного документа (.docx, .xlsx, .txt, .csv) без сторонних утилит."""
    p = Path(file_path)
    if not p.exists() or p.stat().st_size == 0:
        return ""
    ext = p.suffix.lower()
    if ext == ".docx":
        try:
            return extract_text_from_docx(p)
        except Exception:
            return ""
    elif ext == ".xlsx":
        try:
            with zipfile.ZipFile(p) as z:
                if "xl/sharedStrings.xml" in z.namelist():
                    ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
                    strings = []
                    for si in ss_root.findall("{*}si"):
                        t_parts = [t.text for t in si.findall(".//{*}t") if t.text]
                        if t_parts:
                            strings.append("".join(t_parts))
                    return "\n".join(strings).strip()
        except Exception:
            return ""
    elif ext in (".txt", ".csv"):
        try:
            return p.read_text(encoding="utf-8", errors="ignore").strip()
        except Exception:
            return ""
    return ""


# ═══════════════════════════════════════════════════════════════════════════
#  v1.53: встроенный генератор PDF (ReportLab)
#
#  Чем он отличается от v1.31:
#    • TTF-шрифт С КИРИЛЛИЦЕЙ реально встраивается (subset) → глифы верные,
#      копирование и поиск по тексту работают (раньше CID→GID давал «кракозябры»);
#    • макет строится по нашим параметрам (4 pt, поля, интерлиньяж), а не
#      «10 pt / 95 символов / 52 строки», из-за которых PDF раздувался в 8 раз;
#    • страницы нумеруются, у глав есть закладки;
#    • нужен только reportlab (ставится автоматически), Word/LibreOffice —
#      опциональные движки.
# ═══════════════════════════════════════════════════════════════════════════

PDF_FONT_FILES = {
    # семейство: (regular, bold) — все с кириллицей
    "ptsans": ("PTS55F.ttf", "PTS75F.ttf"),
    "ptsansnarrow": ("PTN57F.ttf", "PTN77F.ttf"),
    "liberationsans": ("LiberationSans-Regular.ttf", "LiberationSans-Bold.ttf"),
    "dejavusans": ("DejaVuSans.ttf", "DejaVuSans-Bold.ttf"),
    "arial": ("arial.ttf", "arialbd.ttf"),
    "tahoma": ("tahoma.ttf", "tahomabd.ttf"),
    "verdana": ("verdana.ttf", "verdanab.ttf"),
    "dejavuserif": ("DejaVuSerif.ttf", "DejaVuSerif-Bold.ttf"),
}
# Порядок: сначала гарнитуры с большим x-height (лучше читаются в 4 pt).
PDF_FONT_ORDER = ("ptsans", "liberationsans", "dejavusans", "arial",
                  "tahoma", "verdana", "dejavuserif", "ptsansnarrow")

_PDF_FONT_CACHE = {}
_PDF_FONT_NAME = "DocFont"
_LAST_PDF_ENGINE = ""


def pdf_font_dirs() -> list:
    """Каталоги, где ищем TTF с кириллицей (Windows / Linux / macOS)."""
    dirs = []
    if platform.system() == "Windows":
        windir = os.environ.get("WINDIR") or r"C:\Windows"
        dirs.append(Path(windir) / "Fonts")
        local = os.environ.get("LOCALAPPDATA")
        if local:
            dirs.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
    else:
        dirs.extend([
            Path("/usr/share/fonts"),
            Path("/usr/local/share/fonts"),
            Path.home() / ".fonts",
            Path.home() / ".local" / "share" / "fonts",
        ])
    return [d for d in dirs if d and d.exists()]


def pdf_font_paths():
    """Возвращает (regular, bold, family) первого найденного TTF с кириллицей.

    Кэшируется: поиск по C:\\Windows\\Fonts делается один раз за запуск.
    """
    if "paths" in _PDF_FONT_CACHE:
        return _PDF_FONT_CACHE["paths"]
    result = (None, None, "")
    dirs = pdf_font_dirs()
    for family in PDF_FONT_ORDER:
        names = PDF_FONT_FILES.get(family) or ()
        found = []
        for name in names:
            hit = None
            for d in dirs:
                try:
                    cand = d / name
                    if cand.is_file():
                        hit = cand
                        break
                    for sub in d.rglob(name):
                        if sub.is_file():
                            hit = sub
                            break
                    if hit:
                        break
                except Exception:
                    continue
            found.append(hit)
        if found and found[0]:
            result = (found[0], found[1] if len(found) > 1 else None, family)
            break
    _PDF_FONT_CACHE["paths"] = result
    return result


def _register_pdf_font():
    """Регистрирует найденный TTF в ReportLab. None — нет шрифта с кириллицей."""
    try:
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
    except Exception:
        return None
    reg, bold, _family = pdf_font_paths()
    if not reg:
        return None
    try:
        registered = set(pdfmetrics.getRegisteredFontNames())
    except Exception:
        registered = set()
    try:
        if _PDF_FONT_NAME not in registered:
            pdfmetrics.registerFont(TTFont(_PDF_FONT_NAME, str(reg)))
        bold_name = _PDF_FONT_NAME + "-Bold"
        if bold and bold_name not in registered:
            pdfmetrics.registerFont(TTFont(bold_name, str(bold)))
        else:
            bold_name = _PDF_FONT_NAME
        try:
            pdfmetrics.registerFontFamily(
                _PDF_FONT_NAME, normal=_PDF_FONT_NAME,
                bold=bold_name, italic=_PDF_FONT_NAME, boldItalic=bold_name)
        except Exception:
            pass
        return _PDF_FONT_NAME
    except Exception as e:
        get_logger().warning(f"PDF: не удалось зарегистрировать шрифт {reg}: {e}")
        return None


def _pdf_paragraphs(text: str) -> list:
    """Режет текст на абзацы.

    v1.54: каждый заголовок («Статья N», «Глава N», «ч. N», «Примечание»)
    начинает новый абзац. Иначе при переносе получалось «…структур. Статья» /
    «16. Задержание…» — и ИИ не мог найти статью по номеру.
    """
    t = (text or "").replace("━", "")
    t = t.replace("\r\n", "\n").replace("\r", "\n")
    t = re.sub(r"[ \t\u00a0]+", " ", t)
    t = re.sub(
        r"[ \t]*\n(?=\s*(?:Статья|Глава|Раздел|Подраздел|Параграф|Приложение|"
        r"Примечание|Исключение|Комментарий|ч\.)\s)",
        "\n\n", t)
    t = re.sub(r"\n{2,}", "\n\n", t)
    # v1.56: «куча» (docx после flatten) — ни одного перевода строки. Такой
    # текст рисуем как есть: общий поток, без искусственных разрывов перед
    # «Статья N», чтобы PDF/ENC были той же кучей, что и docx.
    if "\n" not in t:
        return [t.strip()] if t.strip() else []

    # v1.56: в «схлопнутом» docx (одна куча) переносов нет — начинаем новую
    # строку перед «Статья N», «Глава IV», «Приложение № …» и т.п., чтобы
    # ИИ находил статью по номеру, а не в середине строки.
    parts = re.split(
        r"\n{2,}|(?=(?:Статья|Глава|ГЛАВА|Раздел|РАЗДЕЛ|Подраздел|Параграф|"
        r"Приложение|Примечание|Исключение|Комментарий)\s+"
        r"(?:\d+|№|[IVXLCХⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ]+\b))", t)
    return [p.strip() for p in parts if p and p.strip()]


def _render_pdf(text: str, target, *, size=None, columns=1, margin_cm=None,
                leading_pct=None, tracking=None, title="", page_numbers=True) -> bool:
    """Раскладывает текст и рисует PDF. target — путь или файловый объект."""
    try:
        from reportlab.pdfgen import canvas
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.units import cm
        from reportlab.pdfbase import pdfmetrics
    except Exception as e:
        get_logger().warning(f"PDF: reportlab недоступен: {e}")
        return False

    font = _register_pdf_font()
    if not font:
        get_logger().error(
            "PDF: не найден TTF с кириллицей. Установите шрифт (Arial/DejaVu/PT Sans) "
            "или reportlab с поддержкой TTF.")
        return False

    size = float(size or DOC_SIZE)
    columns = max(1, int(columns or 1))
    margin_cm = float(DOC_MARGIN if margin_cm is None else margin_cm)
    tracking = float(DOC_TRACKING if tracking is None else tracking)
    leading = float(size * (leading_pct or DOC_LS))

    page_w, page_h = A4
    m = margin_cm * cm
    gap = 0.35 * cm
    col_w = (page_w - 2 * m - (columns - 1) * gap) / columns
    footer = 12 if page_numbers else 0
    top = page_h - m
    bottom = m + footer

    c = canvas.Canvas(target if hasattr(target, "write") else str(target), pagesize=A4)
    try:
        c.setTitle(title or "Документ")
        c.setAuthor("Murmur Parser")
        c.setSubject("Законодательная база")
        c.setCreator(f"ultiparser {PARSER_VERSION}")
    except Exception:
        pass

    state = {"page": 1, "col": 0, "y": top - size, "x": m, "bm": 0}

    def page_footer():
        if not page_numbers:
            return
        try:
            c.setFont(font, 6)
            c.drawCentredString(page_w / 2, max(2.0, m * 0.30), str(state["page"]))
        except Exception:
            pass

    def next_column():
        state["col"] += 1
        if state["col"] >= columns:
            page_footer()
            c.showPage()
            state["page"] += 1
            state["col"] = 0
        state["y"] = top - size
        state["x"] = m + state["col"] * (col_w + gap)

    def draw_line(s: str):
        try:
            if state["y"] < bottom:
                next_column()
            c.setFont(font, size)
            c.drawString(state["x"], state["y"], s, charSpace=tracking)
            state["y"] -= leading
        except Exception as e:
            get_logger().warning(f"PDF draw error: {e}")

    def add_outline(label: str):
        try:
            key = f"bm{state['bm']}"
            state["bm"] += 1
            c.bookmarkPage(key)
            c.addOutlineEntry(label[:70], key, level=0, closed=True)
        except Exception:
            pass

    space_w = pdfmetrics.stringWidth(" ", font, size) + tracking
    width_cache = {}

    def word_w(word: str) -> float:
        w = width_cache.get(word)
        if w is None:
            w = pdfmetrics.stringWidth(word, font, size) + tracking * len(word)
            width_cache[word] = w
        return w

    def split_long(word: str) -> list:
        """Режет слово, которое шире колонки, по символам."""
        chunks, cur = [], ""
        for ch in word:
            trial = cur + ch
            w = pdfmetrics.stringWidth(trial, font, size) + tracking * len(trial)
            if cur and w > col_w:
                chunks.append(cur)
                cur = ch
            else:
                cur = trial
        if cur:
            chunks.append(cur)
        return chunks

    outline_prefixes = ("Глава", "ГЛАВА", "Раздел", "РАЗДЕЛ",
                        "ОБЩИЕ ПРАВИЛА", "ЗАКОНОДАТЕЛЬНАЯ БАЗА")

    # v1.54: короткие заголовки не разрываем переносом — иначе в текстовом
    # слое получается «…структур. Статья» + «16. Задержание…», и ИИ не находит
    # статью по номеру. Такой заголовок начинается с новой строки целиком.
    _head_re = re.compile(
        r"^(?:Статья|Глава|Раздел|Подраздел|Параграф|Приложение|"
        r"Примечание|Исключение|Комментарий|ч\.)\s")

    def block_w(s: str) -> float:
        return pdfmetrics.stringWidth(s, font, size) + tracking * len(s)

    for block in _pdf_paragraphs(text):
        if block.startswith(outline_prefixes):
            add_outline(block)
        if block and _head_re.match(block) and block_w(block) <= col_w:
            draw_line(block)
            continue
        line, line_w = "", 0.0
        for word in block.split():
            ww = word_w(word)
            if ww > col_w:
                if line:
                    draw_line(line)
                    line, line_w = "", 0.0
                chunks = split_long(word)
                for chunk in chunks[:-1]:
                    draw_line(chunk)
                line = chunks[-1] if chunks else ""
                line_w = word_w(line) if line else 0.0
                continue
            add_w = ww if not line else ww + space_w
            if line and line_w + add_w > col_w:
                draw_line(line)
                line, line_w = word, ww
            else:
                line = word if not line else line + " " + word
                line_w += add_w
        if line:
            draw_line(line)

    page_footer()
    try:
        c.save()
    except Exception as e:
        get_logger().error(f"PDF save error: {e}")
        return False
    return True


def build_pdf_from_text(text: str, pdf_path: Path, *, size=None, columns=1,
                        margin_cm=None, leading_pct=None, tracking=None,
                        title="", page_numbers=True) -> bool:
    """v1.53: собирает PDF из текста встроенным движком (без Word/LibreOffice)."""
    pdf_path = Path(pdf_path)
    try:
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        return _render_pdf(
            text, pdf_path, size=size, columns=columns, margin_cm=margin_cm,
            leading_pct=leading_pct, tracking=tracking, title=title,
            page_numbers=page_numbers)
    except Exception as e:
        get_logger().error(f"build_pdf_from_text failed: {e}")
        return False


def text_to_pdf_bytes(text: str, **kwargs) -> bytes:
    """v1.53: PDF в память (совместимость с прежним API). Пусто — ошибка."""
    buf = io.BytesIO()
    try:
        if not _render_pdf(text, buf, **kwargs):
            return b""
        return buf.getvalue()
    except Exception as e:
        get_logger().error(f"text_to_pdf_bytes failed: {e}")
        return b""


def _pdf_looks_valid(path: Path) -> bool:
    """Проверка результата: это PDF, страниц > 0, размер осмысленный."""
    try:
        p = Path(path)
        if not p.is_file():
            return False
        data = p.read_bytes()
        if len(data) < 512 or not data.startswith(b"%PDF"):
            return False
        m = re.search(rb"/Count\s+(\d+)", data)
        return (not m) or int(m.group(1)) > 0
    except Exception:
        return False


def pdf_text_layer_report(path):
    """v1.54: проверяет, что из PDF действительно извлекается текст.

    Для ИИ/OCR важен не только размер файла, но и валидный текстовый слой:
    пустые страницы и символы U+FFFD означают, что документ прочитают плохо.
    Возвращает {pages, chars, empty_pages, bad_chars} или None, если
    pypdfium2 недоступен.
    """
    try:
        import pypdfium2 as pdfium  # type: ignore
    except Exception:
        return None

    try:
        pdf = pdfium.PdfDocument(str(path))
    except Exception as e:
        get_logger().warning(f"PDF text layer open: {e}")
        return None

    pages = len(pdf)
    empty_pages = []
    chars = 0
    bad_chars = 0
    try:
        for i in range(pages):
            t = pdf[i].get_textpage().get_text_range()
            n = len(t.strip())
            chars += n
            bad_chars += t.count("\ufffd")
            if n < 5:
                empty_pages.append(i + 1)
    except Exception as e:
        get_logger().warning(f"PDF text layer: {e}")
        return None

    return {
        "pages": pages,
        "chars": chars,
        "empty_pages": empty_pages,
        "bad_chars": bad_chars,
    }


def pdf_page_count(path):
    """v1.55: число страниц PDF (pypdfium2, иначе — по /Count)."""
    try:
        import pypdfium2 as pdfium  # type: ignore
        return len(pdfium.PdfDocument(str(path)))
    except Exception:
        pass
    try:
        data = Path(path).read_bytes()
        counts = [int(x) for x in re.findall(rb"/Count\s+(\d+)", data)]
        return max(counts) if counts else None
    except Exception:
        return None


def pdf_text_overflow(path, margin_cm=None, step: int = 5):
    """v1.56: проверяет, что строки PDF не выходят за правое поле.

    Возвращает {'pages', 'max_x', 'limit', 'overflow'} или None, если
    pypdfium2 недоступен. Считаем каждый step-й символ, чтобы не тормозить.
    """
    try:
        import pypdfium2 as pdfium  # type: ignore
        from reportlab.lib.units import cm  # type: ignore
    except Exception:
        return None
    m = float(DOC_MARGIN if margin_cm is None else margin_cm) * cm
    pages = 0
    max_x = 0.0
    limit = 0.0
    overflow = 0
    try:
        doc = pdfium.PdfDocument(str(path))
        pages = len(doc)
        for pi in range(pages):
            page = doc[pi]
            width, _ = page.get_size()
            limit = max(limit, width - m)
            tp = page.get_textpage()
            n = tp.count_chars()
            for i in range(0, n, step):
                try:
                    _, _, right, _ = tp.get_charbox(i)
                except Exception:
                    continue
                if right > max_x:
                    max_x = right
                if right > width - m + 2.0:
                    overflow += 1
    except Exception:
        return None
    return {"pages": pages, "max_x": max_x, "limit": limit, "overflow": overflow}


def parse_pdf_size(value, default=None):
    """v1.55: «4», «4,5», «4.5» -> float в допустимом диапазоне."""
    if value is None:
        return default
    s = str(value).strip().replace(",", ".")
    if not s:
        return default
    try:
        v = float(s)
    except Exception:
        return default
    if v <= 0:
        return default
    return max(PDF_SIZE_MIN, min(PDF_SIZE_MAX, v))


def split_text_into_parts(text: str, parts: int) -> list:
    """v1.55: делит текст на части примерно равного размера.

    Режет по границе предложения/строки около расчётной точки. Работает и для
    «одного длинного абзаца» (docx после flatten() — именно такой).
    """
    parts = max(1, int(parts or 1))
    text = text or ""
    if parts == 1 or not text:
        return [text]

    total = len(text)
    out = []
    start = 0
    for i in range(parts - 1):
        ideal = int(round(start + (total - start) / (parts - i)))
        lo = max(start + 1, ideal - 4000)
        cut = -1
        for sep in ("\n", ". ", "! ", "? ", "; "):
            pos = text.rfind(sep, lo, ideal)
            if pos != -1:
                cut = pos + len(sep)
                break
        if cut == -1:
            pos = text.find(" ", ideal, min(total - 1, ideal + 4000))
            cut = pos + 1 if pos != -1 else ideal
        cut = max(start + 1, min(cut, total))
        out.append(text[start:cut])
        start = cut
    out.append(text[start:])
    return out


def last_pdf_engine() -> str:
    """Движок, которым собран последний PDF (builtin/word/libreoffice)."""
    return _LAST_PDF_ENGINE


def _convert_with_word(docx_path: Path, pdf_path: Path) -> bool:
    """Word COM (только Windows, только если пользователь выбрал этот движок)."""
    if platform.system() != "Windows":
        return False
    try:
        import win32com.client  # type: ignore
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        try:
            word.DisplayAlerts = 0
        except Exception:
            pass
        try:
            doc = word.Documents.Open(str(docx_path.resolve()), ReadOnly=True,
                                      AddToRecentFiles=False)
            doc.SaveAs(str(pdf_path.resolve()), FileFormat=17)  # wdFormatPDF
            doc.Close(False)
        finally:
            try:
                word.Quit()
            except Exception:
                pass
        return _pdf_looks_valid(pdf_path)
    except Exception as e:
        get_logger().warning(f"PDF: Word COM не сработал: {e}")
        return False


def _soffice_candidates() -> list:
    cands = ["soffice", "libreoffice"]
    if platform.system() == "Windows":
        for base in (os.environ.get("ProgramFiles", r"C:\Program Files"),
                     os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
            if base:
                cands.append(str(Path(base) / "LibreOffice" / "program" / "soffice.exe"))
    else:
        cands.extend(["/usr/bin/soffice", "/usr/local/bin/soffice"])
    return cands


def _convert_with_libreoffice(docx_path: Path, pdf_path: Path, timeout=300) -> bool:
    """LibreOffice headless: конвертирует во временную папку, потом переносит."""
    import tempfile
    for cmd in _soffice_candidates():
        try:
            with tempfile.TemporaryDirectory() as tmp:
                res = subprocess.run(
                    [cmd, "--headless", "--norestore", "--convert-to",
                     "pdf:writer_pdf_Export", "--outdir", tmp, str(docx_path)],
                    stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout)
                produced = Path(tmp) / (docx_path.stem + ".pdf")
                if produced.is_file() and _pdf_looks_valid(produced):
                    pdf_path.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copyfile(produced, pdf_path)
                    return _pdf_looks_valid(pdf_path)
                get_logger().warning(
                    f"PDF: LibreOffice ({cmd}) вернул {res.returncode}, "
                    f"файла нет: {res.stderr[-300:]!r}")
        except FileNotFoundError:
            continue
        except subprocess.TimeoutExpired:
            get_logger().warning(f"PDF: LibreOffice ({cmd}) не уложился в {timeout}с")
        except Exception as e:
            get_logger().warning(f"PDF: LibreOffice ({cmd}) ошибка: {e}")
    return False


def convert_docx_to_pdf(docx_path: Path, pdf_path: Path, *, size=None, columns=None,
                        margin_cm=None, leading_pct=None, engine=None) -> bool:
    """v1.53: .docx → .pdf.

    Движки: builtin (по умолчанию, ReportLab), word, libreoffice, auto.
    Результат проверяется: PDF с текстовым слоем, а не просто «файл есть».
    """
    global _LAST_PDF_ENGINE
    _LAST_PDF_ENGINE = ""
    docx_path = Path(docx_path)
    pdf_path = Path(pdf_path)
    if not docx_path.is_file():
        return False

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    # v1.53: старый PDF не должен приниматься за свежий результат.
    try:
        pdf_path.unlink()
    except FileNotFoundError:
        pass
    except Exception as e:
        get_logger().warning(f"PDF: не удалось удалить старый {pdf_path}: {e}")

    engine = (engine or PDF_ENGINE_DEFAULT).strip().lower()
    if engine not in ("builtin", "word", "libreoffice", "auto"):
        engine = "builtin"

    text = ""
    try:
        text = extract_text_from_docx(docx_path)
    except Exception as e:
        get_logger().warning(f"PDF: не удалось прочитать текст {docx_path}: {e}")

    def _builtin() -> bool:
        if not text:
            return False
        ok = build_pdf_from_text(
            text, pdf_path, size=size, columns=columns or 1,
            margin_cm=margin_cm, leading_pct=leading_pct,
            title=docx_path.stem)
        return bool(ok and _pdf_looks_valid(pdf_path))

    if engine in ("builtin", "auto") and _builtin():
        _LAST_PDF_ENGINE = "builtin"
        return True

    if engine in ("word", "auto") and _convert_with_word(docx_path, pdf_path):
        _LAST_PDF_ENGINE = "word"
        return True

    if engine in ("libreoffice", "auto") and _convert_with_libreoffice(docx_path, pdf_path):
        _LAST_PDF_ENGINE = "libreoffice"
        return True

    # Последний шанс: встроенный движок, даже если выбран Word/LO.
    if engine != "builtin" and _builtin():
        _LAST_PDF_ENGINE = "builtin"
        return True

    get_logger().error(f"convert_docx_to_pdf failed for {docx_path}")
    return False


# ─── v1.31: Чистая реализация AES-128 / Fernet для автономного шифрования ────
_FERNET_S_BOX = [
    0x63, 0x7c, 0x77, 0x7b, 0xf2, 0x6b, 0x6f, 0xc5, 0x30, 0x01, 0x67, 0x2b, 0xfe, 0xd7, 0xab, 0x76,
    0xca, 0x82, 0xc9, 0x7d, 0xfa, 0x59, 0x47, 0xf0, 0xad, 0xd4, 0xa2, 0xaf, 0x9c, 0xa4, 0x72, 0xc0,
    0xb7, 0xfd, 0x93, 0x26, 0x36, 0x3f, 0xf7, 0xcc, 0x34, 0xa5, 0xe5, 0xf1, 0x71, 0xd8, 0x31, 0x15,
    0x04, 0xc7, 0x23, 0xc3, 0x18, 0x96, 0x05, 0x9a, 0x07, 0x12, 0x80, 0xe2, 0xeb, 0x27, 0xb2, 0x75,
    0x09, 0x83, 0x2c, 0x1a, 0x1b, 0x6e, 0x5a, 0xa0, 0x52, 0x3b, 0xd6, 0xb3, 0x29, 0xe3, 0x2f, 0x84,
    0x53, 0xd1, 0x00, 0xed, 0x20, 0xfc, 0xb1, 0x5b, 0x6a, 0xcb, 0xbe, 0x39, 0x4a, 0x4c, 0x58, 0xcf,
    0xd0, 0xef, 0xaa, 0xfb, 0x43, 0x4d, 0x33, 0x85, 0x45, 0xf9, 0x02, 0x7f, 0x50, 0x3c, 0x9f, 0xa8,
    0x51, 0xa3, 0x40, 0x8f, 0x92, 0x9d, 0x38, 0xf5, 0xbc, 0xb6, 0xda, 0x21, 0x10, 0xff, 0xf3, 0xd2,
    0xcd, 0x0c, 0x13, 0xec, 0x5f, 0x97, 0x44, 0x17, 0xc4, 0xa7, 0x7e, 0x3d, 0x64, 0x5d, 0x19, 0x73,
    0x60, 0x81, 0x4f, 0xdc, 0x22, 0x2a, 0x90, 0x88, 0x46, 0xee, 0xb8, 0x14, 0xde, 0x5e, 0x0b, 0xdb,
    0xe0, 0x32, 0x3a, 0x0a, 0x49, 0x06, 0x24, 0x5c, 0xc2, 0xd3, 0xac, 0x62, 0x91, 0x95, 0xe4, 0x79,
    0xe7, 0xc8, 0x37, 0x6d, 0x8d, 0xd5, 0x4e, 0xa9, 0x6c, 0x56, 0xf4, 0xea, 0x65, 0x7a, 0xae, 0x08,
    0xba, 0x78, 0x25, 0x2e, 0x1c, 0xa6, 0xb4, 0xc6, 0xe8, 0xdd, 0x74, 0x1f, 0x4b, 0xbd, 0x8b, 0x8a,
    0x70, 0x3e, 0xb5, 0x66, 0x48, 0x03, 0xf6, 0x0e, 0x61, 0x35, 0x57, 0xb9, 0x86, 0xc1, 0x1d, 0x9e,
    0xe1, 0xf8, 0x98, 0x11, 0x69, 0xd9, 0x8e, 0x94, 0x9b, 0x1e, 0x87, 0xe9, 0xce, 0x55, 0x28, 0xdf,
    0x8c, 0xa1, 0x89, 0x0d, 0xbf, 0xe6, 0x42, 0x68, 0x41, 0x99, 0x2d, 0x0f, 0xb0, 0x54, 0xbb, 0x16,
]
_FERNET_R_CON = [0x00, 0x01, 0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80, 0x1B, 0x36]

def _fernet_sub_word(word): return [_FERNET_S_BOX[b] for b in word]
def _fernet_rot_word(word): return word[1:] + word[:1]
def _fernet_key_expansion(key):
    w = [list(key[i:i+4]) for i in range(0, 16, 4)]
    for i in range(4, 44):
        temp = list(w[i - 1])
        if i % 4 == 0:
            temp = _fernet_sub_word(_fernet_rot_word(temp))
            temp[0] ^= _FERNET_R_CON[i // 4]
        w.append([a ^ b for a, b in zip(w[i - 4], temp)])
    return [b for word in w for b in word]

def _fernet_add_round_key(state, rkey): return [s ^ k for s, k in zip(state, rkey)]
def _fernet_sub_bytes(state): return [_FERNET_S_BOX[b] for b in state]
def _fernet_shift_rows(state):
    return [
        state[0], state[5], state[10], state[15],
        state[4], state[9], state[14], state[3],
        state[8], state[13], state[2], state[7],
        state[12], state[1], state[6], state[11]
    ]

def _fernet_xtimes(b): return ((b << 1) ^ 0x1B) & 0xFF if (b & 0x80) else (b << 1)
def _fernet_mix_single_column(a):
    t = a[0] ^ a[1] ^ a[2] ^ a[3]
    u = a[0]
    a[0] ^= t ^ _fernet_xtimes(a[0] ^ a[1])
    a[1] ^= t ^ _fernet_xtimes(a[1] ^ a[2])
    a[2] ^= t ^ _fernet_xtimes(a[2] ^ a[3])
    a[3] ^= t ^ _fernet_xtimes(a[3] ^ u)
    return a

def _fernet_mix_columns(state):
    out = []
    for c in range(4):
        out.extend(_fernet_mix_single_column(state[c*4 : c*4 + 4]))
    return out

def _fernet_aes_encrypt_block(key, block):
    rkeys = _fernet_key_expansion(key)
    state = _fernet_add_round_key(list(block), rkeys[:16])
    for r in range(1, 10):
        state = _fernet_sub_bytes(state)
        state = _fernet_shift_rows(state)
        state = _fernet_mix_columns(state)
        state = _fernet_add_round_key(state, rkeys[r*16 : (r+1)*16])
    state = _fernet_sub_bytes(state)
    state = _fernet_shift_rows(state)
    state = _fernet_add_round_key(state, rkeys[160:176])
    return bytes(state)

def pure_fernet_encrypt(data: bytes, key: bytes = b"legalyze-fernet-key-32bytes-long!") -> bytes:
    """Чисто-питоновская совместимая реализация Fernet (RFC Fernet / cryptography) без C-зависимостей."""
    import hmac
    import struct
    import base64
    import hashlib
    raw_key = hashlib.sha256(key).digest()
    signing_key = raw_key[:16]
    encryption_key = raw_key[16:]

    iv = os.urandom(16)
    current_time = int(time.time())

    pad_len = 16 - (len(data) % 16)
    padded = data + bytes([pad_len] * pad_len)

    ciphertext = bytearray()
    prev = iv
    for i in range(0, len(padded), 16):
        block = bytes(x ^ y for x, y in zip(padded[i:i+16], prev))
        enc = _fernet_aes_encrypt_block(encryption_key, block)
        ciphertext.extend(enc)
        prev = enc

    basic_parts = bytes([0x80]) + struct.pack(">Q", current_time) + iv + bytes(ciphertext)
    digest = hmac.new(signing_key, basic_parts, hashlib.sha256).digest()
    return base64.urlsafe_b64encode(basic_parts + digest)


def get_encrypt_tool_function():
    """
    v1.31: Подключает функцию encrypt_bytes из encrypt_tool.py.
    Ищет encrypt_tool.py в текущей директории, в корне репозитория и рядом со скриптом.
    При необходимости изолирует загрузку от Tkinter GUI или использует чистый Fernet fallback.
    """
    candidates = [
        Path("encrypt_tool.py"),
        Path.cwd() / "encrypt_tool.py",
        Path.cwd().parent / "encrypt_tool.py",
    ]
    if "__file__" in globals() and globals().get("__file__"):
        try:
            p_file = Path(globals()["__file__"]).resolve()
            candidates.extend([
                p_file.parent / "encrypt_tool.py",
                p_file.parent.parent / "encrypt_tool.py",
            ])
        except Exception:
            pass
    tool_file = None
    for cand in candidates:
        if cand.is_file():
            tool_file = cand
            break

    # 1. Попытка прямого импорта
    if tool_file:
        try:
            sys_path_added = False
            tool_dir = str(tool_file.parent.resolve())
            if tool_dir not in sys.path:
                sys.path.insert(0, tool_dir)
                sys_path_added = True
            try:
                import encrypt_tool  # type: ignore
                if hasattr(encrypt_tool, "encrypt_bytes"):
                    return encrypt_tool.encrypt_bytes
            finally:
                if sys_path_added and tool_dir in sys.path:
                    sys.path.remove(tool_dir)
        except Exception:
            pass

        # 2. Безопасный разбор файла без импорта Tkinter
        try:
            code = tool_file.read_text(encoding="utf-8")
            p_app = code.find("class App")
            header = code[:p_app] if p_app != -1 else code
            lines = []
            for line in header.splitlines():
                if "from tkinter" in line or "import tkinter" in line:
                    continue
                lines.append(line)
            cleaned_code = "\n".join(lines)
            ns: dict = {}
            exec(cleaned_code, ns)
            if "encrypt_bytes" in ns:
                return ns["encrypt_bytes"]
        except Exception as e:
            get_logger().warning(f"get_encrypt_tool_function parse error: {e}")

    # 3. Fallback через установленный cryptography
    try:
        import base64
        import hashlib
        from cryptography.fernet import Fernet
        key = b"legalyze-fernet-key-32bytes-long!"
        f = Fernet(base64.urlsafe_b64encode(hashlib.sha256(key).digest()))
        return f.encrypt
    except Exception:
        pass

    # 4. Высоконадёжный чистый Python fallback: Fernet RFC (полная совместимость)
    return pure_fernet_encrypt


def encrypt_file_with_tool(src_path: Path, enc_path: Path) -> bool:
    """
    v1.31: Шифрует файл с помощью encrypt_tool.py и сохраняет в enc_path.
    """
    src_path = Path(src_path)
    enc_path = Path(enc_path)
    if not src_path.is_file():
        return False
    data = src_path.read_bytes()
    enc_fn = get_encrypt_tool_function()
    if enc_fn is None:
        get_logger().error("encrypt_tool.py недоступен или библиотека cryptography не установлена")
        return False
    enc_bytes = enc_fn(data)
    enc_path.parent.mkdir(parents=True, exist_ok=True)
    enc_path.write_bytes(enc_bytes)
    return True


# ── v1.56: архив prompts (как prompts.7z) ───────────────────────────────────
PROMPTS_ARCHIVE_MAP = {
    "законодательная база": ("ПРОМТ", "ЗБ"),
    "регламент огп": ("РЕГЛАМЕНТ ОГП", "РОГП"),
    "устав fib": ("УСТАВ FIB", "УFIB"),
    "устав lscsd": ("УСТАВ LSCSD", "УLSCSD"),
    "устав lspd": ("УСТАВ LSPD", "УLSPD"),
}


def prompts_folder_names(doc_name: str) -> tuple:
    """Имя документа -> (папка в архиве, короткое имя .enc)."""
    key = re.sub(r"\s+", " ", str(doc_name or "")).strip().lower().replace("ё", "е")
    if key in PROMPTS_ARCHIVE_MAP:
        return PROMPTS_ARCHIVE_MAP[key]
    words = [w for w in re.split(r"\s+", str(doc_name or "").strip()) if w]
    if not words:
        return "ДОК", "ДОК"
    folder = " ".join(words).upper()
    if len(words) > 1 and words[0].lower().startswith("устав"):
        short = "У" + words[-1].upper()
    else:
        short = "".join(w[0] for w in words).upper() or "ДОК"
    return folder, short


def collect_prompts_entries(out_dir, server_titles) -> list:
    """Список (путь внутри архива, файл .enc) в структуре prompts.7z."""
    out_dir = Path(out_dir)
    entries = []
    for title in server_titles or []:
        docs_dir = out_dir / "Серверы" / (safe_name(title) or "server") / DOCUMENTS_DIRNAME
        if not docs_dir.is_dir():
            continue
        zb_enc = None
        for docx in sorted(docs_dir.glob("*.docx")):
            if docx.name.startswith("clean_"):
                continue
            enc = docx.with_suffix(".enc")
            if not enc.is_file():
                continue
            folder, short = prompts_folder_names(docx.stem)
            entries.append((f"prompts/{title}/{folder}/{short}.enc", enc))
            if docx.stem.strip().lower().startswith("законодательная база"):
                zb_enc = enc
        if zb_enc is not None:
            entries.append((f"prompts/{title}_ПРОМТ.pdfenc", zb_enc))
    return entries


def _find_7z_exe():
    import shutil as _shutil
    for name in ("7z", "7za", "7z.exe", "7za.exe"):
        path = _shutil.which(name)
        if path:
            return path
    if platform.system() == "Windows":
        for cand in (r"C:\Program Files\7-Zip\7z.exe",
                     r"C:\Program Files (x86)\7-Zip\7z.exe"):
            if Path(cand).is_file():
                return cand
    return None


def build_prompts_archive(out_dir, server_titles) -> Path | None:
    """Собирает <Результаты>/prompts.7z со структурой prompts.7z.

    Порядок движков: py7zr -> 7z.exe -> ZIP (prompts.zip), чтобы архив
    появился даже без 7-Zip.
    """
    out_dir = Path(out_dir)
    entries = collect_prompts_entries(out_dir, server_titles)
    if not entries:
        return None

    target = out_dir / "prompts.7z"
    try:
        target.unlink()
    except FileNotFoundError:
        pass
    except Exception:
        pass

    try:
        import py7zr  # type: ignore
        with py7zr.SevenZipFile(target, "w") as z:
            for arc, src in entries:
                z.write(src, arc)
        return target
    except Exception as e:
        get_logger().warning(f"prompts.7z: py7zr недоступен ({e})")

    exe = _find_7z_exe()
    if exe:
        import subprocess
        import tempfile
        try:
            with tempfile.TemporaryDirectory() as td:
                tmp = Path(td)
                for arc, src in entries:
                    dst = tmp / arc
                    dst.parent.mkdir(parents=True, exist_ok=True)
                    dst.write_bytes(Path(src).read_bytes())
                subprocess.run([exe, "a", "-t7z", "-bso0", "-bsp0",
                                str(target.resolve()), "prompts"],
                               cwd=str(tmp), check=True, timeout=600)
            if target.is_file():
                return target
        except Exception as e:
            get_logger().warning(f"prompts.7z: 7z.exe не сработал ({e})")

    # Fallback: обычный ZIP, чтобы архив всё равно появился.
    import zipfile
    zip_path = out_dir / "prompts.zip"
    try:
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            for arc, src in entries:
                z.write(src, arc)
        return zip_path
    except Exception as e:
        get_logger().error(f"prompts.zip: {e}")
        return None


# ── v1.56: состав документов (какие темы попадают в .enc) ──────────────────
DOCS_MANIFEST_NAME = "_состав.json"


def documents_manifest_path(docs_dir) -> Path:
    return Path(docs_dir) / DOCS_MANIFEST_NAME


def save_documents_manifest(docs_dir, server_title: str, items: list) -> bool:
    """Пишет состав документов сервера (этап 3). items — список dict."""
    try:
        docs_dir = Path(docs_dir)
        docs_dir.mkdir(parents=True, exist_ok=True)
        payload = {"format": "ultiparser-docs/1", "server": server_title,
                   "saved_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                   "documents": items}
        documents_manifest_path(docs_dir).write_text(
            json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return True
    except Exception as e:
        get_logger().warning(f"manifest save failed {docs_dir}: {e}")
        return False


def load_documents_manifest(docs_dir):
    p = documents_manifest_path(docs_dir)
    if not p.is_file():
        return None
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("documents"), list):
            return data
    except Exception as e:
        get_logger().warning(f"manifest load failed {p}: {e}")
    return None


def manifest_from_clean_docx(docs_dir, name: str) -> list:
    """v1.56: состав темы из clean_<имя>.docx, если манифеста ещё нет.

    В clean-копии каждая тема записана как:
        тема создана <дата>
        {
        <название>
        <url>
    Достаточно пары «название + ссылка» после строки «{».
    """
    clean = Path(docs_dir) / ("clean_" + safe_name(name) + ".docx")
    if not clean.is_file():
        return []
    try:
        doc = Document(str(clean))
    except Exception:
        return []
    paras = [(p.text or "").strip() for p in doc.paragraphs]
    threads = []
    i = 0
    while i < len(paras) - 2:
        if paras[i] == "{":
            title, url = paras[i + 1], paras[i + 2]
            if url.startswith("http") and "/threads/" in url:
                threads.append({"title": title, "url": url})
                i += 3
                continue
        i += 1
    return threads


def collect_documents_composition(out_dir, server_titles) -> list:
    """Состав документов всех выбранных серверов для окна этапа 4."""
    out_dir = Path(out_dir)
    result = []
    for title in server_titles or []:
        docs_dir = out_dir / "Серверы" / (safe_name(title) or "server") / DOCUMENTS_DIRNAME
        if not docs_dir.is_dir():
            continue
        man = load_documents_manifest(docs_dir)
        if not man:
            # v1.56: манифеста нет (документы собраны раньше) — восстанавливаем
            # состав из clean_<имя>.docx.
            items = []
            for p_doc in sorted(docs_dir.glob("*.docx")):
                if p_doc.name.startswith("clean_"):
                    continue
                name = p_doc.stem
                th = manifest_from_clean_docx(docs_dir, name)
                if th:
                    items.append({
                        "name": name,
                        "file": p_doc.name,
                        "prompt": name.strip().lower().startswith("законодательная"),
                        "threads": th,
                    })
            if not items:
                continue
            man = {"server": title, "documents": items}
        for item in man.get("documents") or []:
            if not isinstance(item, dict):
                continue
            name = item.get("name") or ""
            docx = docs_dir / (safe_name(name) + ".docx")
            if not docx.is_file():
                continue
            threads = [t for t in (item.get("threads") or [])
                       if isinstance(t, dict) and t.get("url")]
            if not threads:
                continue
            result.append({
                "server": man.get("server") or title,
                "docs_dir": docs_dir,
                "docx": docx,
                "name": name,
                "prompt": bool(item.get("prompt")),
                "threads": threads,
            })
    return result


def topic_search_dirs(out_dir, docs_dir=None) -> list:
    """Где искать JSON тем: <Результаты>/Темы, темы сервера и вложенные."""
    dirs = []
    bases = [Path(out_dir)]
    if docs_dir:
        bases.append(Path(docs_dir).parent)
    for base in bases:
        try:
            cands = [base / TOPICS_SUBDIR]
            cands += [p for p in base.glob("**/" + TOPICS_SUBDIR) if p.is_dir()]
        except Exception:
            cands = []
        for c in cands:
            try:
                if c.is_dir() and c.resolve() not in [d.resolve() for d in dirs]:
                    dirs.append(c)
            except Exception:
                pass
    return dirs


def rebuild_document_docx(docx_path, threads, server_title: str, *, prompt_text: str = "",
                          markup: bool = True, search_dirs=None,
                          topic_filters=None, abbreviations=None, telegraph=None,
                          ocr_min_global: int = 0):
    """v1.56: пересобирает <имя>.docx и clean_<имя>.docx из выбранных тем.

    Возвращает (ok, добавлено_тем). Текст берётся из JSON тем, формат — как
    на этапе 3 (куча + clean).
    """
    docx_path = Path(docx_path)
    dirs = search_dirs or []
    cache = {}
    order = []
    for t in threads or []:
        title = t.get("title", "")
        found_path, data = find_topic_json_for_thread(dirs, t)
        if not data:
            get_logger().warning(f"rebuild {docx_path.name}: нет JSON темы {title}")
            continue
        key = norm_thread_url(t.get("url") or (data or {}).get("url", ""))
        cache[key] = data
        order.append({"url": key, "title": (data or {}).get("title") or title})

    if not order:
        return False, 0

    lines = threads_to_lines(order, cache, topic_filters=topic_filters,
                             abbreviations=abbreviations, telegraph=telegraph,
                             ocr_min_global=ocr_min_global)
    header = [docx_path.stem, f"СЕРВЕР: {server_title}", ""]
    doc_lines = header + lines
    if markup:
        doc_lines = markup_document_lines(doc_lines)

    doc = build_selective_docx(prompt_text, doc_lines, flat=True)
    doc.save(docx_path)
    clean = build_selective_docx(prompt_text, doc_lines, flat=False)
    clean.save(docx_path.with_name("clean_" + docx_path.name), clean=True)
    return True, len(order)


class Project:
    def __init__(self, root_url: str):
        host = urlparse(root_url).netloc or "forum"
        self.dir = SERVERS_ROOT / safe_name(host, 60)
        self.dir.mkdir(parents=True, exist_ok=True)
        self.struct = self.dir / STRUCTURE_FILE
        self.cfg = self.dir / CONFIG_FILE
        self.cookies = self.dir / COOKIES_FILE
        self.checks = self.dir / CHECKS_FILE
        self.out = self.dir / OUTPUT_SUBDIR
        self.cache_dir = self.dir / CACHE_SUBDIR
        self.cache_dir.mkdir(parents=True, exist_ok=True)

    def save_struct(self, nodes) -> bool:
        if not nodes:
            get_logger().warning(
                "save_struct: попытка сохранить ПУСТУЮ структуру отклонена, "
                "существующий structure.json не тронут"
            )
            return False
        self.struct.write_text(
            json.dumps([n.to_dict() for n in nodes], ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return True

    def load_struct(self):
        if not self.struct.exists():
            return None
        try:
            return [Node.from_dict(d) for d in json.loads(self.struct.read_text(encoding="utf-8"))]
        except Exception:
            return None

    def save_config(self, data: dict):
        cur = self.load_config()
        cur.update(data)
        self.cfg.write_text(json.dumps(cur, ensure_ascii=False, indent=2), encoding="utf-8")

    def load_config(self) -> dict:
        if not self.cfg.exists():
            return {}

        try:
            return normalize_config(json.loads(self.cfg.read_text(encoding="utf-8-sig")))
        except Exception as e:
            get_logger().error(f"Не удалось прочитать конфиг {self.cfg}: {e}")
            return {}

    def save_cookies(self, cookies: list):
        self.cookies.write_text(
            json.dumps(cookies, ensure_ascii=False, indent=2, default=str),
            encoding="utf-8",
        )

    def load_cookies(self) -> list:
        if not self.cookies.exists():
            return []
        try:
            return json.loads(self.cookies.read_text(encoding="utf-8"))
        except Exception:
            return []

    def save_checks(self, data: dict):
        """
        Сохраняет состояние галочек и пометок.
        data = {
            'checks': {url: bool, ...},
            'marks':  {url: mark_value, ...},
            'thread_checks': {thread_url: bool, ...}
        }
        """
        self.checks.write_text(
            json.dumps(data, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def load_checks(self) -> dict:
        if not self.checks.exists():
            return {}
        try:
            return json.loads(self.checks.read_text(encoding="utf-8"))
        except Exception:
            return {}

    def load_thread_cache(self, thread_url: str):
        return load_thread_cache(self.dir, thread_url)

    def save_thread_cache(self, thread_url: str, data: dict, checksum: str, fpo: bool = None):
        save_thread_cache(self.dir, thread_url, data, checksum, fpo)


def compute_html_checksum(html: str) -> str:
    """
    SHA-256 только от стабильного содержимого постов темы.
    Игнорирует динамические элементы: счётчики, токены, время посещения и т.д.
    """
    if not html:
        return ""
    try:
        soup = BeautifulSoup(html, BS_PARSER)

        # Удаляем все динамические блоки перед снятием контрольной суммы
        for sel in (
            "script", "style", "noscript",
            # XenForo динамика
            "[data-xf-init]", ".js-visitorMenuBody",
            ".p-navgroup--member", ".p-navgroup--guest",
            # Счётчики просмотров/ответов — меняются при каждом заходе
            ".structItem-cell--meta", ".structItem-cell--latest",
            ".message-lastPost", ".node-stats",
            # CSRF и скрытые поля
            "input[name='_xfToken']", "input[name='_xfRequestUri']",
            # Реклама и баннеры
            ".p-footer", ".p-header", "header", "footer",
            # Навигация
            "nav", ".p-nav", ".p-breadcrumbs", ".pageNav",
            # Онлайн-индикаторы и аватары (содержат временные ссылки)
            ".message-avatar", ".avatarWrapper",
            # Временные метки "онлайн X минут назад" и т.п.
            ".u-concealed", "[data-last-click]",
        ):
            for tag in soup.select(sel):
                tag.decompose()

        # Собираем только содержимое постов
        post_parts = []
        for article in soup.select("article.message, .js-post, .message--post"):
            # Автор
            author = ""
            for s in (".message-name .username", ".username", "[itemprop='name']"):
                t = article.select_one(s)
                if t:
                    author = t.get_text(strip=True)
                    break

            # Тело поста
            body = (
                article.select_one(".message-body .bbWrapper")
                or article.select_one(".bbWrapper")
                or article.select_one(".message-body")
            )
            body_text = body.get_text(separator=" ", strip=True) if body else ""

            if author or body_text:
                post_parts.append(f"{author}::{body_text}")

        if not post_parts:
            # Fallback: если посты не нашлись — берём заголовок темы
            title_tag = soup.select_one("h1.p-title-value, h1.p-title, h1")
            fallback = title_tag.get_text(strip=True) if title_tag else html[:500]
            normalized = re.sub(r'\s+', ' ', fallback).strip()
            return hashlib.sha256(normalized.encode('utf-8')).hexdigest()

        combined = "\n".join(post_parts)
        normalized = re.sub(r'\s+', ' ', combined).strip()
        return hashlib.sha256(normalized.encode('utf-8')).hexdigest()

    except Exception:
        # При любой ошибке парсинга — используем старый метод как fallback
        normalized = re.sub(r'\s+', ' ', html or '').strip()
        return hashlib.sha256(normalized.encode('utf-8')).hexdigest()


def cache_path_for(project_dir: Path, thread_url: str) -> Path:
    """Путь к файлу кэша для конкретной темы."""
    key = hashlib.md5(thread_url.encode()).hexdigest()
    cache_dir = project_dir / CACHE_SUBDIR
    cache_dir.mkdir(parents=True, exist_ok=True)
    return cache_dir / f"{key}.json"


def load_thread_cache(project_dir: Path, thread_url: str):
    """Загружает кэш темы. Возвращает dict или None."""
    p = cache_path_for(project_dir, thread_url)
    if not p.exists():
        return None
    try:
        return json.loads(p.read_text(encoding='utf-8'))
    except Exception:
        return None


def save_thread_cache(project_dir: Path, thread_url: str, data: dict, checksum: str, fpo: bool = None):
    p = cache_path_for(project_dir, thread_url)
    payload = {'checksum': checksum, 'data': data, 'fpo': fpo}
    p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')


def get_thread_checksum_from_web(http: HttpClient, thread_url: str) -> tuple:
    """
    Загружает HTML темы и вычисляет контрольную сумму.
    Возвращает (html, checksum) или (None, None).
    """
    html = http.get(thread_url)
    if not html:
        return None, None
    return html, compute_html_checksum(html)

_EASYOCR_READER = None
_OCR_ENGINE_LOCK = threading.RLock()  # v1.46: EasyOCR не потокобезопасен


def _detect_image_ext(url: str, data: bytes) -> str:
    if data.startswith(b"\xff\xd8\xff"):
        return ".jpg"
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return ".png"
    if data.startswith(b"GIF87a") or data.startswith(b"GIF89a"):
        return ".gif"
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return ".webp"
    if data.startswith(b"BM"):
        return ".bmp"
    ext = os.path.splitext(urlparse(url).path)[1].lower()
    if ext in (".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp"):
        return ext
    return ".img"


def _valid_image_bytes(data) -> bool:
    if not data or len(data) < 50 or len(data) > OCR_IMAGE_MAX_BYTES:
        return False
    low = data[:1000].lstrip().lower()
    if low.startswith(b"<html") or low.startswith(b"<!doctype"):
        return False
    if low.startswith(b"{") or low.startswith(b"["):
        return False
    return True

def _download_image_bytes(url: str, cookies=None, referer: str = FORUM_BASE_URL,
                          timeout: int = 30, ua_variant: int = 0) -> bytes:
    if not url:
        return None
    try:
        if url.lower().startswith("data:"):
            try:
                b64 = url.split(",", 1)[1]
                return base64.b64decode(b64)
            except Exception:
                return None
        if url.startswith("//"):
            url = "https:" + url
        cookie_dict = {}
        try:
            if urlparse(url).netloc.lower().endswith(FORUM_HOST):
                for c in cookies or []:
                    name = c.get("name")
                    if name:
                        cookie_dict[name] = c.get("value", "")
        except Exception:
            cookie_dict = {}
        uas = [
            UA,
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:132.0) Gecko/20100101 Firefox/132.0",
            "Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 "
            "(KHTML, like Gecko) Version/17.0 Mobile/15E148 Safari/604.1",
        ]
        headers = {
            "User-Agent": uas[ua_variant % len(uas)],
            "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
            "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
            "Referer": referer or FORUM_BASE_URL,
            "Sec-Fetch-Dest": "image",
            "Sec-Fetch-Mode": "no-cors",
            "Sec-Fetch-Site": "cross-site",
        }
        r = requests.get(url, headers=headers, cookies=cookie_dict, timeout=timeout)
        if not r.ok:
            return None
        if not _valid_image_bytes(r.content):
            return None
        return r.content
    except Exception:
        return None

def _download_image_curl(url: str, timeout: int = 15) -> bytes:
    if not url:
        return None
    exe = shutil.which("curl") or ("curl.exe" if sys.platform == "win32" else None)
    if not exe:
        return None
    try:
        p = subprocess.run(
            [exe, "-s", "-S", "-L", "--max-time", str(timeout),
             "-A", UA, "-e", FORUM_BASE_URL, url],
            capture_output=True, timeout=timeout + 5,
        )
        if p.returncode == 0 and _valid_image_bytes(p.stdout):
            return p.stdout
    except Exception:
        pass
    return None

def get_doc_download_info(url: str, anchor_text: str = '') -> tuple[str, str]:
    """
    v1.39: Определяет, является ли ссылка документом (Google Docs / Sheets / Slides / Drive,
    Яндекс.Диск или прямая ссылка на .pdf, .docx, .xlsx, .doc, .xls, .txt, .csv, .rtf, .odt).
    Возвращает (download_url, suggested_filename) или (None, None).
    """
    if not url or not isinstance(url, str):
        return None, None
    u = url.strip()
    try:
        p = urlparse(u)
    except Exception:
        return None, None
    netloc = p.netloc.lower()
    path = p.path

    # Не скачиваем ссылки на форум как документы
    if FORUM_HOST in netloc:
        return None, None

    # Очистка якорного текста для использования в имени файла
    clean_anchor = re.sub(r'[^\w\s\d_-]', '', anchor_text or '').strip()
    if clean_anchor.lower() in ('гиперссылка', 'ссылка', 'документ', 'файл', 'link', 'клик', 'тут', 'здесь'):
        clean_anchor = ''

    # 1. Google Docs (/document/d/<id>/...) -> экспорт в docx
    m_doc = re.search(r'docs\.google\.com/document/d/([a-zA-Z0-9_-]+)', u)
    if m_doc:
        doc_id = m_doc.group(1)
        fname = f'{clean_anchor}.docx' if clean_anchor else f'GoogleDoc_{doc_id[:12]}.docx'
        return f'https://docs.google.com/document/d/{doc_id}/export?format=docx', fname

    # 2. Google Sheets (/spreadsheets/d/<id>/...) -> экспорт в xlsx
    m_sheet = re.search(r'docs\.google\.com/spreadsheets/d/([a-zA-Z0-9_-]+)', u)
    if m_sheet:
        sheet_id = m_sheet.group(1)
        fname = f'{clean_anchor}.xlsx' if clean_anchor else f'GoogleSheet_{sheet_id[:12]}.xlsx'
        return f'https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx', fname

    # 3. Google Presentation / Slides (/presentation/d/<id>/...) -> экспорт в pdf
    m_pres = re.search(r'docs\.google\.com/presentation/d/([a-zA-Z0-9_-]+)', u)
    if m_pres:
        pres_id = m_pres.group(1)
        fname = f'{clean_anchor}.pdf' if clean_anchor else f'GoogleSlide_{pres_id[:12]}.pdf'
        return f'https://docs.google.com/presentation/d/{pres_id}/export/pdf', fname

    # 4. Google Drive File (/file/d/<id>/...) -> прямая ссылка на скачивание
    m_drive = re.search(r'drive\.google\.com/file/d/([a-zA-Z0-9_-]+)', u)
    if m_drive:
        file_id = m_drive.group(1)
        fname = f'{clean_anchor}.bin' if clean_anchor else f'GoogleDrive_{file_id[:12]}.bin'
        return f'https://drive.google.com/uc?export=download&id={file_id}', fname

    # 5. Яндекс.Диск публичные ссылки
    if 'disk.yandex.' in netloc and ('/i/' in path or '/d/' in path):
        fname = f'{clean_anchor}.bin' if clean_anchor else f'YandexDisk_{path.rstrip("/").split("/")[-1]}.bin'
        yandex_api = f'https://cloud-api.yandex.net/v1/disk/public/resources/download?public_key={u}'
        try:
            r = requests.get(yandex_api, timeout=10)
            if r.status_code == 200:
                d_href = r.json().get('href')
                if d_href:
                    return d_href, fname
        except Exception:
            pass

    # 6. Прямые документы по расширению файла
    doc_extensions = ('.pdf', '.docx', '.doc', '.xlsx', '.xls', '.csv', '.rtf', '.odt', '.txt')
    path_low = path.lower()
    for ext in doc_extensions:
        if path_low.endswith(ext):
            raw_name = path.rstrip('/').split('/')[-1]
            fname = f'{clean_anchor}{ext}' if clean_anchor else raw_name
            return u, fname

    return None, None


def download_document_file(doc_url: str, save_path: Path, timeout: int = 30) -> bool:
    """
    v1.39: Скачивает документ по URL с защитой от повреждённых/пустых файлов и HTML-страниц ошибок.
    Сохраняет по указанному пути save_path.
    """
    if not doc_url or not save_path:
        return False
    try:
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Accept': '*/*',
        }
        resp = requests.get(doc_url, headers=headers, timeout=timeout, allow_redirects=True, stream=True)
        if resp.status_code != 200:
            return False

        content_chunks = []
        downloaded_bytes = 0
        for chunk in resp.iter_content(chunk_size=65536):
            if chunk:
                content_chunks.append(chunk)
                downloaded_bytes += len(chunk)
                if downloaded_bytes > 100 * 1024 * 1024:  # лимит 100 МБ на документ
                    break

        content = b''.join(content_chunks)
        if len(content) < 32:
            return False

        # Проверка, не вернулась ли HTML-страница ошибки (например, 404 Google Docs в HTML)
        sample = content[:300].lower()
        if b'<!doctype html' in sample or b'<html' in sample:
            # Если ожидался docx или pdf, а пришел html - это страница ошибки/доступа
            if save_path.suffix.lower() in ('.docx', '.xlsx', '.pdf', '.doc', '.xls'):
                return False

        save_path.parent.mkdir(parents=True, exist_ok=True)
        save_path.write_bytes(content)
        return True
    except Exception as e:
        get_logger().warning(f'download_document_file {doc_url}: {e}')
        return False

def _download_image_via_proxy(proxy_url: str, cookies=None, timeout: int = 15) -> bytes:
    if not proxy_url:
        return None
    try:
        u = proxy_url
        if u.startswith("//"):
            u = "https:" + u
        if u.startswith("/"):
            u = urljoin(FORUM_BASE_URL, u)
        if not u.startswith("http"):
            return None
        cookie_dict = {}
        for c in cookies or []:
            name = c.get("name")
            if name:
                cookie_dict[name] = c.get("value", "")
        headers = {
            "User-Agent": UA,
            "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
            "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
            "Referer": FORUM_BASE_URL,
            "Sec-Fetch-Dest": "image",
            "Sec-Fetch-Mode": "no-cors",
            "Sec-Fetch-Site": "same-origin",
        }
        r = requests.get(u, headers=headers, cookies=cookie_dict, timeout=timeout)
        if r.ok and _valid_image_bytes(r.content):
            return r.content
    except Exception:
        pass
    return None

def _download_image_browser_tab(driver, url: str, timeout: int = 25) -> bytes:
    if not url or not url.startswith("http"):
        return None
    try:
        original = driver.current_window_handle
    except Exception:
        return None
    before = set(driver.window_handles)
    try:
        driver.set_script_timeout(timeout)
        driver.execute_script("window.open(arguments[0], '_blank');", url)
    except Exception:
        return None
    new_handle = None
    t0 = time.monotonic()
    while time.monotonic() - t0 < 2:
        diff = set(driver.window_handles) - before
        if diff:
            new_handle = diff.pop()
            break
        time.sleep(0.2)
    if not new_handle:
        return None
    try:
        driver.switch_to.window(new_handle)
        t1 = time.monotonic()
        while time.monotonic() - t1 < 4:
            try:
                if driver.execute_script("return document.readyState;") == "complete":
                    break
            except Exception:
                break
            time.sleep(0.3)
        script = (
            "const cb = arguments[arguments.length - 1];"
            "try {"
            "  fetch(window.location.href, {credentials: 'include'})"
            "    .then(r => r.ok ? r.arrayBuffer() : null)"
            "    .then(buf => {"
            "      if (!buf || buf.byteLength < 50 || buf.byteLength > 20971520) { cb(null); return; }"
            "      const bytes = new Uint8Array(buf);"
            "      let binary = '';"
            "      const chunk = 0x8000;"
            "      for (let i = 0; i < bytes.length; i += chunk) {"
            "        binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));"
            "      }"
            "      cb(btoa(binary));"
            "    })"
            "    .catch(() => cb(null));"
            "} catch (e) { cb(null); }"
        )
        b64 = driver.execute_async_script(script)
        if not b64:
            return None
        raw = base64.b64decode(b64)
        if _valid_image_bytes(raw):
            return raw
        return None
    except Exception:
        return None
    finally:
        try:
            if new_handle in set(driver.window_handles):
                driver.close()
        except Exception:
            pass
        try:
            driver.switch_to.window(original)
        except Exception:
            pass


_last_ocr_engine = ""

def _ocr_log_event(images_dir, event: dict):
    """v1.34/v1.36: Многофункциональный логгер OCR (структурированный JSONL + текстовый лог + единый поток)."""
    try:
        ld = Path(images_dir)
        ld.mkdir(parents=True, exist_ok=True)
        event["ts"] = time.strftime("%Y-%m-%d %H:%M:%S")

        # 1. Структурированный JSONL
        jsonl_path = ld / "ocr_events.jsonl"
        with jsonl_path.open("a", encoding="utf-8") as f:
            f.write(json.dumps(event, ensure_ascii=False) + "\n")

        # 2. Человекочитаемый лог-файл ocr_debug.log
        txt_path = ld / "ocr_debug.log"
        status = event.get("status", "unknown").upper()
        url = event.get("url", "")
        engine = event.get("engine", "") or "none"
        reason = event.get("reason", "") or ""
        chars = event.get("chars", 0)
        dur = event.get("duration_sec", 0.0)
        dims = event.get("dimensions", "")
        size = event.get("size_bytes", 0)

        line = f"[{event['ts']}] [{status}] url={url} | size={size}B {dims} | engine={engine} | chars={chars} | dur={dur:.2f}s"
        if reason:
            line += f" | info={reason}"
        with txt_path.open("a", encoding="utf-8") as f:
            f.write(line + "\n")

        # v1.36: Дублируем в единый лог приложения и в единую телеметрию
        _lg = get_logger()
        if hasattr(_lg, "info"):
            _lg.info(f"[OCR] [{status}] url={url} | chars={chars} | engine={engine} | dur={dur:.2f}s")
        elif hasattr(_lg, "debug"):
            _lg.debug(f"[OCR] [{status}] url={url} | chars={chars} | engine={engine} | dur={dur:.2f}s")
        if "unified_telemetry_event" in globals():
            unified_telemetry_event("ocr", status.lower(), url=url, chars=chars, engine=engine, duration_sec=dur, reason=reason)
    except Exception as e:
        get_logger().debug(f"Failed to log OCR event: {e}")

# ─────────────────────────────────────────────────────────────────────────
# v1.47: профиль OCR — параметры распознавания, которые можно подобрать
# в «OCR-лаборатории» и сохранить для основного парсера.
# ─────────────────────────────────────────────────────────────────────────
OCR_PROFILE_FILE = "ocr_profile.json"
OCR_LAB_REFS_FILE = "ocr_lab_refs.json"   # эталонные тексты для калибровки

# Разрешённые символы. v1.47: ПРОБЕЛ ВКЛЮЧЁН — без него EasyOCR не может
# ставить пробелы внутри строки, и текст склеивался («ОФИСАГЕНЕРАЛЬН»).
OCR_ALLOWLIST_NO_SPACE = (
    "АБВГДЕЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЫЬЭЮЯабвгдежзийклмнопрстуфхцчшщъыьэюя"
    "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"
    ".,;:!?()[]{}<>\"'«»—–-+%#@&*=/\\|№"
)
OCR_ALLOWLIST_WITH_SPACE = OCR_ALLOWLIST_NO_SPACE + " "

OCR_DEFAULT_PREPROCESS = {
    "exif": True,
    "invert_auto": True,
    "invert": False,
    "upscale": 0,          # 0 = авто
    "contrast": 1.25,
    "sharpness": 1.6,
    "median3": True,
    "border": 20,
}

OCR_DEFAULT_EASYOCR = {
    "detail": 1,
    "paragraph": False,
    "text_threshold": 0.6,
    "low_text": 0.3,
    "link_threshold": 0.3,
    "canvas_size": 2560,
    "mag_ratio": 1.5,
    "slope_ths": 0.1,
    "height_ths": 0.5,
    "width_ths": 0.5,
    "decoder": "beamsearch",
    "beamWidth": 5,
    "batch_size": 1,
    "workers": 0,
    "allowlist": "with_space",   # "with_space" | "no_space" | "none"
    "min_conf": 0.25,
}

OCR_DEFAULT_PROFILE = {
    "version": 1,
    "name": "default",
    "engine": "easyocr",              # "easyocr" | "tesseract"
    "passes": ["proc", "orig", "rot180"],
    "preprocess": dict(OCR_DEFAULT_PREPROCESS),
    "easyocr": dict(OCR_DEFAULT_EASYOCR),
    "tesseract": {"lang": "rus+eng", "threshold": 150},
}

_OCR_PROFILE_CACHE = {"mtime": None, "profile": None}


def _deep_update(dst: dict, src: dict) -> dict:
    for k, v in (src or {}).items():
        if isinstance(v, dict) and isinstance(dst.get(k), dict):
            _deep_update(dst[k], v)
        else:
            dst[k] = v
    return dst


def ocr_profile_path() -> Path:
    return Path(SERVERS_ROOT) / OCR_PROFILE_FILE


def load_ocr_profile(force: bool = False) -> dict:
    """Читает ocr_profile.json (с кэшем по mtime и мержем с дефолтами)."""
    path = ocr_profile_path()
    try:
        mtime = path.stat().st_mtime if path.is_file() else None
    except Exception:
        mtime = None
    if not force and _OCR_PROFILE_CACHE["profile"] is not None and _OCR_PROFILE_CACHE["mtime"] == mtime:
        return copy.deepcopy(_OCR_PROFILE_CACHE["profile"])

    prof = copy.deepcopy(OCR_DEFAULT_PROFILE)
    if mtime is not None:
        try:
            data = json.loads(path.read_text(encoding="utf-8-sig"))
            if isinstance(data, dict):
                _deep_update(prof, data)
        except Exception as e:
            get_logger().warning(f"ocr_profile.json: {e}")
    _OCR_PROFILE_CACHE["mtime"] = mtime
    _OCR_PROFILE_CACHE["profile"] = prof
    return copy.deepcopy(prof)


def save_ocr_profile(profile: dict) -> Path:
    prof = copy.deepcopy(OCR_DEFAULT_PROFILE)
    _deep_update(prof, profile or {})
    path = ocr_profile_path()
    try:
        path.write_text(json.dumps(prof, ensure_ascii=False, indent=2), encoding="utf-8")
        _OCR_PROFILE_CACHE["mtime"] = path.stat().st_mtime
        _OCR_PROFILE_CACHE["profile"] = prof
    except Exception as e:
        get_logger().error(f"Не удалось сохранить профиль OCR: {e}")
    return path


def ocr_allowlist(profile: dict) -> str:
    mode = str(((profile or {}).get("easyocr") or {}).get("allowlist", "with_space"))
    if mode == "none":
        return None
    if mode == "no_space":
        return OCR_ALLOWLIST_NO_SPACE
    return OCR_ALLOWLIST_WITH_SPACE


def ocr_readtext_params(profile: dict) -> dict:
    """Параметры reader.readtext() из профиля (без служебных ключей)."""
    params = dict((profile or {}).get("easyocr") or {})
    params.pop("min_conf", None)
    allow = ocr_allowlist(profile)
    if allow is None:
        params.pop("allowlist", None)
    else:
        params["allowlist"] = allow
    return params


# ── оценка качества распознавания для калибровки ──────────────────────────
def normalize_ocr_text(text: str) -> str:
    """Нормализация для сравнения с эталоном: регистр, ё→е, пунктуация, пробелы."""
    s = (text or "").lower().replace("ё", "е")
    s = re.sub(r"[^\w\s]+", " ", s, flags=re.UNICODE)
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def ocr_similarity(reference: str, recognized: str) -> float:
    """Насколько распознанный текст похож на эталон (0..1).

    50 % — посимвольное сходство, 50 % — совпадение слов (F1).
    Слова важны: именно они наказывают склейку «словослово» без пробелов.
    """
    a = normalize_ocr_text(reference)
    b = normalize_ocr_text(recognized)
    if not a or not b:
        return 0.0
    char_ratio = difflib.SequenceMatcher(None, a, b, autojunk=False).ratio()
    wa, wb = a.split(), b.split()
    if wa and wb:
        from collections import Counter
        common = Counter(wa) & Counter(wb)
        overlap = sum(common.values())
        prec = overlap / len(wb)
        rec = overlap / len(wa)
        f1 = (2 * prec * rec / (prec + rec)) if (prec + rec) else 0.0
    else:
        f1 = 0.0
    return round(0.5 * char_ratio + 0.5 * f1, 4)


def _ocr_edit_ops(a, b) -> int:
    """Число правок (замена = 1) по опкодам SequenceMatcher — основа CER/WER."""
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    edits = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        if tag == "replace":
            edits += max(i2 - i1, j2 - j1)
        elif tag == "delete":
            edits += i2 - i1
        else:  # insert
            edits += j2 - j1
    return edits


def ocr_error_rates(reference: str, recognized: str) -> tuple:
    """v1.47: CER (по символам) и WER (по словам) — 0.0 = идеально.

    Считаются по нормализованному тексту (регистр, ё→е, пунктуация),
    пробелы сохраняются: пропавшие пробелы увеличивают CER.
    """
    a = normalize_ocr_text(reference)
    b = normalize_ocr_text(recognized)
    if not a:
        return (0.0, 0.0) if not b else (1.0, 1.0)
    cer = min(_ocr_edit_ops(a, b) / max(len(a), 1), 1.0)
    wa, wb = a.split(), b.split()
    wer = min(_ocr_edit_ops(wa, wb) / max(len(wa), 1), 1.0) if wa else 0.0
    return round(cer, 4), round(wer, 4)


# ── v1.48: пространство поиска для авто-калибровки ───────────────────────
OCR_SEARCH_RANGES = {
    "contrast": (0.9, 1.8),
    "sharpness": (1.0, 2.5),
    "text_threshold": (0.4, 0.8),
    "low_text": (0.2, 0.45),
    "link_threshold": (0.2, 0.8),
    "mag_ratio": (1.0, 2.3),
    "width_ths": (0.2, 0.9),
    "height_ths": (0.3, 0.9),
}
OCR_SEARCH_UPSCALES = (1.0, 1.25, 1.5, 1.75, 2.0, 2.5, 3.0)
OCR_SEARCH_BORDERS = (0, 10, 20, 30, 40)
OCR_SEARCH_CANVAS = (2000, 2560, 3200, 4000)
OCR_SEARCH_ALLOWLISTS = ("with_space", "with_space", "no_space", "none")
OCR_SEARCH_PASSES = (["proc"], ["proc"], ["proc", "orig"],
                     ["proc", "orig", "rot180"])
OCR_SEARCH_NUM_KEYS = ("text_threshold", "low_text", "link_threshold",
                       "mag_ratio", "width_ths", "height_ths")


def _clamp(v, lo, hi):
    return lo if v < lo else hi if v > hi else v


def url_under_prefix(url: str, prefix: str) -> bool:
    """v1.52: лежит ли URL внутри раздела-сервера `prefix`."""
    u = norm_url(url or "").rstrip("/")
    p = norm_url(prefix or "").rstrip("/")
    if not u or not p:
        return False
    return u == p or u.startswith(p + "/") or u.startswith(p + "?") or u.startswith(p + "#")


def server_allowed(owner_url: str, allowed_prefixes) -> bool:
    """v1.52: можно ли обрабатывать узел с таким сервером-владельцем.

    Пустой владелец (узел вне серверов или владелец не определён) —
    разрешаем: такой узел выбран вручную. Запрещаем только известный
    ЧУЖОЙ сервер.
    """
    if not allowed_prefixes:
        return True
    if not owner_url:
        return True
    own = norm_url(owner_url).rstrip("/")
    return any(own == norm_url(p).rstrip("/") for p in allowed_prefixes)


def owner_server_url(url: str, server_urls) -> str:
    """v1.52: самый длинный подходящий сервер-владелец для URL ('' — не найден)."""
    best = ""
    for p in server_urls or []:
        if url_under_prefix(url, p) and len(norm_url(p)) > len(norm_url(best)):
            best = p
    return best


# v1.52: «хлебные крошки» — настоящая цепочка предков страницы.
BREADCRUMB_SELECTORS = (
    "ul.breadcrumb a[href]",
    ".breadcrumb li a[href]",
    "nav.breadcrumb a[href]",
    ".p-breadcrumbs a[href]",
    '[itemprop="itemListElement"] a[href]',
)


def breadcrumb_urls(soup, base: str = "") -> list:
    """v1.52: ссылки крошек страницы (без дублей, в порядке появления)."""
    if soup is None:
        return []
    out, seen = [], set()
    for sel in BREADCRUMB_SELECTORS:
        try:
            anchors = soup.select(sel)
        except Exception:
            continue
        for a in anchors:
            href = (a.get("href") or "").strip()
            if not href or href.startswith("#"):
                continue
            u = abs_url(href, base) if base else href.rstrip("/")
            key = norm_url(u)
            if not key or key in seen:
                continue
            seen.add(key)
            out.append(u)
    return out


def owner_from_page(soup, page_url: str, server_urls) -> str:
    """v1.52: сервер-владелец страницы по её крошкам.

    URL разделов XenForo плоские (`/forums/slug.ID/`), поэтому по префиксу
    родителя владельца не вычислить. Крошки содержат настоящих предков —
    по ним и находим сервер. Нет крошек/совпадений → '' (владелец
    неизвестен, такой узел не блокируем).
    """
    if not server_urls:
        return ""
    base = base_of(page_url) if page_url else ""
    cands = list(breadcrumb_urls(soup, base))
    if page_url:
        cands.append(page_url)
    best = ""
    for u in cands:
        own = owner_server_url(u, server_urls)
        if own and len(norm_url(own)) > len(norm_url(best)):
            best = own
    return best


# ── v1.52: покоординатный подъём — по одному параметру за пробу ───────────
OCR_HILL_NUMERIC = ("contrast", "sharpness", "text_threshold", "low_text",
                    "link_threshold", "mag_ratio", "width_ths", "height_ths")
OCR_HILL_LISTS = {
    "upscale": OCR_SEARCH_UPSCALES,
    "border": OCR_SEARCH_BORDERS,
    "canvas_size": OCR_SEARCH_CANVAS,
    "allowlist": ("with_space", "no_space", "none"),
    "passes": (["proc"], ["proc", "orig"]),
}
OCR_HILL_DISCRETE = ("upscale", "border", "canvas_size", "allowlist",
                     "passes", "median3", "paragraph", "engine")
OCR_HILL_ORDER = OCR_HILL_NUMERIC + OCR_HILL_DISCRETE


def ocr_hill_step_size(key: str) -> float:
    """Начальный шаг: ~8 % диапазона параметра (не меньше 0.01)."""
    if key not in OCR_SEARCH_RANGES:
        return 0.0
    lo, hi = OCR_SEARCH_RANGES[key]
    return max(0.01, round((hi - lo) * 0.08, 2))


def ocr_hill_grow(key: str, step: float) -> float:
    """Шаг растёт, пока параметр улучшает результат (до 30 % диапазона)."""
    if key not in OCR_SEARCH_RANGES:
        return step
    lo, hi = OCR_SEARCH_RANGES[key]
    return min(round(step * 1.6, 2), round((hi - lo) * 0.30, 2))


def ocr_hill_shrink(key: str, step: float) -> float:
    """Шаг уменьшается после неудачи (до 0.01)."""
    if key not in OCR_SEARCH_RANGES:
        return step
    return max(round(step * 0.5, 2), 0.01)


def ocr_hill_exhausted(key: str, step: float) -> bool:
    """Числовой параметр дошёл до минимального шага — двигаться уже некуда."""
    return key in OCR_SEARCH_RANGES and step <= 0.011


def _ocr_closest_index(values, cur) -> int:
    """Индекс текущего значения в списке дискретного параметра."""
    for i, v in enumerate(values):
        if v == cur:
            return i
    if isinstance(cur, (int, float)):
        best_i, best_d = 0, None
        for i, v in enumerate(values):
            try:
                d = abs(float(v) - float(cur))
            except (TypeError, ValueError):
                continue
            if best_d is None or d < best_d:
                best_i, best_d = i, d
        return best_i
    return 0


def ocr_step_param(profile: dict, key: str, direction: int, step: float = 0.0):
    """v1.52: сдвиг ОДНОГО параметра на один шаг.

    Числовой параметр двигается на `step` (с округлением до 0.01), дискретный —
    на одну позицию в списке, флаг — переключается. `None` означает, что
    двигаться некуда (граница диапазона/край списка).
    """
    prof = copy.deepcopy(profile or OCR_DEFAULT_PROFILE)
    pre = prof.setdefault("preprocess", {})
    eo = prof.setdefault("easyocr", {})

    holder = None
    if key in ("contrast", "sharpness"):
        holder = pre
    elif key in OCR_SEARCH_NUM_KEYS:
        holder = eo

    if holder is not None:
        lo, hi = OCR_SEARCH_RANGES[key]
        cur = float(holder.get(key) if holder.get(key) is not None else (lo + hi) / 2)
        new = round(_clamp(cur + direction * step, lo, hi), 2)
        if abs(new - cur) < 1e-9:
            return None
        holder[key] = new
    elif key in OCR_HILL_LISTS:
        values = OCR_HILL_LISTS[key]
        if key == "passes":
            target, cur = prof, list(prof.get("passes") or ["proc"])
        elif key in ("upscale", "border"):
            target, cur = pre, pre.get(key)
        else:
            target, cur = eo, eo.get(key)
        idx = _ocr_closest_index(values, cur)
        nxt = idx + direction
        if nxt < 0 or nxt >= len(values):
            return None
        target[key] = copy.deepcopy(values[nxt])
    elif key in ("median3", "paragraph"):
        target = pre if key == "median3" else eo
        target[key] = not bool(target.get(key))
    elif key == "engine":
        prof["engine"] = "tesseract" if prof.get("engine") != "tesseract" else "easyocr"
    else:
        return None

    pre["invert_auto"] = not bool(pre.get("invert"))
    return prof


def ocr_random_profile(base: dict = None, rng=None) -> dict:
    """v1.48: случайная точка в пространстве параметров OCR."""
    rng = rng or random.Random()
    prof = copy.deepcopy(base or OCR_DEFAULT_PROFILE)
    pre = prof.setdefault("preprocess", {})
    eo = prof.setdefault("easyocr", {})
    pre["upscale"] = rng.choice(OCR_SEARCH_UPSCALES)
    pre["contrast"] = round(rng.uniform(*OCR_SEARCH_RANGES["contrast"]), 2)
    pre["sharpness"] = round(rng.uniform(*OCR_SEARCH_RANGES["sharpness"]), 2)
    pre["border"] = rng.choice(OCR_SEARCH_BORDERS)
    pre["median3"] = rng.random() < 0.6
    pre["invert"] = rng.random() < 0.15
    pre["invert_auto"] = not pre["invert"]
    for key in OCR_SEARCH_NUM_KEYS:
        eo[key] = round(rng.uniform(*OCR_SEARCH_RANGES[key]), 2)
    eo["canvas_size"] = rng.choice(OCR_SEARCH_CANVAS)
    eo["paragraph"] = rng.random() < 0.2
    eo["allowlist"] = rng.choice(OCR_SEARCH_ALLOWLISTS)
    prof["passes"] = copy.deepcopy(rng.choice(OCR_SEARCH_PASSES))
    prof["engine"] = "easyocr" if rng.random() > 0.08 else "tesseract"
    return prof


def ocr_profile_fingerprint(profile: dict) -> str:
    """v1.52: отпечаток набора параметров — по нему отсекаем повторы.

    В отпечаток не входят name/calibration: два профиля с одинаковыми
    параметрами, но разными подписями — это один и тот же тест.
    """
    prof = profile or {}
    return json.dumps([prof.get("engine"), prof.get("passes"),
                       prof.get("preprocess"), prof.get("easyocr")],
                      sort_keys=True, default=str)


def _ocr_bump_number(container: dict, key: str) -> bool:
    """v1.52: сдвигает число на 0.01, если округление не дало разницы."""
    lo, hi = OCR_SEARCH_RANGES[key]
    try:
        cur = float(container.get(key))
    except (TypeError, ValueError):
        return False
    for step in (0.01, -0.01):
        new = round(_clamp(cur + step, lo, hi), 2)
        if new != round(cur, 2):
            container[key] = new
            return True
    return False


def ocr_mutate_profile(profile: dict, rng=None, strength: float = 0.30) -> dict:
    """v1.48: локальная мутация профиля (1–3 параметра) вокруг лучшего."""
    rng = rng or random.Random()
    prof = copy.deepcopy(profile or OCR_DEFAULT_PROFILE)
    pre = prof.setdefault("preprocess", {})
    eo = prof.setdefault("easyocr", {})
    keys = ("upscale", "contrast", "sharpness", "border", "median3",
            "text_threshold", "low_text", "link_threshold", "mag_ratio",
            "width_ths", "height_ths", "canvas_size", "paragraph",
            "allowlist", "passes", "engine")
    for key in rng.sample(keys, k=rng.randint(1, 3)):
        if key == "upscale":
            pre[key] = rng.choice(OCR_SEARCH_UPSCALES)
        elif key in ("contrast", "sharpness"):
            lo, hi = OCR_SEARCH_RANGES[key]
            cur = float(pre.get(key) or (lo + hi) / 2)
            pre[key] = round(_clamp(cur * (1 + rng.uniform(-strength, strength)), lo, hi), 2)
            if pre[key] == round(cur, 2):
                _ocr_bump_number(pre, key)
        elif key == "border":
            step = rng.choice((-10, -5, 5, 10))
            pre[key] = int(_clamp(int(pre.get(key) or 0) + step, 0, OCR_SEARCH_BORDERS[-1]))
        elif key == "median3":
            pre[key] = not bool(pre.get(key))
        elif key in OCR_SEARCH_NUM_KEYS:
            lo, hi = OCR_SEARCH_RANGES[key]
            cur = float(eo.get(key) or (lo + hi) / 2)
            eo[key] = round(_clamp(cur * (1 + rng.uniform(-strength, strength)), lo, hi), 2)
            if eo[key] == round(cur, 2):
                _ocr_bump_number(eo, key)
        elif key == "canvas_size":
            eo[key] = rng.choice(OCR_SEARCH_CANVAS)
        elif key == "paragraph":
            eo[key] = not bool(eo.get(key))
        elif key == "allowlist":
            eo[key] = rng.choice(OCR_SEARCH_ALLOWLISTS)
        elif key == "passes":
            prof[key] = copy.deepcopy(rng.choice(OCR_SEARCH_PASSES))
        elif key == "engine":
            prof[key] = "tesseract" if prof.get("engine") != "tesseract" else "easyocr"
    pre["invert_auto"] = not bool(pre.get("invert"))
    if ocr_profile_fingerprint(prof) == ocr_profile_fingerprint(profile):
        # Мутация зацепила только флаги/перечисления и ничего не изменила —
        # такой вариант бессмысленно гонять по всем картинкам, двигаем число.
        keys2 = ("contrast", "sharpness") + OCR_SEARCH_NUM_KEYS
        for key in rng.sample(keys2, len(keys2)):
            holder = pre if key in ("contrast", "sharpness") else eo
            _ocr_bump_number(holder, key)
            if ocr_profile_fingerprint(prof) != ocr_profile_fingerprint(profile):
                break
    return prof


def ocr_describe_profile(profile: dict) -> str:
    """v1.48: короткая подпись профиля для таблицы результатов."""
    prof = profile or {}
    pre = prof.get("preprocess") or {}
    eo = prof.get("easyocr") or {}

    def f(v, d=0.0):
        try:
            return float(v)
        except Exception:
            return d

    return (f"up{f(pre.get('upscale', 1.0), 1.0):g} c{f(pre.get('contrast', 1.0), 1.0):g} "
            f"sh{f(pre.get('sharpness', 1.0), 1.0):g} b{int(f(pre.get('border', 0)))} "
            f"lt{f(eo.get('link_threshold', 0.3), 0.3):g} tt{f(eo.get('text_threshold', 0.6), 0.6):g} "
            f"mag{f(eo.get('mag_ratio', 1.5), 1.5):g} w{f(eo.get('width_ths', 0.5), 0.5):g} "
            f"al={eo.get('allowlist', 'with_space')} "
            f"par={int(bool(eo.get('paragraph')))} "
            f"p={'+'.join(str(x) for x in (prof.get('passes') or ['proc']))} "
            f"m3={int(bool(pre.get('median3', True)))} "
            f"{'inv ' if pre.get('invert') else ''}"
            f"eng={prof.get('engine', 'easyocr')}")


OCR_LAB_VARIANTS_SPEC = [
    ("1. Текущий профиль", {}),
    ("2. allowlist без пробела (как было)", {"easyocr": {"allowlist": "no_space"}}),
    ("3. Без allowlist", {"easyocr": {"allowlist": "none"}}),
    ("4. Слова отдельно (link_threshold 0.7)", {"easyocr": {"link_threshold": 0.7, "width_ths": 0.3}}),
    ("5. paragraph=True", {"easyocr": {"paragraph": True}}),
    ("6. mag_ratio 2.0", {"easyocr": {"mag_ratio": 2.0, "canvas_size": 3200}}),
    ("7. Без предобработки", {"preprocess": {"upscale": 1.0, "contrast": 1.0, "sharpness": 1.0,
                                             "median3": False, "border": 0}}),
    ("8. Агрессивная предобработка", {"preprocess": {"upscale": 2.5, "contrast": 1.6,
                                                     "sharpness": 2.2, "border": 30}}),
    ("9. Инверсия", {"preprocess": {"invert": True, "invert_auto": False}}),
    ("10. Только оригинал (без preproc)", {"passes": ["orig"]}),
    ("11. Tesseract", {"engine": "tesseract"}),
]


def ocr_aggregate_scores(results: list) -> list:
    """v1.47: средняя точность и CER/WER по вариантам калибровки.

    results: [(path, variant, text, score|None, seconds, chars, diag, cer, wer), ...]
    Возвращает список словарей, отсортированный по средней точности:
        {"name", "score", "n", "time", "chars", "cer", "wer"}
    """
    agg = {}
    for row in results or []:
        if len(row) < 7:
            continue
        name, score = row[1], row[3]
        if score is None:
            continue
        a = agg.setdefault(name, {"sum": 0.0, "n": 0, "time": 0.0, "chars": 0,
                                  "cer": 0.0, "wer": 0.0})
        a["sum"] += float(score)
        a["n"] += 1
        a["time"] += float(row[4] or 0.0)
        a["chars"] += int(row[5] or 0)
        if len(row) >= 9 and row[7] is not None:
            a["cer"] += float(row[7])
            a["wer"] += float(row[8] or 0.0)
    out = []
    for name, a in agg.items():
        n = max(a["n"], 1)
        out.append({"name": name, "score": a["sum"] / n, "n": a["n"],
                    "time": a["time"] / n, "chars": a["chars"],
                    "cer": a["cer"] / n, "wer": a["wer"] / n})
    out.sort(key=lambda d: (d["score"], d["n"], d["chars"]), reverse=True)
    return out


def ocr_lab_variants(base_profile: dict = None) -> list:
    """Список вариантов (name, profile) для авто-калибровки."""
    base = copy.deepcopy(base_profile or load_ocr_profile())
    out = []
    for name, override in OCR_LAB_VARIANTS_SPEC:
        prof = copy.deepcopy(base)
        _deep_update(prof, override)
        prof["name"] = name
        out.append((name, prof))
    return out


def _ocr_preprocess_image(img, opts=None):
    """v1.47: Предобработка изображения; параметры берутся из профиля OCR.

    opts (все ключи опциональны):
      exif        — авто-поворот по EXIF (bool)
      invert_auto — инвертировать, если фон тёмный (bool)
      invert      — принудительная инверсия (bool)
      upscale     — 0 = авто (x1.5/x2.0 для мелких), иначе множитель
      contrast    — множитель контраста (1.0 = без изменений)
      sharpness   — множитель резкости
      median3     — медианный фильтр 3x3
      border      — белая рамка, px
    Возвращает (PIL.Image, список применённых преобразований).
    """
    from PIL import Image, ImageEnhance, ImageFilter, ImageOps

    o = dict(OCR_DEFAULT_PREPROCESS)
    if isinstance(opts, dict):
        o.update({k: v for k, v in opts.items() if v is not None})

    applied = []
    try:
        if o.get("exif", True):
            try:
                img = ImageOps.exif_transpose(img)
                applied.append("exif")
            except Exception:
                pass

        # Инверсия: принудительно или по средней яркости.
        # v1.53: numpy больше не обязателен — без него средняя яркость
        # считается через PIL.ImageStat (раньше инверсия молча терялась).
        try:
            do_inv = bool(o.get("invert"))
            if not do_inv and o.get("invert_auto", True):
                gray = img.convert("L")
                try:
                    import numpy as _np
                    mean = float(_np.asarray(gray).mean())
                except Exception:
                    from PIL import ImageStat
                    mean = float(ImageStat.Stat(gray).mean[0])
                do_inv = mean < 100
            if do_inv:
                img = ImageOps.invert(img.convert("RGB"))
                applied.append("invert")
        except Exception:
            pass

        # Апскейл
        w, h = img.size
        up = o.get("upscale", 0) or 0
        if isinstance(up, (int, float)) and up > 0:
            scale = float(up)
        else:
            min_side = min(w, h)
            if min_side < 600:
                scale = 2.0
            elif min_side < 900:
                scale = 1.5
            else:
                scale = 1.0
        if scale > 1.0:
            nw, nh = int(w * scale), int(h * scale)
            if max(nw, nh) <= 6000:
                img = img.resize((nw, nh), Image.LANCZOS)
                applied.append(f"upscale_x{scale:g}")

        contrast = float(o.get("contrast", 1.0) or 1.0)
        sharpness = float(o.get("sharpness", 1.0) or 1.0)
        if abs(contrast - 1.0) > 0.01 or abs(sharpness - 1.0) > 0.01:
            try:
                img = ImageEnhance.Contrast(img).enhance(contrast)
                img = ImageEnhance.Sharpness(img).enhance(sharpness)
                applied.append("contrast_sharp")
            except Exception:
                pass

        if o.get("median3", False):
            try:
                img = img.filter(ImageFilter.MedianFilter(size=3))
                applied.append("median3")
            except Exception:
                pass

        border = int(o.get("border", 0) or 0)
        if border > 0:
            try:
                img = ImageOps.expand(img, border=border, fill="white")
                applied.append(f"border{border}")
            except Exception:
                pass
    except Exception:
        pass
    return img, applied


def _ocr_readtext(reader, np_img, params=None, min_conf=0.25, **overrides):
    """v1.47: параметры readtext берутся из профиля OCR (params), overrides — поверх.

    Возвращает (text, avg_confidence, n_blocks).
    """
    base = dict(params) if params else ocr_readtext_params(load_ocr_profile())
    if base.get("allowlist") in (None, "", "none"):
        base.pop("allowlist", None)
    base.setdefault("allowlist", OCR_ALLOWLIST_WITH_SPACE)
    params = base
    params.update(overrides)
    try:
        raw = reader.readtext(np_img, **params)
    except TypeError:
        # Старые версии EasyOCR без allowlist/beamWidth
        params.pop("allowlist", None)
        params.pop("beamWidth", None)
        params.pop("decoder", None)
        raw = reader.readtext(np_img, **params)

    if not raw:
        return "", 0.0, 0

    # Сортировка по строкам (y) и внутри строки (x) для правильного порядка чтения
    def _bbox_center(bbox):
        try:
            xs = [float(p[0]) for p in bbox]
            ys = [float(p[1]) for p in bbox]
            return (min(xs), min(ys))
        except Exception:
            return (0, 0)

    items = []
    for entry in raw:
        try:
            if isinstance(entry, (list, tuple)) and len(entry) >= 3:
                bbox, text, conf = entry[0], str(entry[1]).strip(), float(entry[2])
            elif isinstance(entry, str):
                bbox, text, conf = [[0, 0], [0, 0], [0, 0], [0, 0]], entry.strip(), 1.0
            else:
                continue
        except Exception:
            continue
        if not text or conf < float(min_conf):
            continue
        x, y = _bbox_center(bbox)
        items.append((y, x, text, conf))

    if not items:
        return "", 0.0, 0

    # Группировка в строки: блоки с близким y объединяются
    items.sort(key=lambda t: (t[0], t[1]))
    lines = []
    cur_line = [items[0]]
    cur_y = items[0][0]
    for it in items[1:]:
        if abs(it[0] - cur_y) < 18:
            cur_line.append(it)
        else:
            cur_line.sort(key=lambda t: t[1])
            lines.append(" ".join(t[2] for t in cur_line))
            cur_line = [it]
            cur_y = it[0]
    cur_line.sort(key=lambda t: t[1])
    lines.append(" ".join(t[2] for t in cur_line))

    avg_conf = sum(t[3] for t in items) / len(items)
    text = "\n".join(ln.strip() for ln in lines if ln.strip())
    return text.strip(), avg_conf, len(items)


def _ocr_tesseract_fallback(img, opts: dict = None) -> str:
    """v1.43/v1.47: Fallback на Tesseract (язык/порог — из профиля OCR)."""
    try:
        import pytesseract  # type: ignore
        o = dict((opts or {}))
        lang = str(o.get("lang") or "rus+eng")
        thr = int(o.get("threshold", 150) or 0)
        gray = img.convert("L")
        if thr > 0:
            try:
                gray = gray.point(lambda p: 255 if p > thr else 0, mode="L")
            except Exception:
                pass
        return pytesseract.image_to_string(gray, lang=lang).strip()
    except Exception:
        return ""


def _get_ocr_reader():
    """Ленивая загрузка EasyOCR-модели (потокобезопасно, v1.46)."""
    global _EASYOCR_READER
    with _OCR_ENGINE_LOCK:
        if _EASYOCR_READER is not None:
            return _EASYOCR_READER
        import easyocr
        try:
            _EASYOCR_READER = easyocr.Reader(["ru", "en"], verbose=False, gpu=True)
            dev_str = f"GPU: {_CUDA_DEVICE_NAME}" if _CUDA_DEVICE_NAME else "GPU"
            print(f"  ⚡ [EasyOCR] Модель загружена на {dev_str}")
        except Exception as _gpu_e:
            print(f"  ℹ [EasyOCR] Запуск на GPU не удался ({_gpu_e}), переключение на CPU...")
            _EASYOCR_READER = easyocr.Reader(["ru", "en"], verbose=False, gpu=False)
            print("  ℹ [EasyOCR] Модель загружена на CPU")
    return _EASYOCR_READER


def _ocr_image_bytes(data: bytes, diag: dict = None, profile: dict = None) -> str:
    """v1.47: распознавание по профилю (движок, предобработка, параметры, проходы).

    profile=None → берётся ocr_profile.json (если файла нет — дефолты).
    """
    global _last_ocr_engine
    if diag is None:
        diag = {}
    if not data:
        diag["error"] = "no_data"
        _last_ocr_engine = ""
        return ""
    if not HAS_PIL:
        diag["error"] = "pillow_not_installed"
        _last_ocr_engine = ""
        return ""

    prof = profile or load_ocr_profile()
    diag["profile"] = prof.get("name") or "default"
    engine = str(prof.get("engine") or "easyocr").lower()

    try:
        from PIL import Image
        import io
        img = Image.open(io.BytesIO(data)).convert("RGB")
        diag["dimensions"] = f"{img.width}x{img.height}"
    except Exception as e:
        diag["error"] = f"pil_open_failed: {e}"
        get_logger().debug(f"OCR PIL open failed: {e}")
        return ""

    # Предобработка по параметрам профиля
    try:
        img_proc, applied = _ocr_preprocess_image(img, prof.get("preprocess") or {})
        diag["preprocess"] = ",".join(applied) if applied else "none"
    except Exception:
        img_proc = img
        diag["preprocess"] = "failed"

    params = ocr_readtext_params(prof)
    min_conf = float((prof.get("easyocr") or {}).get("min_conf", 0.25))
    passes = [str(x).lower() for x in (prof.get("passes") or ["proc"])]
    t_opts = prof.get("tesseract") or {}

    # Движок Tesseract — без EasyOCR
    if engine == "tesseract":
        t_text = _ocr_tesseract_fallback(img_proc, t_opts)
        if t_text:
            _last_ocr_engine = "Tesseract"
            diag["engine"] = "Tesseract"
            diag["passes"] = "tesseract"
            return t_text.strip()
        diag["error"] = "tesseract_empty"
        _last_ocr_engine = ""
        return ""

    easyocr_err = None
    best_text = ""
    best_conf = 0.0
    try:
        try:
            import ssl
            ssl._create_default_https_context = ssl._create_unverified_context
        except Exception:
            pass

        import numpy as np
        reader = _get_ocr_reader()

        sources = {
            "proc": lambda: img_proc,
            "orig": lambda: img,
            "rot180": lambda: img_proc.rotate(180, expand=True),
            "orig_rot180": lambda: img.rotate(180, expand=True),
        }
        done = []
        for pname in passes:
            make = sources.get(pname)
            if make is None:
                continue
            try:
                with _OCR_ENGINE_LOCK:
                    text, conf, n = _ocr_readtext(
                        reader, np.array(make()), params=params, min_conf=min_conf
                    )
            except Exception:
                continue
            done.append(f"{pname}:{n}@{conf:.2f}")
            if not text:
                continue
            # Лучший проход: уверенность, при близкой — длина текста
            if (not best_text) or conf > best_conf + 0.02 or (
                abs(conf - best_conf) <= 0.02 and len(text) > len(best_text)
            ):
                best_text, best_conf = text, conf
        if done:
            diag["passes"] = " ".join(done)

        if best_text:
            _last_ocr_engine = "EasyOCR"
            diag["engine"] = "EasyOCR"
            diag["confidence"] = round(best_conf, 3)
            return best_text.strip()
        diag["easyocr_empty"] = True
    except Exception as e:
        easyocr_err = str(e)
        diag["easyocr_error"] = easyocr_err
        get_logger().debug(f"OCR EasyOCR error: {e}")

    # Fallback на Tesseract
    try:
        t_text = _ocr_tesseract_fallback(img_proc, t_opts)
        if t_text and len(t_text.strip()) >= 3:
            _last_ocr_engine = "Tesseract"
            diag["engine"] = "Tesseract"
            return t_text.strip()
    except Exception:
        pass

    _last_ocr_engine = ""
    if easyocr_err:
        diag["error"] = f"EasyOCR: {easyocr_err}"
    elif diag.get("easyocr_empty"):
        diag["error"] = "no_text_found_by_engines"
    else:
        diag["error"] = "no_ocr_engines_available"
    return ""


_IMAGE_HOSTS = (
    "ibb.co", "i.ibb.co", "imgur.com", "i.imgur.com",
    "yapx.ru", "i.yapx.ru", "postimg.cc", "i.postimg.cc",
    "imgbb.com", "radikal.host", "fastpic.org", "imageban.ru",
)
_IMAGE_EXTENSIONS = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".avif")

def _is_image_or_host_url(url: str) -> bool:
    """Проверяет, является ли ссылка прямой на картинку или ссылку на фотохостинг."""
    image_hosts = (
        "ibb.co", "i.ibb.co", "imgur.com", "i.imgur.com",
        "yapx.ru", "i.yapx.ru", "postimg.cc", "i.postimg.cc",
        "imgbb.com", "radikal.host", "fastpic.org", "imageban.ru",
    )
    image_extensions = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".avif")
    if not url or not isinstance(url, str):
        return False
    try:
        p = urlparse(url)
        if not p.scheme or not p.netloc:
            return False
        host = p.netloc.lower()
        if any(h == host or host.endswith("." + h) for h in image_hosts):
            return True
        path = p.path.lower()
        if any(path.endswith(ext) for ext in image_extensions):
            return True
    except Exception:
        pass
    return False


def _clean_extracted_url(u: str) -> str:
    """Очищает URL от случайных обрамляющих скобок, кавычек и пунктуации."""
    if not u or not isinstance(u, str):
        return ""
    u = u.strip()
    u = re.sub(r"^[<\"'\(\[\{]+", "", u)
    u = re.sub(r"[\.,;:!?\>\"'\)\]\}]+$", "", u)
    return u.strip()


def _resolve_image_host_direct_url(url: str) -> str:
    """
    Преобразует страницы просмотра популярных фотохостингов в прямой URL изображения.
    Например:
      - ImageBan: https://imageban.ru/show/YYYY/MM/DD/hash/ext -> https://i1.imageban.ru/out/YYYY/MM/DD/hash.ext
      - Imgur: https://imgur.com/a/ID или /gallery/ID или /ID -> https://i.imgur.com/ID.png
    """
    if not url or not isinstance(url, str):
        return ""
    url = _clean_extracted_url(url)
    try:
        p = urlparse(url)
        host = (p.netloc or "").lower()
        path = p.path or ""

        # 1. ImageBan: https://imageban.ru/show/YYYY/MM/DD/<id>/<ext> или /show/YYYY/MM/DD/<id>.<ext>
        if "imageban.ru" in host:
            m = re.match(r"^/show/(\d{4})/(\d{2})/(\d{2})/([a-zA-Z0-9]+)(?:/|\.)([a-zA-Z0-9]+)$", path)
            if m:
                year, month, day, img_id, ext = m.groups()
                return f"https://i1.imageban.ru/out/{year}/{month}/{day}/{img_id}.{ext}"

        # 2. Imgur: https://imgur.com/a/<id> или /gallery/<id> или /<id>
        if "imgur.com" in host and not host.startswith("i."):
            m = re.match(r"^/(?:a|gallery)/([a-zA-Z0-9]+)", path)
            if m:
                img_id = m.group(1)
                return f"https://i.imgur.com/{img_id}.png"
            m = re.match(r"^/([a-zA-Z0-9]{5,8})$", path)
            if m:
                img_id = m.group(1)
                return f"https://i.imgur.com/{img_id}.png"
    except Exception:
        pass
    return url


def _ocr_worth_running(data: bytes) -> bool:
    """Стоит ли гнать движок OCR: отсекает иконки/пустышки/разделители (v1.17/v1.37)."""
    if not data or len(data) < OCR_MIN_BYTES:
        return False
    try:
        from PIL import Image
        import io as _io
        with Image.open(_io.BytesIO(data)) as img:
            w, h = img.size
        # v1.37: Отсекаем слишком узкие полосы и крошечные значки оформления
        if min(w, h) < OCR_MIN_DIM or (w * h) < OCR_MIN_AREA:
            return False
    except Exception:
        pass
    return True


def _ocr_content_key(data: bytes) -> str:
    try:
        return hashlib.sha256(data or b"").hexdigest()[:32]
    except Exception:
        return ""


# v1.44: Версия OCR-кэша. При смене движка/параметров распознавания кэш
# инвалидируется автоматически (старые .txt файлы игнорируются).
OCR_CACHE_VERSION = "v143"


def _ocr_lookup_by_content(data: bytes, images_dir) -> str | None:
    """Уже распознанный такой же файл (другой URL, то же содержимое)?"""
    if not data:
        return None
    try:
        p = Path(images_dir) / f"c_{_ocr_content_key(data)}.{OCR_CACHE_VERSION}.txt"
        if p.exists():
            return p.read_text(encoding="utf-8")
    except Exception:
        pass
    return None


def _ocr_store_by_content(data: bytes, images_dir, text: str):
    try:
        p = Path(images_dir) / f"c_{_ocr_content_key(data)}.{OCR_CACHE_VERSION}.txt"
        if not p.exists():
            p.write_text(text or "", encoding="utf-8")
    except Exception:
        pass


def prefetch_image_file(block: dict, ctx: dict) -> dict:
    """v1.46: Стадия DOWNLOAD конвейера — скачать картинку, НЕ распознавая её.

    Возвращает {"status": "ready"|"dead"|"skip", "url", "url_hash", "img_path"}.
    Файл кладётся в images_dir под именем {sha256(url)}{ext}; `_process_image_block`
    затем находит его и сразу переходит к OCR (скачивание уже не нужно).
    """
    src = (block.get("src") or "").strip()
    if not src:
        return {"status": "skip"}
    url = _resolve_image_host_direct_url(src.split("#")[0])
    if url.startswith("//"):
        url = "https:" + url
    images_dir = Path(ctx.get("images_dir") or (Path.cwd() / IMAGES_SUBDIR))
    images_dir.mkdir(parents=True, exist_ok=True)
    url_hash = hashlib.sha256(url.encode("utf-8")).hexdigest()
    ocr_path = images_dir / f"{url_hash}.{OCR_CACHE_VERSION}.txt"
    dead_path = images_dir / f"{url_hash}.dead"
    meta_path = images_dir / f"{url_hash}.url.txt"

    # OCR уже в кэше — качать нечего
    try:
        if ocr_path.is_file() and ocr_path.read_text(encoding="utf-8").strip():
            return {"status": "ready", "url": url, "url_hash": url_hash, "img_path": None}
    except Exception:
        pass

    # Негативный кэш
    if dead_path.is_file():
        try:
            if (time.time() - dead_path.stat().st_mtime) < (IMAGE_DEAD_TTL_DAYS * 86400):
                return {"status": "dead", "url": url, "url_hash": url_hash}
            dead_path.unlink(missing_ok=True)
        except Exception:
            pass

    existing = [p for p in images_dir.glob(f"{url_hash}.*") if p.suffix.lower() != ".txt"]
    if existing:
        return {"status": "ready", "url": url, "url_hash": url_hash, "img_path": existing[0]}

    raw = None
    proxy_url = (block.get("original_src") or "").strip()
    if proxy_url.startswith("/"):
        proxy_url = urljoin(FORUM_BASE_URL, proxy_url)
    fetcher = ctx.get("fetcher")
    if callable(fetcher):
        try:
            res = fetcher(url, proxy_url=proxy_url)
        except Exception:
            res = None
        raw = res[0] if isinstance(res, tuple) else res
    if not raw:
        raw = _download_image_bytes(
            url,
            cookies=ctx.get("cookies"),
            referer=ctx.get("referer") or FORUM_BASE_URL,
            timeout=IMAGE_FALLBACK_TIMEOUT,
        )
    if not raw:
        try:
            dead_path.write_text(f"{time.time()}|{url}", encoding="utf-8")
        except Exception:
            pass
        _ocr_log_event(images_dir, {
            "status": "download_failed",
            "url": url,
            "url_hash": url_hash,
            "reason": "Не удалось скачать изображение (стадия DOWNLOAD)",
        })
        return {"status": "dead", "url": url, "url_hash": url_hash}

    ext = _detect_image_ext(url, raw)
    img_path = images_dir / f"{url_hash}{ext}"
    try:
        img_path.write_bytes(raw)
        meta_path.write_text(url, encoding="utf-8")
    except Exception:
        pass
    return {"status": "ready", "url": url, "url_hash": url_hash, "img_path": img_path}


def _process_image_block(block: dict, ctx: dict) -> list:
    src = (block.get("src") or "").strip()
    alt = (block.get("alt") or "").strip()
    proxy_url = (block.get("original_src") or "").strip()
    if not src:
        return []
    if ctx.get("count", 0) >= OCR_MAX_IMAGES_PER_POST:
        return []
    ctx["count"] = ctx.get("count", 0) + 1
    url = _resolve_image_host_direct_url(src.split("#")[0])
    if url.startswith("//"):
        url = "https:" + url
    em = ctx.get("emitter")
    pid = ctx.get("parent_id")
    seq_box = ctx.get("seq_box")
    if isinstance(seq_box, list) and seq_box:
        seq_box[0] += 1
        disp_no = seq_box[0]
    else:
        disp_no = ctx.get("count", 0)
    seen = ctx.get("seen")
    if isinstance(seen, dict) and url in seen:
        if em and pid:
            s_dup = em.step_added(pid, f"🖼 Изображение #{disp_no}", "🖼")
            em.step_state(s_dup, "done", "дубль URL — из памяти")
        return [dict(b) for b in seen[url]]
    s_img = None
    if em and pid:
        s_img = em.step_added(pid, f"🖼 Изображение #{disp_no}", "🖼")
        em.step_state(s_img, "running")
    images_dir = Path(ctx.get("images_dir") or (Path.cwd() / IMAGES_SUBDIR))
    images_dir.mkdir(parents=True, exist_ok=True)
    url_hash = hashlib.sha256(url.encode("utf-8")).hexdigest()
    # v1.44: OCR-кэш версионируется — при обновлении движка (v1.43) старый
    # кэш с ошибками ("Ng" вместо "№" и т.п.) не подхватывается, OCR
    # выполняется заново улучшенным пайплайном.
    ocr_path = images_dir / f"{url_hash}.{OCR_CACHE_VERSION}.txt"
    meta_path = images_dir / f"{url_hash}.url.txt"
    dead_path = images_dir / f"{url_hash}.dead"
    # v1.37: Постоянный негативный кэш на диске с TTL
    if dead_path.is_file():
        try:
            mtime = dead_path.stat().st_mtime
            if (time.time() - mtime) < (IMAGE_DEAD_TTL_DAYS * 86400):
                if em and s_img:
                    em.step_state(s_img, "done", "сбойная ссылка (дисковый кэш)")
                if isinstance(ctx.get("seen"), dict):
                    ctx["seen"][url] = []
                return []
            else:
                dead_path.unlink(missing_ok=True)
        except Exception:
            pass
    img_candidates = [
        p for p in images_dir.glob(f"{url_hash}.*")
        if p.suffix.lower() != ".txt"
    ]
    img_path = img_candidates[0] if img_candidates else None
    raw = None
    method = ""
    t_start = time.monotonic()
    if img_path is None:
        s_dl = None
        if em and s_img:
            s_dl = em.step_added(s_img, "Скачивание", "⬇")
            em.step_state(s_dl, "running")
        fetcher = ctx.get("fetcher")
        if callable(fetcher):
            try:
                res = fetcher(url, proxy_url=proxy_url)
            except Exception:
                res = None
            if isinstance(res, tuple):
                raw = res[0]
                method = res[1] or ""
            else:
                raw = res
        if not raw:
            raw = _download_image_bytes(
                url,
                cookies=ctx.get("cookies"),
                referer=ctx.get("referer") or FORUM_BASE_URL,
                timeout=IMAGE_FALLBACK_TIMEOUT,
            )
            if raw:
                method = "requests_fallback"
        elapsed = time.monotonic() - t_start
        if not raw:
            if em and s_dl:
                em.step_state(s_dl, "error", f"не скачалось ({elapsed:.1f}с)")
            if em and s_img:
                em.step_state(s_img, "error", f"не скачалось ({elapsed:.1f}с)")
            # v1.34/1.37: Логируем сбой скачивания и сохраняем негативный маркер
            try:
                dead_path.write_text(f"{time.time()}|{url}", encoding="utf-8")
            except Exception:
                pass
            _ocr_log_event(images_dir, {
                "status": "download_failed",
                "url": url,
                "url_hash": url_hash,
                "reason": f"Не удалось скачать изображение (таймаут/ошибка сети, {elapsed:.1f}с)",
                "duration_sec": elapsed,
            })
            if isinstance(ctx.get("seen"), dict):
                ctx["seen"][url] = []
            return []
        if em and s_dl:
            size_kb = len(raw) // 1024
            em.step_state(s_dl, "done", f"{size_kb} КБ, {method or 'direct'}, {elapsed:.1f}с")
        ext = _detect_image_ext(url, raw)
        img_path = images_dir / f"{url_hash}{ext}"
        try:
            img_path.write_bytes(raw)
        except Exception:
            pass
        try:
            meta_path.write_text(url, encoding="utf-8")
        except Exception:
            pass
    else:
        if em and s_img:
            em.step_metric(s_img, "detail", "из кэша")

    ocr_text = ""
    # v1.33: Если кэш OCR уже существует и не пустой — используем его.
    # Если же он пустой, повторно запускаем распознавание (например, при повторном запуске с установленным движком).
    if ocr_path.exists():
        try:
            cached_ocr = ocr_path.read_text(encoding="utf-8").strip()
        except Exception:
            cached_ocr = ""
        if cached_ocr:
            ocr_text = cached_ocr
            if em and s_img:
                em.step_metric(s_img, "detail", "OCR из кэша")
            _ocr_log_event(images_dir, {
                "status": "cache_hit",
                "url": url,
                "url_hash": url_hash,
                "chars": len(ocr_text),
                "reason": "Загружено из кэша распознавания",
            })

    if not ocr_text:
        if raw is None:
            try:
                raw = img_path.read_bytes()
            except Exception:
                raw = b""

        content_hit = _ocr_lookup_by_content(raw, images_dir) if raw else None
        if content_hit is not None and content_hit.strip():
            ocr_text = content_hit.strip()
            if em and s_img:
                em.step_metric(s_img, "detail", "OCR по содержимому (дубль)")
            _ocr_log_event(images_dir, {
                "status": "content_dedup_hit",
                "url": url,
                "url_hash": url_hash,
                "chars": len(ocr_text),
                "reason": "Дубликат содержимого другого изображения",
            })
        elif not raw or not _ocr_worth_running(raw):
            ocr_text = ""
            if em and s_img:
                em.step_metric(s_img, "detail", "пропуск OCR: маленькая")
            # v1.34: Логируем причину пропуска маленького изображения
            dim_info = ""
            try:
                from PIL import Image
                import io as _io
                with Image.open(_io.BytesIO(raw)) as img:
                    dim_info = f"{img.width}x{img.height}"
            except Exception:
                pass
            _ocr_log_event(images_dir, {
                "status": "skipped",
                "url": url,
                "url_hash": url_hash,
                "size_bytes": len(raw) if raw else 0,
                "dimensions": dim_info,
                "reason": f"Пропуск OCR: размер меньше {OCR_MIN_BYTES} байт или разрешение меньше {OCR_MIN_DIM}px (иконка/смайлик)",
            })
        else:
            s_ocr = None
            if em and s_img:
                s_ocr = em.step_added(s_img, "OCR распознавание", "🔤")
                em.step_state(s_ocr, "running")
            t_ocr = time.monotonic()
            diag = {}
            ocr_text = _ocr_image_bytes(raw, diag=diag) if raw else ""
            elapsed_ocr = time.monotonic() - t_ocr
            if em and s_ocr:
                em.step_state(s_ocr, "done", f"{elapsed_ocr:.1f}с, {len(ocr_text)} симв.")
            if ocr_text and ocr_text.strip():
                _ocr_store_by_content(raw, images_dir, ocr_text.strip())
                _ocr_log_event(images_dir, {
                    "status": "success",
                    "url": url,
                    "url_hash": url_hash,
                    "size_bytes": len(raw),
                    "dimensions": diag.get("dimensions", ""),
                    "engine": diag.get("engine", _last_ocr_engine),
                    "chars": len(ocr_text.strip()),
                    "duration_sec": elapsed_ocr,
                    "reason": f"Успешно распознано движком {diag.get('engine', _last_ocr_engine)}",
                })
            else:
                # v1.34: Детальный лог, ПОЧЕМУ текст не был получен
                err_msg = diag.get("error", "Движки OCR не нашли читаемого текста на изображении")
                _ocr_log_event(images_dir, {
                    "status": "no_text",
                    "url": url,
                    "url_hash": url_hash,
                    "size_bytes": len(raw),
                    "dimensions": diag.get("dimensions", ""),
                    "engine": "none",
                    "chars": 0,
                    "duration_sec": elapsed_ocr,
                    "reason": err_msg,
                })
        # v1.33: Записываем в кэш файл только при успешном ненулевом OCR,
        # чтобы временные сбои или отсутствие библиотек не кэшировались как перманентно пустой OCR.
        if ocr_text and ocr_text.strip():
            try:
                ocr_path.write_text(ocr_text.strip(), encoding="utf-8")
            except Exception:
                pass
    if em and s_img:
        em.step_state(s_img, "done", f"OCR: {len(ocr_text)} симв.")
    _res_blocks = [
        {
            "type": "image",
            "src": url,
            "alt": alt,
            "ocr_text": ocr_text or "",
        }
    ]
    if isinstance(ctx.get("seen"), dict):
        ctx["seen"][url] = [dict(b) for b in _res_blocks]
    return _res_blocks

def _process_blocks_with_images(blocks: list, ctx: dict) -> list:
    """Рекурсивно проходит по блокам и заменяет type='image' на текст + OCR.
    v1.33: Также извлекает прямые ссылки на картинки и популярные хостинги картинок
    (ibb.co, imgur, yapx и др.) из текста параграфов, чтобы они тоже проходили OCR."""
    out = []
    _seen_urls = set()
    for b in blocks or []:
        if not isinstance(b, dict):
            continue
        t = b.get("type")
        if t == "image":
            img_res = _process_image_block(b, ctx)
            for ib in img_res:
                if ib.get("src"):
                    _seen_urls.add(ib["src"])
            out.extend(img_res)
        elif t in ("quote", "spoiler") and isinstance(b.get("blocks"), list):
            nb = dict(b)
            nb["blocks"] = _process_blocks_with_images(b["blocks"], ctx)
            out.append(nb)
        elif t == "paragraph":
            out.append(b)
            # Проверяем наличие URL изображений/хостингов в тексте параграфа
            text = b.get("text", "") or ""
            if "http://" in text or "https://" in text:
                found_urls = re.findall(r"https?://[^\s<>\"\x27\(\)]+", text)
                for u in found_urls:
                    clean_u = _clean_extracted_url(u)
                    if clean_u and clean_u not in _seen_urls and _is_image_or_host_url(clean_u):
                        _seen_urls.add(clean_u)
                        synth_img = {"type": "image", "src": clean_u, "alt": ""}
                        out.extend(_process_image_block(synth_img, ctx))
            # v1.38: также проверяем link_url и links если они были сохранены тегом <a>
            all_block_links = []
            if b.get("link_url"):
                all_block_links.append(b.get("link_url"))
            if isinstance(b.get("links"), list):
                all_block_links.extend(b.get("links"))
            for link_u in all_block_links:
                link_u = _clean_extracted_url(link_u)
                if link_u and link_u not in _seen_urls and _is_image_or_host_url(link_u):
                    _seen_urls.add(link_u)
                    synth_img = {"type": "image", "src": link_u, "alt": ""}
                    out.extend(_process_image_block(synth_img, ctx))
        else:
            out.append(b)
    return out

def enrich_thread_data_with_images(data: dict, project_dir: Path,
                                   cookies=None, base_url: str = "",
                                   fetcher=None, emitter=None, parent_id=None) -> dict:
    if not data or not isinstance(data.get("posts"), list):
        return data
    images_dir = Path(project_dir) / IMAGES_SUBDIR
    base = base_url or data.get("url") or FORUM_BASE_URL
    # v1.17: сквозная нумерация на тему + дедуп одинаковых URL между постами.
    seq_box = [0]
    seen = {}
    for post in data["posts"]:
        ctx = {
            "images_dir": images_dir,
            "cookies": cookies or [],
            "base": base,
            "referer": base_url or FORUM_BASE_URL,
            "fetcher": fetcher,
            "count": 0,
            "seq_box": seq_box,
            "seen": seen,
            "emitter": emitter,
            "parent_id": parent_id,
        }
        post["blocks"] = _process_blocks_with_images(post.get("blocks", []), ctx)
    return data

C = dict(
    bg="#12121f", panel="#1c1c2e", panel2="#22223a",
    accent="#7c6af7", accent2="#4ea8de", green="#3ddc84",
    red="#ff5370", yellow="#ffcb6b", orange="#f78c6c",
    purple="#b388ff",
    text="#eeeeff", sub="#8888aa", entry="#0d0d1a",
    border="#33335a", sel="#2d2b55",
    lv0="#c792ea", lv1="#82aaff", lv2="#4ec9b0",
    lv3="#dcdcaa", lv4="#ce9178", lv5="#9cdcfe",
    debug="#666688", search="#ffee58",
)
LEVEL_COLORS = [C["lv0"], C["lv1"], C["lv2"], C["lv3"], C["lv4"], C["lv5"]]
ICONS = ["🌐", "📁", "🗂", "📂", "📋", "📄"]
MARK_LABELS = {None: "", "general": "📜 Общие", "server": "🖥 Сервер"}

GARBAGE_PATTERNS = [
    r'\[ИЗОБРАЖЕНИЕ НЕ СКАЧАЛОСЬ:.*?\]',
    r'\[ИЗОБРАЖЕНИЕ:.*?\]',
    r'\[ALT изображения:.*?\]',
    r'\[РАСПОЗНАННЫЙ ТЕКСТ С ИЗОБРАЖЕНИЯ\]',
    r'\(текст на изображении не распознан\)',
    r'\[Спойлер:.*?\]',
    r'\[Спойлер\]',
]

def strip_box_drawing_chars(s: str) -> str:
    """v1.31: удаляет все символы '━' (U+2501 box drawings heavy horizontal) из текста."""
    if not s:
        return s
    return s.replace("━", "")


# v1.56: символы, которых нет в Arial, — в PDF они пропадали («Глава .»).
# Римские цифры-лигатуры переводим в обычные латинские, звёздочки — в «•».
_ROMAN_UPPER = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"]
_GLYPH_MAP = {chr(0x2160 + i): r for i, r in enumerate(_ROMAN_UPPER)}
_GLYPH_MAP.update({chr(0x2170 + i): r.lower() for i, r in enumerate(_ROMAN_UPPER)})
_GLYPH_MAP.update({"\u2605": "•", "\u2043": "•", "\u2011": "-"})


def normalize_text(s):
    s = strip_box_drawing_chars(s)
    s = re.sub(r'\s+', ' ', s)
    if any(ch in s for ch in _GLYPH_MAP):
        s = s.translate(str.maketrans(_GLYPH_MAP))
    return s.strip()


# ── v1.54: разделение склеенных заголовков ────────────────────────────────
# В исходном HTML XenForo соседние <div>/<p> иногда не разделены пробелом,
# из-за чего заголовок приклеивается к предыдущему абзацу:
#   «Глава III. Процесс задержанияСтатья 15 Задержание»
#   «Глава I. Гражданское законодательствоСтатья 1. …»
# Такая склейка ломает чтение и распознавание PDF (ИИ видит одно «слово»).
_GLUED_HEADING_RE = re.compile(
    r"(?<=[а-яёa-z0-9\)\]])"
    r"(?=(?:"
    r"(?:Статья|Глава|Раздел|Подраздел|Параграф|Приложение)\s+(?:№\s*)?[IVXLCХ\d]"
    r"|(?:Примечание|Исключение|Комментарий)\s*(?:(?:№\s*)?[IVXLCХ\d]|к\b|[:：])"
    r"))"
)
_GLUED_APPENDIX_RE = re.compile(r"(?<=[:;])(?=Приложение\s+№)")


def split_glued_headings(s: str) -> list:
    """v1.54: режет «…задержанияСтатья 15 …» на отдельные строки.

    Разделяем только те случаи, где заголовок приклеен вплотную к слову
    (нет пробела/перевода строки) — обычный текст с «Статья 15» не трогаем.
    """
    if not s:
        return []
    out = []
    for chunk in _GLUED_APPENDIX_RE.split(s):
        for part in _GLUED_HEADING_RE.split(chunk):
            part = part.strip()
            if part:
                out.append(part)
    return out


def _extend_text_lines(lines: list, text: str, prefix: str = "") -> None:
    """v1.54: добавляет текст в lines, разлепляя склеенные заголовки."""
    for part in split_glued_headings(text):
        if part and not is_garbage_line(part):
            lines.append(normalize_text(prefix + part))

def is_garbage_line(s):
    s = s.strip()
    if not s:
        return True
    for p in GARBAGE_PATTERNS:
        if re.match(p, s, re.IGNORECASE):
            return True
    return False

def apply_abbreviations(s, abbreviations):
    if not s or not abbreviations:
        return s

    items = sorted(
        abbreviations.items(),
        key=lambda x: len((x[0] or "").strip()),
        reverse=True
    )

    for full, abbr in items:
        full = (full or "").strip()
        abbr = (abbr or "").strip()

        if full:
            s = s.replace(full, abbr)

    return s


def apply_telegraph(s, replacements):
    if not s or not replacements:
        return s

    items = sorted(
        replacements.items(),
        key=lambda x: len((x[0] or "").strip()),
        reverse=True
    )

    for full, short in items:
        full = (full or "").strip()
        short = (short or "").strip()

        if full:
            s = s.replace(full, short)

    return s


def normalize_title_for_match(s: str) -> str:
    """
    Нормализует название для сравнения:
    - нижний регистр;
    - ё -> е;
    - убирает лишние пробелы;
    - убирает пунктуацию;
    - оставляет только буквы/цифры/пробелы.
    """
    s = (s or "").lower().replace("ё", "е")
    s = s.replace("_", " ")
    s = re.sub(r"[\u00a0\t]+", " ", s)
    s = re.sub(r"[^\w\s]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


_autocheck_node_keywords = []
_autocheck_thread_keywords = []
_autocheck_thread_exclude = []


# ──────────────────────────────────────────────
#  v1.28-правка: нормализация конфига ключевых слов.
#  СТАЛЬНОЕ ПРАВИЛО: новая версия обязана есть старые данные.
#  Удалённые/заменённые параметры преобразуются здесь, на границе
#  загрузки — ни диалог, ни матчер старого формата не видят:
#  thread.date → thread.azb (непустая дата = azb True, ключ date стирается).
# ──────────────────────────────────────────────
KW_POS_VALUES = ("any", "start", "end")


def normalize_kw_pos(pos) -> str:
    p = str(pos or "any").strip().lower()
    return p if p in KW_POS_VALUES else "any"


def normalize_thread_kw_entry(entry) -> dict:
    """Слово тем → {keyword, azb, whole, pos}. Legacy date → azb (idempotent)."""
    if not isinstance(entry, dict):
        return {"keyword": str(entry or "").strip(), "azb": False,
                "whole": False, "pos": "any"}
    return {"keyword": str(entry.get("keyword", "") or "").strip(),
            "azb": bool(entry.get("azb")) or bool(str(entry.get("date", "") or "").strip()),
            "whole": bool(entry.get("whole", False)),
            "pos": normalize_kw_pos(entry.get("pos", "any"))}


def normalize_node_kw_entry(entry) -> dict:
    """Слово разделов → {keyword, whole, pos} (idempotent)."""
    if not isinstance(entry, dict):
        return {"keyword": str(entry or "").strip(), "whole": False, "pos": "any"}
    return {"keyword": str(entry.get("keyword", "") or "").strip(),
            "whole": bool(entry.get("whole", False)),
            "pos": normalize_kw_pos(entry.get("pos", "any"))}


def normalize_exclude_words(lst) -> list:
    """Нормализует список исключений к единому формату (v1.29).

    Каждый элемент — dict вида:
      {"word": "...", "allowed_threads": [{"keyword": ..., "azb": ..., "whole": ..., "pos": ...}]}
    Строки из старых версий (v1.19-v1.28) прозрачно превращаются в
    {"word": str, "allowed_threads": []} — стальное правило: новая
    версия обязана есть старые данные.
    """
    out = []
    for w in lst or []:
        if isinstance(w, dict):
            s = str(w.get("word", "") or "").strip()
            raw_allowed = w.get("allowed_threads", []) or []
            allowed = [normalize_thread_kw_entry(e) for e in raw_allowed]
            # Отсекаем пустые под-темы
            allowed = [e for e in allowed if (e.get("keyword") or "").strip()]
            if s:
                out.append({"word": s, "allowed_threads": allowed})
        else:
            s = str(w or "").strip()
            if s:
                out.append({"word": s, "allowed_threads": []})
    return out


def normalize_config(cfg: dict) -> dict:
    """Весь конфиг к текущему формату. Отсутствующие ключи не создаются."""
    if not isinstance(cfg, dict):
        return {}
    out = dict(cfg)
    if "stage3_mode" in out:
        val = str(out.get("stage3_mode", "") or "").strip().lower()
        if val in (STAGE3_MODE_WEB, STAGE3_MODE_JSON):
            out["stage3_mode"] = val
        elif "json" in val:
            out["stage3_mode"] = STAGE3_MODE_JSON
        else:
            out["stage3_mode"] = STAGE3_MODE_WEB
    if "auto_check_thread_keywords" in out:
        try:
            out["auto_check_thread_keywords"] = [
                normalize_thread_kw_entry(e) for e in out.get("auto_check_thread_keywords") or []]
        except Exception:
            out["auto_check_thread_keywords"] = []
    if "auto_check_section_keywords" in out:
        try:
            out["auto_check_section_keywords"] = [
                normalize_node_kw_entry(e) for e in out.get("auto_check_section_keywords") or []]
        except Exception:
            out["auto_check_section_keywords"] = []
    if "auto_check_thread_exclude" in out:
        try:
            out["auto_check_thread_exclude"] = normalize_exclude_words(out.get("auto_check_thread_exclude"))
        except Exception:
            out["auto_check_thread_exclude"] = []
    return out


def set_autocheck_keywords(node_kw, thread_kw, thread_exclude=None):
    global _autocheck_node_keywords, _autocheck_thread_keywords, _autocheck_thread_exclude
    _autocheck_node_keywords = [normalize_node_kw_entry(e) for e in (node_kw or [])]
    _autocheck_thread_keywords = [normalize_thread_kw_entry(e) for e in (thread_kw or [])]
    if thread_exclude is not None:
        _autocheck_thread_exclude = normalize_exclude_words(thread_exclude)


def find_matching_exclusion(title: str, section: str = "", exclude_words=None):
    """Находит первое правило исключения, совпавшее с темой или разделом (v1.29).

    Возвращает dict правила {"word": ..., "allowed_threads": [...]}
    или None, если совпадений нет.
    """
    if not exclude_words:
        return None
    texts = [normalize_title_for_match(title), normalize_title_for_match(section or "")]
    texts = [x for x in texts if x]
    if not texts:
        return None
    for item in exclude_words:
        w = item.get("word", "") if isinstance(item, dict) else item
        needle = normalize_title_for_match(str(w or ""))
        if not needle:
            continue
        for x in texts:
            if needle in x:
                return item if isinstance(item, dict) else {"word": str(item), "allowed_threads": []}
    return None


def is_excluded_by_words(title: str, section: str = "", exclude_words=None) -> bool:
    """True, если слово-исключение входит в название темы или раздела (v1.19).

    Используется для автоотметки (базовая проверка) и для скрытия тем
    в «Истории» и «Структуре». Пустой список = ничего не скрываем.
    """
    return find_matching_exclusion(title, section, exclude_words) is not None


def evaluate_thread_check_policy(thr_title: str, section_title: str = "",
                                 thread_date: str = "",
                                 thread_keywords=None,
                                 exclude_words=None,
                                 azb_date: str = "") -> dict:
    """Единая политика автоотметки темы (v1.29).

    Решает судьбу галочки с учётом вложенных исключений:
    1. Если тема/раздел попали под исключение E:
       a) если у E заданы allowed_threads: сверяем тему со списком
          под-тем (АЗБ, целое, позиция).
          - 'check'   → тема ОТМЕЧАЕТСЯ (белый список исключения) ✅
          - 'uncheck' → тема НЕ отмечается (дата старше АЗБ/фильтра) ⏭
          - None      → тема НЕ отмечается (заблокирована исключением) 🚫
       b) если allowed_threads пуст:
          - тема НЕ отмечается (заблокирована исключением) 🚫
    2. Если тема/раздел НЕ попали под исключение:
       - стандартная проверка по глобальным _autocheck_thread_keywords.

    Возвращает dict:
      {"check": bool, "reason": str, "excl": dict|None}
      reason:
        'exception_allowed'          — тема разрешена вложенным списком исключения
        'exception_allowed_outdated' — тема была в белом списке, но дата старше АЗБ
        'excluded'                   — тема заблокирована исключением
        'keyword_match'              — тема совпала с глобальными ключевыми словами
        'keyword_outdated'           — совпала глобально, но дата старше АЗБ
        'no_match'                   — не совпала ни с чем
    """
    matched_excl = find_matching_exclusion(thr_title, section_title, exclude_words)
    if matched_excl is not None:
        allowed = matched_excl.get("allowed_threads", []) if isinstance(matched_excl, dict) else []
        if allowed:
            sub_eval = evaluate_thread_keyword_match(thr_title, thread_date, allowed, azb_date=azb_date)
            if sub_eval == "check":
                return {"check": True, "reason": "exception_allowed", "excl": matched_excl}
            elif sub_eval == "uncheck":
                return {"check": False, "reason": "exception_allowed_outdated", "excl": matched_excl}
        return {"check": False, "reason": "excluded", "excl": matched_excl}

    kw_eval = evaluate_thread_keyword_match(thr_title, thread_date, thread_keywords, azb_date=azb_date)
    if kw_eval == "check":
        return {"check": True, "reason": "keyword_match", "excl": None}
    elif kw_eval == "uncheck":
        return {"check": False, "reason": "keyword_outdated", "excl": None}
    return {"check": False, "reason": "no_match", "excl": None}

def struct_row_hidden(title, section="", q="", excl=None, checked=False):
    """Строка темы скрыта в «Структуре» (v1.25, чистая функция для тестов).

    q уже в нижнем регистре. Исключение ищется в теме И разделе —
    как в автоотметке («есть в теме/разделе»).
    v1.27: checked=True — исключения игнорируются, чтобы было видно
    «импостеров» (темы, случайно попавшие в исключения); поиск q
    по-прежнему прячет несовпадения.
    """
    t = (title or "").lower()
    if q and q not in t:
        return True
    if excl and not checked and is_excluded_by_words(title, section, excl):
        return True
    return False

def match_keyword(text: str, entry) -> bool:
    """Совпадение ключевого слова: целое слово + позиция (v1.20).

    entry: str — как раньше (подстрока, anywhere); dict —
      {"keyword": ..., "whole": bool, "pos": "any|start|end"}.
    whole=True: «закон» не совпадает с «законодательство».
    pos="start"/"end": совпадение только в начале/в конце названия.
    """
    if isinstance(entry, dict):
        kw = entry.get("keyword", "")
        whole = bool(entry.get("whole", False))
        pos = (entry.get("pos", "any") or "any").strip().lower()
    else:
        kw = entry
        whole = False
        pos = "any"
    needle = normalize_title_for_match(str(kw or ""))
    if not needle:
        return False
    ntext = normalize_title_for_match(text)
    if not ntext:
        return False
    if pos not in ("any", "start", "end"):
        pos = "any"
    if whole:
        if pos == "start":
            return ntext == needle or ntext.startswith(needle + " ")
        if pos == "end":
            return ntext == needle or ntext.endswith(" " + needle)
        return re.search(r"\b%s\b" % re.escape(needle), ntext) is not None
    if pos == "start":
        return ntext.startswith(needle)
    if pos == "end":
        return ntext.endswith(needle)
    return needle in ntext


def should_autocheck_new_node(title: str) -> bool:
    for item in _autocheck_node_keywords:
        if match_keyword(title, item):
            return True
    return False

def should_autocheck_new_thread(title: str, keywords=None) -> bool:
    target_kw = _autocheck_thread_keywords if keywords is None else keywords
    for item in target_kw or []:
        if match_keyword(title, item):
            return True
    return False

def thread_autocheck_match(kw_eval, thr_title) -> bool:
    """Автоотметка темы — ТОЛЬКО по словам тем (v1.27-правка, чистая).

    Слова разделов на темы не действуют: раньше название темы сверялось
    и со списком разделов — широкие слова («Правила», «Суд»…) отмечали
    темы, которых «нет в ключевых словах».
    """
    return kw_eval == 'check' or should_autocheck_new_thread(thr_title)

def final_thread_check_value(*, excluded: bool, kw_eval, was_checked: bool, kw_match: bool) -> bool:
    """Финальное решение по галочке темы (v1.24, чистая функция для тестов).

    Исключение бьёт всё: и восстановление старой отметки, и совпадение
    ключевого слова. Порядок остальных веток — как было исторически.
    """
    if excluded:
        return False
    if kw_eval == 'uncheck':
        return False
    if was_checked:
        return True
    if kw_match:
        return True
    return False

_TIME_DT_RE = re.compile(
    r'<time\b[^>]*\bclass\s*=\s*["\'][^"\']*\bu-dt\b[^"\']*["\'][^>]*>', re.IGNORECASE)
_DATA_DATE_RE = re.compile(r'data-date\s*=\s*["\'](\d{2}\.\d{2}\.\d{4})["\']')
_DT_ATTR_RE = re.compile(r'datetime\s*=\s*["\']([^"\']+)["\']')


def extract_thread_creation_date(html):
    # v1.16: быстрый путь — regex по первому <time class="u-dt"> без полного парсинга.
    if html:
        try:
            m = _TIME_DT_RE.search(html[:200000])
            if m:
                tag = m.group(0)
                dm = _DATA_DATE_RE.search(tag)
                if dm:
                    datetime.strptime(dm.group(1), '%d.%m.%Y')
                    return dm.group(1)
                dtm = _DT_ATTR_RE.search(tag)
                if dtm:
                    dt = datetime.fromisoformat(dtm.group(1)[:19])
                    return dt.strftime('%d.%m.%Y')
        except Exception:
            pass
    try:
        soup = BeautifulSoup(html, BS_PARSER)
        time_el = soup.find('time', class_='u-dt')
        if not time_el:
            return ''
        data_date = time_el.get('data-date', '')
        if data_date:
            datetime.strptime(data_date, '%d.%m.%Y')
            return data_date
        dt_attr = time_el.get('datetime', '')
        if dt_attr:
            dt = datetime.fromisoformat(dt_attr[:19])
            return dt.strftime('%d.%m.%Y')
    except Exception:
        pass
    return ''


def thread_dates_path(project_dir: Path) -> Path:
    return project_dir / "thread_dates.json"


def load_thread_dates(project_dir: Path) -> dict:
    p = thread_dates_path(project_dir)
    if not p.exists():
        return {}
    try:
        return json.loads(p.read_text(encoding='utf-8'))
    except Exception:
        return {}


_thread_dates_lock = threading.Lock()
_thread_dates_cache = {"key": None, "mtime": 0.0, "data": {}}


def save_thread_dates(project_dir: Path, dates: dict):
    p = thread_dates_path(project_dir)
    existing = load_thread_dates(project_dir)
    existing.update(dates)
    p.write_text(json.dumps(existing, ensure_ascii=False, indent=2), encoding='utf-8')
    with _thread_dates_lock:
        try:
            _thread_dates_cache["key"] = str(p.resolve())
            _thread_dates_cache["mtime"] = p.stat().st_mtime
            _thread_dates_cache["data"] = dict(existing)
        except Exception:
            _thread_dates_cache["key"] = None


def load_thread_dates_cached(project_dir: Path) -> dict:
    """load_thread_dates + кэш в памяти (защита по mtime). Семантика та же, только быстрее."""
    try:
        p = thread_dates_path(project_dir)
        key = str(p.resolve())
    except Exception:
        return load_thread_dates(project_dir)
    with _thread_dates_lock:
        if _thread_dates_cache.get("key") == key:
            try:
                if p.exists() and p.stat().st_mtime == _thread_dates_cache.get("mtime"):
                    return _thread_dates_cache["data"]
            except Exception:
                pass
    data = load_thread_dates(project_dir)
    with _thread_dates_lock:
        try:
            _thread_dates_cache["key"] = key
            _thread_dates_cache["mtime"] = p.stat().st_mtime if p.exists() else 0.0
            _thread_dates_cache["data"] = data
        except Exception:
            pass
    return data


# ──────────────────────────────────────────────
#  v1.28: АЗБ — актуальность законодательной базы.
#  Средняя дата тем раздела «Законодательная база»
#  каждого сервера. Строго по-своему серверу.
# ──────────────────────────────────────────────
ZB_SECTION_NAME = "Законодательная база"
AZB_FILE = "azb.json"


def average_date_str(dates) -> str:
    """Средняя дата (mean по ordinal) → 'dd.mm.yyyy'. Нет дат → ''."""
    ords = []
    for d in dates or []:
        try:
            ords.append(datetime.strptime(str(d).strip(), '%d.%m.%Y').toordinal())
        except Exception:
            continue
    if not ords:
        return ''
    return datetime.fromordinal(sum(ords) // len(ords)).strftime('%d.%m.%Y')


def find_zb_section(server_node, name: str = ZB_SECTION_NAME):
    """BFS-поиск «Законодательной базы» внутри дерева сервера (любая глубина)."""
    want = normalize_title_for_match(name or '')
    if not want or server_node is None:
        return None
    queue = [server_node]
    seen = set()
    while queue:
        node = queue.pop(0)
        if id(node) in seen:
            continue
        seen.add(id(node))
        if node is not server_node and want in normalize_title_for_match(getattr(node, 'title', '') or ''):
            return node
        try:
            queue.extend(getattr(node, 'children', None) or [])
        except Exception:
            pass
    return None


def owner_server_map(server_roots):
    """{id(node): server_url} для всех деревьев серверов (владелец темы)."""
    out = {}
    for root in server_roots or []:
        try:
            url = root.url or ''
        except Exception:
            continue
        if not url:
            continue
        stack = [root]
        seen = set()
        while stack:
            node = stack.pop()
            if id(node) in seen:
                continue
            seen.add(id(node))
            out[id(node)] = url
            try:
                stack.extend(node.children or [])
            except Exception:
                pass
    return out


def load_azb_map(project_dir):
    """{server_url: {title, azb, dated, total, section, updated}}. Нет файла → {}."""
    try:
        p = Path(project_dir) / AZB_FILE
        if not p.exists():
            return {}
        data = json.loads(p.read_text(encoding='utf-8'))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_azb_entry(project_dir, server_url, entry: dict) -> None:
    try:
        p = Path(project_dir) / AZB_FILE
        data = load_azb_map(project_dir)
        data[str(server_url)] = dict(entry or {})
        p.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding='utf-8')
    except Exception:
        pass


def evaluate_thread_keyword_match(thr_title, thread_date, keywords_config, azb_date: str = ''):
    if not keywords_config:
        return None
    if not normalize_title_for_match(thr_title):
        return None
    has_match = False
    should_check = False
    for entry in keywords_config:
        if isinstance(entry, dict):
            # v1.28: пометка АЗБ — фильтр по средней дате «Законодательной базы»
            # сервера темы; ручная дата — только запасной вариант.
            if entry.get('azb') and (azb_date or '').strip():
                date_filter = (azb_date or '').strip()
            else:
                date_filter = str(entry.get('date', '') or '').strip()
        else:
            date_filter = ''
        if not match_keyword(thr_title, entry):
            continue
        has_match = True
        if not date_filter or not thread_date:
            should_check = True
            break
        try:
            filter_dt = datetime.strptime(date_filter, '%d.%m.%Y')
            thread_dt = datetime.strptime(thread_date, '%d.%m.%Y')
            if thread_dt >= filter_dt:
                should_check = True
                break
        except ValueError:
            should_check = True
            break
    if not has_match:
        return None
    return 'check' if should_check else 'uncheck'

def history_layers(scopes, server):
    """Слои темы в «Истории» (v1.23): подмножество {"general", "server"}.

    Без привязки — общие. Темы чужих серверов — пусто (скрыты).
    """
    sc = [s for s in (scopes or []) if s]
    if not sc:
        return {"general"}
    out = set()
    if "general" in sc:
        out.add("general")
    if server and f"server:{server}" in sc:
        out.add("server")
    return out


def drop_general_when_server(scopes) -> list:
    """Приоритет сервера над общими (v1.27, чистая функция).

    Тема, отмеченная и в общих, и в серверных разделах (кросс-листинг
    на форуме + автоотметка по названию), считается серверной:
    «general» отбрасывается.
    """
    sc = [str(s or "").strip() for s in (scopes or []) if str(s or "").strip()]
    if "general" in sc and any(s.startswith("server:") for s in sc):
        sc = [s for s in sc if s != "general"]
    return sc


def _strip_diff_prefix(text):
    s = (text or "").lstrip()
    for p in ("БЫЛО:", "СТАЛО:", "ДОБАВЛЕНО:", "УДАЛЕНО:"):
        if s.startswith(p):
            return s[len(p):].lstrip()
    return text


def pair_diff_lines(lines):
    """Пары (слева, справа) из подряд идущих diff-строк (v1.26).

    lines: [(текст_без_перевода_строки, тег)]. was/dlt — налево,
    became/add — направо, пары по порядку (zip, пустота при нехватке).
    """
    left, right = [], []
    for s, g in (lines or []):
        if g in ("was", "dlt"):
            left.append(_strip_diff_prefix(s))
        elif g in ("became", "add"):
            right.append(_strip_diff_prefix(s))
    n = max(len(left), len(right))
    left += [""] * (n - len(left))
    right += [""] * (n - len(right))
    return list(zip(left, right))


def render_diff_table(pairs, max_col=48):
    """Таблица БЫЛО/СТАЛО → плоские чанки [(текст, тег)] (v1.26).

    Границы и шапка — тег "ctx", левая колонка — "was", правая — "became".
    Все строки одинаковой длины (моноширинный шрифт), длинные переносятся.
    """
    import textwrap as _tw
    pairs = list(pairs or [])
    wl = min(max([8] + [len(a) for a, _ in pairs]), max_col)
    wr = min(max([8] + [len(b) for _, b in pairs]), max_col)

    def wrap_cell(s, w):
        s = (s or "").expandtabs(4)
        if not s.strip():
            return [""]
        out = _tw.wrap(s, width=w, break_long_words=True,
                       break_on_hyphens=False, replace_whitespace=False,
                       drop_whitespace=True)
        return out or [""]

    top = "┌" + "─" * (wl + 2) + "┬" + "─" * (wr + 2) + "┐\n"
    mid = "├" + "─" * (wl + 2) + "┼" + "─" * (wr + 2) + "┤\n"
    bot = "└" + "─" * (wl + 2) + "┴" + "─" * (wr + 2) + "┘\n"
    out = [(top, "ctx")]
    out += [("│ ", "ctx"), ("БЫЛО".ljust(wl), "was"), (" │ ", "ctx"),
            ("СТАЛО".ljust(wr), "became"), (" │\n", "ctx")]
    out.append((mid, "ctx"))
    for a, b in pairs:
        la = wrap_cell(a, wl)
        lb = wrap_cell(b, wr)
        h = max(len(la), len(lb))
        la += [""] * (h - len(la))
        lb += [""] * (h - len(lb))
        for x, y in zip(la, lb):
            out += [("│ ", "ctx"), (x.ljust(wl), "was"), (" │ ", "ctx"),
                    (y.ljust(wr), "became"), (" │\n", "ctx")]
    out.append((bot, "ctx"))
    return out


class HistoryExcludeWindow(tk.Toplevel):
    """Слова-исключения для «Истории» (v1.19): тема со словом в названии скрывается."""

    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("🚫 Слова-исключения «Истории»")
        self.configure(bg=C["panel"])
        self.geometry("520x500")
        self.transient(parent)
        self.grab_set()
        self._entries = []

        tk.Label(self, text="Темы с этими словами в названии\nне показываются в «Истории»:",
                 bg=C["panel"], fg=C["sub"], font=("Segoe UI", 9),
                 justify="left").pack(anchor="w", padx=10, pady=(8, 2))

        scroll = tk.Frame(self, bg=C["panel"])
        scroll.pack(fill="both", expand=True, padx=10, pady=5)
        canvas = tk.Canvas(scroll, bg=C["panel"], highlightthickness=0)
        vsb = ttk.Scrollbar(scroll, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        frame = tk.Frame(canvas, bg=C["panel"])
        self._frame = frame
        win = canvas.create_window((0, 0), window=frame, anchor="nw")
        frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(win, width=e.width))

        try:
            words = list(self.app.project.load_config().get("history_exclude_words", []) or [])
        except Exception:
            words = []
        for w in words:
            self._add_entry(str(w))
        if not words:
            self._add_entry("")

        btns = tk.Frame(self, bg=C["panel"])
        btns.pack(fill="x", padx=10, pady=5)
        self.app._mk_btn(btns, "+ Слово", lambda: self._add_entry(""), C["green"], small=True).pack(side="left", padx=2)

        bottom = tk.Frame(self, bg=C["panel"])
        bottom.pack(fill="x", padx=10, pady=(0, 8))
        self.app._mk_btn(bottom, "Сохранить", self._save, C["green"]).pack(side="left", padx=2)
        self.app._mk_btn(bottom, "Отмена", self.destroy, C["red"]).pack(side="left", padx=2)

    def _add_entry(self, value=""):
        row = tk.Frame(self._frame, bg=C["panel"])
        row.pack(fill="x", pady=1)
        e = tk.Entry(row, bg=C["entry"], fg=C["text"], insertbackground=C["text"],
                     relief="flat", font=("Segoe UI", 9),
                     highlightthickness=1, highlightbackground=C["border"], highlightcolor=C["accent"])
        e.pack(side="left", fill="x", expand=True, padx=(2, 4), ipady=2)
        e.insert(0, value)
        self.app._mk_btn(row, "✕", lambda r=row: self._remove(r), C["red"], small=True).pack(side="right", padx=2)
        self._entries.append((row, e))

    def _remove(self, row):
        self._entries = [(r, e) for r, e in self._entries if r is not row]
        try:
            row.destroy()
        except Exception:
            pass

    def _save(self):
        words = [e.get().strip() for _, e in self._entries if e.get().strip()]
        try:
            self.app.project.save_config({"history_exclude_words": words})
        except Exception:
            pass
        self.app._log(f"🚫 Слов-исключений «Истории»: {len(words)}", "ok")
        self.destroy()


class StructureExcludeWindow(tk.Toplevel):
    """Слова-исключения для «Структуры» (v1.25): тема скрывается из дерева."""

    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("🚫 Слова-исключения «Структуры»")
        self.configure(bg=C["panel"])
        self.geometry("520x500")
        self.transient(parent)
        self.grab_set()
        self._entries = []

        tk.Label(self, text="Темы с этими словами в названии\nне показываются в «Структуре форума»:",
                 bg=C["panel"], fg=C["sub"], font=("Segoe UI", 9),
                 justify="left").pack(anchor="w", padx=10, pady=(8, 2))

        scroll = tk.Frame(self, bg=C["panel"])
        scroll.pack(fill="both", expand=True, padx=10, pady=5)
        canvas = tk.Canvas(scroll, bg=C["panel"], highlightthickness=0)
        vsb = ttk.Scrollbar(scroll, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        frame = tk.Frame(canvas, bg=C["panel"])
        self._frame = frame
        win = canvas.create_window((0, 0), window=frame, anchor="nw")
        frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(win, width=e.width))

        try:
            words = list(self.app.project.load_config().get("structure_exclude_words", []) or [])
        except Exception:
            words = []
        for w in words:
            self._add_entry(str(w))
        if not words:
            self._add_entry("")

        btns = tk.Frame(self, bg=C["panel"])
        btns.pack(fill="x", padx=10, pady=5)
        self.app._mk_btn(btns, "+ Слово", lambda: self._add_entry(""), C["green"], small=True).pack(side="left", padx=2)

        bottom = tk.Frame(self, bg=C["panel"])
        bottom.pack(fill="x", padx=10, pady=(0, 8))
        self.app._mk_btn(bottom, "Сохранить", self._save, C["green"]).pack(side="left", padx=2)
        self.app._mk_btn(bottom, "Отмена", self.destroy, C["red"]).pack(side="left", padx=2)

    def _add_entry(self, value=""):
        row = tk.Frame(self._frame, bg=C["panel"])
        row.pack(fill="x", pady=1)
        e = tk.Entry(row, bg=C["entry"], fg=C["text"], insertbackground=C["text"],
                     relief="flat", font=("Segoe UI", 9),
                     highlightthickness=1, highlightbackground=C["border"], highlightcolor=C["accent"])
        e.pack(side="left", fill="x", expand=True, padx=(2, 4), ipady=2)
        e.insert(0, value)
        self.app._mk_btn(row, "✕", lambda r=row: self._remove(r), C["red"], small=True).pack(side="right", padx=2)
        self._entries.append((row, e))

    def _remove(self, row):
        self._entries = [(r, e) for r, e in self._entries if r is not row]
        try:
            row.destroy()
        except Exception:
            pass

    def _save(self):
        words = [e.get().strip() for _, e in self._entries if e.get().strip()]
        try:
            self.app.project.save_config({"structure_exclude_words": words})
        except Exception:
            pass
        self.app._log(f"🚫 Слов-исключений «Структуры»: {len(words)}", "ok")
        self.destroy()


class HistoryWindow(tk.Toplevel):
    """Окно «История»: слева темы, справа журнал по датам (v1.17)."""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("📜 История изменений тем")
        self.configure(bg=C["panel"])
        self.geometry("1000x640")
        self.minsize(760, 480)
        self._all = []
        self._keys = []
        self._cur = None
        self._newest_first = tk.BooleanVar(value=True)

        top = tk.Frame(self, bg=C["panel"])
        top.pack(fill="x", padx=8, pady=(8, 4))
        tk.Label(top, text="🔍", bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 10)).pack(side="left")
        self.v_search = tk.StringVar()
        self.v_search.trace_add("write", lambda *_: self._apply_filter())
        tk.Entry(top, textvariable=self.v_search, width=34, bg=C["entry"],
                 fg=C["text"], insertbackground=C["text"], relief="flat",
                 font=("Segoe UI", 9), highlightthickness=1,
                 highlightbackground=C["border"],
                 highlightcolor=C["accent"]).pack(side="left", padx=4, ipady=3)
        tk.Checkbutton(top, text="Сначала новые", variable=self._newest_first,
                       command=self._render_right, bg=C["panel"], fg=C["sub"],
                       activebackground=C["panel"], selectcolor=C["entry"],
                       font=("Segoe UI", 9)).pack(side="left", padx=10)
        # v1.23: переключателя слоёв нет — общие всегда сверху, ниже сервер.
        try:
            _hv = self.app.project.load_config().get("history_view", {}) or {}
        except Exception:
            _hv = {}
        tk.Label(top, text="🖥 Сервер:", bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 9)).pack(side="left", padx=(10, 2))
        self.v_hserver = tk.StringVar(value=_hv.get("server", ""))
        self.cb_hserver = ttk.Combobox(top, textvariable=self.v_hserver,
                                       state="readonly", width=22,
                                       font=("Segoe UI", 9))
        self.cb_hserver.pack(side="left", padx=2)
        self.cb_hserver.bind("<<ComboboxSelected>>", lambda *_: self._on_hserver())
        app._mk_btn(top, "🚫 Исключения…", self._open_exclude, C["accent2"], small=True).pack(side="left", padx=6)
        self.v_count = tk.StringVar(value="")
        tk.Label(top, textvariable=self.v_count, bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 9)).pack(side="right")

        paned = tk.PanedWindow(self, orient="horizontal", bg=C["border"],
                               sashwidth=4, sashrelief="flat")
        paned.pack(fill="both", expand=True, padx=8, pady=4)

        left = tk.Frame(paned, bg=C["panel"])
        paned.add(left, minsize=260)
        sb = tk.Scrollbar(left, orient="vertical")
        sb.pack(side="right", fill="y")
        self.lb = tk.Listbox(left, bg=C["entry"], fg=C["text"],
                             selectbackground=C["sel"], selectforeground="white",
                             font=("Segoe UI", 9), relief="flat",
                             highlightthickness=0, yscrollcommand=sb.set)
        self.lb.pack(side="left", fill="both", expand=True)
        sb.config(command=self.lb.yview)
        self.lb.bind("<<ListboxSelect>>", lambda *_: self._on_select())

        right = tk.Frame(paned, bg=C["panel"])
        paned.add(right, minsize=400)
        self.txt = scrolledtext.ScrolledText(right, bg=C["entry"], fg=C["text"],
                                             font=("Consolas", 9), wrap="none",
                                             relief="flat", highlightthickness=0)
        self.txt.pack(fill="both", expand=True)
        hsb = ttk.Scrollbar(right, orient="horizontal", command=self.txt.xview)
        hsb.pack(fill="x")
        self.txt.configure(xscrollcommand=hsb.set)
        self.txt.tag_configure("h_date", foreground=C["accent"], font=("Consolas", 10, "bold"))
        self.txt.tag_configure("post", foreground=C["accent2"], font=("Consolas", 9, "bold"))
        self.txt.tag_configure("was", foreground=C["red"])
        self.txt.tag_configure("became", foreground=C["green"])
        self.txt.tag_configure("add", foreground=C["green"])
        self.txt.tag_configure("dlt", foreground=C["orange"])
        self.txt.tag_configure("ctx", foreground=C["sub"])
        self.txt.tag_configure("title", foreground=C["text"], font=("Consolas", 11, "bold"))

        bar = tk.Frame(self, bg=C["panel"])
        bar.pack(fill="x", padx=8, pady=(0, 8))
        app._mk_btn(bar, "🌐 Открыть тему", self._open_topic, C["accent2"]).pack(side="left", padx=2)
        app._mk_btn(bar, "📋 Копировать", self._copy, C["accent2"]).pack(side="left", padx=2)
        app._mk_btn(bar, "💾 Сохранить…", self._save, C["green"]).pack(side="left", padx=2)
        app._mk_btn(bar, "🗑 Очистить тему", self._clear_topic, C["red"]).pack(side="left", padx=2)
        app._mk_btn(bar, "🗑 Всю историю…", self._clear_all, C["red"]).pack(side="left", padx=2)
        app._mk_btn(bar, "✖ Закрыть", self.destroy, C["panel"]).pack(side="right", padx=2)

        self._reload()
        if self._keys:
            self.lb.selection_set(0)
            self._on_select()

    def _reload(self):
        try:
            with self.app._history_lock:
                topics = dict((self.app._history or {}).get("topics", {}))
        except Exception:
            topics = {}
        try:
            self._exclude_words = list(self.app.project.load_config().get("history_exclude_words", []) or [])
        except Exception:
            self._exclude_words = []
        rows = []
        servers = set()
        try:
            _infer_scopes = self.app._thread_scopes_by_url()
        except Exception:
            _infer_scopes = {}
        for key, t in topics.items():
            t = t or {}
            evts = t.get("events", [])
            if not evts:
                continue
            scopes = list(t.get("scopes", []) or [])
            # v1.27: слой всегда сверяем с текущими пометками (записанный мог
            # устареть: кросс-листинг, смена пометок, автоотметка). Записанный
            # слой — только для тем, которых уже нет в структуре.
            try:
                if key in (_infer_scopes or {}):
                    scopes = list(_infer_scopes.get(key, []) or [])
            except Exception:
                pass
            for s in scopes:
                if str(s).startswith("server:"):
                    servers.add(str(s)[7:])
            rows.append((key, t.get("title") or "(без названия)",
                         t.get("updated") or "", len(evts),
                         t.get("url") or "", scopes))
        rows.sort(key=lambda r: r[2], reverse=True)
        self._all = rows
        try:
            for sn in (self.app._server_root_nodes() or []):
                if getattr(sn, "title", ""):
                    servers.add(sn.title)
        except Exception:
            pass
        srv_list = sorted(servers)
        try:
            self.cb_hserver["values"] = srv_list
            if self.v_hserver.get() not in srv_list:
                self.v_hserver.set(srv_list[0] if srv_list else "")
        except Exception:
            pass
        self._apply_filter()

    def _apply_filter(self):
        q = (self.v_search.get() or "").strip().lower()
        server = (self.v_hserver.get() or "") if hasattr(self, "v_hserver") else ""
        excl = getattr(self, "_exclude_words", []) or []
        self._keys = []
        self.lb.delete(0, "end")
        gen, srv = [], []
        for key, title, updated, n, _url, scopes in self._all:
            if is_excluded_by_words(title, "", excl):
                continue
            if q and q not in title.lower():
                continue
            layers = history_layers(scopes, server)
            if "general" in layers:
                gen.append((key, title, updated, n))
            if "server" in layers:
                srv.append((key, title, updated, n))
        for key, title, updated, n in gen:
            self._keys.append(key)
            day = (updated or "")[:10]
            self.lb.insert("end", f"📜 {title}  ·  {n} {plural(n, 'событие', 'события', 'событий')}  ·  {day}")
        if server:
            self._keys.append(None)
            self.lb.insert("end", f"───── 🖥 Сервер «{server}» · тем: {len(srv)} ─────")
        for key, title, updated, n in srv:
            self._keys.append(key)
            day = (updated or "")[:10]
            self.lb.insert("end", f"🖥 {title}  ·  {n} {plural(n, 'событие', 'события', 'событий')}  ·  {day}")
        self.v_count.set(f"📜 Общих: {len(gen)}   🖥 Сервера: {len(srv)}")
        if self._keys:
            pick = next((i for i, k in enumerate(self._keys) if k is not None), 0)
            self.lb.selection_clear(0, "end")
            self.lb.selection_set(pick)
            self._on_select()
        else:
            self._cur = None
            self._render_right()

    def _on_hserver(self):
        try:
            self.app.project.save_config({"history_view": {
                "server": self.v_hserver.get()}})
        except Exception:
            pass
        self._apply_filter()

    def _open_exclude(self):
        win = HistoryExcludeWindow(self, self.app)
        try:
            self.wait_window(win)
        except Exception:
            pass
        self._reload()

    def _on_select(self):
        sel = self.lb.curselection()
        if not sel:
            return
        idx = sel[0]
        if 0 <= idx < len(self._keys):
            if self._keys[idx] is None:
                self._cur = None
                self._render_right()
                return
            self._cur = self._keys[idx]
            self._render_right()

    def _cur_topic(self):
        if not self._cur:
            return None
        try:
            with self.app._history_lock:
                return (self.app._history.get("topics", {}) or {}).get(self._cur)
        except Exception:
            return None

    def _render_right(self):
        t = self._cur_topic()
        self.txt.config(state="normal")
        self.txt.delete("1.0", "end")
        if not t:
            self.txt.insert("end", "Выберите тему слева.", "ctx")
            self.txt.config(state="disabled")
            return
        title = t.get("title") or "(без названия)"
        segs = [(f"{title}\n", "title")]
        if t.get("url"):
            segs.append((f"{t['url']}\n", "ctx"))
        segs.append(("\n", None))
        for ev in history_sorted_events(t, self._newest_first.get()):
            for text, tag in history_event_segments(ev):
                segs.append((text + "\n", tag))
            segs.append(("\n", None))
        # Подряд идущие diff-строки — в таблицу БЫЛО/СТАЛО (v1.26).
        buf = []

        def flush():
            if not buf:
                return
            pairs = pair_diff_lines([(s[:-1] if s.endswith("\n") else s, g) for s, g in buf])
            del buf[:]
            if not pairs:
                return
            for s, g in render_diff_table(pairs):
                if g:
                    self.txt.insert("end", s, g)
                else:
                    self.txt.insert("end", s)

        for s, g in segs:
            if g in ("was", "dlt", "became", "add"):
                buf.append((s, g))
            else:
                flush()
                if g:
                    self.txt.insert("end", s, g)
                else:
                    self.txt.insert("end", s)
        flush()
        self.txt.config(state="disabled")

    def _open_topic(self):
        t = self._cur_topic()
        url = (t or {}).get("url", "")
        if url:
            try:
                webbrowser.open(url)
            except Exception:
                pass

    def _copy(self):
        try:
            s = self.txt.get("1.0", "end-1c")
            self.clipboard_clear()
            self.clipboard_append(s)
        except Exception:
            pass

    def _save(self):
        t = self._cur_topic()
        if not t:
            return
        p = filedialog.asksaveasfilename(
            title="Сохранить историю темы", defaultextension=".txt",
            filetypes=[("Text", "*.txt"), ("All", "*.*")],
            initialfile=f"history_{safe_name(t.get('title', 'topic') or 'topic', 40)}.txt",
        )
        if not p:
            return
        try:
            Path(p).write_text(self.txt.get("1.0", "end-1c"), encoding="utf-8")
        except Exception as e:
            messagebox.showerror("История", str(e))

    def _clear_topic(self):
        if not self._cur:
            return
        t = self._cur_topic()
        name = (t or {}).get("title", "")
        if not messagebox.askyesno("История", f"Удалить всю историю темы?\n«{name}»"):
            return
        self.app._clear_history_topic(self._cur)
        self._cur = None
        self._reload()

    def _clear_all(self):
        if not messagebox.askyesno("История", "Удалить ВСЮ историю изменений?"):
            return
        self.app._clear_history_all()
        self._cur = None
        self._reload()


class RichLog(tk.Frame):
    def __init__(self, parent, **kw):
        super().__init__(parent, bg=C["panel"], **kw)
        self._build()
        self._search_pos = "1.0"

    def _build(self):
        tb = tk.Frame(self, bg=C["panel2"])
        tb.pack(fill="x", side="top")

        def mk(text, cmd, color, tip=""):
            b = tk.Button(tb, text=text, command=cmd,
                          bg=color, fg="white", activebackground=color,
                          font=("Segoe UI", 8, "bold"),
                          relief="flat", cursor="hand2", padx=6, pady=1, bd=0)
            b.pack(side="left", padx=1, pady=1)
            if tip:
                self._tooltip(b, tip)
            return b

        mk("📋 Копир. всё", self.copy_all, C["accent2"], "Скопировать весь лог")
        mk("📄 Копир. выд.", self.copy_sel, C["accent"], "Скопировать выделение")
        mk("💾 Сохранить", self.save_to_file, C["green"], "Сохранить лог в файл")
        mk("🗑 Очистить", self.clear, C["red"], "Очистить лог")
        mk("⬇ Вниз", self.scroll_end, C["panel"], "Прокрутить в конец")

        tk.Label(tb, text="  🔍", bg=C["panel2"], fg=C["sub"], font=("Segoe UI", 9)).pack(side="left", padx=(6, 0))
        self.v_search = tk.StringVar()
        e = tk.Entry(tb, textvariable=self.v_search, width=18,
                     bg=C["entry"], fg=C["text"], insertbackground=C["text"],
                     relief="flat", font=("Segoe UI", 8),
                     highlightthickness=1, highlightbackground=C["border"], highlightcolor=C["accent"])
        e.pack(side="left", padx=2, ipady=2)
        e.bind("<Return>", lambda *_: self.find_next())
        e.bind("<KeyRelease>", lambda *_: self._highlight_all())

        mk("↓", self.find_next, C["panel"], "Следующее вхождение")
        mk("↑", self.find_prev, C["panel"], "Предыдущее вхождение")

        self.v_autoscroll = tk.BooleanVar(value=True)
        tk.Checkbutton(tb, text="Автопрокрутка", variable=self.v_autoscroll,
                       bg=C["panel2"], fg=C["sub"], activebackground=C["panel2"],
                       selectcolor=C["entry"], font=("Segoe UI", 8)).pack(side="right", padx=6)

        self.txt = scrolledtext.ScrolledText(
            self, state="disabled", wrap="word",
            bg=C["entry"], fg=C["text"], font=("Consolas", 8),
            insertbackground=C["text"], relief="flat", highlightthickness=0, undo=False,
        )
        self.txt.pack(fill="both", expand=True, padx=2, pady=(0, 2))

        self.txt.tag_configure("ok", foreground=C["green"])
        self.txt.tag_configure("err", foreground=C["red"])
        self.txt.tag_configure("warn", foreground=C["yellow"])
        self.txt.tag_configure("info", foreground=C["accent2"])
        self.txt.tag_configure("head", foreground=C["accent"])
        self.txt.tag_configure("debug", foreground=C["debug"])
        self.txt.tag_configure("normal", foreground=C["text"])
        self.txt.tag_configure("search", background=C["search"], foreground="#000000")
        self.txt.tag_configure("search_current", background="#ff9800", foreground="#000000")

        self.txt.bind("<Control-c>", lambda e: (self.copy_sel(), "break"))
        self.txt.bind("<Control-C>", lambda e: (self.copy_sel(), "break"))
        self.txt.bind("<Control-a>", lambda e: (self._select_all(), "break"))
        self.txt.bind("<Control-A>", lambda e: (self._select_all(), "break"))
        self.txt.bind("<Control-f>", lambda e: (e.widget.focus_set(), "break"))
        self.txt.bind("<Button-3>", self._show_ctx_menu)

        self._ctx = tk.Menu(self.txt, tearoff=0, bg=C["panel"], fg=C["text"],
                             activebackground=C["sel"], activeforeground="white")
        self._ctx.add_command(label="📄 Копировать выделение", command=self.copy_sel)
        self._ctx.add_command(label="📋 Копировать всё", command=self.copy_all)
        self._ctx.add_command(label="✅ Выделить всё", command=self._select_all)
        self._ctx.add_separator()
        self._ctx.add_command(label="💾 Сохранить в файл…", command=self.save_to_file)
        self._ctx.add_command(label="🗑 Очистить лог", command=self.clear)

    def _show_ctx_menu(self, event):
        try:
            self._ctx.tk_popup(event.x_root, event.y_root)
        finally:
            self._ctx.grab_release()

    def _tooltip(self, widget, text):
        tip = {"win": None}

        def enter(_):
            if tip["win"]:
                return
            x = widget.winfo_rootx() + 20
            y = widget.winfo_rooty() + widget.winfo_height() + 2
            w = tk.Toplevel(widget)
            w.wm_overrideredirect(True)
            w.wm_geometry(f"+{x}+{y}")
            tk.Label(w, text=text, bg="#333", fg="white", font=("Segoe UI", 8), padx=6, pady=2).pack()
            tip["win"] = w

        def leave(_):
            if tip["win"]:
                tip["win"].destroy()
                tip["win"] = None

        widget.bind("<Enter>", enter)
        widget.bind("<Leave>", leave)

    def log(self, msg: str, tag="normal"):
        def _do():
            self.txt.config(state="normal")
            self.txt.insert("end", msg + "\n", tag)
            if self.v_autoscroll.get():
                self.txt.see("end")
            self.txt.config(state="disabled")
        try:
            self.after(0, _do)
        except Exception:
            pass

    def _select_all(self):
        self.txt.tag_add("sel", "1.0", "end-1c")
        self.txt.focus_set()

    def copy_sel(self):
        try:
            s = self.txt.selection_get()
        except Exception:
            s = ""
        if not s:
            self.copy_all()
            return
        self.clipboard_clear()
        self.clipboard_append(s)

    def copy_all(self):
        s = self.txt.get("1.0", "end-1c")
        self.clipboard_clear()
        self.clipboard_append(s)

    def clear(self):
        self.txt.config(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.config(state="disabled")
        self._search_pos = "1.0"

    def scroll_end(self):
        self.txt.see("end")

    def save_to_file(self):
        p = filedialog.asksaveasfilename(
            title="Сохранить лог", defaultextension=".log",
            filetypes=[("Log files", "*.log *.txt"), ("All files", "*.*")],
            initialfile=f"forum_log_{time.strftime('%Y%m%d_%H%M%S')}.log",
        )
        if not p:
            return
        try:
            Path(p).write_text(self.txt.get("1.0", "end-1c"), encoding="utf-8")
            messagebox.showinfo("Сохранено", f"Лог сохранён:\n{p}")
        except Exception as e:
            messagebox.showerror("Ошибка", str(e))

    def _highlight_all(self):
        q = self.v_search.get()
        self.txt.tag_remove("search", "1.0", "end")
        self.txt.tag_remove("search_current", "1.0", "end")
        if not q:
            return
        start = "1.0"
        while True:
            idx = self.txt.search(q, start, nocase=True, stopindex="end")
            if not idx:
                break
            end = f"{idx}+{len(q)}c"
            self.txt.tag_add("search", idx, end)
            start = end

    def find_next(self):
        q = self.v_search.get()
        if not q:
            return
        self.txt.tag_remove("search_current", "1.0", "end")
        idx = self.txt.search(q, self._search_pos, nocase=True, stopindex="end")
        if not idx:
            self._search_pos = "1.0"
            idx = self.txt.search(q, "1.0", nocase=True, stopindex="end")
            if not idx:
                return
        end = f"{idx}+{len(q)}c"
        self.txt.tag_add("search_current", idx, end)
        self.txt.see(idx)
        self._search_pos = end

    def find_prev(self):
        q = self.v_search.get()
        if not q:
            return
        self.txt.tag_remove("search_current", "1.0", "end")
        idx = self.txt.search(q, self._search_pos, nocase=True, backwards=True, stopindex="1.0")
        if not idx:
            idx = self.txt.search(q, "end", nocase=True, backwards=True, stopindex="1.0")
            if not idx:
                return
        end = f"{idx}+{len(q)}c"
        self.txt.tag_add("search_current", idx, end)
        self.txt.see(idx)
        self._search_pos = idx

class ProcessDispatcher(tk.Frame):
    STATE_ICONS = {
        "pending": "⏳",
        "running": "🔄",
        "done": "✅",
        "error": "❌",
        "warn": "⚠️",
        "skipped": "⏭",
        "paused": "⏸",
        "cancelled": "⛔",
        "blocked": "🚫",
        "changed": "♻️",
        "new": "🆕",
        "cached": "🔒",
    }

    def __init__(self, parent, **kw):
        super().__init__(parent, bg=C["panel"], **kw)
        self._nodes = {}
        self._emitter = None
        self._build()

    def _build(self):
        hdr = tk.Frame(self, bg=C["panel2"])
        hdr.pack(fill="x")
        tk.Label(hdr, text="📊 Диспетчер процессов", bg=C["panel2"], fg=C["accent"],
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=6, pady=2)
        self._mk_btn(hdr, "⊞", self._expand_all)
        self._mk_btn(hdr, "⊟", self._collapse_all)
        self._mk_btn(hdr, "🗑", self._clear_finished)
        self._mk_btn(hdr, "🗑 Всё", self.clear_all)
        self._mk_btn(hdr, "📋", self.copy_all)
        self.tree = ttk.Treeview(self, style="FM.Treeview", show="tree headings", selectmode="browse")
        self.tree["columns"] = ("status", "progress", "time", "detail")
        self.tree.column("#0", width=280, minwidth=140, stretch=True)
        self.tree.column("status", width=36, minwidth=28, stretch=False, anchor="center")
        self.tree.column("progress", width=110, minwidth=60, stretch=False, anchor="center")
        self.tree.column("time", width=56, minwidth=40, stretch=False, anchor="center")
        self.tree.column("detail", width=140, minwidth=70, stretch=True, anchor="w")
        self.tree.heading("#0", text="Процесс / Шаг")
        self.tree.heading("status", text="")
        self.tree.heading("progress", text="Прогресс")
        self.tree.heading("time", text="Время")
        self.tree.heading("detail", text="Детали")
        vsb = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.bind("<Control-c>", lambda e: (self.copy_all(), "break"))
        self.tree.bind("<Control-C>", lambda e: (self.copy_all(), "break"))
        for st in self.STATE_ICONS:
            color = C["sub"]
            if st == "running":
                color = C["yellow"]
            elif st == "done":
                color = C["green"]
            elif st == "error":
                color = C["red"]
            elif st == "warn":
                color = C["orange"]
            elif st == "changed":
                color = C["orange"]
            elif st == "new":
                color = C["accent2"]
            self.tree.tag_configure(st, foreground=color)

    def _mk_btn(self, parent, text, cmd):
        b = tk.Button(parent, text=text, command=cmd, bg=C["panel"], fg=C["text"],
                      font=("Segoe UI", 8), relief="flat", cursor="hand2", padx=4, pady=1)
        b.pack(side="left", padx=2)
        return b

    def attach(self, emitter):
        self._emitter = emitter
        self._poll()

    def _poll(self):
        if self._emitter is not None:
            try:
                while True:
                    evt = self._emitter.q.get_nowait()
                    self._handle_event(evt)
            except queue.Empty:
                pass
            except Exception:
                pass
        self.after(50, self._poll)

    def _handle_event(self, evt):
        t = evt.get("type")
        if t == "process_started":
            self._add_node(evt["id"], "", evt.get("label", ""), "🚀", "pending")
        elif t == "step_added":
            self._add_node(evt["id"], evt.get("parent", ""), evt.get("label", ""), evt.get("icon", ""), "pending")
        elif t == "step_state":
            self._update_node(evt["id"], state=evt.get("state"), detail=evt.get("detail"))
        elif t == "step_metric":
            self._update_node(evt["id"], metric_key=evt.get("key"), metric_val=evt.get("value"))
        elif t == "process_finished":
            elapsed = float(evt.get("elapsed") or 0)
            self._update_node(
                evt["id"],
                state=evt.get("state"),
                detail=f"⏱ {elapsed:.1f}с",
                metric_key="elapsed",
                metric_val=f"{elapsed:.1f}с"
            )

    def _add_node(self, node_id, parent_id, label, icon, state):
        parent_iid = self._nodes.get(parent_id, "")
        try:
            iid = self.tree.insert(parent_iid, "end", text=f"{icon} {label}",
                                   values=(self.STATE_ICONS.get(state, ""), "", "", ""),
                                   tags=(state,), open=True)
            self._nodes[node_id] = iid
            if parent_iid:
                self.tree.item(parent_iid, open=True)
        except Exception:
            pass

    def _update_node(self, node_id, state=None, detail=None, metric_key=None, metric_val=None):
        iid = self._nodes.get(node_id)
        if not iid:
            return
        try:
            vals = list(self.tree.item(iid, "values"))
            if state:
                vals[0] = self.STATE_ICONS.get(state, state)
                self.tree.item(iid, tags=(state,))
            if detail:
                vals[3] = detail
            if metric_key == "elapsed":
                vals[2] = str(metric_val)
            elif metric_key == "progress":
                vals[1] = str(metric_val)
            self.tree.item(iid, values=vals)
        except Exception:
            pass

    def _expand_all(self):
        def exp(iid):
            self.tree.item(iid, open=True)
            for ch in self.tree.get_children(iid):
                exp(ch)
        for iid in self.tree.get_children():
            exp(iid)

    def _collapse_all(self):
        def col(iid):
            self.tree.item(iid, open=False)
            for ch in self.tree.get_children(iid):
                col(ch)
        for iid in self.tree.get_children():
            col(iid)

    def _clear_finished(self):
        for iid in list(self.tree.get_children()):
            tags = self.tree.item(iid, "tags")
            if any(t in tags for t in ("done", "error", "cancelled")):
                self.tree.delete(iid)
                for nid, tid in list(self._nodes.items()):
                    if tid == iid:
                        del self._nodes[nid]

    def clear_all(self):
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        self._nodes.clear()

    def copy_all(self):
        lines = ["Процесс / Шаг | Статус | Прогресс | Время | Детали"]
        for iid in self.tree.get_children():
            self._collect_copy_item(iid, 0, lines)
        self.clipboard_clear()
        self.clipboard_append("\n".join(lines))

    def _collect_copy_item(self, iid, level, lines):
        text = str(self.tree.item(iid, "text") or "")
        values = list(self.tree.item(iid, "values") or [])
        while len(values) < 4:
            values.append("")
        values = [str(v) for v in values[:4]]
        lines.append(("    " * level) + text + " | " + " | ".join(values))
        for child in self.tree.get_children(iid):
            self._collect_copy_item(child, level + 1, lines)

class KeywordConfigWindow(tk.Toplevel):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("Ключевые слова автоотметки")
        self.configure(bg=C["panel"])
        self.geometry("720x720")
        self.transient(parent)
        self.grab_set()
        self._entries_node = []
        self._entries_thread = []
        self._entries_exclude = []

        scroll = tk.Frame(self, bg=C["panel"])
        scroll.pack(fill="both", expand=True, padx=10, pady=5)

        canvas = tk.Canvas(scroll, bg=C["panel"], highlightthickness=0)
        vsb = ttk.Scrollbar(scroll, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self._frame = tk.Frame(canvas, bg=C["panel"])
        self._canvas = canvas
        self._canvas_window = canvas.create_window((0, 0), window=self._frame, anchor="nw")
        self._frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(self._canvas_window, width=e.width))

        cfg = self.app.project.load_config()

        tk.Label(self._frame, text="Ключевые слова для разделов:",
                 bg=C["panel"], fg=C["accent"], font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(5, 2))
        node_kw = cfg.get("auto_check_section_keywords", [])
        for kw in node_kw:
            e = normalize_node_kw_entry(kw)
            self._add_node_entry(e["keyword"], e["whole"], e["pos"])
        if not node_kw:
            self._add_node_entry("")
        btns1 = tk.Frame(self._frame, bg=C["panel"])
        btns1.pack(anchor="w", pady=5)
        self.app._mk_btn(btns1, "+ Раздел", lambda: self._add_node_entry(""), C["green"], small=True).pack(side="left", padx=2)

        tk.Label(self._frame, text="Ключевые слова для тем:",
                 bg=C["panel"], fg=C["accent2"], font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(10, 2))
        tk.Label(self._frame, text="АЗБ = тема не старше средней даты «Законодательной базы» её сервера",
                 bg=C["panel"], fg=C["sub"], font=("Segoe UI", 8)).pack(anchor="w")
        thread_kw = cfg.get("auto_check_thread_keywords", [])
        for item in thread_kw:
            e = normalize_thread_kw_entry(item)
            self._add_thread_entry(e["keyword"], e["azb"], e["whole"], e["pos"])
        if not thread_kw:
            self._add_thread_entry("", False)
        btns2 = tk.Frame(self._frame, bg=C["panel"])
        btns2.pack(anchor="w", pady=5)
        self.app._mk_btn(btns2, "+ Тема", lambda: self._add_thread_entry("", False), C["green"], small=True).pack(
            side="left", padx=2)

        tk.Label(self._frame, text="🚫 Исключения (есть в теме/разделе — не отмечать):",
                 bg=C["panel"], fg=C["red"], font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(10, 2))
        tk.Label(self._frame, text="Под каждым исключением можно задать темы (или скопировать из тем выше), которые всё же ДОЛЖНЫ отмечаться в этом исключении",
                 bg=C["panel"], fg=C["sub"], font=("Segoe UI", 8)).pack(anchor="w", pady=(0, 4))

        raw_thread_ex = cfg.get("auto_check_thread_exclude", [])
        thread_ex = normalize_exclude_words(raw_thread_ex)
        for ex in thread_ex:
            self._add_exclude_card(ex.get("word", ""), ex.get("allowed_threads", []))
        if not thread_ex:
            self._add_exclude_card("", [])

        btns3 = tk.Frame(self._frame, bg=C["panel"])
        btns3.pack(anchor="w", pady=5)
        self.app._mk_btn(btns3, "+ Исключение", lambda: self._add_exclude_card("", []), C["green"], small=True).pack(
            side="left", padx=2)

        bottom = tk.Frame(self, bg=C["panel"])
        bottom.pack(fill="x", padx=10, pady=5)
        self.app._mk_btn(bottom, "Сохранить", self._save, C["green"]).pack(side="left", padx=2)
        self.app._mk_btn(bottom, "Отмена", self.destroy, C["red"]).pack(side="left", padx=2)

    def _add_node_entry(self, value="", whole=False, pos="any"):
        row = tk.Frame(self._frame, bg=C["panel"])
        row.pack(fill="x", pady=1)
        e = tk.Entry(row, bg=C["entry"], fg=C["text"], insertbackground=C["text"],
                     relief="flat", font=("Segoe UI", 9),
                     highlightthickness=1, highlightbackground=C["border"], highlightcolor=C["accent"])
        e.pack(side="left", fill="x", expand=True, padx=(2, 4), ipady=2)
        e.insert(0, value)
        wv = tk.BooleanVar(value=bool(whole))
        tk.Checkbutton(row, text="целое", variable=wv, bg=C["panel"], fg=C["sub"],
                       activebackground=C["panel"], selectcolor=C["entry"],
                       font=("Segoe UI", 8)).pack(side="left", padx=2)
        pv = tk.StringVar(value={"any": "везде", "start": "в начале", "end": "в конце"}.get(pos, "везде"))
        ttk.Combobox(row, textvariable=pv, values=["везде", "в начале", "в конце"],
                     state="readonly", width=9, font=("Segoe UI", 8)).pack(side="left", padx=2)
        self.app._mk_btn(row, "✕", lambda r=row, en=e: self._remove_entry(r, en, self._entries_node), C["red"], small=True).pack(side="right", padx=2)
        self._entries_node.append((row, e, wv, pv))

    def _add_thread_entry(self, value="", azb=False, whole=False, pos="any"):
        row = tk.Frame(self._frame, bg=C["panel"])
        row.pack(fill="x", pady=1)
        e = tk.Entry(row, bg=C["entry"], fg=C["text"], insertbackground=C["text"],
                     relief="flat", font=("Segoe UI", 9),
                     highlightthickness=1, highlightbackground=C["border"], highlightcolor=C["accent2"])
        e.pack(side="left", fill="x", expand=True, padx=(2, 4), ipady=2)
        e.insert(0, value)
        azv = tk.BooleanVar(value=bool(azb))
        tk.Checkbutton(row, text="АЗБ", variable=azv, bg=C["panel"], fg=C["accent2"],
                       activebackground=C["panel"], selectcolor=C["entry"],
                       font=("Segoe UI", 9, "bold")).pack(side="left", padx=2)
        wv = tk.BooleanVar(value=bool(whole))
        tk.Checkbutton(row, text="целое", variable=wv, bg=C["panel"], fg=C["sub"],
                       activebackground=C["panel"], selectcolor=C["entry"],
                       font=("Segoe UI", 8)).pack(side="left", padx=2)
        pv = tk.StringVar(value={"any": "везде", "start": "в начале", "end": "в конце"}.get(pos, "везде"))
        ttk.Combobox(row, textvariable=pv, values=["везде", "в начале", "в конце"],
                     state="readonly", width=9, font=("Segoe UI", 8)).pack(side="left", padx=2)
        self.app._mk_btn(row, "✕", lambda r=row, en=e: self._remove_entry(r, en, self._entries_thread), C["red"],
                         small=True).pack(side="right", padx=2)
        self._entries_thread.append((row, e, azv, wv, pv))

    def _add_exclude_card(self, word="", allowed_list=None):
        card = tk.Frame(self._frame, bg=C["panel2"],
                        highlightthickness=1, highlightbackground=C["border"])
        card.pack(fill="x", pady=4, padx=2)

        top_row = tk.Frame(card, bg=C["panel2"])
        top_row.pack(fill="x", padx=6, pady=4)

        tk.Label(top_row, text="🚫", bg=C["panel2"], fg=C["red"],
                 font=("Segoe UI", 10)).pack(side="left", padx=(0, 4))
        word_e = tk.Entry(top_row, bg=C["entry"], fg=C["text"], insertbackground=C["text"],
                          relief="flat", font=("Segoe UI", 9, "bold"),
                          highlightthickness=1, highlightbackground=C["border"], highlightcolor=C["red"])
        word_e.pack(side="left", fill="x", expand=True, padx=(0, 4), ipady=2)
        word_e.insert(0, word)

        allowed_frame = tk.Frame(card, bg=C["panel2"])
        allowed_frame.pack(fill="x", padx=16, pady=(0, 4))

        allowed_entries = []
        card_data = (card, word_e, allowed_frame, allowed_entries)
        self._entries_exclude.append(card_data)

        self.app._mk_btn(top_row, "✕",
                         lambda c=card_data: self._remove_exclude_card(c),
                         C["red"], small=True).pack(side="right", padx=2)

        for item in (allowed_list or []):
            item_norm = normalize_thread_kw_entry(item)
            self._add_allowed_thread_row(card_data,
                                         item_norm.get("keyword", ""),
                                         item_norm.get("azb", False),
                                         item_norm.get("whole", False),
                                         item_norm.get("pos", "any"))

        sub_btns = tk.Frame(card, bg=C["panel2"])
        sub_btns.pack(fill="x", padx=16, pady=(2, 6))

        self.app._mk_btn(sub_btns, "+ Новая тема",
                         lambda cd=card_data: self._add_allowed_thread_row(cd, "", False, False, "any"),
                         C["green"], small=True).pack(side="left", padx=2)

        copy_btn = self.app._mk_btn(sub_btns, "📋 Скопировать из тем ▾",
                                    None, C["accent2"], small=True)
        copy_btn.configure(command=lambda btn=copy_btn, cd=card_data: self._show_copy_from_topics_menu(btn, cd))
        copy_btn.pack(side="left", padx=2)

    def _add_allowed_thread_row(self, card_data, value="", azb=False, whole=False, pos="any"):
        card, word_e, allowed_frame, allowed_entries = card_data
        row = tk.Frame(allowed_frame, bg=C["panel2"])
        row.pack(fill="x", pady=1)

        tk.Label(row, text="↳ разрешить:", bg=C["panel2"], fg=C["green"],
                 font=("Segoe UI", 8, "italic")).pack(side="left", padx=(0, 4))

        e = tk.Entry(row, bg=C["entry"], fg=C["text"], insertbackground=C["text"],
                     relief="flat", font=("Segoe UI", 9),
                     highlightthickness=1, highlightbackground=C["border"], highlightcolor=C["green"])
        e.pack(side="left", fill="x", expand=True, padx=(0, 4), ipady=1)
        e.insert(0, value)

        azv = tk.BooleanVar(value=bool(azb))
        tk.Checkbutton(row, text="АЗБ", variable=azv, bg=C["panel2"], fg=C["accent2"],
                       activebackground=C["panel2"], selectcolor=C["entry"],
                       font=("Segoe UI", 9, "bold")).pack(side="left", padx=2)

        wv = tk.BooleanVar(value=bool(whole))
        tk.Checkbutton(row, text="целое", variable=wv, bg=C["panel2"], fg=C["sub"],
                       activebackground=C["panel2"], selectcolor=C["entry"],
                       font=("Segoe UI", 8)).pack(side="left", padx=2)

        pv = tk.StringVar(value={"any": "везде", "start": "в начале", "end": "в конце"}.get(pos, "везде"))
        ttk.Combobox(row, textvariable=pv, values=["везде", "в начале", "в конце"],
                     state="readonly", width=9, font=("Segoe UI", 8)).pack(side="left", padx=2)

        entry_tuple = (row, e, azv, wv, pv)
        allowed_entries.append(entry_tuple)

        self.app._mk_btn(row, "✕",
                         lambda r=row, et=entry_tuple, aes=allowed_entries: self._remove_allowed_row(r, et, aes),
                         C["red"], small=True).pack(side="right", padx=2)

    def _remove_allowed_row(self, row, entry_tuple, allowed_entries):
        if entry_tuple in allowed_entries:
            allowed_entries.remove(entry_tuple)
        row.destroy()

    def _remove_exclude_card(self, card_data):
        if card_data in self._entries_exclude:
            self._entries_exclude.remove(card_data)
        card_data[0].destroy()

    def _show_copy_from_topics_menu(self, button_widget, card_data):
        topics = []
        for item in self._entries_thread:
            kw = item[1].get().strip()
            if kw:
                topics.append({
                    "keyword": kw,
                    "azb": bool(item[2].get()),
                    "whole": bool(item[3].get()),
                    "pos": {"в начале": "start", "в конце": "end"}.get(item[4].get(), "any")
                })
        if not topics:
            m = tk.Menu(self, tearoff=0, bg=C["panel"], fg=C["sub"])
            m.add_command(label="(В «Ключевые слова для тем» нет тем)", state="disabled")
            try:
                m.tk_popup(button_widget.winfo_rootx(), button_widget.winfo_rooty() + button_widget.winfo_height())
            finally:
                m.grab_release()
            return

        m = tk.Menu(self, tearoff=0, bg=C["panel"], fg=C["text"],
                    activebackground=C["sel"], activeforeground="white")
        for t in topics:
            lbl = t["keyword"]
            tags = []
            if t["azb"]:
                tags.append("АЗБ")
            if t["whole"]:
                tags.append("целое")
            if t["pos"] != "any":
                tags.append(t["pos"])
            if tags:
                lbl += f"  [{', '.join(tags)}]"
            m.add_command(
                label=lbl,
                command=lambda item=t, cd=card_data: self._add_allowed_thread_row(
                    cd, item["keyword"], item["azb"], item["whole"], item["pos"]
                )
            )
        try:
            m.tk_popup(button_widget.winfo_rootx(), button_widget.winfo_rooty() + button_widget.winfo_height())
        finally:
            m.grab_release()

    def _remove_entry(self, row, entry, lst):
        for i, item in enumerate(lst):
            if item[0] is row:
                lst.pop(i)
                break
        row.destroy()

    def _save(self):
        _pos_back = {"в начале": "start", "в конце": "end"}
        node_kw = []
        for item in self._entries_node:
            _kw = item[1].get().strip()
            if _kw:
                node_kw.append({"keyword": _kw, "whole": bool(item[2].get()),
                                "pos": _pos_back.get(item[3].get(), "any")})
        thread_kw = []
        for item in self._entries_thread:
            kw_entry = item[1]
            kw = kw_entry.get().strip()
            if kw:
                thread_kw.append({"keyword": kw, "azb": bool(item[2].get()),
                                  "whole": bool(item[3].get()),
                                  "pos": _pos_back.get(item[4].get(), "any")})

        thread_ex = []
        for card_data in self._entries_exclude:
            card, word_e, allowed_frame, allowed_entries = card_data
            w = word_e.get().strip()
            if not w:
                continue
            allowed = []
            for sub_tuple in allowed_entries:
                sub_row, sub_e, sub_azv, sub_wv, sub_pv = sub_tuple
                sub_kw = sub_e.get().strip()
                if sub_kw:
                    allowed.append({
                        "keyword": sub_kw,
                        "azb": bool(sub_azv.get()),
                        "whole": bool(sub_wv.get()),
                        "pos": _pos_back.get(sub_pv.get(), "any")
                    })
            thread_ex.append({"word": w, "allowed_threads": allowed})

        self.app.project.save_config({
            "auto_check_section_keywords": node_kw,
            "auto_check_thread_keywords": thread_kw,
            "auto_check_thread_exclude": thread_ex,
        })
        set_autocheck_keywords(node_kw, thread_kw, thread_ex)
        try:
            self.app._apply_exclusions_to_checks()
        except Exception:
            pass
        self.app._log("Ключевые слова автоотметки сохранены и применены", "ok")
        self.destroy()

class SelectiveParserWindow(tk.Toplevel):
    """
    v1.33: Отдельное окно «Выборочный парсер».
    - Собственное независимое дерево разделов и тем с чекбоксами [Выбор] и [OCR].
    - Выбор целевой папки сохранения и имени итогового .docx файла.
    - Не влияет на пометки и чекбоксы основного дерева.
    - Парсит только выбранные темы, сохраняя их как Темы/*.json и единый clean .docx без форматирования.
    """
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("🎯 Выборочный парсер")
        self.configure(bg=C["panel"])
        self.geometry("980x720")
        self.minsize(800, 550)
        self.transient(parent)

        self._checks = {}        # iid -> tk.BooleanVar ([Выбор])
        self._ocr_checks = {}    # iid -> tk.BooleanVar ([OCR])
        self._nmap = {}          # iid -> node
        self._thread_map = {}    # iid -> (thread_dict, parent_node)
        self._abort = threading.Event()
        self._running = False

        # Верхняя панель: выбор папки и имени файла
        top = tk.Frame(self, bg=C["panel"], pady=8, padx=12)
        top.pack(fill="x")

        # Строка 1: Папка сохранения
        r1 = tk.Frame(top, bg=C["panel"])
        r1.pack(fill="x", pady=2)
        tk.Label(r1, text="📁 Папка сохранения:", bg=C["panel"], fg=C["text"],
                 font=("Segoe UI", 9, "bold"), width=18, anchor="w").pack(side="left")
        default_dir = str(self.app.project.out / "Выборочный")
        self.v_out_dir = tk.StringVar(value=default_dir)
        e_dir = tk.Entry(r1, textvariable=self.v_out_dir, bg=C["entry"], fg=C["text"],
                         insertbackground=C["text"], relief="flat", highlightthickness=1,
                         highlightbackground=C["border"], font=("Segoe UI", 9))
        e_dir.pack(side="left", fill="x", expand=True, padx=(4, 6))
        btn_browse = tk.Button(r1, text="Обзор...", bg=C["accent2"], fg="#ffffff",
                               activebackground=C["accent"], activeforeground="#ffffff",
                               relief="flat", font=("Segoe UI", 9), padx=10, cursor="hand2",
                               command=self._browse_dir)
        btn_browse.pack(side="left")

        # Строка 2: Имя .docx файла и опция исключения создания .docx
        r2 = tk.Frame(top, bg=C["panel"])
        r2.pack(fill="x", pady=4)
        tk.Label(r2, text="📄 Имя .docx файла:", bg=C["panel"], fg=C["text"],
                 font=("Segoe UI", 9, "bold"), width=18, anchor="w").pack(side="left")
        self.v_docx_name = tk.StringVar(value="Выборочный результат.docx")
        self.e_docx = tk.Entry(r2, textvariable=self.v_docx_name, bg=C["entry"], fg=C["text"],
                               insertbackground=C["text"], relief="flat", highlightthickness=1,
                               highlightbackground=C["border"], font=("Segoe UI", 9))
        self.e_docx.pack(side="left", fill="x", expand=True, padx=(4, 6))

        self.v_skip_docx = tk.BooleanVar(value=False)
        chk_skip_docx = tk.Checkbutton(
            r2, text="Только .json (без .docx)", variable=self.v_skip_docx,
            bg=C["panel"], fg=C["accent2"], activebackground=C["panel"],
            activeforeground=C["accent"], selectcolor=C["panel2"],
            font=("Segoe UI", 9, "bold"), cursor="hand2", command=self._on_toggle_skip_docx
        )
        chk_skip_docx.pack(side="left", padx=(4, 0))

        # Строка 3 (v1.39): Опция обхода цепочек связанных тем (DFS) и скачивание документов
        r3 = tk.Frame(top, bg=C["panel"])
        r3.pack(fill="x", pady=2)
        # v1.44: DFS включён по умолчанию — все ссылки на темы/посты в тексте
        # должны проходиться рекурсивно (требование пользователя)
        self.v_dfs_enabled = tk.BooleanVar(value=True)
        chk_dfs = tk.Checkbutton(
            r3, text="🔗 Парсить связанные темы по ссылкам в тексте (DFS цепочка исков)",
            variable=self.v_dfs_enabled, bg=C["panel"], fg=C["purple"],
            activebackground=C["panel"], activeforeground=C["accent"],
            selectcolor=C["panel2"], font=("Segoe UI", 9, "bold"), cursor="hand2"
        )
        chk_dfs.pack(side="left")
        tk.Label(r3, text="  Глубина:", bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 9)).pack(side="left")
        self.v_dfs_depth = tk.IntVar(value=3)
        sp_depth = tk.Spinbox(r3, from_=1, to=10, textvariable=self.v_dfs_depth, width=4,
                              bg=C["entry"], fg=C["text"], buttonbackground=C["panel2"],
                              font=("Segoe UI", 9), justify="center")
        sp_depth.pack(side="left", padx=(4, 8))

        self.v_docs_download = tk.BooleanVar(value=True)
        chk_docs = tk.Checkbutton(
            r3, text="📥 Скачивать документы (Google Docs / Таблицы / PDF / Word)",
            variable=self.v_docs_download, bg=C["panel"], fg=C["accent2"],
            activebackground=C["panel"], activeforeground=C["accent"],
            selectcolor=C["panel2"], font=("Segoe UI", 9, "bold"), cursor="hand2"
        )
        chk_docs.pack(side="left", padx=(8, 0))

        # Строка 4 (v1.42): Режим обработки ссылок на конкретные страницы темы (/page-N)
        r4 = tk.Frame(top, bg=C["panel"])
        r4.pack(fill="x", pady=2)
        tk.Label(r4, text="📑 Ссылки на /page-N:", bg=C["panel"], fg=C["text"],
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        self.v_page_mode = tk.StringVar(value=SEL_DEFAULT_PAGE_MODE)  # v1.45: "single", "full", "from_page"
        r_single = tk.Radiobutton(r4, text="Только указанную страницу", variable=self.v_page_mode,
                                  value="single", bg=C["panel"], fg=C["accent2"],
                                  activebackground=C["panel"], selectcolor=C["panel2"],
                                  font=("Segoe UI", 9, "bold"), cursor="hand2")
        r_single.pack(side="left", padx=(6, 4))
        r_full = tk.Radiobutton(r4, text="Всю тему целиком (все страницы)", variable=self.v_page_mode,
                                value="full", bg=C["panel"], fg=C["text"],
                                activebackground=C["panel"], selectcolor=C["panel2"],
                                font=("Segoe UI", 9), cursor="hand2")
        r_full.pack(side="left", padx=4)
        r_from = tk.Radiobutton(r4, text="С указанной страницы и до конца", variable=self.v_page_mode,
                                value="from_page", bg=C["panel"], fg=C["text"],
                                activebackground=C["panel"], selectcolor=C["panel2"],
                                font=("Segoe UI", 9), cursor="hand2")
        r_from.pack(side="left", padx=4)

        # v1.56: прямая ссылка на тему + диапазон страниц «с … по …»
        r6 = tk.Frame(top, bg=C["panel"])
        r6.pack(fill="x", pady=2)
        tk.Label(r6, text="🔗 Прямая ссылка:", bg=C["panel"], fg=C["text"],
                 font=("Segoe UI", 9, "bold"), width=18, anchor="w").pack(side="left")
        self.v_direct_url = tk.StringVar(value="")
        e_url = tk.Entry(r6, textvariable=self.v_direct_url, bg=C["entry"], fg=C["text"],
                         insertbackground=C["text"], relief="flat", highlightthickness=1,
                         highlightbackground=C["border"], font=("Segoe UI", 9))
        e_url.pack(side="left", fill="x", expand=True, padx=(4, 6))
        e_url.bind("<Return>", lambda _e: self._do_run())
        tk.Label(r6, text="с стр.", bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 9)).pack(side="left")
        self.v_page_from = tk.StringVar(value="1")
        tk.Spinbox(r6, from_=1, to=9999, textvariable=self.v_page_from, width=5,
                   bg=C["entry"], fg=C["text"], buttonbackground=C["panel2"],
                   font=("Segoe UI", 9), justify="center").pack(side="left", padx=(2, 6))
        tk.Label(r6, text="по", bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 9)).pack(side="left")
        self.v_page_to = tk.StringVar(value="0")
        tk.Spinbox(r6, from_=0, to=9999, textvariable=self.v_page_to, width=5,
                   bg=C["entry"], fg=C["text"], buttonbackground=C["panel2"],
                   font=("Segoe UI", 9), justify="center").pack(side="left", padx=(2, 4))
        tk.Label(r6, text="(0 — до конца)", bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 8)).pack(side="left")

        # v1.46.1: настраиваемая пауза перед запросом к форуму
        r5 = tk.Frame(top, bg=C["panel"])
        r5.pack(fill="x", pady=2)
        tk.Label(r5, text="⏱ Пауза перед запросом (стр./тема), сек:", bg=C["panel"],
                 fg=C["text"], font=("Segoe UI", 9, "bold")).pack(side="left", padx=(6, 4))
        # v1.47: используем общие переменные приложения — пауза одна для всех этапов
        self.v_delay_min = getattr(self.app, "v_delay_min", None) or tk.StringVar(value=f"{PAGE_DELAY_MIN:g}")
        self.v_delay_max = getattr(self.app, "v_delay_max", None) or tk.StringVar(value=f"{PAGE_DELAY_MAX:g}")
        for var in (self.v_delay_min, self.v_delay_max):
            tk.Entry(r5, textvariable=var, width=5, bg=C["entry"], fg=C["text"],
                     insertbackground=C["text"], relief="flat",
                     font=("Segoe UI", 9), justify="center").pack(side="left", padx=2)
        tk.Label(r5, text="(от — до; 0 = без паузы, выше риск бана)", bg=C["panel"],
                 fg=C["sub"], font=("Segoe UI", 8)).pack(side="left", padx=(6, 0))

        # v1.45: восстанавливаем выбранный режим страниц из config.json
        try:
            _cfg = self.app.project.load_config()
            _cfg_pm = _cfg.get("selective_page_mode", "")
            if _cfg_pm in SEL_PAGE_MODES:
                self.v_page_mode.set(_cfg_pm)
        except Exception:
            pass

        # Панель быстрых кнопок выбора
        btn_bar = tk.Frame(self, bg=C["panel2"], pady=6, padx=12)
        btn_bar.pack(fill="x")
        self._mk_btn(btn_bar, "☑ Выбрать всё", self._select_all_check, C["accent2"]).pack(side="left", padx=2)
        self._mk_btn(btn_bar, "☐ Снять всё", self._unselect_all_check, C["panel"]).pack(side="left", padx=2)
        tk.Label(btn_bar, text="|", bg=C["panel2"], fg=C["border"]).pack(side="left", padx=6)
        self._mk_btn(btn_bar, "🖼 OCR: Включить всё", self._select_all_ocr, C["orange"]).pack(side="left", padx=2)
        self._mk_btn(btn_bar, "🖼 OCR: Отключить всё", self._unselect_all_ocr, C["panel"]).pack(side="left", padx=2)

        self.v_counter = tk.StringVar(value="Выбрано тем: 0 | OCR: 0")
        tk.Label(btn_bar, textvariable=self.v_counter, bg=C["panel2"], fg=C["sub"],
                 font=("Segoe UI", 9, "bold")).pack(side="right", padx=8)

        # Центр: Дерево с колонками [Выбор], [OCR], [Тем]
        tree_wrap = tk.Frame(self, bg=C["panel"], padx=12, pady=6)
        tree_wrap.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(tree_wrap, style="FM.Treeview", selectmode="browse", show="tree headings")
        self.tree["columns"] = ("check", "ocr", "threads_count")
        self.tree.column("#0", width=550, minwidth=250, stretch=True)
        self.tree.column("check", width=70, minwidth=60, stretch=False, anchor="center")
        self.tree.column("ocr", width=70, minwidth=60, stretch=False, anchor="center")
        self.tree.column("threads_count", width=70, minwidth=60, stretch=False, anchor="center")

        self.tree.heading("#0", text="Раздел / Тема")
        self.tree.heading("check", text="Выбор")
        self.tree.heading("ocr", text="OCR")
        self.tree.heading("threads_count", text="Тем")

        vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)

        self.tree.bind("<Button-1>", self._on_tree_click)

        # Нижняя панель действий и прогресс-бар
        bottom = tk.Frame(self, bg=C["panel"], pady=10, padx=12)
        bottom.pack(fill="x")

        b_top = tk.Frame(bottom, bg=C["panel"])
        b_top.pack(fill="x")

        self.btn_run = tk.Button(b_top, text="▶ Спарсить выборочно", bg=C["green"], fg="#12121f",
                                 activebackground=C["green"], activeforeground="#12121f",
                                 font=("Segoe UI", 10, "bold"), relief="flat", padx=16, pady=6,
                                 cursor="hand2", command=self._do_run)
        self.btn_run.pack(side="left")

        self.btn_cancel = tk.Button(b_top, text="Закрыть", bg=C["panel2"], fg=C["text"],
                                   activebackground=C["panel"], activeforeground=C["text"],
                                   font=("Segoe UI", 9), relief="flat", padx=12, pady=6,
                                   cursor="hand2", command=self._on_close)
        self.btn_cancel.pack(side="left", padx=8)

        self.v_status = tk.StringVar(value="Готов к выбору")
        tk.Label(b_top, textvariable=self.v_status, bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 9)).pack(side="right", padx=10)

        # Прогресс-бар реального времени (v1.33)
        p_frame = tk.Frame(bottom, bg=C["panel"])
        p_frame.pack(fill="x", pady=(8, 0))

        self.progress = ttk.Progressbar(p_frame, orient="horizontal", mode="determinate")
        self.progress.pack(fill="x", expand=True)

        # Заполняем дерево из структуры
        self._populate_tree()

    def _mk_btn(self, parent, text, cmd, bg_col):
        return tk.Button(parent, text=text, command=cmd, bg=bg_col, fg=C["text"] if bg_col != C["green"] else "#12121f",
                         activebackground=C["accent"], activeforeground="#ffffff",
                         font=("Segoe UI", 8, "bold"), relief="flat", padx=8, pady=3, cursor="hand2")

    def _on_toggle_skip_docx(self):
        if self.v_skip_docx.get():
            self.e_docx.config(state="disabled")
        else:
            self.e_docx.config(state="normal")

    def _browse_dir(self):
        d = filedialog.askdirectory(parent=self, title="Выберите папку для сохранения",
                                    initialdir=self.v_out_dir.get())
        if d:
            self.v_out_dir.set(d)

    def _populate_tree(self):
        self.tree.delete(*self.tree.get_children())
        self._checks.clear()
        self._ocr_checks.clear()
        self._nmap.clear()
        self._thread_map.clear()

        def add_node(node: Node, parent_iid="", depth=0):
            icon = ICONS[min(depth, len(ICONS) - 1)]
            thr_count = len(node.threads or [])
            iid = self.tree.insert(
                parent_iid, "end",
                text=f"{icon}  {node.title}",
                values=("☐", "☐", str(thr_count) if thr_count else ""),
                open=(depth < 2)
            )
            self._checks[iid] = tk.BooleanVar(value=False)
            self._ocr_checks[iid] = tk.BooleanVar(value=False)
            self._nmap[iid] = node

            # Вставляем темы этого узла
            for idx, t in enumerate(node.threads or []):
                t_iid = f"SEL_THR::{iid}::{idx}"
                t_title = t.get("title", "").strip() or "(без названия)"
                sticky = "📌 " if t.get("sticky") else ""
                self.tree.insert(
                    iid, "end", iid=t_iid,
                    text=f"📄  {sticky}{t_title}",
                    values=("☐", "☐", ""),
                    open=False
                )
                self._checks[t_iid] = tk.BooleanVar(value=False)
                self._ocr_checks[t_iid] = tk.BooleanVar(value=False)
                self._thread_map[t_iid] = (t, node)

            for child in (node.children or []):
                add_node(child, iid, depth + 1)

        for root_node in (self.app.nodes or []):
            add_node(root_node, "", 0)

        self._update_counter()

    def _on_tree_click(self, event):
        col = self.tree.identify_column(event.x)
        iid = self.tree.identify_row(event.y)
        if not iid:
            return

        if col == "#1":  # Столбец [Выбор]
            var = self._checks.get(iid)
            if var is not None:
                new_val = not var.get()
                self._set_check_recursive(iid, new_val)
                # v1.45: OCR включён по умолчанию — вместе с выбором темы.
                # Иначе картинки/сканы остаются плейсхолдерами ocr_pending
                # (именно так вышло с темой «Постановления ФРБ»).
                self._set_ocr_recursive(iid, new_val)
                self._update_counter()

        elif col == "#2":  # Столбец [OCR]
            var = self._ocr_checks.get(iid)
            if var is not None:
                new_val = not var.get()
                self._set_ocr_recursive(iid, new_val)
                self._update_counter()

    def _set_check_recursive(self, iid, val: bool):
        var = self._checks.get(iid)
        if var is not None:
            var.set(val)
            vals = list(self.tree.item(iid, "values"))
            vals[0] = "✅" if val else "☐"
            self.tree.item(iid, values=vals)

        for child in self.tree.get_children(iid):
            self._set_check_recursive(child, val)

    def _set_ocr_recursive(self, iid, val: bool):
        var = self._ocr_checks.get(iid)
        if var is not None:
            var.set(val)
            vals = list(self.tree.item(iid, "values"))
            vals[1] = "🖼" if val else "☐"
            self.tree.item(iid, values=vals)

        for child in self.tree.get_children(iid):
            self._set_ocr_recursive(child, val)

    def _select_all_check(self):
        for iid in self.tree.get_children(""):
            self._set_check_recursive(iid, True)
        self._update_counter()

    def _unselect_all_check(self):
        for iid in self.tree.get_children(""):
            self._set_check_recursive(iid, False)
        self._update_counter()

    def _select_all_ocr(self):
        for iid in self.tree.get_children(""):
            self._set_ocr_recursive(iid, True)
        self._update_counter()

    def _unselect_all_ocr(self):
        for iid in self.tree.get_children(""):
            self._set_ocr_recursive(iid, False)
        self._update_counter()

    def _update_counter(self):
        sel_thr = 0
        ocr_thr = 0
        for iid, (t, _) in self._thread_map.items():
            if self._checks.get(iid) and self._checks[iid].get():
                sel_thr += 1
                if self._ocr_checks.get(iid) and self._ocr_checks[iid].get():
                    ocr_thr += 1
        self.v_counter.set(f"Выбрано тем: {sel_thr} | OCR: {ocr_thr}")

    def _collect_selected_threads(self):
        """Возвращает список кортежей (thread_dict, ocr_enabled: bool)."""
        seen_urls = set()
        chosen = []
        for iid, (t, _) in self._thread_map.items():
            if self._checks.get(iid) and self._checks[iid].get():
                url = t.get("url", "")
                norm = norm_thread_url(url)
                if norm and norm not in seen_urls:
                    seen_urls.add(norm)
                    ocr_on = bool(self._ocr_checks.get(iid) and self._ocr_checks[iid].get())
                    chosen.append((t, ocr_on))
        return chosen

    def _do_run(self):
        if self._running:
            return

        out_path = Path(self.v_out_dir.get().strip())
        if not out_path:
            messagebox.showwarning("Папка", "Укажите папку для сохранения.")
            return

        docx_fname = self.v_docx_name.get().strip()
        if not docx_fname:
            docx_fname = "Выборочный результат.docx"
        if not docx_fname.lower().endswith(".docx"):
            docx_fname += ".docx"

        # v1.46.1/v1.47: темп запросов к форуму (общая настройка Этапов 2/3 и парсера)
        _dmin, _dmax = self.app._apply_delay_settings(save=True, log=False)
        self.app._log(f"⏱ Темп: пауза перед запросом к форуму {_dmin:g}–{_dmax:g} с "
                      f"(быстрый путь {self.app.http.fast_delay_min:g}–{self.app.http.fast_delay_max:g} с)", "info")

        skip_docx = bool(self.v_skip_docx.get())
        # v1.45: запоминаем режим страниц между запусками
        try:
            self.app.project.save_config({"selective_page_mode": self.v_page_mode.get()})
        except Exception:
            pass
        dfs_enabled = bool(self.v_dfs_enabled.get())
        docs_download_enabled = bool(self.v_docs_download.get()) if hasattr(self, "v_docs_download") else True
        try:
            dfs_max_depth = max(1, min(15, int(self.v_dfs_depth.get())))
        except Exception:
            dfs_max_depth = 3

        # v1.56: прямая ссылка (можно без галочек в дереве)
        direct_raw = (self.v_direct_url.get() if hasattr(self, "v_direct_url") else "").strip()
        direct_thr = None
        direct_end_page = None
        _pf, _pt = 1, 0
        if direct_raw:
            try:
                _pf = max(1, int(str(self.v_page_from.get()).strip() or 1))
            except Exception:
                _pf = 1
            try:
                _pt = max(0, int(str(self.v_page_to.get()).strip() or 0))
            except Exception:
                _pt = 0
            if _pt and _pt < _pf:
                messagebox.showwarning("Страницы", "Конечная страница меньше начальной.")
                return
            direct_thr = direct_thread_from_url(direct_raw, _pf)
            if not direct_thr:
                messagebox.showwarning(
                    "Ссылка",
                    "Нужна ссылка на тему форума:\n"
                    "https://forum.majestic-rp.ru/threads/имя.12345/\n"
                    "(можно с /page-3 или /post-123)")
                return
            direct_end_page = _pt or None

        selected = self._collect_selected_threads()
        if direct_thr is not None:
            selected = [(dict(direct_thr), True)] + list(selected)
            _rng = f"стр. {_pf}" + (f"–{_pt}" if _pt else " до конца")
            self.app._log(f"🔗 Прямая ссылка: {direct_thr['url']} ({_rng})", "info")
        if not selected:
            messagebox.showinfo(
                "Нет выбранных тем",
                "Отметьте галочками [Выбор] хотя бы одну тему или раздел с темами,\n"
                "либо укажите прямую ссылку на тему."
            )
            return

        # Диапазон страниц действует только на тему из прямой ссылки.
        direct_end_by_norm = {}
        if direct_thr is not None and direct_end_page:
            direct_end_by_norm[norm_thread_url(direct_thr["url"])] = direct_end_page

        # v1.35: Проверяем транспорт (быстрый путь/браузер) точно так же, как на Этапе 3
        self.app.http.fast_enabled = self.app.v_fast.get() if hasattr(self.app, "v_fast") else True
        if not (self.app.http.fast_enabled and self.app.http.get_cookies()) and not self.app._ensure_fetch_browser():
            messagebox.showerror(
                "Нет транспорта",
                "Нет cookies для быстрого пути и браузер недоступен.\n"
                "Сначала нажмите «🔑 Войти»."
            )
            return

        self._running = True
        self._abort.clear()
        self.btn_run.config(state="disabled")
        self.btn_cancel.config(text="Прервать")
        self.progress["value"] = 0
        self.progress["maximum"] = len(selected)
        self.v_status.set(f"Подготовка к парсингу {len(selected)} тем...")

        def _is_forum_chain_url(raw_url: str) -> bool:
            """
            v1.39: Проверяет, является ли ссылка темой или постом на форуме для DFS обхода:
            - /threads/...
            - /posts/<id>/
            """
            if not raw_url:
                return False
            u = raw_url.strip()
            if u.startswith("/"):
                u = urljoin(FORUM_BASE_URL, u)
            elif not u.startswith(("http://", "https://")):
                u = "https://" + u
            try:
                parsed = urlparse(u)
            except Exception:
                return False
            if parsed.netloc and FORUM_HOST not in parsed.netloc.lower():
                return False
            path = parsed.path.lower()
            if "/threads/" in path:
                bad_suffixes = ("/post-thread", "/create-thread", "/watch", "/unread", "/latest", "/mark-read")
                for bs in bad_suffixes:
                    if path.rstrip("/").endswith(bs):
                        return False
                return True
            m_post = re.search(r"/posts/(\d+)/?", path)
            if m_post:
                bad_suffixes = ("/bookmark", "/react", "/edit", "/delete", "/report", "/history")
                for bs in bad_suffixes:
                    if path.rstrip("/").endswith(bs):
                        return False
                return True
            return False

        def _extract_all_links_from_data(t_data: dict) -> tuple[list[str], list[tuple[str, str]]]:
            """
            v1.39: Извлекает из структуры темы:
            1) forum_links: ссылки на темы и посты для DFS цепочки (/threads/, /posts/<id>)
            2) doc_links: кортежи (url, anchor_text) для скачивания документов
            """
            forum_links = []
            doc_links = []
            if not t_data or not isinstance(t_data.get("posts"), list):
                return forum_links, doc_links

            def _check_and_add_forum(raw_u: str):
                if not raw_u:
                    return
                u_str = raw_u.strip()
                if u_str.startswith("/"):
                    u_str = urljoin(FORUM_BASE_URL, u_str)
                if _is_forum_chain_url(u_str):
                    forum_links.append(u_str)

            def _check_and_add_doc(raw_u: str, anchor: str = ""):
                if not raw_u:
                    return
                u_str = raw_u.strip()
                dl_url, _ = get_doc_download_info(u_str, anchor)
                if dl_url:
                    doc_links.append((u_str, anchor))

            def _walk_blocks(blocks_list):
                if not isinstance(blocks_list, list):
                    return
                for b in blocks_list:
                    if not isinstance(b, dict):
                        continue
                    # 1. Прямой атрибут link_url / links (вшитая гиперссылка в блоке)
                    all_links = []
                    if b.get("link_url"):
                        all_links.append((b.get("link_url"), b.get("link_text") or ""))
                    if isinstance(b.get("links"), list):
                        for lk in b.get("links"):
                            if lk:
                                all_links.append((lk, ""))

                    for lu, lt in all_links:
                        lu = _clean_extracted_url(lu)
                        if lu:
                            _check_and_add_forum(lu)
                            _check_and_add_doc(lu, lt)

                    # 2. Текст блока: ищем анкор (URL), [сноска: URL], а также открытые http(s)://
                    txt = (b.get("text") or "").strip()
                    if txt:
                        # Извлекаем ссылки из формата: анкор (URL)
                        parens_links = re.finditer(r"([^\(\n]+?)\s*\((https?://[^\s\(\)]+)\)", txt)
                        for pl in parens_links:
                            p_anchor = pl.group(1).strip()
                            p_url = _clean_extracted_url(pl.group(2).strip())
                            _check_and_add_forum(p_url)
                            _check_and_add_doc(p_url, p_anchor)

                        # Извлекаем ссылки из формата сносок: текст [сноска: URL] (для обратной совместимости)
                        footnotes = re.finditer(r"([^\[\]\n]+?)\s*\[сноска:\s*([^\]\s]+)\]", txt)
                        for fn in footnotes:
                            f_anchor = fn.group(1).strip()
                            f_url = _clean_extracted_url(fn.group(2).strip())
                            _check_and_add_forum(f_url)
                            _check_and_add_doc(f_url, f_anchor)

                        bare_fns = re.findall(r"\[сноска:\s*([^\]\s]+)\]", txt)
                        for bf in bare_fns:
                            bf = _clean_extracted_url(bf)
                            _check_and_add_forum(bf)
                            _check_and_add_doc(bf, "")

                        # Извлекаем открытые http/https ссылки
                        urls = re.findall(r'https?://[^\s<>"\'\(\)\[\]]+', txt)
                        for u in urls:
                            cleaned_u = _clean_extracted_url(u)
                            _check_and_add_forum(cleaned_u)
                            _check_and_add_doc(cleaned_u, "")

                        # Относительные ссылки /threads/... или /posts/... в тексте
                        rel_urls = re.findall(r'(?:^|[\s"\'\(])(/(?:threads|posts)/[^\s<>"\'\(\)\[\]]+)', txt)
                        for ru in rel_urls:
                            _check_and_add_forum(_clean_extracted_url(ru))

                    # 3. Рекурсивный обход вложенных блоков (спойлеры, цитаты, контейнеры)
                    if isinstance(b.get("blocks"), list):
                        _walk_blocks(b.get("blocks"))

            for p in t_data.get("posts", []):
                if not isinstance(p, dict):
                    continue
                _walk_blocks(p.get("blocks", []))
                for tl in p.get("thread_links", []):
                    _check_and_add_forum(tl)
                    _check_and_add_doc(tl, "")

            # Дедупликация forum_links
            seen_u = set()
            res_forum = []
            for u in forum_links:
                norm_u = norm_thread_url(u)
                if norm_u not in seen_u:
                    seen_u.add(norm_u)
                    res_forum.append(u)

            # Дедупликация doc_links
            seen_docs = set()
            res_docs = []
            for du, da in doc_links:
                if du not in seen_docs:
                    seen_docs.add(du)
                    res_docs.append((du, da))

            return res_forum, res_docs

        def worker():
            t0 = time.monotonic()
            topics_dir = out_path / TOPICS_SUBDIR
            topics_dir.mkdir(parents=True, exist_ok=True)

            cached_data = {}
            ordered_threads_to_docx = []
            fpo = self.app.v_fpo.get()

            done_count = [0]
            total_counter = [len(selected)]
            done_lock = threading.Lock()
            data_lock = threading.Lock()
            visited_urls = set()

            prompt_text = self.app._load_prompt_text()
            cfg = self.app.project.load_config() if hasattr(self.app, "project") else {}
            topic_filters = cfg.get("topic_filters", getattr(self.app, "_topic_filters", []))
            abbreviations = cfg.get("abbreviations", getattr(self.app, "_abbreviations", {}))
            telegraph = cfg.get("telegraph_replacements", getattr(self.app, "_telegraph", {}))
            ocr_min_global = int(cfg.get("ocr_min_chars", 0))

            # v1.40: Потоковые очереди для параллельного OCR и загрузки документов
            ocr_queue = queue.Queue()
            doc_queue = queue.Queue()
            # v1.46: конвейер из трёх стадий — страницы → скачивание → OCR.
            # Раньше картинки ставились в очередь только после разбора ВСЕЙ темы.
            img_download_queue = queue.Queue()
            queued_img_keys = set()
            queued_img_lock = threading.Lock()
            queued_doc_urls = set()
            queued_doc_lock = threading.Lock()
            # v1.46: статистика конвейера (видна в итоговом логе)
            pipe_stats = {"img_queued": 0, "img_downloaded": 0, "ocr_done": 0, "docs_queued": 0}
            stats_lock = threading.Lock()

            def bump_stat(key: str, inc: int = 1):
                with stats_lock:
                    pipe_stats[key] = pipe_stats.get(key, 0) + inc
            active_tasks = [0]
            tasks_lock = threading.Lock()

            # Сессионный кэш дедупликации изображений и документов
            session_ocr_cache = {}    # url_or_hash -> list_of_ocr_blocks
            session_ocr_lock = threading.Lock()
            session_doc_cache = {}    # doc_url -> downloaded_file_path
            session_doc_lock = threading.Lock()

            # Файловые блокировки тем для безопасной дозаписи из фоновых потоков
            topic_file_locks = {}
            topic_locks_mutex = threading.Lock()

            def get_topic_lock(json_path: Path):
                with topic_locks_mutex:
                    k = os.path.normcase(os.path.abspath(str(json_path)))
                    if k not in topic_file_locks:
                        # v1.46: RLock — блокировка берётся и вокруг read-modify-write
                        topic_file_locks[k] = threading.RLock()
                    return topic_file_locks[k]

            def atomic_save_topic_json(json_path: Path, payload: dict):
                lock = get_topic_lock(json_path)
                with lock:
                    import uuid
                    json_path.parent.mkdir(parents=True, exist_ok=True)
                    tmp_name = f"{json_path.stem}_{uuid.uuid4().hex[:8]}.tmp"
                    tmp = json_path.with_name(tmp_name)
                    tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
                    for attempt in range(8):
                        try:
                            tmp.replace(json_path)
                            break
                        except (PermissionError, OSError) as pe:
                            if attempt == 7:
                                # Последняя попытка через прямое копирование/запись
                                try:
                                    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
                                    if tmp.exists():
                                        tmp.unlink()
                                except Exception:
                                    raise pe
                            time.sleep(0.05 * (attempt + 1))

            def atomic_read_topic_json(json_path: Path) -> dict:
                lock = get_topic_lock(json_path)
                with lock:
                    if not json_path.exists():
                        return {}
                    for attempt in range(5):
                        try:
                            return json.loads(json_path.read_text(encoding="utf-8"))
                        except Exception:
                            if attempt == 4:
                                return {}
                            time.sleep(0.05 * (attempt + 1))
                    return {}

            # v1.46: Стадия DOWNLOAD — параллельное скачивание картинок.
            # Как только файл на диске, задача сразу уходит в OCR-очередь,
            # не дожидаясь остальных страниц/тем.
            def img_download_worker():
                while True:
                    task = img_download_queue.get()
                    if task is None:
                        img_download_queue.task_done()
                        break
                    json_path0, norm0, thr0, post_idx0, block_path0, img_info = task
                    forwarded = False
                    try:
                        if not self._abort.is_set():
                            ctx = {
                                "images_dir": Path(self.app.project.dir) / IMAGES_SUBDIR,
                                "fetcher": self.app._fetch_image_bytes,
                                "cookies": self.app.http.get_cookies(),
                                "referer": FORUM_BASE_URL,
                            }
                            st = prefetch_image_file(img_info, ctx)
                            if st.get("status") == "ready":
                                bump_stat("img_downloaded")
                                with tasks_lock:
                                    active_tasks[0] += 1  # задача перешла в OCR
                                ocr_queue.put((json_path0, norm0, thr0, post_idx0,
                                               block_path0, img_info))
                                forwarded = True
                    except Exception as e:
                        get_logger().warning(f"img_download_worker task error: {e}")
                    finally:
                        if not forwarded:
                            with tasks_lock:
                                active_tasks[0] = max(0, active_tasks[0] - 1)
                        img_download_queue.task_done()

            def merge_ocr_from_disk(json_path0: Path, posts: list) -> dict:
                """v1.46: подтягивает уже распознанный OCR и downloaded_docs из файла.

                Нужно, потому что каркас JSON пересохраняется после каждой
                страницы, пока OCR-потоки дописывают результаты в тот же файл.
                """
                with get_topic_lock(json_path0):
                    cur = atomic_read_topic_json(json_path0) or {}
                merge_ocr_into_posts(posts, cur)
                return cur

            def append_doc_entry(json_path0: Path, doc_entry: dict):
                """v1.46: добавление документа в JSON под блокировкой темы."""
                with get_topic_lock(json_path0):
                    cur_p = atomic_read_topic_json(json_path0)
                    if not cur_p:
                        return False
                    cur_p.setdefault("downloaded_docs", [])
                    if any(d.get("original_url") == doc_entry.get("original_url")
                           for d in cur_p["downloaded_docs"]):
                        return False
                    cur_p["downloaded_docs"].append(doc_entry)
                    atomic_save_topic_json(json_path0, cur_p)
                return True

            def apply_ocr_result(json_path0: Path, post_idx: int, block_path: list,
                                 recognized_blocks: list):
                """v1.46: read-modify-write под одной блокировкой темы.

                Иначе конвейер (каркас JSON) и OCR-поток могли перезаписать
                друг друга: терялись либо посты новых страниц, либо OCR-текст.
                """
                with get_topic_lock(json_path0):
                    payload = atomic_read_topic_json(json_path0)
                    if not payload or "posts" not in payload:
                        return
                    p_list = payload.get("posts", [])
                    if not (0 <= post_idx < len(p_list)):
                        return
                    b_list = get_block_by_path(p_list[post_idx].get("blocks", []), block_path)
                    if b_list is None or not block_path:
                        return
                    _bi = block_path[-1]
                    if not (0 <= _bi < len(b_list)):
                        return
                    b_list[_bi:_bi+1] = recognized_blocks
                    payload["content_checksum"] = compute_content_checksum(payload)
                    atomic_save_topic_json(json_path0, payload)

            # Фоновый рабочий поток OCR: извлекает картинки, распознает и дописывает в JSON
            def ocr_worker():
                while True:
                    task = ocr_queue.get()
                    if task is None:
                        ocr_queue.task_done()
                        break
                    json_path, norm_u, thr_ref, post_idx, block_path, img_info = task
                    # v1.45: block_path — путь индексов (картинка может быть в спойлере)
                    if isinstance(block_path, int):
                        block_path = [block_path]
                    try:
                        if not self._abort.is_set():
                            img_url = img_info.get("src", "")
                            norm_img = img_url.split("#")[0] if img_url else ""

                            # Проверка сессионного кэша OCR
                            cached_ocr_blocks = None
                            with session_ocr_lock:
                                if norm_img in session_ocr_cache:
                                    cached_ocr_blocks = session_ocr_cache[norm_img]

                            if cached_ocr_blocks is not None:
                                recognized_blocks = [dict(b) for b in cached_ocr_blocks]
                            else:
                                dummy_data = {"posts": [{"blocks": [img_info]}]}
                                enriched = enrich_thread_data_with_images(
                                    dummy_data,
                                    project_dir=self.app.project.dir,
                                    cookies=self.app.http.get_cookies(),
                                    base_url=img_url or FORUM_BASE_URL,
                                    fetcher=self.app._fetch_image_bytes,
                                )
                                recognized_blocks = enriched["posts"][0]["blocks"]
                                with session_ocr_lock:
                                    session_ocr_cache[norm_img] = [dict(b) for b in recognized_blocks]

                            # Атомарное обновление JSON файла темы
                            apply_ocr_result(json_path, post_idx, block_path, recognized_blocks)

                            bump_stat("ocr_done")
                            # Обновляем память темы для итогового DOCX
                            with data_lock:
                                if norm_u in cached_data and cached_data[norm_u]:
                                    t_data = cached_data[norm_u]
                                    if "posts" in t_data and 0 <= post_idx < len(t_data["posts"]):
                                        b_list = get_block_by_path(t_data["posts"][post_idx].get("blocks", []), block_path)
                                        if b_list is not None and block_path and 0 <= block_path[-1] < len(b_list):
                                            _bi = block_path[-1]
                                            b_list[_bi:_bi+1] = recognized_blocks
                    except Exception as e:
                        get_logger().warning(f"ocr_worker task error: {e}")
                    finally:
                        with tasks_lock:
                            active_tasks[0] = max(0, active_tasks[0] - 1)
                        ocr_queue.task_done()

            # Фоновый рабочий поток загрузки документов
            def doc_worker():
                while True:
                    task = doc_queue.get()
                    if task is None:
                        doc_queue.task_done()
                        break
                    json_path, norm_u, docs_save_dir, doc_orig_url, doc_anchor = task
                    try:
                        if not self._abort.is_set():
                            cached_file = None
                            with session_doc_lock:
                                if doc_orig_url in session_doc_cache:
                                    cached_file = session_doc_cache[doc_orig_url]

                            dl_url, suggested_fname = get_doc_download_info(doc_orig_url, doc_anchor)
                            if dl_url:
                                clean_fname = safe_name(Path(suggested_fname).stem) + Path(suggested_fname).suffix
                                doc_file_path = docs_save_dir / clean_fname

                                if cached_file and Path(cached_file).exists() and Path(cached_file) != doc_file_path:
                                    # Мгновенно копируем из кэша без повторного сетевого скачивания
                                    docs_save_dir.mkdir(parents=True, exist_ok=True)
                                    shutil.copy2(cached_file, doc_file_path)
                                    self.app._log(f"    ⚡ [Документ] Скопировано из кэша сессии: {clean_fname}", "debug")
                                    dl_success = True
                                elif doc_file_path.exists() and doc_file_path.stat().st_size > 0:
                                    dl_success = True
                                else:
                                    self.app._log(f"    📥 [Документ] Скачивание «{clean_fname}»...", "info")
                                    dl_success = download_document_file(dl_url, doc_file_path)
                                    if dl_success:
                                        self.app._log(f"    ✅ [Документ] Успешно скачан: {clean_fname}", "ok")
                                        with session_doc_lock:
                                            session_doc_cache[doc_orig_url] = doc_file_path
                                    else:
                                        self.app._log(f"    ⚠ [Документ] Ошибка загрузки: {clean_fname}", "warn")

                                # Дописываем скачанный документ в JSON темы
                                if dl_success and doc_file_path.exists():
                                    doc_text = extract_text_from_any_doc(doc_file_path)
                                    doc_entry = {
                                        "name": clean_fname,
                                        "original_url": doc_orig_url,
                                        "file_path": str(doc_file_path.relative_to(out_path)),
                                        "downloaded": True,
                                        "extracted_text": doc_text if doc_text else "",
                                    }
                                    append_doc_entry(json_path, doc_entry)

                                    with data_lock:
                                        if norm_u in cached_data and cached_data[norm_u]:
                                            t_d = cached_data[norm_u]
                                            if "downloaded_docs" not in t_d:
                                                t_d["downloaded_docs"] = []
                                            if not any(d.get("original_url") == doc_orig_url for d in t_d["downloaded_docs"]):
                                                t_d["downloaded_docs"].append(doc_entry)
                    except Exception as e:
                        get_logger().warning(f"doc_worker task error: {e}")
                    finally:
                        with tasks_lock:
                            active_tasks[0] = max(0, active_tasks[0] - 1)
                        doc_queue.task_done()

            # Запуск пулов фоновых рабочих потоков
            # v1.46: 3 потока скачивания — сеть не простаивает, пока идёт OCR
            img_pool_threads = [threading.Thread(target=img_download_worker, daemon=True) for _ in range(3)]
            for th in img_pool_threads:
                th.start()

            ocr_pool_threads = [threading.Thread(target=ocr_worker, daemon=True) for _ in range(2)]
            for th in ocr_pool_threads:
                th.start()

            doc_pool_threads = [threading.Thread(target=doc_worker, daemon=True) for _ in range(3)]
            for th in doc_pool_threads:
                th.start()

            # v1.41: Очередь для последовательного скачивания тем с форума (как в Этапе 3)
            # Защита от бана: темы запрашиваются строго последовательно с паузой между запросами
            # Все новые найденные ссылки ставятся в очередь без повторов
            # Если тема уже встречалась/существует — копируем готовый JSON без обращения к сайту
            import collections
            thread_queue = collections.deque()
            saved_topics_by_url = {}
            # v1.44: Отображение /posts/<id> -> нормализованный URL темы.
            # Позволяет не парсить одну тему повторно, если на неё ссылаются
            # несколько разных постов (например, иск №105 ссылается на
            # /posts/11830060/ — это пост темы «Решение ВС», а не отдельная тема).
            post_to_thread_norm = {}

            for thr, ocr_en in selected:
                thread_queue.append((thr, ocr_en, False, 0, None))

            def _find_existing_topic_file_and_data(norm_u: str):
                # 1. Проверяем в текущем сеансе
                if norm_u in saved_topics_by_url:
                    p = saved_topics_by_url[norm_u]
                    if p and p.is_file():
                        d = load_topic_json_data(p)
                        if d:
                            return p, d

                # 2. Ищем в целевой папке topics_dir (включая поддиректории DFS)
                if topics_dir.is_dir():
                    for fp in topics_dir.rglob("*.json"):
                        d = load_topic_json_data(fp)
                        if d and norm_thread_url(d.get("url", "")) == norm_u:
                            saved_topics_by_url[norm_u] = fp
                            return fp, d

                # 3. Ищем в кэше проекта / основных папках тем проекта
                try:
                    all_subdirs = [topics_dir, self.app.project.out / TOPICS_SUBDIR]
                    for sd in self.app.project.out.glob("**/Темы"):
                        if sd not in all_subdirs:
                            all_subdirs.append(sd)
                    found_p, found_d = find_topic_json_for_thread(all_subdirs, {"url": norm_u})
                    if found_p and found_d:
                        saved_topics_by_url[norm_u] = found_p
                        return found_p, found_d
                except Exception:
                    pass

                return None, None

            # Последовательная обработка тем из очереди
            is_first_thread = True
            page_mode = getattr(self, "v_page_mode", None)
            page_mode_val = page_mode.get() if page_mode else SEL_DEFAULT_PAGE_MODE

            # ── v1.46: стадии конвейера ────────────────────────────────────
            def enqueue_images_for_post(post: dict, post_index: int, json_path0: Path,
                                        norm0: str, thr0: dict, ocr_on: bool) -> int:
                """Ставит картинки ОДНОГО поста в очередь скачивания."""
                if not ocr_on or post_index is None:
                    return 0
                added = 0
                pid = post.get("post_id") or f"{post.get('author','')}_{post.get('date','')}"
                for b_path, b in iter_image_blocks(post.get("blocks", [])):
                    if b.get("ocr_text"):
                        continue
                    b["ocr_text"] = None
                    b["ocr_pending"] = True
                    key = (norm0, pid, tuple(b_path), (b.get("src") or ""))
                    with queued_img_lock:
                        if key in queued_img_keys:
                            continue
                        queued_img_keys.add(key)
                    with tasks_lock:
                        active_tasks[0] += 1
                    img_download_queue.put((json_path0, norm0, thr0, post_index,
                                            list(b_path), dict(b)))
                    bump_stat("img_queued")
                    added += 1
                return added

            def enqueue_docs_now(doc_links, json_path0: Path, norm0: str, save_dir: Path):
                """Ставит найденные документы в очередь загрузки сразу."""
                if not docs_download_enabled or not doc_links or self._abort.is_set():
                    return 0
                added = 0
                for doc_orig_url, doc_anchor in doc_links:
                    with queued_doc_lock:
                        if doc_orig_url in queued_doc_urls:
                            continue
                        queued_doc_urls.add(doc_orig_url)
                    with tasks_lock:
                        active_tasks[0] += 1
                    doc_queue.put((json_path0, norm0, save_dir, doc_orig_url, doc_anchor))
                    bump_stat("docs_queued")
                    added += 1
                return added

            def enqueue_children_now(links, depth0: int, ocr_on: bool, title0: str,
                                     target_dir: Path):
                """Ставит найденные форумные ссылки в DFS-очередь сразу."""
                if not (dfs_enabled and depth0 < dfs_max_depth) or self._abort.is_set():
                    return 0
                next_dir = target_dir
                if depth0 == 0 and dfs_enabled:
                    next_dir = topics_dir / safe_name(title0)
                added = 0
                for cl_url in links or []:
                    if self._abort.is_set():
                        break
                    cl_norm = norm_thread_url(cl_url)
                    has_page_cl = bool(re.search(r'/page-\d+', cl_url.split('?')[0].split('#')[0]))
                    cl_visit_key = cl_url if (has_page_cl and page_mode_val == "single") else cl_norm
                    if cl_visit_key in visited_urls:
                        continue
                    if any((item[0].get("url", "") == cl_url if (has_page_cl and page_mode_val == "single")
                            else norm_thread_url(item[0].get("url", "")) == cl_norm)
                           for item in thread_queue):
                        continue
                    with done_lock:
                        total_counter[0] += 1
                        new_tot = total_counter[0]
                    self.after(0, lambda tot=new_tot: self.progress.configure(maximum=tot))
                    child_thr = {
                        "title": f"Связанная тема: {cl_url.rstrip('/').split('/')[-1]}",
                        "url": cl_url,
                        "sticky": False,
                    }
                    self.app._log(f"    🔗 [DFS/{depth0+1}] Найдена ссылка на связанную тему (в очередь): {cl_url}", "info")
                    # v1.46: сразу следующей темой (DFS), не ждём остальные темы
                    thread_queue.appendleft((child_thr, ocr_on, True, depth0 + 1, next_dir))
                    added += 1
                return added

            while thread_queue and not self._abort.is_set():
                thr, ocr_enabled, is_child, depth, target_save_dir = thread_queue.popleft()
                if self._abort.is_set():
                    break

                raw_u = thr.get("url", "")
                norm_u = norm_thread_url(raw_u)
                title = thr.get("title", "").strip() or "(без названия)"

                # v1.45.1: /unread и /latest — не отдельные страницы, а редиректы
                # на первую непрочитанную. Раньше из-за них делался лишний запрос.
                if re.search(r'/(unread|latest)/?$', raw_u.split('?')[0].split('#')[0]):
                    raw_u = norm_u

                # v1.44: Если это ссылка на пост (/posts/<id>/), а тема этого
                # поста уже была спарсена ранее в этом сеансе — не парсим
                # повторно, а используем готовый JSON темы.
                if re.search(r'/posts/\d+/?$', raw_u.split('?')[0].split('#')[0]):
                    known_thread_norm = post_to_thread_norm.get(norm_u)
                    if known_thread_norm:
                        if known_thread_norm in visited_urls:
                            self.app._log(f"    ⏭ [DFS] Пост уже относится к спарсенной теме, пропускаю: {raw_u}", "debug")
                            continue
                        norm_u = known_thread_norm
                        raw_u = known_thread_norm

                # Определение режима работы со страницами темы
                has_page_suffix = bool(re.search(r'/page-\d+', raw_u.split('?')[0].split('#')[0]))
                effective_url = raw_u
                is_single_page = False

                # v1.45: связанные темы DFS (Иск №97, Решение ВС и т.п.) всегда
                # парсим целиком — требование «каждый привязанный топик полностью».
                _pm = "full" if is_child else page_mode_val
                # v1.56: тема из прямой ссылки — сохраняем /page-N в URL,
                # иначе стартовая страница потеряется (parse_thread_content
                # пойдёт с первой). Конец диапазона — end_page.
                if thr.get("direct") and not is_child:
                    _pm = "from_page"

                if has_page_suffix:
                    if _pm == "full":
                        effective_url = norm_u
                        is_single_page = False
                    elif _pm == "from_page":
                        effective_url = raw_u
                        is_single_page = False
                    else:  # "single"
                        effective_url = raw_u
                        is_single_page = True

                visit_key = raw_u if (has_page_suffix and _pm == "single") else norm_u
                if visit_key in visited_urls:
                    continue
                visited_urls.add(visit_key)

                current_save_dir = target_save_dir if target_save_dir is not None else topics_dir
                current_save_dir.mkdir(parents=True, exist_ok=True)
                fname = safe_name(title) + ".json"
                json_path = current_save_dir / fname

                data = None
                existing_fp, existing_data = _find_existing_topic_file_and_data(norm_u)

                # Если есть готовый файл и мы НЕ запрашиваем отдельную страницу — используем готовый
                if existing_fp and existing_data and not (has_page_suffix and _pm in ("single", "from_page")):
                    data = existing_data
                    if data.get("title"):
                        title = data["title"]
                        thr["title"] = title
                        fname = safe_name(title) + ".json"
                        json_path = current_save_dir / fname

                    if existing_fp.resolve() != json_path.resolve():
                        try:
                            shutil.copy2(existing_fp, json_path)
                            self.app._log(f"    ⚡ [Выборочный] Скопировано из уже сохранённых тем: «{title}» ({existing_fp.name})", "ok")
                        except Exception as e:
                            get_logger().warning(f"copy existing topic {existing_fp} -> {json_path}: {e}")
                    else:
                        self.app._log(f"    ⚡ [Выборочный] Использован готовый файл: «{title}»", "ok")
                else:
                    # Новая тема или дозагрузка конкретной страницы — скачиваем с форума последовательно с паузой
                    if not is_first_thread:
                        delay = random.uniform(
                            getattr(self.app.http, "page_delay_min", PAGE_DELAY_MIN),
                            getattr(self.app.http, "page_delay_max", PAGE_DELAY_MAX),
                        )
                        self.app._log(f"    ⏳ [Темп] Пауза {delay:.1f}с перед запросом следующей темы с форума...", "debug")
                        t_sleep_start = time.monotonic()
                        while time.monotonic() - t_sleep_start < delay:
                            if self._abort.is_set():
                                break
                            time.sleep(0.1)

                    if self._abort.is_set():
                        break

                    is_first_thread = False
                    prefix = f"    📄 [Выборочный/DFS-{depth}]" if is_child else "    📄 [Выборочный]"
                    mode_info = " [только указанная страница]" if is_single_page else (" [все страницы]" if _pm == "full" else "")
                    self.app._log(f"{prefix} Загрузка темы с форума: «{title}»{mode_info}...", "debug")

                    try:
                        raw_html = self.app.http.get(effective_url)
                        thr_for_parse = dict(thr)
                        thr_for_parse["url"] = effective_url

                        if raw_html:
                            canonical_match = re.search(r'<link[^>]+rel=["\']canonical["\'][^>]*href=["\']([^"\'\s>]+)["\']', raw_html, re.IGNORECASE)
                            if not canonical_match:
                                canonical_match = re.search(r'<meta[^>]+property=["\']og:url["\'][^>]*content=["\']([^"\'\s>]+)["\']', raw_html, re.IGNORECASE)
                            if canonical_match:
                                c_url = canonical_match.group(1).strip()
                                if "/threads/" in c_url.lower():
                                    norm_u = norm_thread_url(c_url)
                                    if not has_page_suffix or _pm == "full":
                                        thr_for_parse["url"] = c_url
                                    # v1.44: Ссылка была на пост (/posts/<id>/) —
                                    # запоминаем, к какой теме он относится, чтобы
                                    # другие посты той же темы не парсились повторно.
                                    # Также обновляем thr["url"], чтобы в JSON
                                    # сохранился URL темы, а не поста.
                                    if re.search(r'/posts/\d+/?$', effective_url.split('?')[0].split('#')[0]):
                                        post_norm = norm_thread_url(effective_url)
                                        post_to_thread_norm[post_norm] = norm_u
                                        visited_urls.add(norm_u)
                                        thr["url"] = c_url
                                        self.app._log(f"    🔗 [DFS] Пост {effective_url} → тема {c_url}", "debug")

                        # ── v1.46: постраничный конвейер ──────────────────
                        # Существующие посты темы + накопление новых по мере
                        # разбора страниц. Картинки/документы/ссылки уходят в
                        # фоновые пулы СРАЗУ после страницы, не после темы.
                        _pre_payload = atomic_read_topic_json(json_path) or existing_data or {}
                        pipe_posts = [dict(pp) for pp in (_pre_payload.get("posts") or [])]

                        def _save_skeleton():
                            # v1.46: весь цикл «прочитать OCR из файла → собрать
                            # каркас → записать» идёт под одной блокировкой темы,
                            # иначе OCR-поток может успеть между шагами.
                            try:
                                with get_topic_lock(json_path):
                                    _cur = merge_ocr_from_disk(json_path, pipe_posts)
                                    _layer = f"selective_dfs_depth_{depth}" if is_child else "selective"
                                    _pl = build_topic_json(
                                        thr,
                                        {"title": title, "url": thr.get("url") or effective_url,
                                         "posts": pipe_posts},
                                        is_new=False,
                                        checksum=compute_content_checksum({"posts": pipe_posts}),
                                        layer=_layer,
                                        parsed_at=time.strftime("%Y-%m-%d %H:%M:%S"),
                                    )
                                    if _cur.get("downloaded_docs") and not _pl.get("downloaded_docs"):
                                        _pl["downloaded_docs"] = _cur["downloaded_docs"]
                                    atomic_save_topic_json(json_path, _pl)
                            except Exception as _e:
                                get_logger().warning(f"pipeline skeleton save: {_e}")

                        def _on_page(info):
                            nonlocal json_path, title
                            page_posts = info.get("page_posts") or []
                            if not page_posts:
                                return self._abort.is_set()
                            t = (info.get("thread") or {}).get("title") or title
                            if t and t != title:
                                title = t
                                json_path = current_save_dir / (safe_name(t) + ".json")
                            merged = merge_thread_posts(pipe_posts, page_posts)
                            pipe_posts[:] = merged
                            idx_by_key = {}
                            for _i, _pp in enumerate(merged):
                                _k = _pp.get("post_id") or f"{_pp.get('author','')}_{_pp.get('date','')}"
                                idx_by_key.setdefault(_k, _i)
                            n_img = 0
                            for _pp in page_posts:
                                _k = _pp.get("post_id") or f"{_pp.get('author','')}_{_pp.get('date','')}"
                                n_img += enqueue_images_for_post(
                                    _pp, idx_by_key.get(_k), json_path, norm_u, thr, ocr_enabled)
                            try:
                                pg_forum, pg_docs = _extract_all_links_from_data({"posts": page_posts})
                            except Exception:
                                pg_forum, pg_docs = [], []
                            n_doc = enqueue_docs_now(pg_docs, json_path, norm_u, current_save_dir)
                            n_link = enqueue_children_now(pg_forum, depth, ocr_enabled,
                                                          title, target_save_dir)
                            _save_skeleton()
                            if n_img or n_doc or n_link:
                                self.app._log(
                                    f"    ⚙ [Конвейер] стр. {info.get('page_num')}"
                                    + (f"/{info.get('total_pages')}" if info.get("total_pages") else "")
                                    + f": в загрузку картинок {n_img}, документов {n_doc}, ссылок {n_link}",
                                    "debug")
                            return self._abort.is_set()

                        _end_page = None
                        if not is_child and direct_end_by_norm:
                            _end_page = direct_end_by_norm.get(
                                norm_thread_url(thr.get("url") or effective_url))
                        data = parse_thread_content(
                            self.app.http, thr_for_parse, fpo, initial_html=raw_html,
                            single_page_only=is_single_page, on_page=_on_page,
                            end_page=_end_page)
                        # Посты уже накоплены конвейером (с дедупликацией по post_id)
                        if data and pipe_posts:
                            data["posts"] = pipe_posts
                        # v1.45: явный отчёт о полноте прогона — видно, если пагинация оборвалась
                        if data:
                            _pp = int(data.get("pages_processed") or 0)
                            _tp = int(data.get("total_pages") or 0)
                            if _tp and _pp < _tp:
                                self.app._log(
                                    f"{prefix} ⚠️ Пагинация неполная: обработано {_pp} из {_tp} страниц "
                                    f"(«{title}»). Проверьте соединение/блокировку.", "warn")
                            else:
                                self.app._log(
                                    f"{prefix} ✅ Страниц обработано: {_pp}"
                                    + (f" из {_tp}" if _tp else "") + f", постов: {len(data.get('posts') or [])}", "ok")
                        if data and data.get("title"):
                            title = data["title"]
                            thr["title"] = title
                            fname = safe_name(title) + ".json"
                            json_path = current_save_dir / fname
                        elif data and not data.get("title"):
                            data["title"] = title
                    except Exception as e:
                        get_logger().warning(f"selective direct parse {effective_url}: {e}")
                        data = {"title": title, "url": effective_url, "posts": []}

                    # v1.42: Слияние (Merge) с существующим JSON темы, если в нём уже были посты
                    existing_payload = atomic_read_topic_json(json_path)
                    if not existing_payload and existing_data:
                        existing_payload = existing_data

                    if existing_payload and "posts" in existing_payload and data and "posts" in data:
                        merged_posts = merge_thread_posts(existing_payload.get("posts", []), data.get("posts", []))
                        data["posts"] = merged_posts
                        # Сохраняем также ранее скачанные документы, если они есть
                        if "downloaded_docs" in existing_payload:
                            if "downloaded_docs" not in data:
                                data["downloaded_docs"] = []
                            for d_doc in existing_payload["downloaded_docs"]:
                                if not any(x.get("original_url") == d_doc.get("original_url") for x in data["downloaded_docs"]):
                                    data["downloaded_docs"].append(d_doc)
                        self.app._log(f"    🔄 [Слияние] Объединено {len(merged_posts)} постов в общем JSON: «{title}»", "ok")

                    # Выделение плейсхолдеров картинок и отправка задач в очередь OCR
                    # v1.45: рекурсивно — картинки в спойлерах/цитатах тоже OCR-имся
                    if data and "posts" in data:
                        # v1.46: добираем картинки, которые не были поставлены
                        # постранично (старые JSON с ocr_pending и т.п.).
                        # Дубли отсекаются queued_img_keys, поэтому безопасно.
                        for p_idx, post in enumerate(data["posts"]):
                            enqueue_images_for_post(post, p_idx, json_path, norm_u, thr, ocr_enabled)

                    # Сохраняем исходный базовый JSON (с плейсхолдерами картинок)
                    try:
                        merge_ocr_from_disk(json_path, (data or {}).get("posts") or [])
                        new_chk = compute_content_checksum(data or {})
                        layer_mark = f"selective_dfs_depth_{depth}" if is_child else "selective"
                        payload = build_topic_json(
                            thr, data or {}, is_new=False, checksum=new_chk, layer=layer_mark,
                            parsed_at=time.strftime("%Y-%m-%d %H:%M:%S"),
                        )
                        atomic_save_topic_json(json_path, payload)
                        self.app._log(f"    💾 [Выборочный] Сохранён каркас .json: {json_path}", "ok")
                    except Exception as e:
                        get_logger().error(f"save selective json {json_path}: {e}")

                saved_topics_by_url[norm_u] = json_path

                # Извлечение форумных ссылок и документов
                child_forum_links = []
                child_doc_links = []
                if data:
                    child_forum_links, child_doc_links = _extract_all_links_from_data(data)

                # Постановка документов в очередь параллельной загрузки
                # (v1.46: основная часть уже ушла постранично, здесь — добор)
                enqueue_docs_now(child_doc_links, json_path, norm_u, current_save_dir)

                with data_lock:
                    cached_data[norm_u] = data
                    ordered_threads_to_docx.append((thr, is_child, depth))

                with done_lock:
                    done_count[0] += 1
                    cur_d = done_count[0]
                    cur_tot = total_counter[0]

                self.after(0, lambda d=cur_d, tot=cur_tot, t_name=title: self._update_progress_ui(d, tot, t_name))

                # Добавление новых связанных тем в конец очереди DFS
                # (v1.46: большинство ссылок уже поставлено постранично, здесь — добор)
                enqueue_children_now(child_forum_links, depth, ocr_enabled, title, target_save_dir)

            # v1.46: итог работы конвейера
            self.app._log(
                f"⚙ [Конвейер] картинок в очередь: {pipe_stats['img_queued']}, "
                f"скачано: {pipe_stats['img_downloaded']}, "
                f"распознано: {pipe_stats['ocr_done']}, "
                f"документов в загрузку: {pipe_stats['docs_queued']}", "ok")

            # Ждём завершения оставшихся задач OCR и скачивания документов перед сборкой DOCX
            if not self._abort.is_set():
                while True:
                    with tasks_lock:
                        rem = active_tasks[0]
                    if rem == 0 or self._abort.is_set():
                        break
                    self.after(0, lambda r=rem: self.v_status.set(f"Дораспознавание OCR и загрузка документов... (осталось {r})"))
                    time.sleep(0.3)

            # Остановка фоновых потоков
            for _ in img_pool_threads:
                img_download_queue.put(None)
            for _ in ocr_pool_threads:
                ocr_queue.put(None)
            for _ in doc_pool_threads:
                doc_queue.put(None)

            # Формирование итогового .docx документа только из спарсенных и скачанных материалов выбранных тем
            if not skip_docx and not self._abort.is_set():
                lines_for_docx = []
                for thr, is_child, depth in ordered_threads_to_docx:
                    u_norm = norm_thread_url(thr.get("url", ""))
                    with data_lock:
                        d_obj = cached_data.get(u_norm)
                    if d_obj:
                        if is_child:
                            lines_for_docx.append(f"\n[🔗 СВЯЗАННАЯ ТЕМА ПО ЦЕПОЧКЕ DFS (Глубина {depth}): «{d_obj.get('title', '')}»]")
                        thr_lines = threads_to_lines(
                            [thr], {u_norm: d_obj},
                            topic_filters=topic_filters,
                            abbreviations=abbreviations,
                            telegraph=telegraph,
                            ocr_min_global=ocr_min_global,
                        )
                        lines_for_docx.extend(thr_lines)

                        # Прикрепление содержимого скачанных документов в тело темы
                        downloaded_docs = d_obj.get("downloaded_docs", [])
                        for d_info in downloaded_docs:
                            ext_text = (d_info.get("extracted_text") or "").strip()
                            d_name = d_info.get("name", "Документ")
                            lines_for_docx.append(f"\n[📎 ПРИКРЕПЛЁННЫЙ ДОКУМЕНТ: {d_name}]")
                            if ext_text:
                                for d_ln in ext_text.splitlines():
                                    d_ln = d_ln.strip()
                                    if d_ln and not is_garbage_line(d_ln):
                                        lines_for_docx.append(normalize_text(d_ln))

                docx_path = out_path / docx_fname
                try:
                    doc_gen = build_selective_docx(prompt_text, lines_for_docx)
                    doc_gen.save(docx_path, clean=True)
                    self.app._log(f"✅ [Выборочный] Итоговый документ сохранён: {docx_path}", "ok")
                except Exception as e:
                    get_logger().error(f"selective docx save error: {e}")
                    self.app._log(f"❌ [Выборочный] Ошибка сохранения .docx: {e}", "err")
            else:
                if skip_docx:
                    self.app._log("ℹ [Выборочный] Создание .docx пропущено (режим: только .json)", "info")

            dt = time.monotonic() - t0
            self._running = False
            cur_done = done_count[0]
            cur_total = total_counter[0]
            self.after(0, lambda: self.v_status.set(f"Готово за {dt:.1f}с ({cur_done}/{cur_total} тем)"))
            self.after(0, lambda: self.btn_run.config(state="normal"))
            self.after(0, lambda: self.btn_cancel.config(text="Закрыть"))

            doc_info = f"Документ: {docx_fname}" if not skip_docx else "Создание .docx: отключено (только .json)"
            self.after(100, lambda: messagebox.showinfo(
                "Выборочный парсер",
                f"Выборочный парсинг успешно завершён!\n\n"
                f"Спарсено тем: {cur_done} из {cur_total}\n"
                f"Папка: {out_path}\n"
                f"{doc_info}"
            ))
            self.after(500, lambda: self.app._open_folder(out_path))
        threading.Thread(target=worker, daemon=True).start()

    def _update_progress_ui(self, done: int, total: int, current_title: str):
        self.progress["value"] = done
        self.v_status.set(f"[{done}/{total}] {current_title[:38]}")

    def _on_close(self):
        if self._running:
            self._abort.set()
            self._running = False
        self.destroy()


class DocumentCompositionDialog(tk.Toplevel):
    """v1.56: этап 4 — какие темы попадут в каждый .enc.

    Дерево: документ -> его темы с галочками. Снятая галочка у темы убирает
    её из <имя>.docx / clean_ / .pdf / .enc при пересборке. Если снять все
    темы документа — он не собирается вовсе.
    """

    def __init__(self, parent, composition):
        super().__init__(parent)
        self.title("📦 Состав документов для PDF/ENC")
        self.configure(bg=C["panel"])
        self.geometry("900x620")
        self.minsize(720, 460)
        self.transient(parent)
        self.result = None
        self._composition = composition or []
        self._vars = {}        # iid -> BooleanVar
        self._doc_of = {}      # iid -> doc dict (для строк документа)
        self._topic_of = {}    # iid -> (doc dict, idx)

        tk.Label(self, text="Снимите галочки с тем, которые не должны попасть в файл.\n"
                            "Пустой документ не собирается.",
                 bg=C["panel"], fg=C["sub"], font=("Segoe UI", 9), justify="left",
                 anchor="w").pack(fill="x", padx=12, pady=(8, 4))

        wrap = tk.Frame(self, bg=C["panel"], padx=12)
        wrap.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(wrap, style="FM.Treeview", selectmode="browse",
                                 show="tree headings")
        self.tree["columns"] = ("check",)
        self.tree.heading("#0", text="Документ / тема")
        self.tree.heading("check", text="В файле")
        self.tree.column("#0", width=720, minwidth=400, stretch=True)
        self.tree.column("check", width=90, minwidth=80, stretch=False, anchor="center")
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="left", fill="y")
        self.tree.bind("<Button-1>", self._on_click)

        self.v_summary = tk.StringVar(value="")
        bottom = tk.Frame(self, bg=C["panel"], padx=12, pady=10)
        bottom.pack(fill="x")
        tk.Button(bottom, text="☑ Всё", bg=C["accent2"], fg="#ffffff", relief="flat",
                  font=("Segoe UI", 9), padx=10, cursor="hand2",
                  command=lambda: self._set_all(True)).pack(side="left")
        tk.Button(bottom, text="☐ Ничего", bg=C["panel2"], fg=C["text"], relief="flat",
                  font=("Segoe UI", 9), padx=10, cursor="hand2",
                  command=lambda: self._set_all(False)).pack(side="left", padx=6)
        tk.Label(bottom, textvariable=self.v_summary, bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 9)).pack(side="left", padx=10)
        tk.Button(bottom, text="✅ Собрать", bg=C["green"], fg="#12121f", relief="flat",
                  font=("Segoe UI", 9, "bold"), padx=14, cursor="hand2",
                  command=self._apply).pack(side="right")
        tk.Button(bottom, text="Отмена", bg=C["panel2"], fg=C["text"], relief="flat",
                  font=("Segoe UI", 9), padx=12, cursor="hand2",
                  command=self._cancel).pack(side="right", padx=6)

        self._populate()
        self.grab_set()

    def _populate(self):
        for doc in self._composition:
            iid = self.tree.insert(
                "", "end", text=f"📄 {doc['name']}  ·  {doc['server']}  ·  тем {len(doc['threads'])}",
                values=("✅",), open=True)
            self._vars[iid] = tk.BooleanVar(value=True)
            self._doc_of[iid] = doc
            for idx, t in enumerate(doc["threads"]):
                tiid = self.tree.insert(iid, "end", text=f"     • {t.get('title') or t.get('url')}",
                                        values=("✅",))
                self._vars[tiid] = tk.BooleanVar(value=True)
                self._topic_of[tiid] = (doc, idx)
        self._update_summary()

    def _on_click(self, event):
        col = self.tree.identify_column(event.x)
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        if col == "#2":  # колонка «В файле»
            self._toggle(iid, not self._vars[iid].get())

    def _toggle(self, iid, val: bool):
        self._vars[iid].set(val)
        self.tree.item(iid, values=("✅" if val else "☐",))
        for ch in self.tree.get_children(iid):
            self._toggle(ch, val)
        self._update_summary()

    def _set_all(self, val: bool):
        for iid in self.tree.get_children(""):
            self._toggle(iid, val)

    def _update_summary(self):
        docs = 0
        topics = 0
        for iid, doc in self._doc_of.items():
            sel = [i for i, _ in enumerate(doc["threads"])
                   if self._vars[self.tree.get_children(iid)[i]].get()]
            if sel:
                docs += 1
                topics += len(sel)
        self.v_summary.set(f"Документов: {docs} · тем: {topics}")

    def _apply(self):
        res = []
        for iid, doc in self._doc_of.items():
            children = self.tree.get_children(iid)
            threads = [doc["threads"][i] for i, ch in enumerate(children)
                       if self._vars[ch].get()]
            res.append({"doc": doc, "threads": threads})
        self.result = res
        self.destroy()

    def _cancel(self):
        self.result = None
        self.destroy()


class TopicFilterWindow(tk.Toplevel):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("Фильтр тем")
        self.configure(bg=C["panel"])
        self.geometry("750x550")
        self.transient(parent)
        self.grab_set()
        self._rows = []
        scroll = tk.Frame(self, bg=C["panel"])
        scroll.pack(fill="both", expand=True, padx=10, pady=5)
        canvas = tk.Canvas(scroll, bg=C["panel"], highlightthickness=0)
        vsb = ttk.Scrollbar(scroll, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self._frame = tk.Frame(canvas, bg=C["panel"])
        self._canvas = canvas
        self._canvas_window = canvas.create_window((0, 0), window=self._frame, anchor="nw")
        self._frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(self._canvas_window, width=e.width))
        ocr_top = tk.Frame(self._frame, bg=C["panel"])
        ocr_top.pack(fill="x", pady=(2, 6))
        tk.Label(ocr_top, text="Порог OCR (симв.):", bg=C["panel"], fg=C["sub"], font=("Segoe UI", 9)).pack(side="left")
        cfg = self.app.project.load_config()
        self._ocr_entry = tk.Entry(ocr_top, bg=C["entry"], fg=C["text"], insertbackground=C["text"],
                                   relief="flat", font=("Segoe UI", 9), width=8,
                                   highlightthickness=1, highlightbackground=C["border"], highlightcolor=C["accent"])
        self._ocr_entry.pack(side="left", padx=(6, 0), ipady=2)
        self._ocr_entry.insert(0, str(cfg.get("ocr_min_chars", 0)))
        filters = cfg.get("topic_filters", [])
        for f in filters:
            self._add_row(f)
        if not filters:
            self._add_row({})
        btns = tk.Frame(self._frame, bg=C["panel"])
        btns.pack(anchor="w", pady=5)
        self.app._mk_btn(btns, "+ Добавить", lambda: self._add_row({}), C["green"], small=True).pack(side="left", padx=2)
        bottom = tk.Frame(self, bg=C["panel"])
        bottom.pack(fill="x", padx=10, pady=5)
        self.app._mk_btn(bottom, "Сохранить", self._save, C["green"]).pack(side="left", padx=2)
        self.app._mk_btn(bottom, "Отмена", self.destroy, C["red"]).pack(side="left", padx=2)

    def _add_row(self, data=None):
        data = data or {}
        row = tk.Frame(self._frame, bg=C["panel2"], padx=5, pady=5)
        row.pack(fill="x", pady=2)
        r1 = tk.Frame(row, bg=C["panel2"])
        r1.pack(fill="x")
        tk.Label(r1, text="Ключевая фраза:", bg=C["panel2"], fg=C["sub"], font=("Segoe UI", 8)).pack(side="left")
        kw_entry = tk.Entry(r1, bg=C["entry"], fg=C["text"], insertbackground=C["text"],
                            relief="flat", font=("Segoe UI", 9),
                            highlightthickness=1, highlightbackground=C["border"], highlightcolor=C["accent"])
        kw_entry.pack(side="left", fill="x", expand=True, padx=5, ipady=2)
        kw_entry.insert(0, data.get("keyword", ""))
        r2 = tk.Frame(row, bg=C["panel2"])
        r2.pack(fill="x", pady=(3, 0))
        img_var = tk.BooleanVar(value=data.get("parse_images", True))
        txt_var = tk.BooleanVar(value=data.get("parse_text", True))
        tk.Checkbutton(r2, text="изображение", variable=img_var,
                       bg=C["panel2"], fg=C["text"], activebackground=C["panel2"],
                       selectcolor=C["entry"], font=("Segoe UI", 8)).pack(side="left", padx=5)
        tk.Checkbutton(r2, text="текст", variable=txt_var,
                       bg=C["panel2"], fg=C["text"], activebackground=C["panel2"],
                       selectcolor=C["entry"], font=("Segoe UI", 8)).pack(side="left", padx=5)
        self.app._mk_btn(r2, "✕", lambda r=row: self._remove_row(r), C["red"], small=True).pack(side="right", padx=2)
        self._rows.append((row, kw_entry, img_var, txt_var))

    def _remove_row(self, row):
        for i, (r, *_) in enumerate(self._rows):
            if r is row:
                self._rows.pop(i)
                break
        row.destroy()

    def _save(self):
        filters = []
        for row, kw_e, img_v, txt_v in self._rows:
            kw = kw_e.get().strip()
            if not kw:
                continue
            filters.append({
                "keyword": kw,
                "parse_images": img_v.get(),
                "parse_text": txt_v.get(),
            })
        try:
            ocr_min = int(self._ocr_entry.get().strip())
        except ValueError:
            ocr_min = 0
        self.app.project.save_config({"topic_filters": filters, "ocr_min_chars": ocr_min})
        self.app._topic_filters = filters
        self.app._log("Фильтр тем сохранён", "ok")
        self.destroy()

class ParticipationWindow(tk.Toplevel):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("Участвующие разделы")
        self.configure(bg=C["panel"])
        self.geometry("680x620")
        self.transient(parent)
        self.grab_set()

        self._rows = []

        top = tk.Frame(self, bg=C["panel"])
        top.pack(fill="x", padx=10, pady=5)

        tk.Label(
            top,
            text="Разделы и все внутренние подразделы, участвующие в Этапе 2 и формировании документов:",
            bg=C["panel"], fg=C["accent"], font=("Segoe UI", 9, "bold"),
            wraplength=640, justify="left"
        ).pack(anchor="w")

        btns = tk.Frame(top, bg=C["panel"])
        btns.pack(anchor="w", pady=6)

        self.app._mk_btn(btns, "✅ Выбрать все", self._select_all, C["green"], small=True).pack(side="left", padx=2)
        self.app._mk_btn(btns, "☐ Убрать все", self._unselect_all, C["red"], small=True).pack(side="left", padx=2)

        scroll = tk.Frame(self, bg=C["panel"])
        scroll.pack(fill="both", expand=True, padx=10, pady=5)

        canvas = tk.Canvas(scroll, bg=C["panel"], highlightthickness=0)
        vsb = ttk.Scrollbar(scroll, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self._frame = tk.Frame(canvas, bg=C["panel"])
        self._canvas = canvas
        self._canvas_window = canvas.create_window((0, 0), window=self._frame, anchor="nw")

        self._frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(self._canvas_window, width=e.width))

        selected = self.app._participation_selected_urls()
        items = self.app._participation_items()

        if not items:
            tk.Label(
                self._frame,
                text="Нет разделов. Сначала выполните сканирование.",
                bg=C["panel"], fg=C["yellow"], font=("Segoe UI", 9)
            ).pack(anchor="w", pady=10)

        for node, depth in items:
            self._add_row(node, depth, selected)

        bottom = tk.Frame(self, bg=C["panel"])
        bottom.pack(fill="x", padx=10, pady=5)

        self.app._mk_btn(bottom, "Сохранить", self._save, C["green"]).pack(side="left", padx=2)
        self.app._mk_btn(bottom, "Отмена", self.destroy, C["red"]).pack(side="left", padx=2)

    def _add_row(self, node, depth, selected):
        row = tk.Frame(self._frame, bg=C["panel"])
        row.pack(fill="x", pady=1)

        var = tk.BooleanVar(value=True if selected is None else node.url in selected)
        indent = "    " * depth

        cb = tk.Checkbutton(
            row,
            text=f"{indent}{node.title}",
            variable=var,
            bg=C["panel"], fg=C["text"], activebackground=C["panel"],
            selectcolor=C["entry"], font=("Segoe UI", 9),
            anchor="w", justify="left", padx=2, pady=0, relief="flat"
        )

        cb.pack(fill="x", anchor="w")
        self._rows.append((node, var))

    def _select_all(self):
        for _, var in self._rows:
            var.set(True)

    def _unselect_all(self):
        for _, var in self._rows:
            var.set(False)

    def _save(self):
        selected_urls = []
        seen = set()

        for node, var in self._rows:
            if var.get():
                url = node.url
                if url not in seen:
                    seen.add(url)
                    selected_urls.append(url)

        self.app.project.save_config({"participation_sections": selected_urls})
        self.app._log(f"🎯 Участвующих разделов сохранено: {len(selected_urls)}", "ok")
        self.destroy()

class OcrLabWindow(tk.Toplevel):
    """v1.47: лаборатория калибровки OCR по эталонному тексту.

    Пользователь загружает картинки, вставляет напротив каждой точный текст,
    запускает перебор вариантов распознавания — программа считает CER/WER-метрику
    (ocr_similarity), показывает точность каждого варианта и сохраняет лучший
    профиль в ocr_profile.json, который использует основной парсер.
    """

    IMG_EXTS = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tif", ".tiff", ".avif")

    def __init__(self, master, app=None):
        super().__init__(master)
        self.app = app
        self.title("🔬 OCR-лаборатория — калибровка по эталону")
        self.geometry("1520x940")
        self.minsize(1150, 720)
        self.configure(bg=C["bg"])

        self.items = []          # [{"path": str, "ref": str, "best": str}]
        self.idx = -1
        self._busy = False
        self._photo = None
        self._last_variants = {}
        self._results = []
        # v1.48: параллельный авто-поиск
        self._search_stop = None
        self._search_q = None
        self._search_res = None
        self._img_cache = {}
        self._best_iid = None
        self._best_cand = None
        self._search_t0 = 0.0

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._build_ui()
        self._load_refs()
        self._profile_to_fields(load_ocr_profile())
        self._refresh_list()

    # ── построение интерфейса ────────────────────────────────────────────
    def _mk_btn(self, parent, text, cmd, color=None):
        return tk.Button(parent, text=text, command=cmd, bg=color or C["panel2"],
                         fg=C["text"], activebackground=C["sel"], activeforeground=C["text"],
                         relief="flat", bd=0, padx=10, pady=4,
                         font=("Segoe UI", 9, "bold"), cursor="hand2")

    def _build_ui(self):
        top = tk.Frame(self, bg=C["panel"], pady=6, padx=8)
        top.pack(fill="x")
        for text, cmd, color in (
            ("➕ Изображения", self.add_files, C["accent"]),
            ("📁 Папка", self.add_folder, C["accent2"]),
            ("🗑 Убрать", self.remove_current, C["red"]),
            ("▶ Тест вариантов", self.run_current, C["green"]),
            ("🧪 Авто-калибровка", self.auto_calibrate, C["orange"]),
            ("💾 Применить выбранный вариант", self.apply_selected, C["purple"]),
        ):
            self._mk_btn(top, text, cmd, color).pack(side="left", padx=3)

        self.v_fast = tk.BooleanVar(value=True)
        tk.Checkbutton(top, text="быстрый тест (5 вариантов)", variable=self.v_fast,
                       bg=C["panel"], fg=C["sub"], selectcolor=C["entry"],
                       activebackground=C["panel"], activeforeground=C["text"],
                       font=("Segoe UI", 8)).pack(side="left", padx=8)
        self.lbl_profile = tk.Label(top, text="", bg=C["panel"], fg=C["sub"],
                                    font=("Segoe UI", 8))
        self.lbl_profile.pack(side="right", padx=8)

        # v1.48: настройки параллельного авто-поиска
        srow = tk.Frame(self, bg=C["panel2"], pady=4, padx=8)
        srow.pack(fill="x")
        tk.Label(srow, text="Авто-поиск:", bg=C["panel2"], fg=C["accent"],
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))
        self.v_threads = tk.StringVar(value="3")
        self.v_target = tk.StringVar(value="99")
        self.v_limit = tk.StringVar(value="0")
        for text, var, width in (("потоков", self.v_threads, 3),
                                 ("цель, %", self.v_target, 4),
                                 ("лимит, шт", self.v_limit, 5)):
            tk.Label(srow, text=text, bg=C["panel2"], fg=C["sub"],
                     font=("Segoe UI", 8)).pack(side="left", padx=(8, 2))
            ent = tk.Entry(srow, textvariable=var, width=width, bg=C["entry"],
                           fg=C["text"], insertbackground=C["text"], relief="flat",
                           font=("Segoe UI", 9), justify="center")
            ent.pack(side="left")
            self._bind_clipboard(ent)
        self.v_apply_now = tk.BooleanVar(value=True)
        tk.Checkbutton(srow, text="применять лучший сразу", variable=self.v_apply_now,
                       bg=C["panel2"], fg=C["green"], selectcolor=C["entry"],
                       activebackground=C["panel2"], activeforeground=C["text"],
                       font=("Segoe UI", 8)).pack(side="left", padx=(10, 4))
        self.btn_stop_search = tk.Button(
            srow, text="⏹ Стоп", command=self._stop_search, bg=C["red"], fg=C["text"],
            activebackground=C["sel"], activeforeground=C["text"], relief="flat", bd=0,
            padx=10, pady=2, font=("Segoe UI", 9, "bold"), cursor="hand2")
        self.btn_stop_search.pack(side="left", padx=(10, 4))
        self.lbl_search = tk.Label(srow, text="", bg=C["panel2"], fg=C["sub"],
                                   font=("Segoe UI", 8), anchor="w")
        self.lbl_search.pack(side="left", padx=8)
        tk.Label(srow, text="0 = без лимита · случайные + мутации",
                 bg=C["panel2"], fg=C["sub"], font=("Segoe UI", 8)).pack(side="right", padx=6)

        paned = tk.PanedWindow(self, orient="horizontal", bg=C["bg"], sashwidth=6, bd=0)
        paned.pack(fill="both", expand=True, padx=8, pady=(6, 2))

        # Левая колонка — список картинок
        lf = tk.Frame(paned, bg=C["panel"])
        tk.Label(lf, text="Изображения", bg=C["panel"], fg=C["accent"],
                 font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.lbl_count = tk.Label(lf, text="", bg=C["panel"], fg=C["sub"],
                                  font=("Segoe UI", 8))
        self.lbl_count.pack(anchor="w", padx=6)
        lb_wrap = tk.Frame(lf, bg=C["panel"])
        lb_wrap.pack(fill="both", expand=True, padx=4, pady=4)
        self.listbox = tk.Listbox(lb_wrap, bg=C["entry"], fg=C["text"],
                                  selectbackground=C["sel"], selectforeground=C["text"],
                                  highlightthickness=1, highlightbackground=C["border"],
                                  relief="flat", font=("Segoe UI", 9), activestyle="none")
        sb = tk.Scrollbar(lb_wrap, command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.listbox.pack(side="left", fill="both", expand=True)
        self.listbox.bind("<<ListboxSelect>>", self._on_select)
        paned.add(lf, minsize=230, width=270)

        # Центр — превью
        cf = tk.Frame(paned, bg=C["panel"])
        self.canvas = tk.Canvas(cf, bg=C["entry"], highlightthickness=1,
                                highlightbackground=C["border"], bd=0)
        self.canvas.pack(fill="both", expand=True, padx=4, pady=4)
        self.lbl_img = tk.Label(cf, text="Загрузите изображения", bg=C["panel"],
                                fg=C["sub"], font=("Segoe UI", 8), anchor="w", justify="left")
        self.lbl_img.pack(fill="x", padx=6, pady=(0, 4))
        paned.add(cf, minsize=360, width=620)

        # Правая колонка — эталон и лучший результат
        rf = tk.Frame(paned, bg=C["panel"])
        tk.Label(rf, text="Эталонный текст (Ctrl+V — вставить; правая кнопка — меню)",
                 bg=C["panel"], fg=C["green"], font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=6, pady=(4, 2))
        self.txt_ref = tk.Text(rf, height=11, wrap="word", bg=C["entry"], fg=C["text"],
                               insertbackground=C["text"], relief="flat", bd=0,
                               font=("Segoe UI", 9), undo=True)
        self.txt_ref.pack(fill="both", expand=True, padx=6)
        self.txt_ref.bind("<KeyRelease>", lambda e: self._save_current_ref())
        self._bind_clipboard(self.txt_ref)

        tk.Label(rf, text="Лучшее распознавание", bg=C["panel"], fg=C["accent2"],
                 font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=6, pady=(6, 2))
        self.txt_best = tk.Text(rf, height=11, wrap="word", bg=C["entry"], fg=C["text"],
                                relief="flat", bd=0, font=("Segoe UI", 9))
        self.txt_best.pack(fill="both", expand=True, padx=6, pady=(0, 4))
        self._bind_clipboard(self.txt_best)
        paned.add(rf, minsize=380, width=560)

        # Параметры
        pf = tk.LabelFrame(self, text=" Параметры распознавания ", bg=C["panel"],
                           fg=C["accent"], font=("Segoe UI", 9, "bold"),
                           bd=0, padx=8, pady=4)
        pf.pack(fill="x", padx=8, pady=(4, 2))
        self.fields = {}
        specs = [
            ("engine", "движок", ["easyocr", "tesseract"]),
            ("allowlist", "allowlist", ["with_space", "no_space", "none"]),
            ("passes", "проходы", None),
            ("upscale", "upscale", None),
            ("contrast", "контраст", None),
            ("sharpness", "резкость", None),
            ("border", "рамка", None),
            ("text_threshold", "text_thr", None),
            ("low_text", "low_text", None),
            ("link_threshold", "link_thr", None),
            ("mag_ratio", "mag_ratio", None),
            ("width_ths", "width_ths", None),
            ("canvas_size", "canvas", None),
            ("min_conf", "min_conf", None),
        ]
        for i, (key, label, choices) in enumerate(specs):
            row, col = divmod(i, 7)
            cell = tk.Frame(pf, bg=C["panel"])
            cell.grid(row=row, column=col, sticky="w", padx=6, pady=2)
            tk.Label(cell, text=label, bg=C["panel"], fg=C["sub"],
                     font=("Segoe UI", 8)).pack(anchor="w")
            var = tk.StringVar()
            self.fields[key] = var
            if choices:
                om = tk.OptionMenu(cell, var, *choices)
                om.configure(bg=C["entry"], fg=C["text"], activebackground=C["sel"],
                             activeforeground=C["text"], highlightthickness=0,
                             relief="flat", font=("Segoe UI", 8), width=11)
                om["menu"].configure(bg=C["entry"], fg=C["text"])
                om.pack(anchor="w")
            else:
                ent = tk.Entry(cell, textvariable=var, width=13, bg=C["entry"], fg=C["text"],
                               insertbackground=C["text"], relief="flat", bd=0,
                               font=("Segoe UI", 8))
                ent.pack(anchor="w")
                self._bind_clipboard(ent)

        checks = tk.Frame(pf, bg=C["panel"])
        checks.grid(row=0, column=7, rowspan=2, sticky="nw", padx=6)
        self.v_invert = tk.BooleanVar(value=False)
        self.v_median = tk.BooleanVar(value=True)
        self.v_paragraph = tk.BooleanVar(value=False)
        for text, var in (("инверсия", self.v_invert), ("median3", self.v_median),
                          ("paragraph", self.v_paragraph)):
            tk.Checkbutton(checks, text=text, variable=var, bg=C["panel"], fg=C["text"],
                           selectcolor=C["entry"], activebackground=C["panel"],
                           activeforeground=C["text"], font=("Segoe UI", 8)).pack(anchor="w")

        btn_row = tk.Frame(self, bg=C["bg"])
        btn_row.pack(fill="x", padx=8)
        self._mk_btn(btn_row, "▶ Тест с этими параметрами", self.test_fields,
                     C["accent"]).pack(side="left", padx=(0, 4))
        self._mk_btn(btn_row, "💾 Сохранить параметры как профиль", self.save_fields_profile,
                     C["green"]).pack(side="left", padx=4)
        self._mk_btn(btn_row, "↺ Профиль по умолчанию", self.reset_profile,
                     C["red"]).pack(side="left", padx=4)
        self.lbl_status = tk.Label(btn_row, text="", bg=C["bg"], fg=C["sub"],
                                   font=("Segoe UI", 8), anchor="w")
        self.lbl_status.pack(side="left", fill="x", expand=True, padx=8)

        # Результаты
        resf = tk.Frame(self, bg=C["bg"])
        resf.pack(fill="x", padx=8, pady=(2, 6))
        cols = ("variant", "score", "cer", "wer", "time", "chars")
        self.tree = ttk.Treeview(resf, columns=cols, show="headings", height=6,
                                 style="FM.Treeview", selectmode="browse")
        for c, t, w in (("variant", "Вариант", 360), ("score", "Точность", 85),
                        ("cer", "CER", 70), ("wer", "WER", 70),
                        ("time", "Время, с", 75), ("chars", "Символов", 75)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="w" if c == "variant" else "center")
        tsb = tk.Scrollbar(resf, command=self.tree.yview)
        self.tree.configure(yscrollcommand=tsb.set)
        tsb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="x", expand=True)
        self.tree.tag_configure("best", background="#1e3a2a", foreground=C["green"])
        self.tree.bind("<Double-1>", self._show_variant_text)

    # ── буфер обмена (v1.47.1) ───────────────────────────────────────────
    # На русской раскладке Tk присылает keysym «Cyrillic_em» вместо «v»,
    # поэтому стандартный Ctrl+V не срабатывал. Ловим и физические клавиши,
    # и виртуальные события, и правую кнопку мыши.
    _CLIP_KEYS = {
        "c": "copy", "cyrillic_es": "copy",
        "v": "paste", "cyrillic_em": "paste",
        "x": "cut", "cyrillic_che": "cut",
        "a": "select_all", "cyrillic_ef": "select_all",
    }
    # Windows VK-коды: C=67, V=86, X=88, A=65 (не зависят от раскладки)
    _CLIP_VK = {67: "copy", 86: "paste", 88: "cut", 65: "select_all"}

    def _clip_action(self, widget, action):
        try:
            if action == "select_all":
                if isinstance(widget, tk.Text):
                    widget.tag_add("sel", "1.0", "end-1c")
                    widget.mark_set("insert", "1.0")
                    widget.see("insert")
                else:
                    widget.selection_range(0, "end")
                    widget.icursor("end")
            elif action in ("copy", "paste", "cut"):
                widget.event_generate("<<" + action.capitalize() + ">>")
        except Exception:
            pass
        return "break"

    def _on_ctrl_key(self, event, widget):
        keysym = (event.keysym or "").lower()
        action = self._CLIP_KEYS.get(keysym)
        if action is None and sys.platform == "win32":
            action = self._CLIP_VK.get(getattr(event, "keycode", None))
        if action is None:
            return None
        return self._clip_action(widget, action)

    def _on_insert_key(self, event, widget, action):
        return self._clip_action(widget, action)

    def _bind_clipboard(self, widget):
        """Ctrl+C/V/X/A, Shift+Insert, Ctrl+Insert и меню по правой кнопке."""
        widget.bind("<Control-KeyPress>",
                    lambda e, w=widget: self._on_ctrl_key(e, w), add="+")
        widget.bind("<Shift-Insert>",
                    lambda e, w=widget: self._on_insert_key(e, w, "paste"), add="+")
        widget.bind("<Control-Insert>",
                    lambda e, w=widget: self._on_insert_key(e, w, "copy"), add="+")
        self._attach_clip_menu(widget)

    def _attach_clip_menu(self, widget):
        menu = tk.Menu(self, tearoff=0, bg=C["panel"], fg=C["text"],
                       activebackground=C["sel"], activeforeground=C["text"],
                       font=("Segoe UI", 9))
        menu.add_command(label="Копировать   Ctrl+C",
                         command=lambda w=widget: self._clip_action(w, "copy"))
        menu.add_command(label="Вставить     Ctrl+V",
                         command=lambda w=widget: self._clip_action(w, "paste"))
        menu.add_command(label="Вырезать     Ctrl+X",
                         command=lambda w=widget: self._clip_action(w, "cut"))
        menu.add_separator()
        menu.add_command(label="Выделить всё Ctrl+A",
                         command=lambda w=widget: self._clip_action(w, "select_all"))

        def _popup(event, w=widget, m=menu):
            try:
                w.focus_set()
                m.tk_popup(event.x_root, event.y_root)
            finally:
                m.grab_release()

        widget.bind("<Button-3>", _popup, add="+")
        widget.bind("<Control-Button-1>", _popup, add="+")

    # ── список изображений и эталоны ─────────────────────────────────────
    def _load_refs(self):
        try:
            path = Path(SERVERS_ROOT) / OCR_LAB_REFS_FILE
            if path.is_file():
                data = json.loads(path.read_text(encoding="utf-8"))
                self._refs = data if isinstance(data, dict) else {}
            else:
                self._refs = {}
        except Exception:
            self._refs = {}

    def _save_refs(self):
        try:
            refs = {it["path"]: it.get("ref", "") for it in self.items if it.get("ref", "").strip()}
            refs.update({k: v for k, v in getattr(self, "_refs", {}).items()
                         if k in refs or Path(k).is_file()})
            (Path(SERVERS_ROOT) / OCR_LAB_REFS_FILE).write_text(
                json.dumps(refs, ensure_ascii=False, indent=2), encoding="utf-8")
            self._refs = refs
        except Exception as e:
            get_logger().debug(f"ocr_lab_refs: {e}")

    def _initial_dir(self):
        """Стартовая папка диалога — images/ последнего проекта, если есть."""
        try:
            root = Path(SERVERS_ROOT)
            direct = root / IMAGES_SUBDIR
            if direct.is_dir():
                return str(direct)
            for d in root.rglob(IMAGES_SUBDIR):
                if d.is_dir():
                    return str(d)
        except Exception:
            pass
        return None

    def add_files(self):
        kwargs = {}
        init = self._initial_dir()
        if init:
            kwargs["initialdir"] = init
        paths = filedialog.askopenfilenames(
            parent=self, title="Изображения для калибровки",
            filetypes=[("Изображения", "*.png *.jpg *.jpeg *.webp *.bmp *.gif *.tif *.tiff"),
                       ("Все файлы", "*.*")], **kwargs)
        self._add_paths(paths)

    def add_folder(self):
        kwargs = {}
        init = self._initial_dir()
        if init:
            kwargs["initialdir"] = init
        folder = filedialog.askdirectory(parent=self, title="Папка с изображениями", **kwargs)
        if not folder:
            return
        paths = [str(p) for p in sorted(Path(folder).rglob("*"))
                 if p.is_file() and p.suffix.lower() in self.IMG_EXTS]
        self._add_paths(paths)

    def _add_paths(self, paths):
        known = {it["path"] for it in self.items}
        added = 0
        for raw in paths or []:
            path = str(Path(raw).resolve())
            if path in known:
                continue
            self.items.append({"path": path,
                               "ref": getattr(self, "_refs", {}).get(path, ""),
                               "best": ""})
            known.add(path)
            added += 1
        self._refresh_list()
        if added:
            self._select(len(self.items) - added)
        self._status(f"Добавлено изображений: {added}")

    def remove_current(self):
        if self.idx < 0 or self.idx >= len(self.items):
            return
        item = self.items.pop(self.idx)
        try:
            self._refs.pop(item["path"], None)
        except Exception:
            pass
        self._refresh_list()
        if self.items:
            self._select(min(self.idx, len(self.items) - 1))
        else:
            self.idx = -1
            self.txt_ref.delete("1.0", "end")
            self.txt_best.delete("1.0", "end")
            self.canvas.delete("all")
        self._save_refs()

    def _refresh_list(self):
        self.listbox.delete(0, "end")
        for it in self.items:
            mark = "✔ " if it.get("ref", "").strip() else "   "
            self.listbox.insert("end", mark + Path(it["path"]).name)
        self._update_count()

    def _update_count(self):
        with_ref = sum(1 for it in self.items if it.get("ref", "").strip())
        self.lbl_count.configure(text=f"{len(self.items)} шт., с эталоном: {with_ref}")

    def _select(self, i):
        if not (0 <= i < len(self.items)):
            return
        self._save_current_ref()
        self.idx = i
        self.listbox.selection_clear(0, "end")
        self.listbox.selection_set(i)
        self.listbox.see(i)
        self._load_current()

    def _on_select(self, _evt=None):
        sel = self.listbox.curselection()
        if not sel:
            return
        i = int(sel[0])
        if i == self.idx:
            return
        self._save_current_ref()
        self.idx = i
        self._load_current()

    def _load_current(self):
        if not (0 <= self.idx < len(self.items)):
            return
        it = self.items[self.idx]
        self.txt_ref.delete("1.0", "end")
        self.txt_ref.insert("1.0", it.get("ref", ""))
        self.txt_best.delete("1.0", "end")
        self.txt_best.insert("1.0", it.get("best", ""))
        # v1.52: таблица результатов не очищается при переключении картинок
        self._show_image(it["path"])
        self._save_refs()

    def _save_current_ref(self):
        if not (0 <= self.idx < len(self.items)):
            return
        self.items[self.idx]["ref"] = self.txt_ref.get("1.0", "end").strip()
        # Обновляем только метку строки — без пересборки списка на каждый символ
        try:
            mark = "✔ " if self.items[self.idx]["ref"] else "   "
            self.listbox.delete(self.idx)
            self.listbox.insert(self.idx, mark + Path(self.items[self.idx]["path"]).name)
            self.listbox.selection_set(self.idx)
        except Exception:
            pass
        self._update_count()

    def _show_image(self, path):
        try:
            from PIL import Image, ImageTk
        except Exception:
            self.lbl_img.configure(text=f"{path}\n(Pillow не установлен — превью недоступно)")
            return
        try:
            img = Image.open(path).convert("RGB")
            cw = max(self.canvas.winfo_width(), 400)
            ch = max(self.canvas.winfo_height(), 400)
            img.thumbnail((cw - 12, ch - 12), Image.LANCZOS)
            self._photo = ImageTk.PhotoImage(img)
            self.canvas.delete("all")
            self.canvas.create_image(cw // 2, ch // 2, image=self._photo, anchor="center")
            self.lbl_img.configure(text=f"{Path(path).name}  ·  {img.width}×{img.height}")
        except Exception as e:
            self.lbl_img.configure(text=f"{path}\nошибка превью: {e}")

    # ── параметры ↔ профиль ──────────────────────────────────────────────
    def _profile_to_fields(self, prof):
        pre = prof.get("preprocess") or {}
        eo = prof.get("easyocr") or {}
        self.fields["engine"].set(str(prof.get("engine") or "easyocr"))
        self.fields["allowlist"].set(str(eo.get("allowlist") or "with_space"))
        self.fields["passes"].set(",".join(str(p) for p in (prof.get("passes") or ["proc"])))
        self.fields["upscale"].set(str(pre.get("upscale", 0)))
        self.fields["contrast"].set(str(pre.get("contrast", 1.25)))
        self.fields["sharpness"].set(str(pre.get("sharpness", 1.6)))
        self.fields["border"].set(str(pre.get("border", 20)))
        self.fields["text_threshold"].set(str(eo.get("text_threshold", 0.6)))
        self.fields["low_text"].set(str(eo.get("low_text", 0.3)))
        self.fields["link_threshold"].set(str(eo.get("link_threshold", 0.3)))
        self.fields["mag_ratio"].set(str(eo.get("mag_ratio", 1.5)))
        self.fields["width_ths"].set(str(eo.get("width_ths", 0.5)))
        self.fields["canvas_size"].set(str(eo.get("canvas_size", 2560)))
        self.fields["min_conf"].set(str(eo.get("min_conf", 0.25)))
        self.v_invert.set(bool(pre.get("invert")))
        self.v_median.set(bool(pre.get("median3", True)))
        self.v_paragraph.set(bool(eo.get("paragraph", False)))
        self.lbl_profile.configure(text=f"профиль: {prof.get('name') or 'default'}")

    def _num(self, key, cast=float, default=0.0):
        try:
            return cast(float(str(self.fields[key].get()).replace(",", ".")))
        except Exception:
            return default

    def _profile_from_fields(self):
        prof = load_ocr_profile()
        prof["name"] = "manual"
        prof["engine"] = self.fields["engine"].get().strip() or "easyocr"
        passes = [p.strip().lower() for p in self.fields["passes"].get().split(",") if p.strip()]
        prof["passes"] = passes or ["proc"]
        pre = prof.setdefault("preprocess", {})
        pre["upscale"] = self._num("upscale", float, 0.0)
        pre["contrast"] = self._num("contrast", float, 1.25)
        pre["sharpness"] = self._num("sharpness", float, 1.6)
        pre["border"] = self._num("border", int, 20)
        pre["invert"] = bool(self.v_invert.get())
        pre["invert_auto"] = not pre["invert"]
        pre["median3"] = bool(self.v_median.get())
        eo = prof.setdefault("easyocr", {})
        eo["allowlist"] = self.fields["allowlist"].get().strip() or "with_space"
        eo["text_threshold"] = self._num("text_threshold", float, 0.6)
        eo["low_text"] = self._num("low_text", float, 0.3)
        eo["link_threshold"] = self._num("link_threshold", float, 0.3)
        eo["mag_ratio"] = self._num("mag_ratio", float, 1.5)
        eo["width_ths"] = self._num("width_ths", float, 0.5)
        eo["canvas_size"] = self._num("canvas_size", int, 2560)
        eo["min_conf"] = self._num("min_conf", float, 0.25)
        eo["paragraph"] = bool(self.v_paragraph.get())
        return prof

    def save_fields_profile(self):
        prof = self._profile_from_fields()
        prof["name"] = "manual"
        path = save_ocr_profile(prof)
        self._mirror_to_config(prof)
        self.lbl_profile.configure(text=f"профиль: manual ({path.name})")
        self._status(f"Сохранено: {path}")
        self._log("💾 Профиль OCR сохранён (manual) — применяется и в основном парсере")

    def reset_profile(self):
        if not messagebox.askyesno("Профиль OCR", "Вернуть параметры по умолчанию?", parent=self):
            return
        path = Path(SERVERS_ROOT) / OCR_PROFILE_FILE
        try:
            if path.is_file():
                path.unlink()
        except Exception:
            pass
        _OCR_PROFILE_CACHE["mtime"] = None
        _OCR_PROFILE_CACHE["profile"] = None
        # убираем копию из config.json, иначе она восстановится при следующем старте
        try:
            proj = getattr(self.app, "project", None)
            if proj is not None:
                cfg = proj.load_config()
                if cfg.pop("ocr_profile", None) is not None:
                    proj.cfg.write_text(json.dumps(cfg, ensure_ascii=False, indent=2),
                                        encoding="utf-8")
        except Exception as e:
            get_logger().debug(f"reset ocr_profile в config.json: {e}")
        self._profile_to_fields(load_ocr_profile(force=True))
        self._status("Профиль сброшен на параметры по умолчанию")

    # ── запуск распознавания ─────────────────────────────────────────────
    def _variants(self, quick=False):
        variants = ocr_lab_variants(self._profile_from_fields())
        if quick:
            keep = ("1.", "2.", "3.", "4.", "7.")
            variants = [(n, p) for n, p in variants if n.startswith(keep)]
        self._last_variants = {n: p for n, p in variants}
        return variants

    def test_fields(self):
        if self.idx < 0:
            messagebox.showinfo("OCR-лаборатория", "Сначала выберите изображение.", parent=self)
            return
        self._save_current_ref()
        variants = [("Параметры из полей", self._profile_from_fields())]
        self._last_variants = {variants[0][0]: variants[0][1]}
        self._start_worker([self.items[self.idx]], variants, quick=False, auto=False)

    def run_current(self):
        if self.idx < 0:
            messagebox.showinfo("OCR-лаборатория", "Сначала выберите изображение.", parent=self)
            return
        self._save_current_ref()
        self._start_worker([self.items[self.idx]], self._variants(quick=bool(self.v_fast.get())),
                           quick=True, auto=False)

    def auto_calibrate(self):
        """v1.50: параллельный поиск лучшего способа распознавания.

        Каждый набор параметров проверяется на ВСЕХ картинках с эталоном;
        показатель варианта — среднее сходство по ним. Строка таблицы
        обновляется по мере проверки («⏳ k/n»), после последней картинки
        показывает финальное среднее; лидер помечается ★ и сразу применяется.
        Поиск идёт, пока не нажата «⏹ Стоп», не достигнута цель (99 %) или
        не исчерпан лимит вариантов (0 = без лимита).
        """
        if self._busy:
            messagebox.showinfo("OCR-лаборатория", "Распознавание уже идёт.", parent=self)
            return
        self._save_current_ref()
        items = [it for it in self.items if (it.get("ref") or "").strip()]
        if not items:
            messagebox.showinfo(
                "OCR-лаборатория",
                "Нет эталонов. Выберите картинку, вставьте справа точный текст — "
                "и повторите для нескольких изображений.", parent=self)
            return

        def _num(var, default, cast=float):
            try:
                return cast(float(str(var.get()).replace(",", ".")))
            except Exception:
                return default

        threads = max(1, min(8, int(_num(self.v_threads, 3))))
        target = min(1.0, max(0.01, _num(self.v_target, 99.0) / 100.0))
        limit = max(0, int(_num(self.v_limit, 0)))

        # v1.50: каждый набор параметров проверяется на ВСЕХ картинках
        # с эталоном, показатель варианта — среднее по ним.
        subset = list(items)
        base = self._profile_from_fields()

        self._img_cache = {}
        for it in subset:
            try:
                self._img_cache[it["path"]] = Path(it["path"]).read_bytes()
            except Exception as e:
                self._log(f"OCR-лаборатория: не прочитать {it['path']}: {e}")
        subset = [it for it in subset if it["path"] in self._img_cache]
        if not subset:
            messagebox.showerror("OCR-лаборатория",
                                 "Не удалось прочитать выбранные изображения.", parent=self)
            return

        self._busy = True
        self._search_stop = threading.Event()
        self._search_q = queue.Queue()
        self._search_res = queue.Queue()
        self._best_iid = None
        self._best_cand = None
        self._search_t0 = time.time()
        self.tree.delete(*self.tree.get_children())
        self._status(f"Авто-поиск: {threads} потоков · {len(subset)} изобр. · "
                     f"сначала базовая проверка, затем по одному параметру · "
                     f"цель {target * 100:.0f} % · лимит {limit or '∞'}")
        self.lbl_search.configure(text="загрузка модели и первые тесты…")

        for _ in range(threads):
            threading.Thread(target=self._search_worker, daemon=True).start()
        standing = load_ocr_profile()
        threading.Thread(target=self._search_controller,
                         args=(subset, base, standing, target, limit, threads),
                         daemon=True).start()

    def _stop_search(self):
        st = getattr(self, "_search_stop", None)
        if st is not None and not st.is_set():
            st.set()
            self._status("⏹ Останавливаю поиск — лучший найденный вариант будет сохранён…")

    def _search_worker(self):
        """Поток-исполнитель: забирает (вариант, картинка) и распознаёт."""
        stop = self._search_stop
        while not stop.is_set():
            try:
                task = self._search_q.get(timeout=0.2)
            except queue.Empty:
                continue
            if task is None or stop.is_set():
                break
            cid, prof, idx, data = task
            t0 = time.time()
            diag = {}
            try:
                text = _ocr_image_bytes(data, diag=diag, profile=prof)
            except Exception as e:
                text = ""
                diag["error"] = str(e)
            self._search_res.put((cid, idx, text, time.time() - t0, diag))

    def _paint_row(self, cand, best=False):
        """Перерисовать строку варианта (значения + подсветка лучшего)."""
        try:
            iid = cand.get("iid")
            if iid is None or not self.tree.exists(iid):
                return
            if cand.get("is_baseline"):
                name = "0 · текущий профиль (база)"
            else:
                name = f"#{cand.get('cid', 0) + 1} {cand['desc']}"
            if cand.get("partial"):
                name += f"  ⏳ {len(cand.get('scores') or {})}/{cand.get('n_images', 1)}"
            if best:
                name += "  ★ ЛУЧШИЙ"
            vals = (name, f"{cand.get('last_mean', 0.0) * 100:.1f} %",
                    f"{cand.get('last_cer', 0.0) * 100:.1f} %",
                    f"{cand.get('last_wer', 0.0) * 100:.1f} %",
                    f"{cand.get('last_dt', 0.0):.1f}", cand.get("chars", 0))
            self.tree.item(iid, values=vals, tags=("best",) if best else ())
        except Exception:
            pass

    def _search_row(self, cid, cand, best=False, mean=None, partial=False):
        """Строка результата: среднее по всем картинкам с эталоном."""
        scores = cand.get("scores") or {}
        cand["cid"] = cid
        cand["partial"] = partial
        if mean is None:
            mean = (sum(scores.values()) / len(scores)) if scores else cand.get("last_mean", 0.0)
        n = max(len(scores), 1)
        cand["last_mean"] = mean
        cand["last_cer"] = sum(cand["cer"].values()) / n if cand.get("cer") else 0.0
        cand["last_wer"] = sum(cand["wer"].values()) / n if cand.get("wer") else 0.0
        cand["last_dt"] = sum(cand["dt"].values()) if cand.get("dt") else 0.0
        try:
            iid = cand.get("iid")
            if iid is None or not self.tree.exists(iid):
                cand["iid"] = self.tree.insert("", "end", values=("",))
            self._paint_row(cand, best)
            if best:
                prev = getattr(self, "_best_cand", None)
                if prev is not None and prev is not cand:
                    self._paint_row(prev, False)
                self._best_cand = cand
                self._best_iid = cand["iid"]
                self.tree.see(cand["iid"])
        except Exception:
            pass

    def _apply_live_best(self, prof, mean, cid=None):
        """v1.49: новый лучший вариант сразу сохраняется и применяется везде.

        Профиль пишется в ocr_profile.json (его читает основной OCR при каждом
        изображении) и дублируется в config.json проекта — перезапуск не нужен.
        """
        try:
            if not self.v_apply_now.get():
                return
            p = copy.deepcopy(prof)
            p["name"] = f"live: {ocr_describe_profile(p)}"
            p["calibration"] = {
                "score": round(float(mean), 4),
                "updated": datetime.now().isoformat(timespec="seconds"),
                "live": True,
            }
            save_ocr_profile(p)
            self._mirror_to_config(p)
            self._profile_to_fields(p)
            self.lbl_profile.configure(text=f"профиль: live {mean * 100:.1f} %")
            self._log(f"⭐ Лучший вариант {mean * 100:.1f} % применён сразу — "
                      f"используется всем OCR (ocr_profile.json)")
        except Exception as e:
            get_logger().debug(f"live apply: {e}")

    def _search_progress(self, checks, variants, best):
        try:
            elapsed = int(time.time() - getattr(self, "_search_t0", time.time()))
            best_s = f"{best['mean'] * 100:.1f} %" if best else "—"
            self.lbl_search.configure(
                text=f"проверок: {checks} · вариантов: {variants} · лучший {best_s} · "
                     f"цель {self.v_target.get()} % · {elapsed // 60:02d}:{elapsed % 60:02d}")
        except Exception:
            pass

    def _search_controller(self, subset, base, standing, target, limit, threads):
        """v1.52: пошаговый подъём — за пробу двигаем ОДИН параметр.

        Сначала на всех картинках проверяется профиль, который сейчас стоит в
        программе (это планка). Дальше берём текущий лучший набор и слегка
        меняем в нём один параметр:

        * стало лучше — значение остаётся, следующий шаг идёт в ту же сторону
          (шаг при этом подрастает);
        * стало хуже — значение откатывается, проба повторяется в обратную
          сторону; если и там не лучше — переходим к следующему параметру.

        Применяется только то, что строго лучше планки (правило v1.51).
        """
        rng = random.Random()
        stop = self._search_stop
        n_imgs = len(subset)
        cands = {}
        inflight = 0
        next_cid = 1          # 0 — проверка текущего (стоящего) профиля
        created = 0           # созданные пробы (без базовой)
        checks = 0
        attempts = 0
        best = None
        baseline_done = False
        cur_prof = copy.deepcopy(standing)
        cur_mean = None
        active = None         # (cid, key): какая проба сейчас считается
        seen = set()
        seq = list(OCR_HILL_ORDER)
        pos = 0
        state = {k: {"dir": rng.choice((-1, 1)),
                     "step": ocr_hill_step_size(k),
                     "fails": 0} for k in seq}

        def _drop_key():
            nonlocal pos
            if not seq:
                return
            seq.pop(pos % len(seq))
            if seq:
                pos %= len(seq)
            else:
                pos = 0

        def _advance():
            nonlocal pos
            if seq:
                pos = (pos + 1) % len(seq)

        def _next_candidate():
            """Профиль следующей пробы: ровно один параметр на один шаг."""
            while seq:
                key = seq[pos % len(seq)]
                st = state[key]
                prof = ocr_step_param(cur_prof, key, st["dir"], st["step"])
                if prof is None:
                    # Упёрлись в границу — пробуем в обратную сторону.
                    st["dir"] *= -1
                    prof = ocr_step_param(cur_prof, key, st["dir"], st["step"])
                if prof is None or ocr_profile_fingerprint(prof) in seen:
                    _drop_key()
                    continue
                return key, prof
            return None, None

        def _finalize(cid, cand):
            nonlocal best, attempts, baseline_done, cur_prof, cur_mean, active
            cand["done"] = True
            mean = sum(cand["scores"].values()) / max(len(cand["scores"]), 1)

            if cid == 0:
                # Базовая проверка: это и есть текущий профиль программы.
                baseline_done = True
                cand["is_baseline"] = True
                cur_prof = copy.deepcopy(cand["prof"])
                cur_mean = mean
                best = {"mean": mean, "prof": copy.deepcopy(cand["prof"]),
                        "desc": cand["desc"], "cid": 0, "cand": cand}
                self.after(0, functools.partial(self._search_row, cid, cand, mean=mean))
                return False, mean

            attempts += 1
            key = active[1] if active and active[0] == cid else None
            active = None
            improved = cur_mean is not None and mean > cur_mean + 1e-9
            st = state.get(key) if key else None

            if improved:
                cur_prof = copy.deepcopy(cand["prof"])
                cur_mean = mean
                best = {"mean": mean, "prof": copy.deepcopy(cand["prof"]),
                        "desc": cand["desc"], "cid": cid, "cand": cand}
                if st is not None:
                    st["fails"] = 0
                    st["step"] = ocr_hill_grow(key, st["step"])
                    if key in ("median3", "paragraph", "engine"):
                        _drop_key()          # флаг/движок уже переключён — хватит
                self.after(0, functools.partial(
                    self._apply_live_best, copy.deepcopy(cand["prof"]), mean, cid))
            else:
                # Откат: cur_prof не меняется — найденное хуже не применяем.
                if st is not None:
                    st["dir"] *= -1
                    st["fails"] += 1
                    st["step"] = ocr_hill_shrink(key, st["step"])
                    if key in ("median3", "paragraph", "engine"):
                        _drop_key()          # переключение — уже и есть обратный ход
                    elif key in OCR_HILL_LISTS:
                        _advance()           # обратный ход вернёт текущее значение
                    elif st["fails"] >= 2:
                        st["fails"] = 0
                        if ocr_hill_exhausted(key, st["step"]):
                            _drop_key()
                        else:
                            _advance()

            self.after(0, functools.partial(
                self._search_row, cid, cand, best=improved, mean=mean))
            return improved, mean

        def _enqueue(cid, prof):
            nonlocal inflight
            for i in range(n_imgs):
                self._search_q.put((cid, prof, i,
                                    self._img_cache[subset[i]["path"]]))
                inflight += 1

        # ── планка: текущий профиль программы ──
        base_prof = copy.deepcopy(standing)
        base_prof["name"] = "текущий профиль (база)"
        cand0 = {"prof": base_prof, "desc": "текущий профиль (база)",
                 "scores": {}, "cer": {}, "wer": {}, "dt": {}, "chars": 0,
                 "idx_left": set(range(n_imgs)), "n_images": n_imgs,
                 "done": False, "iid": None, "is_baseline": True}
        cands[0] = cand0
        seen.add(ocr_profile_fingerprint(base_prof))
        _enqueue(0, base_prof)

        try:
            while not stop.is_set():
                # ── следующая проба ставится, только когда предыдущая посчитана ──
                if baseline_done and active is None:
                    if limit > 0 and created >= limit:
                        break
                    key, prof = _next_candidate()
                    if prof is None:
                        break                # все параметры исчерпаны
                    cid = next_cid
                    next_cid += 1
                    created += 1
                    desc = ocr_describe_profile(prof)
                    prof["name"] = f"поиск #{cid}: {desc}"
                    cand = {"prof": prof, "desc": desc, "scores": {}, "cer": {},
                            "wer": {}, "dt": {}, "chars": 0,
                            "idx_left": set(range(n_imgs)), "n_images": n_imgs,
                            "done": False, "iid": None}
                    cands[cid] = cand
                    seen.add(ocr_profile_fingerprint(prof))
                    active = (cid, key)
                    _enqueue(cid, prof)

                if inflight == 0:
                    continue

                try:
                    cid, idx, text, dt, diag = self._search_res.get(timeout=0.2)
                except queue.Empty:
                    continue
                inflight -= 1
                cand = cands.get(cid)
                if cand is None:
                    continue
                checks += 1

                ref = (subset[idx].get("ref") or "").strip()
                score = ocr_similarity(ref, text) if ref else 0.0
                cer, wer = ocr_error_rates(ref, text) if ref else (0.0, 0.0)
                cand["scores"][idx] = score
                cand["cer"][idx] = cer
                cand["wer"][idx] = wer
                cand["dt"][idx] = dt
                cand["chars"] = cand.get("chars", 0) + len(text or "")
                cand["idx_left"].discard(idx)

                if not cand["done"]:
                    if cand["idx_left"]:
                        # промежуточное среднее по уже проверенным картинкам
                        self.after(0, functools.partial(
                            self._search_row, cid, cand, partial=True))
                    else:
                        _is_best, mean = _finalize(cid, cand)
                        self.after(0, lambda: self._search_progress(checks, next_cid, best))
                        if mean >= target:
                            stop.set()
                            break
                self.after(0, lambda: self._search_progress(checks, next_cid, best))
        except Exception as e:
            try:
                self.after(0, lambda err=str(e): self._error(err))
            except Exception:
                pass
        finally:
            try:
                self.after(0, lambda: self._search_finished(best, attempts, n_imgs))
            except Exception:
                pass

    def _sort_search_rows(self):
        """v1.50: по завершении — лучшие средние сверху, незавершённые внизу."""
        try:
            rows = []
            for iid in self.tree.get_children():
                vals = self.tree.item(iid, "values")
                name = str(vals[0]) if vals else ""
                try:
                    score = float(str(vals[1]).replace("%", "").strip())
                except Exception:
                    score = -1.0
                rows.append((-1.0 if "⏳" in name else score, iid))
            rows.sort(key=lambda t: t[0], reverse=True)
            for idx, (_score, iid) in enumerate(rows):
                self.tree.move(iid, "", idx)
        except Exception:
            pass

    def _search_finished(self, best, attempts, images):
        self._busy = False
        self._sort_search_rows()
        if best is None:
            self._status(f"Поиск завершён: {attempts} тестов, лучший вариант не найден")
            return
        if best.get("cid") == 0:
            # Текущий профиль оказался лучше всех найденных — не трогаем его.
            self._status(f"Текущий профиль лучше всех найденных: "
                         f"{best['mean'] * 100:.1f} % ({attempts} тестов) — оставлен без изменений")
            self._log(f"🧪 Авто-поиск OCR: текущий профиль лучше найденных "
                      f"({best['mean'] * 100:.1f} %, {attempts} тестов) — параметры не изменены")
            try:
                if self.winfo_exists():
                    messagebox.showinfo(
                        "Авто-поиск завершён",
                        f"Текущий профиль показал лучшее среднее: {best['mean'] * 100:.1f} %.\n"
                        f"Проверено вариантов: {attempts}.\n\n"
                        f"Ни один найденный вариант не лучше — параметры оставлены как есть.",
                        parent=self)
            except Exception:
                pass
            return
        try:
            prof = copy.deepcopy(best["prof"])
            prof["name"] = f"auto: {best['desc']}"
            prof["calibration"] = {
                "score": round(best["mean"], 4),
                "images": images,
                "attempts": attempts,
                "updated": datetime.now().isoformat(timespec="seconds"),
            }
            path = save_ocr_profile(prof)
            self._mirror_to_config(prof)
            self._profile_to_fields(prof)
            self.lbl_profile.configure(text=f"профиль: {prof['name']}")
            self._status(f"★ Лучший вариант: {best['mean'] * 100:.1f} % · "
                         f"{attempts} тестов · сохранён в {path.name}")
            self._log(f"🧪 Авто-поиск OCR: лучший {best['mean'] * 100:.1f} % за {attempts} тестов "
                      f"({best['desc']}) — сохранён в {path.name}")
            if self.winfo_exists():
                messagebox.showinfo(
                    "Авто-поиск завершён",
                    f"Лучший вариант: {best['mean'] * 100:.1f} %\n"
                    f"Проверено вариантов: {attempts}\n\n{best['desc']}\n\n"
                    f"Профиль сохранён в {path.name} и уже применяется парсером.\n"
                    f"Вернуть заводские параметры — «↺ Профиль по умолчанию».",
                    parent=self)
        except Exception as e:
            get_logger().debug(f"search finish: {e}")
            self._status(f"Поиск завершён, но профиль не сохранён: {e}")

    def _start_worker(self, items, variants, quick=False, auto=False):
        if self._busy:
            messagebox.showinfo("OCR-лаборатория", "Распознавание уже идёт.", parent=self)
            return
        self._busy = True
        self._live_best = -1.0
        self.tree.delete(*self.tree.get_children())
        threading.Thread(target=self._worker,
                         args=(list(items), list(variants), quick, auto),
                         daemon=True).start()

    def _worker(self, items, variants, quick, auto):
        total = len(items) * len(variants)
        results = []   # (item_path, variant_name, text, score, dt, chars)
        k = 0
        try:
            for it in items:
                try:
                    data = Path(it["path"]).read_bytes()
                except Exception as e:
                    self._ui_status(f"не прочитать {it['path']}: {e}")
                    continue
                for name, prof in variants:
                    k += 1
                    self._ui_status(f"[{k}/{total}] {name} · {Path(it['path']).name}")
                    t0 = time.time()
                    diag = {}
                    try:
                        text = _ocr_image_bytes(data, diag=diag, profile=prof)
                    except Exception as e:
                        text = ""
                        diag["error"] = str(e)
                    dt = time.time() - t0
                    ref = (it.get("ref") or "").strip()
                    if ref:
                        score = ocr_similarity(ref, text)
                        cer, wer = ocr_error_rates(ref, text)
                    else:
                        score, cer, wer = None, None, None
                    results.append((it["path"], name, text, score, dt, len(text),
                                    diag, cer, wer))
                    if not auto:
                        self._ui_live_row(name, text, score, dt, len(text), cer, wer)
                    self._ui_status(f"[{k}/{total}] {name}: "
                                    + (f"{score * 100:.1f} %" if score is not None else f"{len(text)} симв.")
                                    + f" за {dt:.1f} с")
            self.after(0, lambda: self._finish(results, variants, auto))
        except Exception as e:
            self.after(0, lambda err=str(e): self._error(err))
        finally:
            self._busy = False

    def _error(self, msg):
        self._status(f"Ошибка: {msg}")
        messagebox.showerror("OCR-лаборатория", msg, parent=self)

    def _finish(self, results, variants, auto):
        self._results = results
        self.tree.delete(*self.tree.get_children())

        # Диагностика: ни один вариант не дал текста (нет движка / битые картинки)
        if results and not any((r[2] or "").strip() for r in results):
            errs = [r[6].get("error") for r in results
                    if len(r) > 6 and isinstance(r[6], dict) and r[6].get("error")]
            tail = f" ({errs[0]})" if errs else ""
            self._status("Текст не распознан ни одним вариантом — проверьте, что установлены "
                         f"EasyOCR/Tesseract{tail}")

        if auto:
            # Средняя точность по вариантам (только изображения с эталоном)
            ranked = ocr_aggregate_scores(results)
            for r in ranked:
                self.tree.insert("", "end", values=(
                    r["name"], f"{r['score'] * 100:.1f} %",
                    f"{r['cer'] * 100:.1f} %", f"{r['wer'] * 100:.1f} %",
                    f"{r['time']:.1f}", r["chars"]))
            if not ranked:
                self._status("Не удалось посчитать точность — проверьте эталоны.")
                return
            best_name = ranked[0]["name"]
            best_mean = ranked[0]["score"]
            best_n = ranked[0]["n"]
            self.tree.selection_set(self.tree.get_children()[0])
            self._status(f"Лучший вариант: {best_name} — {best_mean * 100:.1f} % "
                         f"на {best_n} изобр.")
            # Автоматически применяем лучший способ — пользователю не нужно
            # ничего выбирать вручную (вернуть заводские значения можно кнопкой «↺»).
            prof = copy.deepcopy(self._last_variants.get(best_name) or self._profile_from_fields())
            prof["name"] = f"auto: {best_name}"
            prof["calibration"] = {"score": round(best_mean, 4),
                                   "images": best_n,
                                   "updated": datetime.now().isoformat(timespec="seconds")}
            path = save_ocr_profile(prof)
            self._mirror_to_config(prof)
            self._profile_to_fields(prof)
            self.lbl_profile.configure(text=f"профиль: auto ({path.name})")
            self._log(f"🧪 OCR-калибровка: выбран «{best_name}» "
                      f"({best_mean * 100:.1f} %, {best_n} изобр.) — сохранён в {path.name}")
            messagebox.showinfo(
                "Авто-калибровка",
                f"Лучший способ:\n{best_name}\nТочность: {best_mean * 100:.1f} %\n\n"
                f"Профиль сохранён в {path.name} и уже применяется парсером.\n"
                f"Вернуть заводские параметры — кнопка «↺ Профиль по умолчанию».",
                parent=self)
            return

        # Один снимок: таблица вариантов + лучший текст
        ranked = sorted(results, key=lambda r: (r[3] is not None, r[3] or 0.0, r[5]), reverse=True)
        for _path, name, _text, score, dt, chars, _diag, cer, wer in ranked:
            self.tree.insert("", "end", values=(
                name,
                f"{score * 100:.1f} %" if score is not None else "—",
                f"{cer * 100:.1f} %" if cer is not None else "—",
                f"{wer * 100:.1f} %" if wer is not None else "—",
                f"{dt:.1f}", chars))
        if ranked and self.idx >= 0:
            best = ranked[0]
            self.items[self.idx]["best"] = best[2]
            self.txt_best.delete("1.0", "end")
            self.txt_best.insert("1.0", best[2])
            if self.tree.get_children():
                self.tree.selection_set(self.tree.get_children()[0])
            if best[3] is not None:
                self._status(f"Лучший вариант: {best[1]} — {best[3] * 100:.1f} %")
            else:
                self._status(f"Готово: {len(ranked)} вариантов, эталон не задан — точность не считается")

    def _show_variant_text(self, _evt=None):
        """Двойной клик по строке — показать текст этого варианта справа."""
        sel = self.tree.selection()
        if not sel:
            return
        name = str(self.tree.item(sel[0], "values")[0])
        for row in self._results:
            if len(row) < 7:
                continue
            _path, vname, text, score = row[0], row[1], row[2], row[3]
            if vname == name:
                self.txt_best.delete("1.0", "end")
                self.txt_best.insert("1.0", text)
                if score is not None:
                    cer = row[7] if len(row) > 7 else None
                    wer = row[8] if len(row) > 8 else None
                    tail = f" · CER {cer * 100:.1f} % · WER {wer * 100:.1f} %" if cer is not None else ""
                    self._status(f"Показан вариант «{name}» — {score * 100:.1f} %{tail}")
                else:
                    self._status(f"Показан вариант «{name}» — {len(text)} символов")
                return

    def apply_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("OCR-лаборатория",
                                "Выберите строку с вариантом в таблице результатов.", parent=self)
            return
        name = str(self.tree.item(sel[0], "values")[0])
        prof = self._last_variants.get(name)
        if not prof:
            messagebox.showinfo("OCR-лаборатория",
                                "Этот вариант не сохранён в списке. Нажмите «Тест с этими параметрами» "
                                "или сохраните параметры как профиль.", parent=self)
            return
        prof = copy.deepcopy(prof)
        prof["name"] = f"выбран: {name}"
        path = save_ocr_profile(prof)
        self._mirror_to_config(prof)
        self.lbl_profile.configure(text=f"профиль: {prof['name']} ({path.name})")
        self._status(f"Профиль сохранён: {path.name}")
        self._log(f"💾 Профиль OCR: «{name}» сохранён в {path.name}")

    # ── мелочи ────────────────────────────────────────────────────────────
    def _status(self, text):
        self.lbl_status.configure(text=text)

    def _ui_status(self, text):
        try:
            self.after(0, lambda: self.lbl_status.configure(text=text))
        except Exception:
            pass

    def _ui_live_row(self, name, text, score, dt, chars, cer=None, wer=None):
        """v1.47: строка результата появляется сразу после варианта (не в конце)."""
        def _do():
            try:
                self.tree.insert("", "end", values=(
                    name, f"{score * 100:.1f} %" if score is not None else "—",
                    f"{cer * 100:.1f} %" if cer is not None else "—",
                    f"{wer * 100:.1f} %" if wer is not None else "—",
                    f"{dt:.1f}", chars))
                if text and (score is None or score > getattr(self, "_live_best", -1.0)):
                    if score is not None:
                        self._live_best = score
                    self.txt_best.delete("1.0", "end")
                    self.txt_best.insert("1.0", text)
            except Exception:
                pass
        try:
            self.after(0, _do)
        except Exception:
            pass

    def _log(self, msg):
        try:
            if self.app and hasattr(self.app, "_log"):
                self.app._log(msg, "info")
        except Exception:
            pass

    def _mirror_to_config(self, prof):
        """v1.47: профиль дублируется в config.json проекта (ключ ocr_profile)."""
        try:
            if self.app is not None and hasattr(self.app, "project"):
                self.app.project.save_config({"ocr_profile": copy.deepcopy(prof)})
        except Exception as e:
            get_logger().debug(f"ocr_profile → config.json: {e}")

    def _on_close(self):
        if getattr(self, "_search_stop", None) is not None:
            self._search_stop.set()
        self._save_current_ref()
        self._save_refs()
        try:
            if self.app:
                self.app._ocr_lab = None
        except Exception:
            pass
        self.destroy()


class SpeedWindow(tk.Toplevel):
    """v1.52: отдельное окно настройки скорости для всех этапов."""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("⏱ Скорость — паузы и адаптивный режим")
        self.configure(bg=C["bg"])
        self.geometry("640x600")
        self.resizable(False, False)
        try:
            self.transient(app)
        except Exception:
            pass
        cfg = dict(app._speed_cfg)
        self.vars = {}
        self.v_adaptive = tk.BooleanVar(value=bool(cfg.get("adaptive", True)))
        self.v_step = tk.StringVar(value=f"{cfg.get('adaptive_step', 0.05) * 100:g}")
        self.v_backoff = tk.StringVar(value=f"{cfg.get('adaptive_backoff', 0.15) * 100:g}")
        self.v_okrun = tk.StringVar(value=str(cfg.get("adaptive_ok_run", 10)))
        self.v_now = tk.StringVar(value="")
        self._build(cfg)
        try:
            self.grab_set()
        except Exception:
            pass
        self.after(500, self._tick)

    # ── построение ────────────────────────────────────────────
    def _entry(self, parent, key, cfg, width=6):
        val = cfg.get(key, 0)
        text = f"{val:g}" if isinstance(val, (int, float)) else str(val)
        var = tk.StringVar(value=text)
        self.vars[key] = var
        tk.Entry(parent, textvariable=var, width=width, bg=C["entry"], fg=C["text"],
                 insertbackground=C["text"], relief="flat", justify="center",
                 font=("Segoe UI", 9)).pack(side="left", padx=2)

    def _pair(self, parent, label, key_min, key_max, cfg, hint=""):
        f = tk.Frame(parent, bg=C["panel"])
        f.pack(fill="x", padx=10, pady=3)
        tk.Label(f, text=label, width=30, anchor="w", bg=C["panel"], fg=C["text"],
                 font=("Segoe UI", 9)).pack(side="left")
        self._entry(f, key_min, cfg)
        tk.Label(f, text="—", bg=C["panel"], fg=C["sub"]).pack(side="left")
        self._entry(f, key_max, cfg)
        if hint:
            tk.Label(f, text=hint, bg=C["panel"], fg=C["sub"],
                     font=("Segoe UI", 8)).pack(side="left", padx=8)

    def _build(self, cfg):
        tk.Label(self, text="Скорость работы с форумом", bg=C["bg"], fg=C["accent"],
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=12, pady=(10, 0))
        tk.Label(self, text="Одна настройка на всё: Этапы 2 и 3, выборочный парсер, загрузка тем.",
                 bg=C["bg"], fg=C["sub"], font=("Segoe UI", 8)).pack(anchor="w", padx=12)

        p1 = tk.LabelFrame(self, text=" Паузы, секунды (от — до; 0 = без паузы) ",
                           bg=C["panel"], fg=C["accent"], bd=1, relief="groove",
                           font=("Segoe UI", 9, "bold"), padx=6, pady=4)
        p1.pack(fill="x", padx=12, pady=(8, 4))
        self._pair(p1, "Перед каждым запросом к форуму", "request_min", "request_max", cfg,
                   "общий темп")
        self._pair(p1, "Между страницами раздела", "page_min", "page_max", cfg,
                   "листание /page-N")
        self._pair(p1, "Между разделами (Этап 2)", "topic_min", "topic_max", cfg,
                   "переход к следующему разделу")

        p2 = tk.LabelFrame(self, text=" Адаптивный режим ",
                           bg=C["panel"], fg=C["accent"], bd=1, relief="groove",
                           font=("Segoe UI", 9, "bold"), padx=6, pady=4)
        p2.pack(fill="x", padx=12, pady=4)
        tk.Checkbutton(p2, text="Искать максимальный безопасный темп автоматически",
                       variable=self.v_adaptive, bg=C["panel"], fg=C["text"],
                       activebackground=C["panel"], selectcolor=C["entry"],
                       font=("Segoe UI", 9)).pack(anchor="w", padx=6, pady=2)
        tk.Label(p2, text="Пока форум не блокирует — пауза постепенно уменьшается; "
                          "при блокировке слегка откатывается назад.",
                 bg=C["panel"], fg=C["sub"], font=("Segoe UI", 8),
                 wraplength=560, justify="left").pack(anchor="w", padx=6)

        f1 = tk.Frame(p2, bg=C["panel"])
        f1.pack(fill="x", padx=10, pady=(4, 2))
        tk.Label(f1, text="Ускорение за серию успехов, %", width=30, anchor="w",
                 bg=C["panel"], fg=C["text"], font=("Segoe UI", 9)).pack(side="left")
        tk.Entry(f1, textvariable=self.v_step, width=6, bg=C["entry"], fg=C["text"],
                 insertbackground=C["text"], relief="flat", justify="center",
                 font=("Segoe UI", 9)).pack(side="left", padx=2)
        tk.Label(f1, text="успехов подряд:", width=16, anchor="w", bg=C["panel"],
                 fg=C["sub"], font=("Segoe UI", 8)).pack(side="left", padx=(10, 2))
        tk.Entry(f1, textvariable=self.v_okrun, width=5, bg=C["entry"], fg=C["text"],
                 insertbackground=C["text"], relief="flat", justify="center",
                 font=("Segoe UI", 9)).pack(side="left", padx=2)

        f2 = tk.Frame(p2, bg=C["panel"])
        f2.pack(fill="x", padx=10, pady=(0, 4))
        tk.Label(f2, text="Откат при блокировке, %", width=30, anchor="w",
                 bg=C["panel"], fg=C["text"], font=("Segoe UI", 9)).pack(side="left")
        tk.Entry(f2, textvariable=self.v_backoff, width=6, bg=C["entry"], fg=C["text"],
                 insertbackground=C["text"], relief="flat", justify="center",
                 font=("Segoe UI", 9)).pack(side="left", padx=2)
        tk.Label(f2, text="пауза делится на 100 и умножается на (1 + %/100)",
                 bg=C["panel"], fg=C["sub"], font=("Segoe UI", 8)).pack(side="left", padx=8)

        tk.Label(self, textvariable=self.v_now, bg=C["bg"], fg=C["green"],
                 font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=14, pady=(6, 0))

        btns = tk.Frame(self, bg=C["bg"])
        btns.pack(fill="x", padx=12, pady=10)
        for text, cmd, color in (("Применить", self._apply, C["green"]),
                                 ("Сброс к безопасным", self._reset, C["orange"]),
                                 ("Закрыть", self._close, C["red"])):
            tk.Button(btns, text=text, command=cmd, bg=color, fg=C["text"],
                      relief="flat", bd=0, padx=12, pady=4,
                      font=("Segoe UI", 9, "bold"), cursor="hand2").pack(side="left", padx=4)

        tk.Label(self, text="Потоки (Глобальные настройки) влияют только на Этап 3 — "
                            "параллельный парсинг тем. Этап 2 идёт последовательно: "
                            "его скорость задаётся паузами выше.",
                 bg=C["bg"], fg=C["sub"], font=("Segoe UI", 8), wraplength=600,
                 justify="left").pack(anchor="w", padx=12)

    # ── действия ──────────────────────────────────────────────
    def _fill(self, cfg):
        for key, var in self.vars.items():
            val = cfg.get(key)
            if isinstance(val, (int, float)):
                var.set(f"{val:g}")
        self.v_adaptive.set(bool(cfg.get("adaptive")))
        self.v_step.set(f"{cfg.get('adaptive_step', 0.05) * 100:g}")
        self.v_backoff.set(f"{cfg.get('adaptive_backoff', 0.15) * 100:g}")
        self.v_okrun.set(str(cfg.get("adaptive_ok_run", 10)))

    def _collect(self):
        raw = {k: v.get() for k, v in self.vars.items()}
        raw["adaptive"] = bool(self.v_adaptive.get())
        try:
            raw["adaptive_step"] = float(str(self.v_step.get()).replace(",", ".")) / 100.0
        except Exception:
            pass
        try:
            raw["adaptive_backoff"] = float(str(self.v_backoff.get()).replace(",", ".")) / 100.0
        except Exception:
            pass
        try:
            raw["adaptive_ok_run"] = int(float(str(self.v_okrun.get()).replace(",", ".")))
        except Exception:
            pass
        return raw

    def _apply(self):
        cfg = self.app._set_speed(self._collect())
        self._fill(cfg)

    def _reset(self):
        cfg = self.app._set_speed(dict(SPEED_DEFAULTS))
        self._fill(cfg)

    def _close(self):
        try:
            self.grab_release()
        except Exception:
            pass
        try:
            self.app._speed_win = None
        except Exception:
            pass
        self.destroy()

    def _tick(self):
        try:
            rate = self.app.http._rate
            state = "ВКЛ" if SPEED.get("adaptive") else "ВЫКЛ"
            self.v_now.set(f"Сейчас: пауза {rate.interval():.2f} с  ·  "
                           f"×{rate.multiplier():.2f} к минимуму  ·  адаптив {state}")
        except Exception:
            pass
        try:
            self.after(700, self._tick)
        except Exception:
            pass


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Форум-Менеджер {PARSER_VERSION}")
        self.geometry("1400x900")
        self.minsize(1000, 640)
        self.configure(bg=C["bg"])

        self.http = HttpClient()
        self.http.cookie_harvester = self._harvest_browser_cookies
        self.http.cookies_persister = self._persist_harvested_cookies
        self.http.browser_ensurer = self._ensure_fetch_browser
        self.executor = ThreadPoolExecutor(max_workers=MAX_WORKERS)
        self.project = Project(FORUM_BASE_URL)

        # v1.52: единые настройки скорости (окно «⏱ Скорость»)
        try:
            self._cfg_initial = self.project.load_config()
        except Exception:
            self._cfg_initial = {}
        _raw_speed = dict(self._cfg_initial.get("speed") or {})
        if not _raw_speed:
            # совместимость: старые поля «Пауза перед запросом»
            if self._cfg_initial.get("request_delay_min") is not None:
                _raw_speed["request_min"] = self._cfg_initial.get("request_delay_min")
            if self._cfg_initial.get("request_delay_max") is not None:
                _raw_speed["request_max"] = self._cfg_initial.get("request_delay_max")
        self._speed_cfg = apply_speed_raw(_raw_speed)
        self.http.apply_speed(self._speed_cfg)
        self.v_delay_min = tk.StringVar(value=f"{self._speed_cfg['request_min']:g}")
        self.v_delay_max = tk.StringVar(value=f"{self._speed_cfg['request_max']:g}")
        self.v_speed_info = tk.StringVar(value=self._speed_summary(self._speed_cfg))
        self._speed_win = None

        # v1.47: профиль OCR мог сохраниться в config.json — переносим в файл движка
        try:
            if not ocr_profile_path().is_file():
                _cfg_prof = self.project.load_config().get("ocr_profile")
                if isinstance(_cfg_prof, dict) and _cfg_prof:
                    save_ocr_profile(_cfg_prof)
        except Exception:
            pass

        self.nodes = []
        self._scanner = None
        self._login_browser = None
        self._fetch_browser = None
        self._fetch_browser_lock = threading.Lock()
        self._running = False
        self._logged_in = False
        self._abort = threading.Event()
        self.http.abort_event = self._abort  # v1.21: «Стоп» прерывает и паузы рубильника
        self._checks = {}
        self._nmap = {}
        self._depths = {}
        self._thread_map = {}
        self._thread_checks = {}
        self._history = {"topics": {}}
        self._history_lock = threading.Lock()
        self._history_loaded_for = None
        self._sel_url = None
        self._show_debug = tk.BooleanVar(value=True)
        self._emitter = None
        cfg = self.project.load_config()
        self._prompt_path = str(cfg.get("prompt_path") or "").strip()
        self._topic_filters = cfg.get("topic_filters", [])
        self._abbreviations = cfg.get("abbreviations", {})
        self._telegraph = cfg.get("telegraph_replacements", {})
        self.v_fast = tk.BooleanVar(value=bool(cfg.get("fast_path_enabled", FAST_PATH_ENABLED_DEFAULT)))
        self.v_fast.trace_add("write", lambda *_: self._on_fast_toggle())
        self.http.fast_enabled = self.v_fast.get()
        # v1.30: режим Этапа 3 (веб-парсер форума или чтение существующих .json)
        saved_s3 = str(cfg.get("stage3_mode", STAGE3_MODE_WEB) or STAGE3_MODE_WEB).strip().lower()
        if saved_s3 not in (STAGE3_MODE_WEB, STAGE3_MODE_JSON):
            saved_s3 = STAGE3_MODE_WEB
        self.v_stage3_mode = tk.StringVar(value=saved_s3)
        self.v_stage3_mode.trace_add("write", lambda *_: self._on_stage3_mode_change())
        node_kw = cfg.get("auto_check_section_keywords", [])
        thread_kw = cfg.get("auto_check_thread_keywords", [])
        thread_ex = cfg.get("auto_check_thread_exclude", [])
        set_autocheck_keywords(node_kw, thread_kw, thread_ex)
        try:
            self._workers_n = max(1, min(64, int(cfg.get("workers", MAX_WORKERS))))
        except Exception:
            self._workers_n = MAX_WORKERS
        if self._workers_n != MAX_WORKERS:
            try:
                _old_ex = self.executor
                self.executor = ThreadPoolExecutor(max_workers=self._workers_n)
                _old_ex.shutdown(wait=False)
            except Exception:
                pass
        if not cfg.get("abbreviations"):
            self.project.save_config({"abbreviations": {}})
        if not cfg.get("telegraph_replacements"):
            self.project.save_config({"telegraph_replacements": {}})
        if not cfg.get("auto_check_section_keywords"):
            self.project.save_config({"auto_check_section_keywords": ["ОБРАЩЕНИЕ О ДАЧЕ РАЗЪЯСНЕНИЙ"]})
        if not cfg.get("auto_check_thread_keywords"):
            self.project.save_config({"auto_check_thread_keywords": ["ОБРАЩЕНИЕ О ДАЧЕ РАЗЪЯСНЕНИЙ"]})
        if not cfg.get("topic_filters"):
            self.project.save_config({"topic_filters": []})
        if "fast_path_enabled" not in cfg:
            self.project.save_config({"fast_path_enabled": FAST_PATH_ENABLED_DEFAULT})
        self._build()
        self._chain = None
        self._enable_global_copy()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._update_login_indicator()
        self.after(300, self._auto_load_state)
        self.after(2000, self._poll_transport_stats)
        self.after(600, self._update_history_badge)

    def _build(self):
        self._build_topbar()
        self._build_main()
        self._build_statusbar()

    def _mk_btn(self, parent, text, cmd, color, small=False):
        fs = 8 if small else 9
        pd = (5, 2) if small else (10, 4)
        return tk.Button(parent, text=text, command=cmd,
                          bg=color, fg="white", activebackground=color,
                          font=("Segoe UI", fs, "bold"), relief="flat",
                          cursor="hand2", padx=pd[0], pady=pd[1])

    def _server_dir_names(self, server_nodes):
        name_counts = {}

        for sn in server_nodes:
            base_dir = safe_name(sn.title) or "server"
            name_counts[base_dir] = name_counts.get(base_dir, 0) + 1

        used_server_dirs = set()
        result = {}

        for sn in server_nodes:
            base_dir = safe_name(sn.title) or "server"
            dir_name = base_dir

            if name_counts.get(base_dir, 0) > 1:
                digest = hashlib.md5((sn.url or sn.title or "").encode("utf-8")).hexdigest()[:8]
                dir_name = f"{base_dir}_{digest}"

                counter = 1
                while dir_name in used_server_dirs:
                    counter += 1
                    dir_name = f"{base_dir}_{digest}_{counter}"
            else:
                counter = 1
                while dir_name in used_server_dirs:
                    counter += 1
                    dir_name = f"{base_dir}_{counter}"

            used_server_dirs.add(dir_name)
            result[id(sn)] = dir_name

        return result

    def _uncheck_threads_by_url(self, urls_to_uncheck):
        urls_set = set(urls_to_uncheck)
        changed = False
        for thr_iid, thr in self._thread_map.items():
            norm_url = norm_thread_url(thr.get('url', ''))
            if norm_url not in urls_set:
                continue
            var = self._thread_checks.get(thr_iid)
            if var is None:
                continue
            if not var.get():
                continue
            var.set(False)
            changed = True
            try:
                vals = list(self.tree.item(thr_iid, "values"))
                vals[0] = "☐"
                self.tree.item(thr_iid, values=vals)
            except Exception:
                pass
            parent_iid = self.tree.parent(thr_iid)
            node = self._nmap.get(parent_iid)
            if node:
                node.thread_checks[thr.get('url', '')] = False
        if changed:
            self._propagate_thread_selection()
            self._save_state()
            self._log(f"⏭ Снято чекбоксов с тем (дата до фильтра): {len(urls_set)}", "warn")

    def _enable_global_copy(self):
        """v1.27: Ctrl+C копирует из любого текстового виджета во всех окнах."""
        for pat in ("<Control-c>", "<Control-C>", "<Control-Insert>",
                    "<Control-Cyrillic_es>", "<Control-Cyrillic_ES>"):
            try:
                self.bind_all(pat, self._global_copy)
            except Exception:
                pass

    def _global_copy(self, event):
        """v1.27: копирование из виджета в фокусе; без выделения — всё содержимое."""
        try:
            w = event.widget
            cls = w.winfo_class()
        except Exception:
            return None
        try:
            text = None
            if cls == "Text":
                try:
                    text = w.get("sel.first", "sel.last") if w.tag_ranges("sel") else w.get("1.0", "end-1c")
                except Exception:
                    text = None
            elif cls in ("Entry", "Spinbox", "TEntry", "TSpinbox", "TCombobox", "Combobox"):
                try:
                    text = w.selection_get() if w.selection_present() else w.get()
                except Exception:
                    try:
                        text = w.get()
                    except Exception:
                        text = None
            elif cls == "Listbox":
                try:
                    sel = w.curselection()
                    idxs = sel if sel else range(w.size())
                    text = "\n".join(str(w.get(i)) for i in idxs)
                except Exception:
                    text = None
            elif cls == "Treeview":
                try:
                    lines = []
                    for iid in (w.selection() or ()):
                        try:
                            item = w.item(iid)
                            cells = [item.get("text", "")] + list(item.get("values", ()))
                            lines.append("\t".join(str(c) for c in cells if str(c) != ""))
                        except Exception:
                            continue
                    text = "\n".join(lines) if lines else None
                except Exception:
                    text = None
            else:
                return None
            if not text:
                return None
            self.clipboard_clear()
            self.clipboard_append(text)
            return "break"
        except Exception:
            return None

    def _build_topbar(self):
        outer = tk.Frame(self, bg=C["panel"])
        outer.pack(fill="x")

        bar = tk.Frame(outer, bg=C["panel"], pady=6, padx=10)
        bar.pack(fill="x")

        tk.Label(bar, text="Форум:", bg=C["panel"], fg=C["sub"], font=("Segoe UI", 9)).pack(side="left")
        tk.Label(bar, text=FORUM_HOST, bg=C["panel"], fg=C["yellow"], font=("Segoe UI", 10, "bold")).pack(side="left", padx=(4, 14))

        self.v_auth = tk.StringVar(value="🔒 Не авторизован")
        self.lbl_auth = tk.Label(bar, textvariable=self.v_auth, bg=C["panel"], fg=C["red"],
                                 font=("Segoe UI", 9, "bold"))
        self.lbl_auth.pack(side="left", padx=(0, 14))

        self.v_transport = tk.StringVar(value="⚡ cookies")
        self.lbl_transport = tk.Label(bar, textvariable=self.v_transport, bg=C["panel"], fg=C["green"],
                                      font=("Segoe UI", 8, "bold"))
        self.lbl_transport.pack(side="left", padx=(0, 14))

        self.btn_login = self._mk_btn(bar, "🔑 Войти", self._do_login, C["orange"])
        self.btn_check_cookies = self._mk_btn(bar, "🍪 Проверить cookies", self._check_fast_session_click, C["green"])
        self.btn_scan = self._mk_btn(bar, "🔍 Сканировать", self._do_scan, C["accent"])
        self.btn_stop = self._mk_btn(bar, "⏹ Стоп", self._do_stop, C["red"])
        self.btn_load = self._mk_btn(bar, "💾 Загрузить", self._do_load, C["accent2"])
        self.btn_reset_profile = self._mk_btn(bar, "🧹 Сброс профиля", self._reset_browser_profile, C["red"])
        self.btn_reset_profile.pack(side="left", padx=3)
        self.btn_keywords = self._mk_btn(bar, "🔑 Ключевые слова", self._open_keyword_config, C["accent2"])
        self.btn_keywords.pack(side="left", padx=3)
        self.btn_topic_filter = self._mk_btn(bar, "🔍 Фильтр тем", self._open_topic_filter, C["accent2"])
        self.btn_topic_filter.pack(side="left", padx=3)

        for b in (self.btn_login, self.btn_check_cookies, self.btn_scan, self.btn_stop, self.btn_load):
            b.pack(side="left", padx=3)
        self.btn_stop.config(state="disabled")

        bar2 = tk.Frame(outer, bg=C["panel"], pady=8, padx=10)
        bar2.pack(fill="x")

        self.btn_mark_general = self._mk_btn(bar2, "📜 Общие правила",
                                             lambda: self._mark_selected("general"), C["accent2"])
        self.btn_mark_server = self._mk_btn(bar2, "🖥 Сервер",
                                            lambda: self._mark_selected("server"), C["accent"])
        self.btn_unmark = self._mk_btn(bar2, "🚫 Снять пометку",
                                       lambda: self._mark_selected(None), C["red"])
        self.btn_selective = self._mk_btn(bar2, "🎯 Выборочный парсер",
                                          self._show_selective_parser, C["purple"])
        self.btn_history = self._mk_btn(bar2, "📜 История",
                                        self._show_history, C["accent2"])
        self.btn_ocr_lab = self._mk_btn(bar2, "🔬 OCR-лаборатория",
                                        self._show_ocr_lab, C["green"])
        for b in (self.btn_mark_general, self.btn_mark_server,
                  self.btn_unmark, self.btn_selective, self.btn_history,
                  self.btn_ocr_lab):
            b.pack(side="left", padx=3)

        self.v_marks_info = tk.StringVar(value="📜 Общие: 0   🖥 Сервер: 0")
        tk.Label(bar2, textvariable=self.v_marks_info, bg=C["panel"], fg=C["sub"], font=("Segoe UI", 9)).pack(side="right", padx=10)

        # v1.27: единый конвейер вместо разрозненных кнопок.
        # Правка: только Этапы 2–3; «Ключевые слова» — отдельный фильтр,
        # а Этап 1 («Сканировать» + ручные пометки) в конвейер не входит.
        bar3 = tk.LabelFrame(outer, text="Конвейер", bg=C["panel"], fg=C["accent"],
                             font=("Segoe UI", 9, "bold"), pady=6, padx=10)
        bar3.pack(fill="x")
        self.btn_stage2 = self._mk_btn(bar3, "Этап 2: Сканировать выбранные",
                                       self._do_scan_deep, C["orange"])
        self.btn_stage3 = self._mk_btn(bar3, "Этап 3: Сформировать документы",
                                       self._do_generate, C["green"])
        self.btn_stage4 = self._mk_btn(bar3, "Этап 4: PDF и зашифровать",
                                       self._do_stage4_pdf_encrypt, C["purple"])
        self.btn_run_all = self._mk_btn(bar3, "▶ Выполнить всё (2→3)",
                                        self._do_run_all, C["accent"])
        for b in (self.btn_stage2, self.btn_stage3, self.btn_stage4,
                  self.btn_run_all):
            b.pack(side="left", padx=3)

        # v1.30: Селектор режима Этапа 3 прямо в панели конвейера
        mode_frame = tk.Frame(bar3, bg=C["panel"])
        mode_frame.pack(side="left", padx=(10, 3))
        tk.Label(mode_frame, text="Этап 3:", bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 2))
        self.rb_s3_web = tk.Radiobutton(
            mode_frame, text="🌐 Сайт", variable=self.v_stage3_mode,
            value=STAGE3_MODE_WEB, bg=C["panel"], fg=C["text"],
            activebackground=C["panel"], selectcolor=C["entry"],
            font=("Segoe UI", 8)
        )
        self.rb_s3_web.pack(side="left", padx=1)
        self.rb_s3_json = tk.Radiobutton(
            mode_frame, text="📁 Исходные .json", variable=self.v_stage3_mode,
            value=STAGE3_MODE_JSON, bg=C["panel"], fg=C["text"],
            activebackground=C["panel"], selectcolor=C["entry"],
            font=("Segoe UI", 8)
        )
        self.rb_s3_json.pack(side="left", padx=1)
        tk.Label(bar3, text="по одному или всё сразу: скан → документы (+clean)",
                 bg=C["panel"], fg=C["sub"], font=("Segoe UI", 8)).pack(side="right", padx=10)

        # v1.52: скорость — единое окно для всех этапов
        tempo = tk.Frame(outer, bg=C["panel2"], pady=4, padx=10)
        tempo.pack(fill="x")
        tk.Label(tempo, text="⏱ Скорость:", bg=C["panel2"], fg=C["text"],
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 6))
        tk.Label(tempo, textvariable=self.v_speed_info, bg=C["panel2"], fg=C["sub"],
                 font=("Segoe UI", 8)).pack(side="left")
        tk.Button(tempo, text="⚙ Настроить скорость…", command=self._show_speed_window,
                  bg=C["accent"], fg=C["text"], relief="flat", bd=0, padx=10, pady=3,
                  font=("Segoe UI", 8, "bold"), cursor="hand2").pack(side="right", padx=4)

    def _on_tree_double_click(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        thr = self._thread_map.get(iid)
        if thr and thr.get("url"):
            try:
                webbrowser.open(thr["url"])
            except Exception:
                pass

    def _build_main(self):
        paned = tk.PanedWindow(self, orient="horizontal", bg=C["border"], sashwidth=4, sashrelief="flat")
        paned.pack(fill="both", expand=True, padx=6, pady=6)

        left = tk.Frame(paned, bg=C["panel"])
        paned.add(left, minsize=460)

        hdr = tk.Frame(left, bg=C["accent"], pady=5, padx=8)
        hdr.pack(fill="x")
        tk.Label(hdr, text="📋  Структура форума", bg=C["accent"], fg="white", font=("Segoe UI", 10, "bold")).pack(
            side="left")
        btn_row = tk.Frame(hdr, bg=C["accent"])
        btn_row.pack(side="right")
        self._mk_btn(btn_row, "✅ Все", self._check_all, C["green"], small=True).pack(side="left", padx=2)
        self._mk_btn(btn_row, "☐ Сброс", self._uncheck_all, C["red"], small=True).pack(side="left", padx=2)
        self._mk_btn(btn_row, "➕ Раскрыть", self._expand_all, C["panel2"], small=True).pack(side="left", padx=2)
        self._mk_btn(btn_row, "➖ Свернуть", self._collapse_all, C["panel2"], small=True).pack(side="left", padx=2)

        leg = tk.Frame(left, bg=C["panel2"], pady=3)
        leg.pack(fill="x")
        labels = ["Корень", "Раздел", "Подраздел", "Ур.3", "Ур.4", "Ур.5+"]
        for icon, color, lbl in zip(ICONS, LEVEL_COLORS, labels):
            tk.Label(leg, text=f"{icon} {lbl}", fg=color, bg=C["panel2"], font=("Segoe UI", 7)).pack(side="left",
                                                                                                     padx=5)

        self.v_count = tk.StringVar(value="Разделов: 0")
        tk.Label(left, textvariable=self.v_count, bg=C["panel"], fg=C["sub"], font=("Segoe UI", 8)).pack(anchor="w",
                                                                                                         padx=8, pady=2)

        wrap = tk.Frame(left, bg=C["panel"])
        wrap.pack(fill="both", expand=True, padx=4, pady=(0, 4))
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("FM.Treeview", background=C["panel"], foreground=C["text"],
                        fieldbackground=C["panel"], rowheight=24, font=("Segoe UI", 9), borderwidth=0)
        style.configure("FM.Treeview.Heading", background=C["panel2"], foreground=C["sub"],
                        font=("Segoe UI", 8, "bold"), relief="flat")
        style.map("FM.Treeview", background=[("selected", C["sel"])], foreground=[("selected", "white")])

        self.tree = ttk.Treeview(wrap, style="FM.Treeview", selectmode="browse", show="tree headings")
        self.tree["columns"] = ("check", "mark", "threads", "kids")
        self.tree.column("#0", width=440, minwidth=200, stretch=True)
        self.tree.column("check", width=60, minwidth=50, stretch=False, anchor="center")
        self.tree.column("mark", width=100, minwidth=80, stretch=False, anchor="center")
        self.tree.column("threads", width=60, minwidth=50, stretch=False, anchor="center")
        self.tree.column("kids", width=70, minwidth=50, stretch=False, anchor="center")
        self.tree.heading("#0", text="Раздел / Подраздел")
        self.tree.heading("check", text="Выбор")
        self.tree.heading("mark", text="Пометка")
        self.tree.heading("threads", text="Тем")
        self.tree.heading("kids", text="Дочерних")
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        sframe = tk.Frame(wrap, bg=C["panel"])
        sframe.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(4, 0))
        tk.Label(sframe, text="🔍", bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 9)).pack(side="left", padx=(2, 0))
        self.v_tsearch = tk.StringVar()
        self.v_tsearch.trace_add("write", lambda *_: self._apply_struct_filter())
        tk.Entry(sframe, textvariable=self.v_tsearch, bg=C["entry"], fg=C["text"],
                 insertbackground=C["text"], relief="flat", font=("Segoe UI", 9),
                 highlightthickness=1, highlightbackground=C["border"],
                 highlightcolor=C["accent"]).pack(side="left", fill="x", expand=True, padx=4, ipady=2)
        self.v_tcount = tk.StringVar(value="")
        tk.Label(sframe, textvariable=self.v_tcount, bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 8)).pack(side="left", padx=4)
        self._mk_btn(sframe, "🚫 Исключения…", self._open_struct_exclude,
                     C["accent2"], small=True).pack(side="left", padx=4)
        # v1.27-правка: временное отключение исключений структуры (на сессию).
        self.v_struct_excl_on = tk.BooleanVar(value=True)
        self.btn_struct_excl_toggle = self._mk_btn(sframe, "🚫 Искл.: ВКЛ", self._toggle_struct_excl,
                                                   C["green"], small=True)
        self.btn_struct_excl_toggle.pack(side="left", padx=4)
        self._struct_hidden = []
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)
        for i, color in enumerate(LEVEL_COLORS):
            self.tree.tag_configure(f"lv{i}", foreground=color)
        self.tree.tag_configure("checked", foreground=C["green"])
        self.tree.tag_configure("unchecked", foreground=C["text"])
        self.tree.tag_configure("thread", foreground=C["sub"])
        self.tree.bind("<Button-1>", self._on_tree_click)
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<Double-1>", self._on_tree_double_click)

        right = tk.Frame(paned, bg=C["panel"])
        paned.add(right, minsize=380)
        right.rowconfigure(2, weight=2)
        right.rowconfigure(3, weight=1)
        right.columnconfigure(0, weight=1)

        info_f = tk.LabelFrame(right, text="  ℹ  Выбранный раздел  ", bg=C["panel"], fg=C["accent"],
                               font=("Segoe UI", 9, "bold"), bd=1, relief="groove")
        info_f.grid(row=0, column=0, sticky="ew", padx=6, pady=(6, 3))
        self.v_sel_title = tk.StringVar(value="— не выбрано —")
        tk.Label(info_f, textvariable=self.v_sel_title, bg=C["panel"], fg=C["yellow"],
                 font=("Segoe UI", 9, "bold"), wraplength=340, justify="left").pack(anchor="w", padx=8, pady=(4, 2))

        cfg_f = tk.LabelFrame(right, text="  ⚙  Глобальные настройки  ", bg=C["panel"], fg=C["accent"],
                              font=("Segoe UI", 9, "bold"), bd=1, relief="groove")
        cfg_f.grid(row=1, column=0, sticky="ew", padx=6, pady=(0, 3))
        cfg_f.columnconfigure(1, weight=1)
        tk.Label(cfg_f, text="Промт:", bg=C["panel"], fg=C["sub"], font=("Segoe UI", 8)).grid(row=0, column=0,
                                                                                              sticky="w", padx=8,
                                                                                              pady=4)
        self.v_prompt_path = tk.StringVar(value=self._prompt_path or "— не выбран —")
        tk.Label(cfg_f, textvariable=self.v_prompt_path, bg=C["panel"], fg=C["text"],
                 font=("Segoe UI", 8), wraplength=200, justify="left").grid(row=0, column=1, sticky="w", padx=4)
        self._mk_btn(cfg_f, "📄 Выбрать", self._choose_prompt, C["accent2"], small=True).grid(row=0, column=2, padx=6)
        self.v_fpo = tk.BooleanVar(value=DEFAULT_FIRST_POST_ONLY)
        tk.Checkbutton(cfg_f, text="Только первый пост темы", variable=self.v_fpo,
                       bg=C["panel"], fg=C["text"], activebackground=C["panel"],
                       selectcolor=C["entry"], font=("Segoe UI", 8)).grid(row=1, column=0, columnspan=3, sticky="w",
                                                                          padx=8, pady=2)
        tk.Checkbutton(cfg_f, text="Показывать DEBUG-лог фильтрации ссылок", variable=self._show_debug,
                       bg=C["panel"], fg=C["sub"], activebackground=C["panel"],
                       selectcolor=C["entry"], font=("Segoe UI", 8)).grid(row=2, column=0, columnspan=3, sticky="w",
                                                                          padx=8, pady=2)
        tk.Label(cfg_f, text="Потоков (Этап 3):", bg=C["panel"], fg=C["sub"],
                 font=("Segoe UI", 8)).grid(row=3, column=0,
                                                                                                sticky="w", padx=8,
                                                                                                pady=4)
        self.v_workers = tk.IntVar(value=getattr(self, "_workers_n", MAX_WORKERS))
        tk.Spinbox(cfg_f, from_=1, to=64, textvariable=self.v_workers, width=5,
                   bg=C["entry"], fg=C["text"], relief="flat").grid(row=3, column=1, sticky="w")
        self._mk_btn(cfg_f, "Применить", self._apply_workers, C["accent2"], small=True).grid(row=3, column=2, padx=6)
        tk.Checkbutton(cfg_f, text="⚡ Быстрый режим (cookies, браузер — запасной)", variable=self.v_fast,
                       bg=C["panel"], fg=C["text"], activebackground=C["panel"],
                       selectcolor=C["entry"], font=("Segoe UI", 8)).grid(row=4, column=0, columnspan=3, sticky="w",
                                                                          padx=8, pady=2)
        tk.Button(cfg_f, text="⏱ Скорость: паузы и адаптивный режим…",
                  command=self._show_speed_window, bg=C["accent"], fg=C["text"],
                  relief="flat", bd=0, padx=8, pady=2,
                  font=("Segoe UI", 8, "bold"), cursor="hand2").grid(
                      row=5, column=0, columnspan=3, sticky="w", padx=8, pady=4)

        disp_f = tk.LabelFrame(right, text="  📊  Диспетчер процессов  ", bg=C["panel"], fg=C["green"],
                               font=("Segoe UI", 9, "bold"), bd=1, relief="groove")
        disp_f.grid(row=2, column=0, sticky="nsew", padx=6, pady=(0, 3))
        disp_f.rowconfigure(0, weight=1)
        disp_f.columnconfigure(0, weight=1)
        self.dispatcher = ProcessDispatcher(disp_f)
        self.dispatcher.grid(row=0, column=0, sticky="nsew", padx=2, pady=2)

        log_f = tk.LabelFrame(right, text="  📜  Лог  ", bg=C["panel"], fg=C["accent2"],
                              font=("Segoe UI", 9, "bold"), bd=1, relief="groove")
        log_f.grid(row=3, column=0, sticky="nsew", padx=6, pady=(0, 6))
        log_f.rowconfigure(0, weight=1)
        log_f.columnconfigure(0, weight=1)
        self.rlog = RichLog(log_f)
        self.rlog.grid(row=0, column=0, sticky="nsew", padx=2, pady=2)

    def _build_statusbar(self):
        bar = tk.Frame(self, bg=C["panel2"], pady=3)
        bar.pack(fill="x", side="bottom")
        self.v_status = tk.StringVar(value="Готов. Сначала нажмите «🔑 Войти», затем «🔍 Сканировать».")
        tk.Label(bar, textvariable=self.v_status, bg=C["panel2"], fg=C["sub"], font=("Segoe UI", 8), anchor="w").pack(
            side="left", padx=10)

    def _log(self, msg: str, tag="normal"):
        self.rlog.log(msg, tag)
        clean = re.sub(r"[\x00-\x1f\x7f-\x9f]", "", msg)
        get_logger().info(f"[UI] [{tag.upper()}] {clean}")
        unified_telemetry_event("ui", "log", tag=tag, message=clean)

    def _debug(self, msg: str):
        if self._show_debug.get():
            self.rlog.log(msg, "debug")
        clean = re.sub(r"[\x00-\x1f\x7f-\x9f]", "", msg)
        get_logger().debug(f"[UI] [DEBUG] {clean}")
        unified_telemetry_event("ui", "debug", message=clean)

    def _status(self, msg: str):
        self.after(0, lambda: self.v_status.set(msg))

    def _set_busy(self, on: bool):
        self._running = on

        def _do():
            extra = []
            if getattr(self, "btn_participation", None):
                extra.append(self.btn_participation)
            buttons = (
                          self.btn_scan, self.btn_login, self.btn_load,
                          self.btn_mark_general, self.btn_mark_server,
                          self.btn_unmark, self.btn_topic_filter,
                          self.btn_keywords, self.btn_stage2, self.btn_stage3,
                          getattr(self, "btn_stage4", None),
                          self.btn_run_all,
                      ) + tuple(extra)
            if on:
                for b in buttons:
                    b.config(state="disabled")
                self.btn_stop.config(state="normal")
            else:
                for b in buttons:
                    b.config(state="normal")
                self.btn_stop.config(state="disabled")

        self.after(0, _do)

    def _start_emitter(self, label, total=0):
        self._emitter = ProcessEmitter()
        self.dispatcher.clear_all()
        self.dispatcher.attach(self._emitter)
        return self._emitter.process_started(label, total)

    def _on_fast_toggle(self):
        try:
            val = bool(self.v_fast.get())
        except Exception:
            return
        self.http.fast_enabled = val
        try:
            self.project.save_config({"fast_path_enabled": val})
        except Exception:
            pass
        self._update_transport_indicator()
        self._log(f"⚡ Быстрый режим {'ВКЛ (cookies + браузер-запасной)' if val else 'ВЫКЛ (только браузер)'}",
                  "info")

    def _on_stage3_mode_change(self):
        try:
            mode = str(self.v_stage3_mode.get() or STAGE3_MODE_WEB).strip().lower()
            if mode not in (STAGE3_MODE_WEB, STAGE3_MODE_JSON):
                mode = STAGE3_MODE_WEB
            self.project.save_config({"stage3_mode": mode})
        except Exception:
            pass

    def _update_transport_indicator(self):
        try:
            st = self.http.get_stats()
        except Exception:
            return
        if not st.get("enabled"):
            self.v_transport.set("🌐 только браузер")
            self.lbl_transport.config(fg=C["yellow"])
            return
        bleft = st.get("breaker_left", 0)
        if bleft > 0:
            mm, ss = divmod(int(bleft), 60)
            self.v_transport.set(f"⏸ форум отдыхает {mm}:{ss:02d} · ⚡{st['fast']} 🌐{st['browser']}")
            self.lbl_transport.config(fg=C["yellow"])
            return
        left = st.get("browser_only_left", 0)
        if left > 0:
            mm, ss = divmod(int(left), 60)
            self.v_transport.set(f"🌐 браузер-only {mm}:{ss:02d} · ⚡{st['fast']} 🌐{st['browser']}")
            self.lbl_transport.config(fg=C["yellow"])
        else:
            self.v_transport.set(f"⚡cookies {st['fast']} · 🌐{st['browser']} · ⛔{st['fast_blocks']}")
            self.lbl_transport.config(fg=C["green"])

    def _poll_transport_stats(self):
        try:
            self._update_transport_indicator()
        except Exception:
            pass
        try:
            self.after(2000, self._poll_transport_stats)
        except Exception:
            pass

    def _persist_harvested_cookies(self, cookies):
        """v1.19: свежие cookies из браузера сразу пишем в файл (не только в память)."""
        try:
            if cookies:
                self.project.save_cookies(list(cookies))
                get_logger().debug(f"harvest: {len(cookies)} cookies сохранены в файл")
        except Exception:
            pass

    def _harvest_browser_cookies(self):
        if not self._fetch_browser_lock.acquire(blocking=False):
            return None
        try:
            browser = self._fetch_browser
            if not browser or not browser.driver:
                return None
            try:
                return browser.export_cookies()
            except Exception:
                return None
        finally:
            self._fetch_browser_lock.release()

    def _update_login_indicator(self):
        has_cookies = self.project.cookies.exists()
        with self._fetch_browser_lock:
            has_fallback = bool(self._fetch_browser and self._fetch_browser.driver)
        suffix = "  🌐(браузер-фолбэк активен)" if has_fallback else ""
        if self._logged_in:
            self.v_auth.set(f"🔓 Авторизован{suffix}")
            self.lbl_auth.config(fg=C["green"])
        elif has_cookies:
            self.v_auth.set(f"🔑 Cookies сохранены{suffix}")
            self.lbl_auth.config(fg=C["yellow"])
        else:
            self.v_auth.set("🔒 Не авторизован")
            self.lbl_auth.config(fg=C["red"])

    def _open_struct_exclude(self):
        try:
            win = StructureExcludeWindow(self, self)
        except Exception:
            return
        try:
            self.wait_window(win)
        except Exception:
            pass
        try:
            self._apply_struct_filter()
        except Exception:
            pass

    def _toggle_struct_excl(self):
        """v1.27-правка: временно вкл/выкл исключений структуры (только показ)."""
        try:
            on = not bool(self.v_struct_excl_on.get())
            self.v_struct_excl_on.set(on)
        except Exception:
            return
        try:
            self.btn_struct_excl_toggle.config(text=f"🚫 Искл.: {'ВКЛ' if on else 'ВЫКЛ'}")
        except Exception:
            pass
        self._log(f"🚫 Исключения структуры: {'ВКЛЮЧЕНЫ' if on else 'ВРЕМЕННО ОТКЛЮЧЕНЫ'}", "info")
        try:
            self._apply_struct_filter()
        except Exception:
            pass

    def _apply_struct_filter(self):
        """Поиск по темам/разделам в дереве + исключения структуры (v1.25; v1.27: снапшот + checked)."""
        try:
            q = (self.v_tsearch.get() or "").strip().lower()
        except Exception:
            return
        try:
            excl = list((self.project.load_config() or {}).get("structure_exclude_words", []) or [])
        except Exception:
            excl = []
        # v1.27-правка: тумблер временно гасит исключения структуры (только показ).
        try:
            _excl_on = bool(self.v_struct_excl_on.get())
        except Exception:
            _excl_on = True
        if not _excl_on:
            excl = []
        # Возвращаем спрятанное: по родителям, в порядке исходных индексов.
        try:
            items = list(getattr(self, "_struct_hidden", []) or [])
        except Exception:
            items = []
        try:
            items.sort(key=lambda e: (str(e[1]), e[2]))
        except Exception:
            pass
        for iid, par, idx in items:
            try:
                self.tree.move(iid, par, idx)
            except Exception:
                pass
        self._struct_hidden = []
        try:
            self.v_tcount.set("")
        except Exception:
            pass
        if not q and not excl:
            return
        hidden = []
        hidden_excl = 0

        # v1.27: двухфазное скрытие — сначала СНАПШОТ позиций скрываемых
        # (индексы среди нетронутых соседей), потом detach. Раньше индекс
        # брался в момент скрытия, когда соседи уже были отцеплены, и при
        # возврате объекты «съезжали» (лечилось только перезапуском).
        def snap(iid):
            try:
                return (iid, self.tree.parent(iid), self.tree.index(iid))
            except Exception:
                return None

        def detach_all(entries):
            for e in entries:
                if not e:
                    continue
                hidden.append(e)
                try:
                    self.tree.detach(e[0])
                except Exception:
                    pass

        try:
            thr_items = list((self._thread_map or {}).items())
        except Exception:
            thr_items = []
        shown = 0
        to_hide_thr = []
        for thr_iid, thr in thr_items:
            try:
                title = thr.get("title", "") or ""
            except Exception:
                title = ""
            try:
                _pn = (self._nmap or {}).get(self.tree.parent(thr_iid))
                _sec = _pn.title if _pn else ""
            except Exception:
                _sec = ""
            # v1.27: отмеченная «Выбор» тема игнорирует исключения структуры.
            try:
                _var = (self._thread_checks or {}).get(thr_iid)
                _checked = bool(_var.get()) if _var is not None else False
            except Exception:
                _checked = False
            if struct_row_hidden(title, _sec, q, excl, checked=_checked):
                _snap = snap(thr_iid)
                if _snap:
                    to_hide_thr.append(_snap)
                try:
                    if excl and is_excluded_by_words(title, _sec, excl):
                        hidden_excl += 1
                except Exception:
                    pass
            else:
                shown += 1
        detach_all(to_hide_thr)
        try:
            node_iids = list((self._nmap or {}).keys())
        except Exception:
            node_iids = []
        try:
            node_iids.sort(key=lambda i: (self._depths or {}).get(i, 0), reverse=True)
        except Exception:
            pass
        # Позиции разделов — ДО detach'а любого из них (индексы разделов
        # от detach'а тем не меняются — другой уровень). Решения — вживую,
        # снизу вверх, чтобы опустевшие родители тоже прятались.
        node_pos = {}
        for iid in node_iids:
            _snap = snap(iid)
            if _snap:
                node_pos[iid] = _snap
        for iid in node_iids:
            try:
                node = (self._nmap or {}).get(iid)
                _nt = ((node.title if node else "") or "").lower()
                own_q = bool(q) and q in _nt
                kids = self.tree.get_children(iid)
            except Exception:
                continue
            if own_q or kids:
                continue
            if not q:
                # Только исключения: непросканированные разделы не трогаем.
                try:
                    _has = bool(node.threads)
                except Exception:
                    _has = False
                if not _has:
                    continue
            _snap = node_pos.get(iid) or snap(iid)
            if _snap:
                hidden.append(_snap)
            try:
                self.tree.detach(iid)
            except Exception:
                pass
        self._struct_hidden = hidden
        try:
            _lbl = f"Найдено тем: {shown}" if q else f"Тем: {shown}"
            if hidden_excl:
                _lbl += f" · скрыто: {hidden_excl}"
            self.v_tcount.set(_lbl if (q or hidden_excl) else "")
        except Exception:
            pass

    def _build_tree(self, nodes):
        # v1.27-правка: сначала удаляем отсоединённые фильтром (их delete
        # по видимым не достаёт — сироты плодили ::N-суффиксы и мусор,
        # который пропадал только с перезапуском).
        try:
            for _iid, _par, _idx in list(getattr(self, "_struct_hidden", []) or []):
                try:
                    self.tree.delete(_iid)
                except Exception:
                    pass
        except Exception:
            pass
        self._struct_hidden = []
        self.tree.delete(*self.tree.get_children())
        self._checks.clear()
        self._nmap.clear()
        self._depths.clear()
        self._thread_map.clear()
        self._thread_checks.clear()
        total = [0]

        def insert(parent_iid: str, node: Node, depth: int):
            total[0] += 1

            raw_iid = node.url
            iid = raw_iid
            suffix = 0
            while True:
                try:
                    self.tree.item(iid)
                    suffix += 1
                    iid = f"{raw_iid}::{suffix}"
                except tk.TclError:
                    break

            self._nmap[iid] = node
            self._nmap[node.url] = node
            self._checks[iid] = tk.BooleanVar(value=False)
            self._depths[iid] = depth
            node._tree_iid = iid

            lv = min(depth, len(LEVEL_COLORS) - 1)
            icon = ICONS[min(depth, len(ICONS) - 1)]
            kids = len(node.children)

            self.tree.insert(
                parent_iid, "end",
                iid=iid,
                text=f"{icon}  {node.title}",
                values=(
                    "☐",
                    MARK_LABELS.get(node.mark, ""),
                    str(node.thread_count) if node.thread_count else "",
                    str(kids) if kids else "",
                ),
                open=(depth < 2),
                tags=(f"lv{lv}", "unchecked"),
            )

            # ── Темы ──────────────────────────────────────────────────
            for idx, t in enumerate(node.threads):
                thr_iid = f"THR::{iid}::{idx}"
                self._thread_map[thr_iid] = t
                sticky = "📌 " if t.get("sticky") else ""
                thr_url = t.get("url", "")

                # Состояние галочки темы берём из node.thread_checks
                thr_checked = node.thread_checks.get(thr_url, False)
                self._thread_checks[thr_iid] = tk.BooleanVar(value=thr_checked)
                thr_sym = "✅" if thr_checked else "☐"

                self.tree.insert(
                    iid, "end",
                    iid=thr_iid,
                    text=f"📄  {sticky}{t.get('title', '')}",
                    values=(thr_sym, "", "", ""),
                    tags=("thread",),
                )

            # ── Рекурсия ──────────────────────────────────────────────
            for child in node.children:
                insert(iid, child, depth + 1)

        for n in nodes:
            insert("", n, 0)

        # Автоматически проставляем "Выбор" узлам, у которых есть
        # выбранные темы (по умолчанию все темы считаются выбранными)
        self._propagate_thread_selection()

        self.after(0, lambda: self.v_count.set(f"Разделов: {total[0]}"))
        self.after(0, self._refresh_marks_info)
        self.after(0, self._apply_struct_filter)

    def _refresh_marks_info(self):
        g = len(find_marked_nodes(self.nodes, "general")) if self.nodes else 0
        s = len(find_marked_nodes(self.nodes, "server")) if self.nodes else 0
        self.v_marks_info.set(f"📜 Общие: {g}   🖥 Сервер: {s}")

    def _set_check(self, iid: str, val: bool, recursive=True):
        if iid not in self._checks:
            return
        self._checks[iid].set(val)
        sym = "✅" if val else "☐"
        tag2 = "checked" if val else "unchecked"
        lv = min(self._depths.get(iid, 0), len(LEVEL_COLORS) - 1)
        try:
            vals = list(self.tree.item(iid, "values"))
            vals[0] = sym
            self.tree.item(iid, values=vals, tags=(f"lv{lv}", tag2))
        except Exception:
            pass

        # Синхронизируем галочки тем этого узла
        node = self._nmap.get(iid)
        for child_iid in self.tree.get_children(iid):
            if child_iid.startswith("THR::"):
                thr = self._thread_map.get(child_iid)
                # v1.23: исключения бьют и отметку раздела — такие темы не ставим
                # (иначе клик по разделу / «Все» / восстановление состояния
                # возвращали бы галочки, снятые на Этапе 2).
                eff = val
                if eff and thr is not None and node is not None:
                    try:
                        # v1.29: если раздел/тема в исключении, разрешаем только темы из белого списка исключения
                        thr_t = thr.get("title", "")
                        ex_rule = find_matching_exclusion(thr_t, node.title, _autocheck_thread_exclude)
                        if ex_rule is not None:
                            allowed = ex_rule.get("allowed_threads", []) or []
                            if not (allowed and should_autocheck_new_thread(thr_t, allowed)):
                                eff = False
                    except Exception:
                        pass
                # Обновляем BooleanVar и отображение темы
                thr_var = self._thread_checks.get(child_iid)
                if thr_var is not None:
                    thr_var.set(eff)
                    thr_sym = "✅" if eff else "☐"
                    try:
                        thr_vals = list(self.tree.item(child_iid, "values"))
                        thr_vals[0] = thr_sym
                        self.tree.item(child_iid, values=thr_vals)
                    except Exception:
                        pass
                # Обновляем node.thread_checks
                if node is not None and thr:
                    node.thread_checks[thr.get("url", "")] = eff
            elif recursive:
                # Рекурсия в дочерние подразделы
                self._set_check(child_iid, val, recursive=True)

    def _set_check_visual_only(self, iid: str, val: bool):
        """
        Обновляет чекбокс узла БЕЗ рекурсивного изменения его тем/детей.
        Используется когда галочка подраздела должна проставиться
        автоматически из-за выбора вложенной темы.
        """
        if iid not in self._checks:
            return
        self._checks[iid].set(val)
        sym = "✅" if val else "☐"
        tag2 = "checked" if val else "unchecked"
        lv = min(self._depths.get(iid, 0), len(LEVEL_COLORS) - 1)
        try:
            vals = list(self.tree.item(iid, "values"))
            vals[0] = sym
            self.tree.item(iid, values=vals, tags=(f"lv{lv}", tag2))
        except Exception:
            pass

    def _is_node_checked(self, node) -> bool:
        """Проверяет, установлена ли галочка у данного узла в дереве."""
        iid = getattr(node, "_tree_iid", None)
        if iid is None:
            return False
        var = self._checks.get(iid)
        if var is None:
            return False
        return bool(var.get())

    def _propagate_thread_selection(self):
        """
        Автоматически ставит "Выбор" любому узлу (и всем его родителям
        вплоть до корня), если внутри него самого или в его потомках
        есть хотя бы одна выбранная тема. Уже стоящие галочки не снимает.
        Тема считается выбранной если явно не снята (по умолчанию True).
        """

        def walk(node) -> bool:
            has_selected = False
            for t in node.threads:
                if node.thread_checks.get(t.get("url", ""), False):
                    has_selected = True
            for c in node.children:
                if walk(c):
                    has_selected = True
            if has_selected:
                iid = getattr(node, "_tree_iid", None)
                if iid and iid in self._checks and not self._checks[iid].get():
                    self._set_check_visual_only(iid, True)
            return has_selected

        for n in self.nodes or []:
            walk(n)

    def _is_thread_checked(self, node: "Node", thread: dict) -> bool:
        """
        Проверяет выбор отдельной темы.
        По умолчанию тема считается НЕ выбранной, пока пользователь
        явно не поставит галочку (запись True в thread_checks).
        """
        thr_url = thread.get('url', '')
        return node.thread_checks.get(thr_url, False)

    def _set_mark(self, iid: str, value):
        node = self._nmap.get(iid)
        if not node:
            return
        node.mark = value
        try:
            vals = list(self.tree.item(iid, "values"))
            vals[1] = MARK_LABELS.get(value, "")
            self.tree.item(iid, values=vals)
        except Exception:
            pass

    def _get_ancestor_iids(self, iid):
        """Список iid всех родителей узла (от ближайшего к корню)."""
        ids = []
        cur = self.tree.parent(iid)
        while cur:
            ids.append(cur)
            cur = self.tree.parent(cur)
        return ids

    def _get_descendant_iids(self, iid):
        """Список iid всех потомков узла (без тем)."""
        ids = []

        def walk(i):
            for ch in self.tree.get_children(i):
                if ch.startswith("THR::"):
                    continue
                ids.append(ch)
                walk(ch)

        walk(iid)
        return ids

    def _selected_section_iid(self):
        sel = self.tree.selection()
        if not sel:
            return None

        iid = sel[0]

        if iid.startswith("THR::"):
            parent_iid = self.tree.parent(iid)
            if not parent_iid:
                return None

            self.tree.selection_set(parent_iid)
            iid = parent_iid

        return iid

    def _mark_selected(self, value):
        iid = self._selected_section_iid()

        if not iid:
            self._log("⚠ Сначала выберите раздел в дереве", "warn")
            self._status("⚠ Выберите раздел в дереве")
            return

        node = self._nmap.get(iid)
        if not node:
            self._log("⚠ Выбранный элемент не является разделом", "warn")
            return

        if value == "server":
            depth = self._depths.get(iid, -1)
            if depth != 0 and node.mark != "server":
                self._log(
                    f"⚠ Пропущено «{node.title}»: пометка «Сервер» доступна "
                    f"только для узлов уровня «Корень»", "warn"
                )
                return

        old_mark = node.mark

        if value is None:
            new_mark = None
        elif old_mark == value:
            new_mark = None
        else:
            new_mark = value

        if old_mark == new_mark:
            self._log(f"ℹ Пометка «{node.title}» уже пустая", "info")
            return

        self._set_mark(iid, new_mark)

        if new_mark is None:
            self._log(f"🏷 Пометка снята с «{node.title}»", "info")
        else:
            label = {"general": "Общие правила", "server": "Сервер"}[new_mark]
            self._log(f"🏷 «{node.title}» помечен как «{label}»", "info")

        self._refresh_marks_info()
        self._on_tree_select(None)

        if self.nodes:
            self.project.save_struct(self.nodes)

        self._save_state()

    def _auto_load_state(self):
        """Автоматически загружает последнее сохранённое состояние при запуске."""
        nodes = self.project.load_struct()
        if not nodes:
            self._log("ℹ Нет сохранённой структуры. Выполните сканирование.", "info")
            return
        self.nodes = nodes
        self._build_tree(nodes)
        # Восстанавливаем галочки и пометки
        self._restore_checks()
        cnt = len(flatten_nodes(nodes))
        self._status(f"✅ Автозагрузка: {cnt} разделов")
        self._log(f"💾 Автозагружено {cnt} разделов из сохранённого файла", "ok")

    def _restore_checks(self):
        """Восстанавливает галочки, пометки и выбор тем из файла checks.json."""
        saved = self.project.load_checks()
        if not saved:
            return
        checks = saved.get('checks', {})
        marks = saved.get('marks', {})
        t_chks = saved.get('thread_checks', {})

        # Восстанавливаем галочки разделов
        for iid, var in self._checks.items():
            node = self._nmap.get(iid)
            if node is None:
                continue
            # Ищем по URL узла
            url = node.url
            if url in checks:
                val = checks[url]
                self._set_check(iid, val, recursive=False)

        # Восстанавливаем пометки
        for iid in list(self._nmap.keys()):
            node = self._nmap.get(iid)
            if node is None:
                continue
            url = node.url
            if url in marks:
                node.mark = marks[url]
                try:
                    vals = list(self.tree.item(iid, "values"))
                    vals[1] = MARK_LABELS.get(node.mark, "")
                    self.tree.item(iid, values=vals)
                except Exception:
                    pass

        # Восстанавливаем галочки тем
        for thr_iid, var in self._thread_checks.items():
            thr = self._thread_map.get(thr_iid)
            if thr is None:
                continue
            thr_url = thr.get('url', '')
            if thr_url in t_chks:
                val = t_chks[thr_url]
                # v1.24: рестор тоже уважает исключения + синхрон модели
                # (раньше ставил визуал мимо списка и рассинхронизировал модель).
                try:
                    # v1.29: рестор уважает вложенные исключения
                    _pn = self._nmap.get(self.tree.parent(thr_iid))
                    thr_t = thr.get('title', '')
                    ex_rule = find_matching_exclusion(thr_t, _pn.title if _pn else '', _autocheck_thread_exclude)
                    if val and ex_rule is not None:
                        allowed = ex_rule.get("allowed_threads", []) or []
                        if not (allowed and should_autocheck_new_thread(thr_t, allowed)):
                            val = False
                except Exception:
                    pass
                var.set(val)
                sym = "✅" if val else "☐"
                try:
                    vals = list(self.tree.item(thr_iid, "values"))
                    vals[0] = sym
                    self.tree.item(thr_iid, values=vals)
                except Exception:
                    pass
                try:
                    _pn2 = self._nmap.get(self.tree.parent(thr_iid))
                    if _pn2 is not None:
                        _pn2.thread_checks[thr_url] = val
                except Exception:
                    pass

        self._propagate_thread_selection()
        self._refresh_marks_info()
        self._log("✅ Состояние восстановлено из сохранённого файла", "ok")

    def _apply_pre_scan_selection(self, before_snapshot: dict, owner_map=None, azb_map=None):
        """
        Восстанавливает галочки строго по снимку состояния ДО Этапа 2.
        Всё, чего не было в снимке:
          - новые разделы/подразделы;
          - новые темы;
        остаётся/становится снятым.

        Исключения:
          - если новый раздел/подраздел подходит под список
            AUTO_CHECK_NEW_TITLE_KEYWORDS, он автоматически отмечается;
          - если тема подходит под список
            AUTO_CHECK_NEW_THREAD_TITLE_KEYWORDS, она автоматически отмечается.
        """
        checks = before_snapshot.get("checks", {}) or {}
        marks = before_snapshot.get("marks", {}) or {}
        t_chks = before_snapshot.get("thread_checks", {}) or {}

        def node_key(u: str) -> str:
            u = (u or "").strip()
            if not u:
                return ""

            # Якорные категории вида "/#category.97" нельзя нормализовать
            # через norm_url(), иначе срежется часть после '#'.
            if u.startswith("#") or u.startswith("/#"):
                return u.lower().rstrip("/")

            return norm_url(u)

        checked_nodes = {
            node_key(u)
            for u, v in checks.items()
            if v and u
        }

        # Все узлы, которые уже существовали ДО текущего сканирования.
        # Если URL узла отсутствует в known_nodes — узел найден впервые.
        known_nodes = {
            node_key(u)
            for u in checks.keys()
            if u
        }

        marks_nodes = {
            node_key(u): v
            for u, v in marks.items()
            if u
        }

        # Темы, которые уже существовали ДО текущего сканирования.
        known_threads = {
            norm_thread_url(u)
            for u in t_chks.keys()
            if u
        }

        # Темы, которые были отмечены ДО текущего сканирования.
        checked_threads = {
            norm_thread_url(u)
            for u, v in t_chks.items()
            if v and u
        }

        # ── Разделы/подразделы ─────────────────────────────────────
        autochecked_new_nodes = []

        for iid, var in self._checks.items():
            node = self._nmap.get(iid)
            if node is None:
                continue

            key = node_key(node.url)

            # Якорные категории /#... обычно не являются реальными
            # сканируемыми разделами, поэтому их автоотметку пропускаем.
            is_anchor = (
                    (node.url or "").startswith("#")
                    or (node.url or "").startswith("/#")
            )

            if key in checked_nodes:
                new_checked = True
            elif not is_anchor and should_autocheck_new_node(node.title):
                # Проверяем по ключевым словам ВСЕГДА, даже если раздел уже известен
                new_checked = True
                autochecked_new_nodes.append(node.title)
            else:
                new_checked = False

            self._set_check_visual_only(iid, new_checked)

            # Заодно восстанавливаем пометку, если она была в снимке.
            if key in marks_nodes:
                new_mark = marks_nodes[key]
                if node.mark != new_mark:
                    node.mark = new_mark
                    try:
                        vals = list(self.tree.item(iid, "values"))
                        vals[1] = MARK_LABELS.get(new_mark, "")
                        self.tree.item(iid, values=vals)
                    except Exception:
                        pass

        # ── Темы ───────────────────────────────────────────────────
        autochecked_threads = []
        blocked_by_exclude = 0
        thread_dates = load_thread_dates_cached(self.project.dir)
        for thr_iid, var in self._thread_checks.items():
            thr = self._thread_map.get(thr_iid)
            if thr is None:
                continue

            thr_url = thr.get("url", "")
            thr_title = thr.get("title", "")

            if not thr_url:
                var.set(False)
                try:
                    vals = list(self.tree.item(thr_iid, "values"))
                    vals[0] = "☐"
                    self.tree.item(thr_iid, values=vals)
                except Exception:
                    pass
                continue

            key = norm_thread_url(thr_url)
            is_new_thread = key not in known_threads

            cached_date = thread_dates.get(key, '')
            try:
                _own_node = self._nmap.get(self.tree.parent(thr_iid))
                _own_url = (owner_map or {}).get(id(_own_node), "") if _own_node is not None else ""
            except Exception:
                _own_url = ""
            _azb_d = ((azb_map or {}).get(_own_url, {}) or {}).get("azb", "") or ""
            kw_eval = evaluate_thread_keyword_match(thr_title, cached_date, _autocheck_thread_keywords, azb_date=_azb_d)
            # v1.24: исключения бьют и финальное восстановление (иначе оно
            # воскрешало галочки, снятые сканером, и ставило новые мимо списка).
            try:
                _pn = self._nmap.get(self.tree.parent(thr_iid))
                _pt = _pn.title if _pn else ""
                # v1.29: единая политика автоотметки для финального восстановления
                _pol = evaluate_thread_check_policy(
                    thr_title, _pt, cached_date,
                    thread_keywords=_autocheck_thread_keywords,
                    exclude_words=_autocheck_thread_exclude,
                    azb_date=_azb_d
                )
            except Exception:
                _pol = {"check": False, "reason": "error", "excl": None}
            _was = key in checked_threads
            _kwm = _pol["check"]
            _excluded = (_pol["reason"] == "excluded")
            if _excluded and (_was or kw_eval == 'check' or should_autocheck_new_thread(thr_title)):
                blocked_by_exclude += 1
            val = final_thread_check_value(excluded=_excluded, kw_eval=kw_eval,
                                           was_checked=_was, kw_match=_kwm)
            if val and _kwm and not _was:
                if thr_title and thr_title not in autochecked_threads:
                    autochecked_threads.append(thr_title)

            var.set(val)
            sym = "✅" if val else "☐"

            try:
                vals = list(self.tree.item(thr_iid, "values"))
                vals[0] = sym
                self.tree.item(thr_iid, values=vals)
            except Exception:
                pass

            parent_iid = self.tree.parent(thr_iid)
            parent_node = self._nmap.get(parent_iid)

            if parent_node is not None:
                parent_node.thread_checks[thr_url] = val

        if autochecked_new_nodes:
            self._log(
                f"🆕✅ Автоматически отмечено новых разделов по списку исключений: "
                f"{len(autochecked_new_nodes)}",
                "info"
            )
            for title in autochecked_new_nodes[:20]:
                self._log(f"    + {title}", "info")

            if len(autochecked_new_nodes) > 20:
                self._log(
                    f"    … и ещё {len(autochecked_new_nodes) - 20}",
                    "info"
                )

        if autochecked_threads:
            self._log(
                f"✅ Автоматически отмечено тем по списку исключений: "
                f"{len(autochecked_threads)}",
                "info"
            )
            for title in autochecked_threads[:20]:
                self._log(f"    + {title}", "info")

            if len(autochecked_threads) > 20:
                self._log(
                    f"    … и ещё {len(autochecked_threads) - 20}",
                    "info"
                )

        if blocked_by_exclude:
            self._log(f"⏭ Снято отметок (исключения, финал): {blocked_by_exclude}", "info")

        # Чтобы родительские разделы визуально отметились, если внутри есть
        # выбранные темы.
        self._propagate_thread_selection()
        self._refresh_marks_info()

    def _snapshot_state(self) -> dict:
        """Снимок текущего состояния 'Выбор' / пометок / выбора тем по URL."""
        checks, marks, t_chks = {}, {}, {}
        for iid, var in self._checks.items():
            node = self._nmap.get(iid)
            if node is None:
                continue
            checks[node.url] = bool(var.get())
            marks[node.url] = node.mark
        for thr_iid, var in self._thread_checks.items():
            thr = self._thread_map.get(thr_iid)
            if thr:
                t_chks[thr.get("url", "")] = bool(var.get())
        return {"checks": checks, "marks": marks, "thread_checks": t_chks}

    def _title_by_url(self, url: str) -> str:
        node = self._nmap.get(url)
        return node.title if node else url

    def _diff_state(self, before: dict, after: dict) -> list:
        lines = []
        b_checks, a_checks = before.get("checks", {}), after.get("checks", {})
        b_marks, a_marks = before.get("marks", {}), after.get("marks", {})
        b_t, a_t = before.get("thread_checks", {}), after.get("thread_checks", {})

        for url, val in a_checks.items():
            if url in b_checks and b_checks[url] != val:
                lines.append(f"Выбор «{self._title_by_url(url)}»: {b_checks[url]} → {val}")

        for url, val in a_marks.items():
            if url in b_marks and b_marks[url] != val:
                bl = MARK_LABELS.get(b_marks[url], "нет")
                al = MARK_LABELS.get(val, "нет")
                lines.append(f"Пометка «{self._title_by_url(url)}»: {bl} → {al}")

        for url, val in a_t.items():
            if url in b_t and b_t[url] != val:
                lines.append(f"Выбор темы изменён: {url}: {b_t[url]} → {val}")

        return lines



    def _save_state(self):
        """Сохраняет текущее состояние галочек, пометок и выбора тем."""
        checks = {}
        marks = {}
        for iid, var in self._checks.items():
            node = self._nmap.get(iid)
            if node is None:
                continue
            checks[node.url] = bool(var.get())
            if node.mark is not None:
                marks[node.url] = node.mark

        t_chks = {}
        for thr_iid, var in self._thread_checks.items():
            thr = self._thread_map.get(thr_iid)
            if thr is None:
                continue
            t_chks[thr.get('url', '')] = bool(var.get())

        self.project.save_checks({
            'checks': checks,
            'marks': marks,
            'thread_checks': t_chks,
        })

    def _on_tree_click(self, event):
        col = self.tree.identify_column(event.x)
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        if col == "#1":
            # Клик по чекбоксу темы
            if iid.startswith("THR::"):
                var = self._thread_checks.get(iid)
                if var is not None:
                    new_val = not var.get()
                    var.set(new_val)
                    sym = "✅" if new_val else "☐"
                    try:
                        vals = list(self.tree.item(iid, "values"))
                        vals[0] = sym
                        self.tree.item(iid, values=vals)
                    except Exception:
                        pass

                    # Обновляем thread_checks в узле
                    thr = self._thread_map.get(iid)
                    if thr:
                        parent_iid = self.tree.parent(iid)
                        node = self._nmap.get(parent_iid)
                        if node:
                            node.thread_checks[thr.get('url', '')] = new_val

                    # Если тема включена — проставляем галочку родительскому
                    # подразделу и всем его предкам вплоть до корня.
                    # Если тема снята — проверяем: если у родителя не осталось
                    # ни одной выбранной темы И ни одного выбранного потомка,
                    # снимаем его галочку тоже.
                    parent_iid = self.tree.parent(iid)
                    if new_val:
                        # Включаем всех предков (только визуально, без рекурсии вниз)
                        cur_iid = parent_iid
                        while cur_iid and cur_iid in self._checks:
                            self._set_check_visual_only(cur_iid, True)
                            cur_iid = self.tree.parent(cur_iid)
                    else:
                        # Пересчитываем — возможно у предка ещё есть выбранные темы
                        self._propagate_thread_selection()

                    self._save_state()
                return

            # Якорные категории без чекбокса — пропускаем
            if iid not in self._checks:
                return
            cur = self._checks[iid].get()
            self._set_check(iid, not cur, recursive=True)
            self._save_state()

    def _on_tree_select(self, _event):
        sel = self.tree.selection()
        if not sel:
            return
        url = sel[0]
        node = self._nmap.get(url)
        if node:
            self._sel_url = url
            mark_txt = MARK_LABELS.get(node.mark, "") or "нет"
            self.v_sel_title.set(f"{node.title}\n{node.url}\nТем: {node.thread_count}   Пометка: {mark_txt}")
            return
        thr = self._thread_map.get(url)
        if thr:
            self._sel_url = None
            self.v_sel_title.set(f"📄 {thr.get('title', '')}\n{thr.get('url', '')}\n(двойной клик — открыть в браузере)")

    def _check_all(self):
        for iid in self._checks:
            self._set_check(iid, True, recursive=False)

    def _uncheck_all(self):
        for iid in self._checks:
            self._set_check(iid, False, recursive=False)

    def _expand_all(self):
        def expand(iid):
            self.tree.item(iid, open=True)
            for ch in self.tree.get_children(iid):
                expand(ch)
        for iid in self.tree.get_children():
            expand(iid)

    def _collapse_all(self):
        def collapse(iid):
            self.tree.item(iid, open=False)
            for ch in self.tree.get_children(iid):
                collapse(ch)
        for iid in self.tree.get_children():
            collapse(iid)

    def _choose_prompt(self):
        p = filedialog.askopenfilename(
            title="Выберите файл промта",
            filetypes=[("Текстовые файлы", "*.txt"), ("Все файлы", "*.*")],
        )
        if p:
            self._prompt_path = p
            self.v_prompt_path.set(p)
            self.project.save_config({"prompt_path": p})
            self._log(f"📄 Промт выбран: {p}", "info")

    def _load_prompt_text(self):
        if not self._prompt_path:
            return ""

        prompt_path = str(self._prompt_path).strip()

        if not prompt_path:
            return ""

        p = Path(prompt_path)
        # v1.56: относительный путь ищем и от папки программы, а не только от CWD.
        candidates = [p]
        if not p.is_absolute():
            candidates.append(Path(SERVERS_ROOT) / p)

        last_err = None
        for cand in candidates:
            for enc in ("utf-8-sig", "cp1251"):
                try:
                    text = cand.read_text(encoding=enc)
                    self._prompt_loaded_path = str(cand)
                    return text
                except FileNotFoundError as e:
                    last_err = e
                    break
                except Exception as e:
                    last_err = e
                    continue
        self._prompt_loaded_path = ""
        self._log(
            f"⚠ Не удалось прочитать промт: {prompt_path} "
            f"(искали: {', '.join(str(c) for c in candidates)})", "warn")
        get_logger().warning(f"prompt load failed {candidates}: {last_err}")
        return ""

    def _apply_workers(self):
        if self._running:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.")
            return
        n = max(1, min(64, self.v_workers.get()))
        try:
            self.project.save_config({"workers": n})
        except Exception:
            pass
        old = self.executor
        self.executor = ThreadPoolExecutor(max_workers=n)
        old.shutdown(wait=False)
        self._log(
            f"⚙ Потоков установлено: {n} — это потоки Этапа 3 "
            f"(параллельный парсинг тем). Этап 2 идёт последовательно: "
            f"его скорость задаётся паузами в окне «⏱ Скорость»; "
            f"глобальный рейт-лимитер держит безопасный темп, "
            f"запросы через браузер 🌐 всегда строго последовательны.",
            "info"
        )
        if n > SAFE_WORKERS_FAST:
            self._log(
                f"⚠ Потоков больше {SAFE_WORKERS_FAST}: риск бана резко растёт. "
                f"Снизьте до 1–{SAFE_WORKERS_FAST} или увеличьте паузы в окне «⏱ Скорость».", "warn"
            )

    def _ensure_cookies_loaded(self) -> bool:
        if self.http.get_cookies():
            return True
        cookies = self.project.load_cookies()
        if cookies:
            self.http.set_cookies(cookies)
            self._log(f"🔑 Загружено cookies из файла: {len(cookies)}", "info")
            return True
        return False

    def _verify_fast_session_async(self, reason=""):
        """Проверка быстрого пути в фоне с вердиктом в лог (v1.19)."""
        def worker():
            try:
                res = self.http.verify_fast_session()
            except Exception as e:
                try:
                    n = len(self.http.get_cookies())
                except Exception:
                    n = 0
                res = {"ok": False, "cause": f"error:{type(e).__name__}", "kb": 0,
                       "marker": "", "cookies_n": n, "xf_user": False}
            self.after(0, lambda: self._report_fast_verify(res, reason))
        threading.Thread(target=worker, daemon=True).start()

    def _check_fast_session_click(self):
        if self._running:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.")
            return
        if not self.http.get_cookies():
            try:
                cks = self.project.load_cookies()
            except Exception:
                cks = []
            if cks:
                self.http.set_cookies(cks)
        if not self.http.get_cookies():
            messagebox.showwarning("Нет cookies", "Сначала нажмите «🔑 Войти».")
            return
        self._log("🍪 Проверка быстрого пути: запрашиваю главную форума через ⚡cookies…", "info")
        self._verify_fast_session_async("ручная проверка")

    def _report_fast_verify(self, res, reason=""):
        res = res or {}
        where = f" ({reason})" if reason else ""
        n = res.get("cookies_n", 0)
        xu = "есть" if res.get("xf_user") else "НЕТ"
        cause = res.get("cause", "")
        if res.get("ok"):
            self._log(f"✅ Быстрый путь РАБОТАЕТ{where}: форум узнал вас по cookies "
                      f"(маркер: {res.get('marker')}, cookies: {n}, xf_user: {xu}). "
                      f"Запросы пойдут через ⚡.", "ok")
        elif cause == "no_cookies":
            self._log(f"❌ Нет cookies для проверки{where}: нажмите «🔑 Войти».", "err")
        elif cause in ("login_form", "redirect_login"):
            _a = res.get("analysis") if isinstance(res.get("analysis"), dict) else {}
            _extra = ""
            if _a:
                _extra = (f" Разбор страницы: заголовок «{_a.get('title', '?')}», "
                          f"маркеров входа: {len(_a.get('markers', []))} "
                          f"(сильных: {len(_a.get('strong', []))}), "
                          f"контент: {'есть' if _a.get('content_ok') else 'нет'}.")
            self._log(f"❌ Форум НЕ узнал сессию{where} ({cause}, cookies: {n}, xf_user: {xu}).{_extra} "
                      f"Быстрый путь будет падать в браузер. Нажмите «🔑 Войти» заново "
                      f"(с галочкой «Запомнить меня»).", "err")
        else:
            self._log(f"⚠ Быстрый путь под вопросом{where}: {cause} "
                      f"(cookies: {n}, xf_user: {xu}). Если форум требует вход — "
                      f"нажмите «🔑 Войти» заново.", "warn")

    def _do_login(self):
        if self._running:
            return
        self._set_busy(True)
        self._log("=" * 50, "head")
        self._log("🔑 Открытие браузера для авторизации...", "head")

        def worker():
            t0 = time.monotonic()
            pid = self._start_emitter("🔑 Авторизация")
            em = self._emitter
            try:
                s_init = em.step_added(pid, "Инициализация браузера", "🌐")
                em.step_state(s_init, "running")
                browser = Browser()
                ok = browser.start(log_cb=lambda s: self._log(s, "info"), emitter=em, parent_id=s_init)
                if not ok:
                    em.step_state(s_init, "error", "Chrome не запущен")
                    em.process_finished("error", time.monotonic() - t0)
                    self._set_busy(False)
                    return
                em.step_state(s_init, "done")
                self._login_browser = browser
                s_open = em.step_added(pid, "Открытие страницы входа", "🌐")
                em.step_state(s_open, "running")
                try:
                    browser.driver.get(FORUM_LOGIN_URL)
                    em.step_state(s_open, "done")
                except Exception as e:
                    em.step_state(s_open, "error", str(e)[:80])
                    self._log(f"⚠ {e}", "warn")
                s_wait = em.step_added(pid, "Ожидание ручного входа пользователя", "⏳")
                em.step_state(s_wait, "running")
                self.after(500, self._prompt_login_complete)
            except Exception as e:
                self._log(f"❌ {e}", "err")
                get_logger().exception(e)
                em.process_finished("error", time.monotonic() - t0)
                self._set_busy(False)

        threading.Thread(target=worker, daemon=True).start()

    def _reset_browser_profile(self):
        if self._running:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.")
            return
        r = messagebox.askyesno(
            "Сбросить профиль браузера",
            "Это удалит сохранённый профиль Chrome (куки/кэш антибот-проверки).\n"
            "Понадобится войти на форум заново. Продолжить?"
        )
        if not r:
            return
        try:
            if PERSISTENT_PROFILE.exists():
                shutil.rmtree(PERSISTENT_PROFILE, ignore_errors=True)
            self._log("🧹 Профиль браузера сброшен. Нажмите «🔑 Войти» заново.", "warn")
        except Exception as e:
            self._log(f"⚠ Не удалось сбросить профиль: {e}", "err")

    def _prompt_login_complete(self):
        top = tk.Toplevel(self)
        top.title("Авторизация")
        top.configure(bg=C["panel"])
        top.geometry("500x260")
        top.resizable(False, False)
        top.transient(self)
        top.grab_set()

        tk.Label(top, text="🔑  Авторизация на форуме", bg=C["panel"], fg=C["accent"],
                 font=("Segoe UI", 13, "bold")).pack(pady=(20, 10))

        info = (
            "1. Перейдите в окно Chrome, которое только что открылось.\n"
            "2. Войдите на форуме своим логином и паролем.\n"
            "3. Убедитесь, что вы видите свой профиль в шапке форума.\n"
            "4. Вернитесь сюда и нажмите «✅ Я вошёл»."
        )
        tk.Label(top, text=info, bg=C["panel"], fg=C["text"], font=("Segoe UI", 9), justify="left").pack(padx=20)

        btns = tk.Frame(top, bg=C["panel"])
        btns.pack(pady=15)

        def on_ok():
            top.destroy()
            self._save_session_cookies()

        def on_cancel():
            top.destroy()
            self._log("↩ Авторизация отменена", "warn")
            try:
                if self._login_browser:
                    self._login_browser.close()
            except Exception:
                pass
            self._login_browser = None
            self._set_busy(False)

        self._mk_btn(btns, "✅ Я вошёл", on_ok, C["green"]).pack(side="left", padx=6)
        self._mk_btn(btns, "❌ Отмена", on_cancel, C["red"]).pack(side="left", padx=6)

    def _save_session_cookies(self):
        def worker():
            t0 = time.monotonic()
            em = self._emitter
            pid = em._process_id if em else None
            try:
                s_check = None
                if em and pid:
                    s_check = em.step_added(pid, "Проверка авторизации", "🍪")
                    em.step_state(s_check, "running")
                browser = self._login_browser
                logged = browser.check_logged_in(FORUM_BASE_URL, log_cb=lambda s: self._log(s, "info"))
                cookies = browser.export_cookies()
                if em and s_check:
                    if logged:
                        em.step_state(s_check, "done", f"xf_user найден, {len(cookies)} cookies")
                    else:
                        em.step_state(s_check, "warn", "Авторизация не подтверждена")
                s_export = None
                if em and pid:
                    s_export = em.step_added(pid, "Экспорт и сохранение cookies", "📦")
                    em.step_state(s_export, "running")
                self.project.save_cookies(cookies)
                self.http.set_cookies(cookies)
                if not has_xf_session_cookie(cookies):
                    self._log("⚠ В cookies НЕТ xf_user — похоже, вход был БЕЗ галочки «Запомнить меня»: "
                              "быстрый путь (⚡cookies) перестанет работать после закрытия браузера. "
                              "Войдите заново с галочкой.", "warn")
                self._logged_in = logged
                self._update_login_indicator()
                names = sorted(set(c.get("name", "") for c in cookies))
                self._log(
                    f"🍪 Экспортировано cookies: {len(cookies)} ({', '.join(names[:10])}{'…' if len(names) > 10 else ''})",
                    "debug")
                if logged:
                    self._log("✅ Авторизация подтверждена, cookies сохранены", "ok")
                    self._status("✅ Авторизация успешна. Теперь можно сканировать.")
                else:
                    self._log("⚠ Cookies сохранены, но авторизация не подтверждена", "warn")
                if em and s_export:
                    em.step_state(s_export, "done", f"{len(cookies)} cookies")
                s_fb = None
                if em and pid:
                    s_fb = em.step_added(pid, "Привязка браузера как фолбэк", "🌐")
                    em.step_state(s_fb, "running")
                with self._fetch_browser_lock:
                    self._fetch_browser = browser
                self.http.browser_fallback = self._browser_fetch
                self._login_browser = None
                self._log("🌐 Браузер оставлен активным как фолбэк для обхода антибота при сканировании", "info")
                if em and s_fb:
                    em.step_state(s_fb, "done")
                # v1.19: сразу проверяем, узнаёт ли форум cookies быстрым путём.
                self._verify_fast_session_async("после входа")
                if em:
                    em.process_finished("done", time.monotonic() - t0)
            except Exception as e:
                self._log(f"❌ {e}", "err")
                get_logger().exception(e)
                if em:
                    em.process_finished("error", time.monotonic() - t0)
            finally:
                self._set_busy(False)

        threading.Thread(target=worker, daemon=True).start()

    def _browser_fetch(self, url: str):
        """
        Вызывается из HttpClient для получения HTML через реальный браузер.

        ⚠ КРИТИЧНО: физически это ОДНО окно/вкладка Selenium — оно не может
        обслуживать два запроса одновременно. Раньше лок держался только на
        момент чтения self._fetch_browser, а сам driver.get(url) выполнялся
        БЕЗ защиты. Из-за этого при параллельном сканировании нескольких
        выбранных разделов (Scanner.scan_deep запускает DFS каждого корня
        в отдельном потоке) один поток успевал перенаправить вкладку на
        свой URL прямо во время ожидания загрузки у другого потока —
        в результате оба потока получали содержимое ОДНОЙ и той же
        (последней загруженной) страницы. Это и проявлялось как
        "дублирование" названий разделов/тем при множественном выборе.

        Исправление: лок держится на ВСЁ время запроса (навигация + ожидание
        загрузки), поэтому запросы к браузеру теперь строго очередь,
        один за другим, независимо от того, сколько потоков сканирует.
        """
        with self._fetch_browser_lock:
            browser = self._fetch_browser
            if not browser or not browser.driver:
                return None
            t_start = time.monotonic()
            unified_telemetry_event("browser", "fetch_start", url=url)
            get_logger().info(f"[BROWSER] [NAVIGATE] Запрос страницы через браузер: {url}")
            try:
                res = browser.get(url)
                dur = time.monotonic() - t_start
                size_kb = len(res) // 1024 if res else 0
                is_ok = html_ok(res) if res else False
                get_logger().info(f"[BROWSER] [NAVIGATE_DONE] URL: {url} | Длительность: {dur:.2f}с | Размер: {size_kb} КБ | Валиден: {is_ok}")
                unified_telemetry_event("browser", "fetch_done", url=url, duration_sec=dur, size_bytes=len(res) if res else 0, html_ok=is_ok)
                return res
            except Exception as e:
                dur = time.monotonic() - t_start
                get_logger().warning(f"[BROWSER] [NAVIGATE_ERROR] _browser_fetch({url}): {e} (за {dur:.2f}с)")
                unified_telemetry_event("browser", "fetch_error", url=url, duration_sec=dur, error=str(e))
                return None

    def _ensure_fetch_browser(self, log_cb=None, emitter=None, parent_id=None) -> bool:
        cb = log_cb or self._log
        em = emitter
        with self._fetch_browser_lock:
            if self._fetch_browser and self._fetch_browser.driver:
                unified_telemetry_event("browser", "already_running")
                get_logger().info("[BROWSER] [STATUS] Фолбэк-браузер уже активен и готов")
                return True
        cookies = self.http.get_cookies() or self.project.load_cookies()
        if cookies:
            self.http.set_cookies(cookies)
        else:
            cb("⚠ Сохранённых cookies нет — пробую запустить браузер на сохранённом профиле...", "warn")
        cb("🌐 Запускаю фоновый браузер для обхода антибота "
           "(используются сохранённые cookies, повторный логин не нужен)...", "info")
        s_start = None
        if em and parent_id:
            s_start = em.step_added(parent_id, "Запуск нового браузера", "🌐")
            em.step_state(s_start, "running")
        browser = Browser()
        ok = browser.start(log_cb=lambda s: self._log(s, "debug"), emitter=em, parent_id=s_start)
        if not ok or not browser.driver:
            cb("❌ Не удалось поднять фоновый браузер-фолбэк", "err")
            if em and s_start:
                em.step_state(s_start, "error")
            return False
        if em and s_start:
            em.step_state(s_start, "done")
        s_nav = None
        if em and parent_id:
            s_nav = em.step_added(parent_id, "Переход на форум и применение cookies", "🌐")
            em.step_state(s_nav, "running")
        try:
            browser.driver.get(FORUM_BASE_URL)
            time.sleep(1)
            applied = 0
            for c in cookies:
                name = c.get("name")
                if not name:
                    continue
                try:
                    browser.driver.add_cookie({
                        "name": name,
                        "value": c.get("value", ""),
                        "domain": (c.get("domain") or FORUM_HOST).lstrip("."),
                        "path": c.get("path", "/"),
                    })
                    applied += 1
                except Exception:
                    pass
            browser.driver.get(FORUM_BASE_URL)
            time.sleep(2)
            cb(f"  🍪 В браузер применено cookies: {applied}/{len(cookies)}", "debug")
            try:
                _logged = browser.check_logged_in(FORUM_BASE_URL, log_cb=lambda s: None)
            except Exception:
                _logged = False
            if _logged:
                try:
                    _fresh = browser.export_cookies()
                except Exception:
                    _fresh = []
                if _fresh:
                    self.http.set_cookies(_fresh)
                    self._logged_in = True
                    try:
                        self.project.save_cookies(_fresh)
                    except Exception:
                        pass
                    cb(f"  ✅ Сессия в браузере активна, cookies обновлены ({len(_fresh)})", "ok")
                    try:
                        self._update_login_indicator()
                    except Exception:
                        pass
            else:
                cb("  ⚠ В браузере нет активной сессии — для закрытых разделов нужен ручной вход («🔑 Войти»)",
                   "warn")
            if em and s_nav:
                em.step_state(s_nav, "done", f"{applied}/{len(cookies)} cookies")
        except Exception as e:
            cb(f"⚠ Ошибка применения cookies в браузере: {e}", "warn")
            if em and s_nav:
                em.step_state(s_nav, "warn", str(e)[:60])
        with self._fetch_browser_lock:
            self._fetch_browser = browser
        self.http.browser_fallback = self._browser_fetch
        cb("✅ Фоновый браузер-фолбэк готов и будет использоваться при блокировках", "ok")
        get_logger().info("[BROWSER] [READY] Фоновый браузер успешно инициализирован и подключён как фолбэк")
        unified_telemetry_event("browser", "ready", cookies_count=len(cookies))
        return True

    def _do_scan(self):
        if self._running:
            return
        self._ensure_cookies_loaded()
        if not self.http.get_cookies():
            r = messagebox.askyesno(
                "Нет авторизации",
                "Cookies не найдены. Продолжить без авторизации?"
            )
            if not r:
                return
        self._abort.clear()
        self._set_busy(True)
        self._log("=" * 50, "head")
        self._log("🚀 ЭТАП 1: Сканирование верхнего уровня форума", "head")
        self._log("   После завершения — пометьте разделы и нажмите «Этап 2»", "info")

        def worker():
            t0 = time.monotonic()
            pid = self._start_emitter("🔍 Этап 1: Сканирование")
            em = self._emitter
            try:
                self.http.fast_enabled = self.v_fast.get()
                self.http.ensure_real_ua()
                s_tr = em.step_added(pid, "Выбор транспорта", "⚡")
                em.step_state(s_tr, "running")
                if self.http.fast_enabled and self.http.get_cookies():
                    em.step_state(s_tr, "done", "⚡ cookies, браузер — по требованию")
                    self._log("⚡ Быстрый режим: запросы через cookies, браузер поднимется только при блокировках",
                              "info")
                else:
                    s_fb = em.step_added(s_tr, "Проверка фолбэк-браузера", "🌐")
                    em.step_state(s_fb, "running")
                    if not self._ensure_fetch_browser(emitter=em, parent_id=s_fb):
                        em.step_state(s_fb, "error", "Браузер недоступен")
                        em.step_state(s_tr, "error", "Нет транспорта")
                        em.process_finished("error", time.monotonic() - t0)
                        self._log(
                            "❌ Сканирование отменено: нет cookies для быстрого пути, браузер недоступен. "
                            "Сначала нажмите «🔑 Войти».", "err"
                        )
                        self._status("❌ Нет транспорта — сканирование отменено")
                        return
                    em.step_state(s_fb, "done")
                    em.step_state(s_tr, "done", "🌐 только браузер")
                s_snap = em.step_added(pid, "Снимок состояния ДО", "📸")
                em.step_state(s_snap, "running")
                before_snapshot = self._snapshot_state()
                em.step_state(s_snap, "done")
                scanner = Scanner(
                    self.http, self.executor, self._abort,
                    log_cb=lambda s: self._log(s),
                    progress_cb=lambda s: self._status(s),
                    debug_cb=lambda s: self._debug(s),
                    emitter=em, parent_id=pid,
                    project_dir=self.project.dir,
                )
                self._scanner = scanner
                nodes = scanner.scan_top_level()
                if not nodes:
                    self._log(
                        "❌ Этап 1: пустой результат сканирования — "
                        "СУЩЕСТВУЮЩАЯ структура НЕ изменена и НЕ перезаписана.", "err"
                    )
                    self._status("❌ Этап 1: сбой, старые данные сохранены")
                    em.process_finished("error", time.monotonic() - t0)
                    return
                s_merge = em.step_added(pid, "Слияние с предыдущим состоянием", "🔄")
                em.step_state(s_merge, "running")
                merge_preserve_state(nodes, self.nodes)
                em.step_state(s_merge, "done")
                self.nodes = nodes
                s_save = em.step_added(pid, "Сохранение структуры в JSON", "💾")
                em.step_state(s_save, "running")
                if self.project.save_struct(nodes):
                    self._log(f"💾 Структура сохранена: {self.project.struct}", "ok")
                    em.step_state(s_save, "done")
                else:
                    em.step_state(s_save, "warn", "Пустая структура")
                cnt = len(nodes)
                s_build = em.step_added(pid, "Перестроение дерева в GUI", "🖥")
                em.step_state(s_build, "running")

                def _after_build():
                    self._build_tree(nodes)
                    self._restore_checks()
                    self._save_state()
                    after_snapshot = self._snapshot_state()
                    diff = self._diff_state(before_snapshot, after_snapshot)
                    self._log_state_diff(diff, "Этап 1")
                    if em:
                        em.step_state(s_build, "done")
                        em.process_finished("done", time.monotonic() - t0)

                self.after(0, self._guarded_after_build(_after_build, "Этап 1"))
                self._status(
                    f"✅ Этап 1 завершён: {cnt} {plural(cnt, 'раздел', 'раздела', 'разделов')}. "
                    f"Пометьте нужные → «Этап 2»."
                )
            except Exception as e:
                self._log(f"❌ {e}", "err")
                get_logger().exception(e)
                if em:
                    em.process_finished("error", time.monotonic() - t0)
            finally:
                self._set_busy(False)
                self._scanner = None

        threading.Thread(target=worker, daemon=True).start()

    def _open_participation_window(self):
        ParticipationWindow(self, self)

    def _participation_items(self):
        items = []

        def walk(node, depth):
            items.append((node, depth))
            for child in node.children:
                walk(child, depth + 1)

        for node in self.nodes or []:
            walk(node, 0)

        return items

    def _participation_config_present(self):
        cfg = self.project.load_config()
        return "participation_sections" in cfg

    def _participation_selected_urls(self):
        cfg = self.project.load_config()

        if "participation_sections" not in cfg:
            return None

        return set(cfg.get("participation_sections", []))

    def _participation_allowed_ids(self):
        selected = self._participation_selected_urls()

        if selected is None:
            return None

        allowed = set()

        def walk(node, parent_allowed):
            current_allowed = parent_allowed or (node.url in selected)

            if current_allowed:
                allowed.add(id(node))

            for child in node.children:
                walk(child, current_allowed)

        for node in self.nodes or []:
            walk(node, False)

        return allowed

    def _node_participates(self, node, allowed_ids=None):
        if allowed_ids is None:
            allowed_ids = self._participation_allowed_ids()

        if allowed_ids is None:
            return True

        return id(node) in allowed_ids

    def _subtree_has_participation(self, node, allowed_ids=None):
        if allowed_ids is None:
            allowed_ids = self._participation_allowed_ids()

        if allowed_ids is None:
            return True

        def walk(n):
            if id(n) in allowed_ids:
                return True

            for child in n.children:
                if walk(child):
                    return True

            return False

        return walk(node)

    def _participation_top_selected_nodes(self):
        selected = self._participation_selected_urls()

        if selected is None:
            return []

        top = []

        def walk(node, parent_active):
            current_active = parent_active or (node.url in selected)

            if current_active and not parent_active:
                top.append(node)

            for child in node.children:
                walk(child, current_active)

        for node in self.nodes or []:
            walk(node, False)

        return top

    def _is_anchor_node(self, node):
        return bool(node) and ((node.url or "").startswith("/#") or (node.url or "").startswith("#"))

    def _server_root_nodes(self):
        return [node for node in self.nodes or [] if node.mark == "server"]

    def _ask_selected_servers(self, server_nodes, action_text="Продолжить", show_stage3_mode=False):
        result = {"nodes": None, "stage3_mode": None}

        cfg = self.project.load_config()
        saved_urls = set(cfg.get("selected_server_urls", []))
        has_saved = "selected_server_urls" in cfg
        saved_mode = str(cfg.get("stage3_mode", STAGE3_MODE_WEB) or STAGE3_MODE_WEB).strip().lower()
        if saved_mode not in (STAGE3_MODE_WEB, STAGE3_MODE_JSON):
            saved_mode = STAGE3_MODE_WEB

        top = tk.Toplevel(self)
        top.title("Выбор параметров формирования" if show_stage3_mode else "Выбор серверов")
        top.configure(bg=C["panel"])
        top.geometry("600x640" if show_stage3_mode else "560x560")
        top.transient(self)
        top.grab_set()

        mode_var = tk.StringVar(value=saved_mode)

        if show_stage3_mode:
            mode_box = tk.LabelFrame(
                top,
                text="Режим Этапа 3 (Сформировать документы):",
                bg=C["panel"], fg=C["accent"], font=("Segoe UI", 10, "bold"),
                padx=10, pady=8
            )
            mode_box.pack(fill="x", padx=10, pady=(10, 6))

            rb_web = tk.Radiobutton(
                mode_box,
                text=f"🌐 {STAGE3_MODE_LABELS[STAGE3_MODE_WEB]} (загрузка с форума + создание .json + .docx)",
                variable=mode_var,
                value=STAGE3_MODE_WEB,
                bg=C["panel"], fg=C["text"], activebackground=C["panel"],
                selectcolor=C["entry"], font=("Segoe UI", 9, "bold"),
                anchor="w"
            )
            rb_web.pack(fill="x", anchor="w", pady=2)

            rb_json = tk.Radiobutton(
                mode_box,
                text=f"📁 {STAGE3_MODE_LABELS[STAGE3_MODE_JSON]} (из папок «Темы» с новым промтом, без сети)",
                variable=mode_var,
                value=STAGE3_MODE_JSON,
                bg=C["panel"], fg=C["text"], activebackground=C["panel"],
                selectcolor=C["entry"], font=("Segoe UI", 9, "bold"),
                anchor="w"
            )
            rb_json.pack(fill="x", anchor="w", pady=2)

        tk.Label(
            top,
            text="Выберите серверы для обработки:",
            bg=C["panel"], fg=C["accent"], font=("Segoe UI", 10, "bold")
        ).pack(anchor="w", padx=10, pady=(6 if show_stage3_mode else 10, 2))

        btns_top = tk.Frame(top, bg=C["panel"])
        btns_top.pack(anchor="w", padx=10, pady=(0, 5))

        rows = []

        def select_all():
            for _, var in rows:
                var.set(True)

        def unselect_all():
            for _, var in rows:
                var.set(False)

        self._mk_btn(btns_top, "Выбрать все", select_all, C["green"], small=True).pack(side="left", padx=2)
        self._mk_btn(btns_top, "Убрать все", unselect_all, C["red"], small=True).pack(side="left", padx=2)

        scroll = tk.Frame(top, bg=C["panel"])
        scroll.pack(fill="both", expand=True, padx=10, pady=5)

        canvas = tk.Canvas(scroll, bg=C["panel"], highlightthickness=0)
        vsb = ttk.Scrollbar(scroll, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        frame = tk.Frame(canvas, bg=C["panel"])
        win = canvas.create_window((0, 0), window=frame, anchor="nw")

        frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(win, width=e.width))

        try:
            _azb_rows = load_azb_map(self.project.dir)
        except Exception:
            _azb_rows = {}
        for node in server_nodes:
            var = tk.BooleanVar(value=True if not has_saved else node.url in saved_urls)

            cb = tk.Checkbutton(
                frame,
                text=f"{node.title}  ·  АЗБ: {((_azb_rows.get(node.url, {}) or {}).get('azb')) or '—'}",
                variable=var,
                bg=C["panel"], fg=C["text"], activebackground=C["panel"],
                selectcolor=C["entry"], font=("Segoe UI", 9),
                anchor="w"
            )

            cb.pack(fill="x", anchor="w", pady=1)
            rows.append((node, var))

        bottom = tk.Frame(top, bg=C["panel"])
        bottom.pack(fill="x", padx=10, pady=5)

        def on_ok():
            chosen = [node for node, var in rows if var.get()]

            if not chosen:
                messagebox.showwarning(
                    "Ничего не выбрано",
                    "Отметьте хотя бы один сервер.",
                    parent=top
                )
                return

            chosen_mode = mode_var.get() if show_stage3_mode else None
            cfg_update = {"selected_server_urls": [n.url for n in chosen]}
            if chosen_mode:
                cfg_update["stage3_mode"] = chosen_mode
            self.project.save_config(cfg_update)
            result["nodes"] = chosen
            result["stage3_mode"] = chosen_mode
            top.destroy()

        def on_cancel():
            result["nodes"] = None
            result["stage3_mode"] = None
            top.destroy()

        self._mk_btn(bottom, action_text, on_ok, C["green"]).pack(side="left", padx=2)
        self._mk_btn(bottom, "Отмена", on_cancel, C["red"]).pack(side="left", padx=2)

        top.protocol("WM_DELETE_WINDOW", on_cancel)
        top.wait_window()

        if show_stage3_mode:
            return result["nodes"], result["stage3_mode"]
        return result["nodes"]

    def _node_server_url(self, node) -> str:
        """v1.52: сервер-владелец узла — сначала по URL, потом по дереву.

        Раньше принадлежность определялась только по `_tree_iid`, и если у
        корня сервера iid не совпадал с текущим деревом, владелец считался
        неизвестным — такой узел проходил фильтр и сканировался, даже когда
        его сервер не выбран в окне «Выберите серверы для обработки».
        """
        url = getattr(node, "url", "") or ""
        servers = [(sn.url or "") for sn in self._server_root_nodes()]
        own = owner_server_url(url, servers)
        if own:
            return norm_url(own).rstrip("/")

        iid = getattr(node, "_tree_iid", None)
        if not iid:
            return ""
        by_iid = {}
        for sn in self._server_root_nodes():
            siid = getattr(sn, "_tree_iid", None)
            if siid and (sn.url or ""):
                by_iid[siid] = norm_url(sn.url).rstrip("/")
        cur = iid
        while cur:
            if cur in by_iid:
                return by_iid[cur]
            cur = self.tree.parent(cur)
        return ""

    def _selected_nodes_for_stage2(self, selected_servers):
        all_server_iids = set()

        for node in self._server_root_nodes():
            iid = getattr(node, "_tree_iid", None)
            if iid:
                all_server_iids.add(iid)

        selected_server_iids = set()

        for node in selected_servers:
            iid = getattr(node, "_tree_iid", None)
            if iid:
                selected_server_iids.add(iid)

        def owner_server_iid(iid):
            cur = iid

            while cur:
                if cur in all_server_iids:
                    return cur
                cur = self.tree.parent(cur)

            return None

        def allowed_iid(iid):
            own = owner_server_iid(iid)

            if own is None:
                return True

            return own in selected_server_iids

        chosen_urls = [norm_url(n.url or "").rstrip("/") for n in selected_servers]
        owners = owner_server_map(self._server_root_nodes())

        seen = set()
        selected = []

        for iid, var in self._checks.items():
            if not var.get():
                continue

            node = self._nmap.get(iid)
            if node is None:
                continue

            if self._is_anchor_node(node):
                continue

            # v1.52: главный фильтр — сервер-владелец по дереву (owner_map),
            # затем по URL/дереву. Неизвестный владелец разрешён.
            owner = owners.get(id(node)) or self._node_server_url(node)
            if not server_allowed(owner, chosen_urls):
                continue

            if not allowed_iid(iid):
                continue

            parent_iid = self.tree.parent(iid)
            is_child_of_selected = False

            while parent_iid:
                parent_node = self._nmap.get(parent_iid)
                parent_var = self._checks.get(parent_iid)

                if parent_var and parent_var.get() and not self._is_anchor_node(parent_node) and allowed_iid(
                        parent_iid):
                    is_child_of_selected = True
                    break

                parent_iid = self.tree.parent(parent_iid)

            if is_child_of_selected:
                continue

            node_id = id(node)

            if node_id in seen:
                continue

            seen.add(node_id)
            selected.append(node)

        return selected

    def _filter_nodes_by_selected_servers(self, nodes, selected_servers):
        all_server_iids = set()

        for node in self._server_root_nodes():
            iid = getattr(node, "_tree_iid", None)
            if iid:
                all_server_iids.add(iid)

        selected_server_iids = set()

        for node in selected_servers:
            iid = getattr(node, "_tree_iid", None)
            if iid:
                selected_server_iids.add(iid)

        def owner_server_iid(iid):
            cur = iid

            while cur:
                if cur in all_server_iids:
                    return cur
                cur = self.tree.parent(cur)

            return None

        chosen_urls = [norm_url(n.url or "").rstrip("/") for n in selected_servers]
        owners = owner_server_map(self._server_root_nodes())

        result = []

        for node in nodes:
            own = owners.get(id(node)) or self._node_server_url(node)
            if not server_allowed(own, chosen_urls):
                continue

            iid = getattr(node, "_tree_iid", None)
            if own or not iid:
                result.append(node)
                continue

            owner = owner_server_iid(iid)
            if owner is None or owner in selected_server_iids:
                result.append(node)

        return result

    def _compute_server_azb(self, selected_servers, scanner, em=None, parent_id=None):
        """v1.28: АЗБ выбранных серверов — средняя дата тем «Законодательной базы».

        Считается ПЕРВЫМ делом на Этапе 2, до сканирования. Возвращает
        {server_url: entry}; каждая entry также сохраняется в azb.json.
        """
        out = {}
        for sn in selected_servers or []:
            if self._abort.is_set():
                break
            try:
                skey = sn.url or ""
            except Exception:
                continue
            if not skey:
                continue
            title = getattr(sn, "title", "") or skey
            zb = None
            try:
                zb = find_zb_section(sn)
            except Exception:
                zb = None
            if zb is None:
                self._log(f"📊 АЗБ «{title}»: раздел «{ZB_SECTION_NAME}» не найден — без фильтра по дате", "warn")
                entry = {"title": title, "azb": "", "dated": 0, "total": 0,
                         "section": "", "updated": time.strftime("%d.%m.%Y %H:%M")}
                save_azb_entry(self.project.dir, skey, entry)
                out[skey] = entry
                continue
            self._log(f"📊 АЗБ «{title}»: читаю «{zb.title}»…", "info")
            topics = []
            try:
                _soup = scanner._fetch_soup(zb.url, emitter=em, parent_id=parent_id)
                if _soup is not None:
                    topics = extract_threads(_soup, base_of(zb.url))
            except Exception as e:
                self._log(f"📊 АЗБ «{title}»: не удалось прочитать раздел ({e})", "warn")
            dates = []
            dated_urls = {}
            for t in topics or []:
                if self._abort.is_set():
                    break
                try:
                    u = t.get("url", "")
                except Exception:
                    continue
                if not u:
                    continue
                try:
                    html = self.http.get(u)
                except Exception:
                    continue
                d = extract_thread_creation_date(html) if html else ""
                if d:
                    dates.append(d)
                    dated_urls[norm_thread_url(u)] = d
            if dated_urls:
                try:
                    save_thread_dates(self.project.dir, dated_urls)
                except Exception:
                    pass
            azb = average_date_str(dates)
            entry = {"title": title, "azb": azb, "dated": len(dates),
                     "total": len(topics or []), "section": zb.title,
                     "section_url": zb.url,
                     "updated": time.strftime("%d.%m.%Y %H:%M")}
            save_azb_entry(self.project.dir, skey, entry)
            out[skey] = entry
            if azb:
                self._log(f"📊 АЗБ «{title}»: {azb} (дат: {len(dates)}/{len(topics or [])})", "ok")
            else:
                self._log(f"📊 АЗБ «{title}»: даты не найдены (тем: {len(topics or [])}) — без фильтра по дате", "warn")
        return out

    def _do_scan_deep(self, _servers=None, _chain=False):
        if self._running:
            return
        # v1.47: пауза из полей панели «Конвейер» (общая для Этапов 2/3)
        self._apply_delay_settings(save=True, log=False)
        if not self.nodes:
            messagebox.showinfo(
                "Нет данных",
                "Сначала просканируйте структуру (кнопка «🔍 Сканировать»)."
            )
            return
        server_nodes = self._server_root_nodes()
        if not server_nodes:
            messagebox.showwarning(
                "Нет серверов",
                "Отметьте хотя бы один корневой раздел как «Сервер»."
            )
            return
        # v1.27: цепочка «Выполнить всё» передаёт серверы, выбранные один раз.
        if _servers is None:
            selected_servers = self._ask_selected_servers(server_nodes, "Сканировать")
            if selected_servers is None:
                self._log("↩ Выбор серверов отменён", "warn")
                return
        else:
            selected_servers = list(_servers)
        selected = self._selected_nodes_for_stage2(selected_servers)
        if not selected:
            messagebox.showwarning(
                "Ничего не выбрано",
                "В выбранных серверах нет разделов с отметкой «Выбор»."
            )
            return
        self.http.fast_enabled = self.v_fast.get()
        if not (self.http.fast_enabled and self.http.get_cookies()) and not self._ensure_fetch_browser():
            messagebox.showerror(
                "Нет транспорта",
                "Нет cookies для быстрого пути и браузер недоступен.\nСначала нажмите «🔑 Войти»."
            )
            return
        self._abort.clear()
        self._set_busy(True)
        # v1.27: цепочка взводится только при реальном старте Этапа 2.
        self._chain = {"servers": list(selected_servers)} if _chain else None
        self._log("=" * 50, "head")
        self._log(f"🔍 ЭТАП 2: Глубокое сканирование {len(selected)} {plural(len(selected), 'раздел', 'раздела', 'разделов')}", "head")
        # v1.52: явный список серверов в обработке — чтобы в логе было видно,
        # кого именно сканируем (и кого сканировать НЕ должны).
        _srv_names = ", ".join((getattr(sn, "title", "") or getattr(sn, "url", ""))
                               for sn in selected_servers)
        self._log(f"🖥 Серверы в обработке ({len(selected_servers)}): {_srv_names}", "info")

        def worker():
            t0 = time.monotonic()
            _sel_total = sum(len(flatten_nodes([n])) for n in selected)
            pid = self._start_emitter(f"🔍 Этап 2: Глубокое сканирование ({len(selected)} {plural(len(selected), 'раздел', 'раздела', 'разделов')})", _sel_total)
            em = self._emitter
            self.http.fast_enabled = self.v_fast.get()
            self.http.ensure_real_ua()
            try:
                s_snap = em.step_added(pid, "Снимок состояния ДО", "📸")
                em.step_state(s_snap, "running")
                before_snapshot = self._snapshot_state()
                em.step_state(s_snap, "done")
                scanner = Scanner(
                    self.http, self.executor, self._abort,
                    log_cb=lambda s: self._log(s),
                    progress_cb=lambda s: self._status(s),
                    debug_cb=lambda s: self._debug(s),
                    emitter=em, parent_id=pid,
                )
                self._scanner = scanner
                all_known = flatten_nodes(self.nodes)
                scanner._visited = {
                    norm_url(n.url)
                    for n in all_known
                    if not self._is_anchor_node(n)
                }
                for n in selected:
                    scanner._visited.discard(norm_url(n.url))
                s_azb = em.step_added(pid, "АЗБ законодательной базы", "📊")
                em.step_state(s_azb, "running")
                _azb_map = load_azb_map(self.project.dir)
                _azb_map.update(self._compute_server_azb(selected_servers, scanner, em, s_azb))
                _owner_map = owner_server_map(self._server_root_nodes())
                _azb_n = sum(1 for v in _azb_map.values() if (v or {}).get("azb"))
                em.step_state(s_azb, "done", f"АЗБ есть: {_azb_n}")
                scanner.scan_deep(
                    selected, owner_map=_owner_map, azb_map=_azb_map,
                    allowed_prefixes=[n.url for n in selected_servers],
                    server_prefixes=[n.url for n in self._server_root_nodes()],
                )
                s_save = em.step_added(pid, "Сохранение структуры", "💾")
                em.step_state(s_save, "running")
                self.project.save_struct(self.nodes)
                self._log(f"💾 Структура обновлена: {self.project.struct}", "ok")
                em.step_state(s_save, "done")
                disappeared = list(scanner.disappeared_selected_threads)
                new_found = list(scanner.new_threads_found)
                s_build = em.step_added(pid, "Перестроение дерева и восстановление", "🖥")
                em.step_state(s_build, "running")

                def _after_build():
                    self._build_tree(self.nodes)
                    self._apply_pre_scan_selection(before_snapshot, owner_map=_owner_map, azb_map=_azb_map)
                    self._save_state()
                    after_snapshot = self._snapshot_state()
                    diff = self._diff_state(before_snapshot, after_snapshot)
                    self._log_state_diff(diff, "Этап 2")
                    self._record_scan_history(disappeared, new_found)
                    self._save_history()
                    self.after(0, self._update_history_badge)
                    if em:
                        em.step_state(s_build, "done")
                        em.process_finished("done", time.monotonic() - t0)
                    # v1.27: цепочка «Выполнить всё» — дальше Этап 3.
                    self.after(0, self._chain_next_after_stage2)

                self.after(0, self._guarded_after_build(_after_build, "Этап 2"))
                total = sum(len(flatten_nodes([n])) for n in selected)
                self._status(f"✅ Этап 2 завершён. Просканировано: {total} {plural(total, 'узел', 'узла', 'узлов')}")
            except Exception as e:
                self._log(f"❌ {e}", "err")
                get_logger().exception(e)
                if em:
                    em.process_finished("error", time.monotonic() - t0)
                if getattr(self, "_chain", None):
                    self._chain = None
                    self._log("↩ Цепочка «Выполнить всё» прервана (ошибка Этапа 2)", "warn")
            finally:
                self._set_busy(False)
                self._scanner = None

        threading.Thread(target=worker, daemon=True).start()

    # ── v1.53: настройки PDF ──────────────────────────────────────────────
    PDF_ENGINE_LABELS = {
        "builtin": "Встроенный (ReportLab) — без Word, верный текстовый слой",
        "word": "Microsoft Word (COM)",
        "libreoffice": "LibreOffice (headless)",
        "auto": "Авто: встроенный → Word → LibreOffice",
    }

    def _pdf_settings_from_config(self) -> dict:
        cfg = self.project.load_config()
        preset = str(cfg.get("pdf_preset", PDF_PRESET_DEFAULT) or PDF_PRESET_DEFAULT)
        if preset not in PDF_PRESETS:
            preset = PDF_PRESET_DEFAULT
        engine = str(cfg.get("pdf_engine", PDF_ENGINE_DEFAULT) or PDF_ENGINE_DEFAULT)
        if engine not in self.PDF_ENGINE_LABELS:
            engine = PDF_ENGINE_DEFAULT
        size = parse_pdf_size(cfg.get("pdf_size"), None)
        if size is None:
            size = float(PDF_PRESETS[preset]["size"])
        try:
            page_limit = int(cfg.get("pdf_page_limit", 0) or 0)
        except Exception:
            page_limit = 0
        mode = str(cfg.get("pdf_limit_mode", "shrink") or "shrink")
        if mode not in PDF_LIMIT_MODES:
            mode = "shrink"
        docs_mode = str(cfg.get("documents_mode", DOCUMENTS_MODE_SINGLE) or "").strip().lower()
        if docs_mode not in (DOCUMENTS_MODE_SINGLE, DOCUMENTS_MODE_SPLIT):
            docs_mode = DOCUMENTS_MODE_SINGLE
        return {
            "preset": preset,
            "engine": engine,
            "second_large": bool(cfg.get("pdf_second_large", False)),
            "size": size,
            "page_limit": max(0, page_limit),
            "limit_mode": mode,
            "documents_mode": docs_mode,
        }

    def _ask_pdf_settings(self):
        """v1.53: окно «Настройки PDF» — кегль/колонки и движок конвертации."""
        cur = self._pdf_settings_from_config()
        result = {"value": None}

        top = tk.Toplevel(self)
        top.title("Настройки PDF")
        top.configure(bg=C["panel"])
        top.geometry("660x700")
        top.transient(self)
        top.grab_set()

        tk.Label(
            top,
            text="Профиль PDF (влияет на читаемость готового .pdf):",
            bg=C["panel"], fg=C["accent"], font=("Segoe UI", 10, "bold")
        ).pack(anchor="w", padx=12, pady=(12, 4))

        preset_var = tk.StringVar(value=cur["preset"])
        hints = {
            "compact": "4 pt — максимально компактно; основной вариант для .enc",
            "readable": "5 pt — заметно читаемее, страниц примерно на 50% больше",
            "ocr": "6 pt в две колонки — для сканирования/OCR-сервисов",
        }
        for key, info in PDF_PRESETS.items():
            row = tk.Frame(top, bg=C["panel"])
            row.pack(fill="x", padx=14, pady=1)
            tk.Radiobutton(
                row, text=info["label"], variable=preset_var, value=key,
                command=lambda k=key: size_var.set(f"{PDF_PRESETS[k]['size']:g}"),
                bg=C["panel"], fg=C["text"], activebackground=C["panel"],
                selectcolor=C["entry"], font=("Segoe UI", 9, "bold"), anchor="w"
            ).pack(anchor="w")
            tk.Label(row, text=hints.get(key, ""), bg=C["panel"], fg=C["sub"],
                     font=("Segoe UI", 8)).pack(anchor="w", padx=22)

        # v1.55: точный кегль (в т.ч. дробный) и лимит страниц под ИИ.
        size_row = tk.Frame(top, bg=C["panel"])
        size_row.pack(fill="x", padx=14, pady=(8, 2))
        tk.Label(size_row, text="Кегль, pt (можно дробный — 4,5):",
                 bg=C["panel"], fg=C["text"], font=("Segoe UI", 9)).pack(side="left")
        size_var = tk.StringVar(value=f"{cur['size']:g}")
        tk.Spinbox(
            size_row, from_=PDF_SIZE_MIN, to=PDF_SIZE_MAX, increment=0.1,
            textvariable=size_var, width=7, format="%.1f",
            bg=C["entry"], fg=C["text"], insertbackground=C["text"]
        ).pack(side="left", padx=(6, 12))
        tk.Label(size_row, text=f"{PDF_SIZE_MIN:g}–{PDF_SIZE_MAX:g} pt",
                 bg=C["panel"], fg=C["sub"], font=("Segoe UI", 8)).pack(side="left")

        limit_row = tk.Frame(top, bg=C["panel"])
        limit_row.pack(fill="x", padx=14, pady=(2, 2))
        tk.Label(limit_row, text="Лимит страниц на файл (0 — без лимита):",
                 bg=C["panel"], fg=C["text"], font=("Segoe UI", 9)).pack(side="left")
        limit_var = tk.StringVar(value=str(cur["page_limit"] or 0))
        tk.Spinbox(
            limit_row, from_=0, to=1000, increment=1,
            textvariable=limit_var, width=7,
            bg=C["entry"], fg=C["text"], insertbackground=C["text"]
        ).pack(side="left", padx=(6, 12))
        tk.Label(limit_row, text=f"ИИ обычно видит ≤ {PDF_AI_PAGE_HINT} стр. за файл",
                 bg=C["panel"], fg=C["sub"], font=("Segoe UI", 8)).pack(side="left")

        mode_var = tk.StringVar(value=cur["limit_mode"])
        mode_row = tk.Frame(top, bg=C["panel"])
        mode_row.pack(fill="x", padx=14, pady=(0, 2))
        tk.Label(mode_row, text="Если не влезает в лимит:",
                 bg=C["panel"], fg=C["text"], font=("Segoe UI", 9)).pack(side="left")
        for _mk, _ml in PDF_LIMIT_MODES.items():
            tk.Radiobutton(
                mode_row, text=_ml, variable=mode_var, value=_mk,
                bg=C["panel"], fg=C["text"], selectcolor=C["entry"],
                activebackground=C["panel"], font=("Segoe UI", 9)
            ).pack(side="left", padx=(8, 0))

        second_var = tk.BooleanVar(value=cur["second_large"])
        tk.Checkbutton(
            top, text=f"Дополнительно собрать крупный PDF ({PDF_SECOND_LARGE_SIZE:g} pt) для чтения — не шифруется",
            variable=second_var, bg=C["panel"], fg=C["text"],
            activebackground=C["panel"], selectcolor=C["entry"], font=("Segoe UI", 9)
        ).pack(anchor="w", padx=12, pady=(10, 2))

        split_var = tk.BooleanVar(
            value=(cur.get("documents_mode") == DOCUMENTS_MODE_SPLIT))
        tk.Checkbutton(
            top,
            text="Отдельный .docx/.pdf/.enc на каждый документ "
                 "(план: document_plan в config.json)",
            variable=split_var, bg=C["panel"], fg=C["text"],
            activebackground=C["panel"], selectcolor=C["entry"],
            font=("Segoe UI", 9)
        ).pack(anchor="w", padx=12, pady=(6, 2))

        tk.Label(
            top, text="Движок конвертации .docx → .pdf:",
            bg=C["panel"], fg=C["accent"], font=("Segoe UI", 10, "bold")
        ).pack(anchor="w", padx=12, pady=(10, 2))

        engine_var = tk.StringVar(value=self.PDF_ENGINE_LABELS[cur["engine"]])
        labels_to_key = {v: k for k, v in self.PDF_ENGINE_LABELS.items()}
        box = ttk.Combobox(
            top, textvariable=engine_var, state="readonly", width=62,
            values=list(self.PDF_ENGINE_LABELS.values())
        )
        box.pack(anchor="w", padx=14, pady=2)

        tk.Label(
            top,
            text="Встроенный движок не требует Word/LibreOffice и всегда даёт\n"
                 "текстовый слой, из которого копируется и распознаётся кириллица.",
            bg=C["panel"], fg=C["sub"], font=("Segoe UI", 8), justify="left"
        ).pack(anchor="w", padx=14, pady=(4, 0))

        bottom = tk.Frame(top, bg=C["panel"])
        bottom.pack(side="bottom", fill="x", padx=12, pady=10)

        def on_ok():
            engine = labels_to_key.get(engine_var.get(), PDF_ENGINE_DEFAULT)
            size = parse_pdf_size(size_var.get(), None)
            if size is None:
                messagebox.showwarning(
                    "Кегль",
                    f"Введите число от {PDF_SIZE_MIN:g} до {PDF_SIZE_MAX:g} "
                    f"(можно дробное: 4,5).")
                return
            try:
                limit = max(0, int(str(limit_var.get()).strip() or 0))
            except Exception:
                limit = 0
            value = {
                "preset": preset_var.get(),
                "engine": engine,
                "second_large": bool(second_var.get()),
                "size": size,
                "page_limit": limit,
                "limit_mode": mode_var.get(),
                "documents_mode": (DOCUMENTS_MODE_SPLIT if split_var.get()
                                   else DOCUMENTS_MODE_SINGLE),
            }
            self.project.save_config({
                "pdf_preset": value["preset"],
                "pdf_engine": value["engine"],
                "pdf_second_large": value["second_large"],
                "pdf_size": value["size"],
                "pdf_page_limit": value["page_limit"],
                "pdf_limit_mode": value["limit_mode"],
                "documents_mode": value["documents_mode"],
            })
            result["value"] = value
            top.destroy()

        def on_cancel():
            result["value"] = None
            top.destroy()

        self._mk_btn(bottom, "Продолжить", on_ok, C["green"]).pack(side="left", padx=2)
        self._mk_btn(bottom, "Отмена", on_cancel, C["red"]).pack(side="left", padx=2)
        top.protocol("WM_DELETE_WINDOW", on_cancel)
        top.wait_window()
        return result["value"]

    def _do_stage4_pdf_encrypt(self, _servers=None):
        """v1.31: Этап 4 — формирование PDF из сгенерированных .docx и их шифрование через encrypt_tool.py."""
        if self._running:
            return
        server_nodes = self._server_root_nodes()
        if not server_nodes:
            messagebox.showwarning(
                "Нет серверов",
                "Отметьте хотя бы один корневой раздел как «Сервер»."
            )
            return

        if _servers is None:
            selected_servers = self._ask_selected_servers(server_nodes, "Сформировать PDF и зашифровать")
            if selected_servers is None:
                self._log("↩ Выбор серверов отменён", "warn")
                return
        else:
            selected_servers = list(_servers)

        if not selected_servers:
            messagebox.showwarning("Нет серверов", "Выберите хотя бы один сервер.")
            return

        out_dir = self.project.out
        if not out_dir.exists():
            messagebox.showwarning(
                "Нет сформированных документов",
                f"Папка результатов не найдена:\n{out_dir}\nСначала выполните Этап 3."
            )
            return

        # Ищем целевые .docx файлы
        docs_to_process = []
        # 1. Общие правила (если есть)
        common_path = out_dir / "Общие правила" / "Общие правила.docx"
        if common_path.is_file():
            docs_to_process.append(common_path)

        # 2. Серверные .docx
        servers_dir = out_dir / "Серверы"
        for sn in selected_servers:
            dir_name = safe_name(sn.title) or "server"
            fname = f"{safe_name(sn.title)}.docx"
            srv_path = servers_dir / dir_name / fname
            if srv_path.is_file():
                docs_to_process.append(srv_path)
            else:
                # Также проверяем legacy путь напрямую в Общие правила / <server>
                legacy_path = out_dir / "Общие правила" / dir_name / fname
                if legacy_path.is_file():
                    docs_to_process.append(legacy_path)
            # v1.56: отдельные документы (уставы/регламенты/законодательная база).
            docs_dir = servers_dir / dir_name / DOCUMENTS_DIRNAME
            if docs_dir.is_dir():
                for p_doc in sorted(docs_dir.glob("*.docx")):
                    if not p_doc.name.startswith("clean_"):
                        docs_to_process.append(p_doc)

        docs_to_process = list(dict.fromkeys(docs_to_process))
        if not docs_to_process:
            # Если по точным именам не нашли, ищем любые .docx в out_dir (исключая clean_)
            for p in out_dir.rglob("*.docx"):
                if not p.name.startswith("clean_") and not p.parent.name == "Темы":
                    docs_to_process.append(p)

        if not docs_to_process:
            messagebox.showwarning(
                "Нет файлов .docx",
                "В папке результатов не найдено готовых .docx файлов для выбранных серверов.\n"
                "Сначала сформируйте документы на Этапе 3."
            )
            return

        # v1.56: состав .enc — какие темы попадут в каждый документ.
        composition_changes = []
        if _servers is None:
            try:
                composition = collect_documents_composition(
                    out_dir, [getattr(sn, "title", "") for sn in selected_servers])
            except Exception as _ce:
                composition = []
                get_logger().warning(f"composition collect: {_ce}")
            if composition:
                dlg = DocumentCompositionDialog(self, composition)
                self.wait_window(dlg)
                if dlg.result is None:
                    self._log("↩ Состав документов: отмена", "info")
                    return
                for row in dlg.result:
                    _doc = row["doc"]
                    _old = [norm_thread_url(t.get("url", "")) for t in _doc["threads"]]
                    _new = [norm_thread_url(t.get("url", "")) for t in row["threads"]]
                    if _old != _new:
                        composition_changes.append({"doc": _doc,
                                                    "threads": row["threads"]})
                for _ch in composition_changes:
                    self._log(
                        f"📦 «{_ch['doc']['name']}»: тем было "
                        f"{len(_ch['doc']['threads'])}, стало {len(_ch['threads'])}", "info")

        # v1.53: профиль PDF и движок конвертации.
        if _servers is None:
            pdf_cfg = self._ask_pdf_settings()
            if pdf_cfg is None:
                self._log("↩ Настройки PDF отменены", "warn")
                return
        else:
            pdf_cfg = self._pdf_settings_from_config()

        pdf_preset = PDF_PRESETS.get(pdf_cfg.get("preset"), PDF_PRESETS[PDF_PRESET_DEFAULT])
        pdf_engine = pdf_cfg.get("engine", PDF_ENGINE_DEFAULT)
        make_large = bool(pdf_cfg.get("second_large"))
        # v1.55: точный кегль (дробный) и лимит страниц.
        pdf_size = float(pdf_cfg.get("size") or pdf_preset["size"])
        page_limit = int(pdf_cfg.get("page_limit") or 0)
        limit_mode = pdf_cfg.get("limit_mode") or "shrink"

        self._abort.clear()
        self._set_busy(True)
        self._log("=" * 50, "head")
        self._log(f"🔒 Этап 4: Конвертация в PDF и шифрование ({len(docs_to_process)} док.)", "head")
        _limit_note = ""
        if page_limit:
            _limit_note = (f" · лимит {page_limit} стр. "
                           f"({PDF_LIMIT_MODES.get(limit_mode, limit_mode)})")
        _preset_short = {"compact": "Компактный", "readable": "Читаемый", "ocr": "OCR"}
        self._log(
            f"📐 Профиль PDF: {_preset_short.get(pdf_cfg.get('preset'), pdf_preset['label'])} · "
            f"кегль {pdf_size:g} pt · {pdf_preset['columns']} кол. · "
            f"поля {pdf_preset['margin']:g} см · движок: {pdf_engine}{_limit_note}", "info")

        def worker():
            t0 = time.monotonic()
            pid = self._start_emitter(f"🔒 Сформировать PDF и зашифровать ({len(docs_to_process)} док.)")
            em = self._emitter
            s_all = em.step_added(pid, "PDF + Шифрование (encrypt_tool)", "🔐")
            em.step_state(s_all, "running")

            ok_count = 0
            err_count = 0

            # v1.56: пересборка документов с изменённым на этапе 4 составом.
            if composition_changes:
                try:
                    _cfg4 = self.project.load_config() or {}
                except Exception:
                    _cfg4 = {}
                _markup4 = bool(_cfg4.get("doc_markup", True))
                _filters4 = _cfg4.get("topic_filters", getattr(self, "_topic_filters", []))
                _abbr4 = _cfg4.get("abbreviations", getattr(self, "_abbreviations", {}))
                _tel4 = _cfg4.get("telegraph_replacements", getattr(self, "_telegraph", {}))
                _ocr4 = int(_cfg4.get("ocr_min_chars", 0) or 0)
                for _ch in composition_changes:
                    _doc = _ch["doc"]
                    _docx = Path(_doc["docx"])
                    if not _ch["threads"]:
                        self._log(f"🚫 «{_doc['name']}»: все темы сняты — файл не собирается", "warn")
                        try:
                            if _docx in docs_to_process:
                                docs_to_process.remove(_docx)
                        except Exception:
                            pass
                        continue
                    _dirs = topic_search_dirs(out_dir, _doc["docs_dir"])
                    _prompt4 = self._load_prompt_text() if _doc.get("prompt") else ""
                    try:
                        _ok, _n = rebuild_document_docx(
                            _docx, _ch["threads"], _doc["server"],
                            prompt_text=_prompt4, markup=_markup4, search_dirs=_dirs,
                            topic_filters=_filters4, abbreviations=_abbr4,
                            telegraph=_tel4, ocr_min_global=_ocr4)
                    except Exception as _re:
                        _ok, _n = False, 0
                        self._log(f"⚠ Пересборка «{_doc['name']}»: {_re}", "warn")
                    if _ok:
                        self._log(f"♻ «{_doc['name']}» пересобран: тем {_n}", "ok")
                        try:
                            _man = load_documents_manifest(_doc["docs_dir"])
                            if _man:
                                for _it in _man.get("documents") or []:
                                    if _it.get("name") == _doc["name"]:
                                        _it["threads"] = [
                                            {"title": t.get("title", ""),
                                             "url": t.get("url", ""),
                                             "section": t.get("section", "")}
                                            for t in _ch["threads"]]
                                save_documents_manifest(_doc["docs_dir"],
                                                        _man.get("server", ""),
                                                        _man.get("documents") or [])
                        except Exception as _me:
                            get_logger().warning(f"manifest update: {_me}")
                    else:
                        self._log(f"⚠ «{_doc['name']}»: не удалось пересобрать (нет JSON тем?)", "warn")

            for docx_file in docs_to_process:
                if self._abort.is_set():
                    self._log("⏹ Операция прервана пользователем", "warn")
                    break

                doc_step = em.step_added(s_all, f"{docx_file.name}", "📄")
                em.step_state(doc_step, "running")
                pdf_file = docx_file.with_suffix(".pdf")
                enc_file = docx_file.with_suffix(".enc")

                self._log(f"🔄 Конвертация в PDF: {docx_file.name}...", "info")
                size_now = pdf_size
                pages_now = None
                ok_pdf = False
                for _attempt in range(5):
                    ok_pdf = convert_docx_to_pdf(
                        docx_file, pdf_file,
                        size=size_now,
                        columns=pdf_preset["columns"],
                        margin_cm=pdf_preset["margin"],
                        leading_pct=pdf_preset["leading"],
                        engine=pdf_engine,
                    )
                    if not ok_pdf or not pdf_file.is_file():
                        break
                    pages_now = pdf_page_count(pdf_file)
                    if (not page_limit or not pages_now or pages_now <= page_limit
                            or limit_mode in ("split", "none")
                            or size_now <= PDF_SIZE_MIN + 1e-6):
                        break
                    new_size = max(
                        PDF_SIZE_MIN,
                        round(size_now * (page_limit / pages_now) ** 0.5 * 0.97, 1))
                    if new_size >= size_now:
                        new_size = round(max(PDF_SIZE_MIN, size_now - 0.2), 1)
                    self._log(
                        f"📉 {pages_now} стр. > лимита {page_limit}: "
                        f"кегль {size_now:g} → {new_size:g} pt", "info")
                    size_now = new_size
                if not ok_pdf or not pdf_file.is_file():
                    self._log(f"❌ Ошибка создания PDF для {docx_file.name}", "err")
                    if not HAS_REPORTLAB:
                        self._log("   ℹ Установите reportlab: pip install reportlab "
                                  "(или проверьте, что в системе есть Arial/DejaVu/PT Sans)", "warn")
                    em.step_state(doc_step, "failed", "Ошибка PDF")
                    err_count += 1
                    continue

                if pages_now:
                    self._log(
                        f"📄 Страниц: {pages_now} · кегль {size_now:g} pt", "info")

                _eng = {"builtin": "встроенный ReportLab",
                        "word": "Microsoft Word",
                        "libreoffice": "LibreOffice"}.get(last_pdf_engine(),
                                                          last_pdf_engine() or "—")
                self._log(
                    f"✅ Создан PDF ({_eng}): {pdf_file.name} — "
                    f"{pdf_file.stat().st_size // 1024} КБ", "ok")

                # v1.54: проверяем именно текстовый слой — от него зависит,
                # насколько корректно PDF прочитает ИИ/OCR.
                tl = pdf_text_layer_report(pdf_file)
                # v1.56: контроль переносов — строки не должны вылезать за поля.
                ov = pdf_text_overflow(pdf_file, margin_cm=pdf_preset["margin"])
                if ov:
                    if ov["overflow"]:
                        self._log(
                            f"⚠ Переносы: {ov['overflow']} симв. за правым полем "
                            f"(макс. x {ov['max_x']:.1f} при {ov['limit']:.1f})", "warn")
                    else:
                        self._log(
                            f"↔ Переносы: строки в пределах полей "
                            f"(макс. x {ov['max_x']:.1f} из {ov['limit']:.1f})", "info")

                if tl:
                    num = f"{tl['chars']:,}".replace(",", " ")
                    if tl["empty_pages"] or tl["bad_chars"]:
                        self._log(
                            f"⚠ Текстовый слой: {tl['pages']} стр., {num} симв.; "
                            f"пустых стр.: {len(tl['empty_pages'])}, "
                            f"битых символов: {tl['bad_chars']}", "warn")
                        report_integrity_issues(
                            f"{docx_file.name} (PDF)",
                            {"articles": 0, "parts": 0},
                            [f"Текстовый слой: пустые страницы "
                             f"{tl['empty_pages'][:20]}, битых символов {tl['bad_chars']}"])
                    else:
                        self._log(
                            f"🔎 Текстовый слой: {tl['pages']} стр., {num} симв. — "
                            f"извлекается корректно", "ok")

                self._log(f"🔐 Шифрование через encrypt_tool.py: {pdf_file.name}...", "info")
                ok_enc = encrypt_file_with_tool(pdf_file, enc_file)
                if not ok_enc or not enc_file.is_file():
                    self._log(f"❌ Ошибка шифрования {pdf_file.name} (проверьте cryptography / encrypt_tool.py)", "err")
                    em.step_state(doc_step, "failed", "Ошибка шифрования")
                    err_count += 1
                    continue

                self._log(f"🔒 Зашифрован: {enc_file} ({enc_file.stat().st_size} байт)", "ok")

                # v1.53: дополнительный крупный PDF только для чтения (не шифруется).
                if make_large:
                    big_pdf = docx_file.with_name(f"{docx_file.stem}_крупный.pdf")
                    if convert_docx_to_pdf(
                            docx_file, big_pdf,
                            size=PDF_SECOND_LARGE_SIZE, columns=1,
                            margin_cm=1.0, leading_pct=1.15, engine="builtin"):
                        self._log(f"📖 Крупный PDF для чтения: {big_pdf.name}", "info")
                    else:
                        self._log("⚠ Не удалось собрать крупный PDF", "warn")

                # v1.55: режим «разбивать на части» — PDF для ИИ (не шифруются).
                if (page_limit and pages_now and pages_now > page_limit
                        and limit_mode == "split"):
                    try:
                        text_all = extract_text_from_docx(docx_file)
                        n_parts = max(2, -(-pages_now // page_limit))
                        chunks = split_text_into_parts(text_all, n_parts)
                        self._log(
                            f"✂ {pages_now} стр. > лимита {page_limit}: "
                            f"делю на {len(chunks)} частей (не шифруются)", "info")
                        for idx, chunk in enumerate(chunks, 1):
                            part_pdf = docx_file.with_name(
                                f"{docx_file.stem}_часть{idx}.pdf")
                            if build_pdf_from_text(
                                    f"Часть {idx} из {len(chunks)}\n{chunk}",
                                    part_pdf, size=size_now,
                                    columns=pdf_preset["columns"],
                                    margin_cm=pdf_preset["margin"],
                                    leading_pct=pdf_preset["leading"],
                                    title=f"{docx_file.stem} — часть {idx}"):
                                p_pages = pdf_page_count(part_pdf)
                                self._log(
                                    f"   • часть {idx}/{len(chunks)}: "
                                    f"{p_pages or '?'} стр., кегль {size_now:g} pt — "
                                    f"{part_pdf.name}", "info")
                            else:
                                self._log(f"⚠ Не удалось собрать часть {idx}", "warn")
                    except Exception as e:
                        self._log(f"⚠ Разбиение на части: {e}", "warn")

                em.step_state(doc_step, "done")
                ok_count += 1

            # v1.56: архив prompts со структурой prompts.7z.
            try:
                _arc_on = bool(self.project.load_config().get("prompts_archive", True))
            except Exception:
                _arc_on = True
            try:
                arc = build_prompts_archive(
                    out_dir, [getattr(sn, "title", "") for sn in selected_servers]
                ) if _arc_on else None
                if not _arc_on:
                    self._log("ℹ Архив prompts отключён (prompts_archive: false)", "info")
                elif arc is not None:
                    if arc.suffix == ".7z":
                        self._log(f"📦 Архив: {arc} ({arc.stat().st_size // 1024} КБ)", "ok")
                    else:
                        self._log(
                            f"📦 Архив: {arc} — 7z недоступен (pip install py7zr), "
                            f"собран ZIP с той же структурой", "warn")
                else:
                    self._log("ℹ Архив prompts не собран: нет .enc файлов", "info")
            except Exception as e:
                self._log(f"⚠ Архив prompts: {e}", "warn")

            dt = time.monotonic() - t0
            if err_count == 0:
                em.step_state(s_all, "done", f"{ok_count} готово")
                self._log(f"🎉 Этап 4 завершён успешно: {ok_count} PDF и зашифрованных файлов за {dt:.1f}с", "head")
                em.process_finished("done", dt)
            else:
                em.step_state(s_all, "failed" if ok_count == 0 else "done", f"{ok_count} успешно, {err_count} ошибок")
                self._log(f"⚠️ Этап 4 завершён с ошибками: {ok_count} успешно, {err_count} ошибок за {dt:.1f}с", "warn")
                em.process_finished("warn" if ok_count > 0 else "error", dt)

            self._set_busy(False)

        threading.Thread(target=worker, daemon=True).start()

    def _do_run_all(self):
        """v1.27: цепочка «Выполнить всё»: Этап 2 → 3 (правка: без этапа 1)."""
        if self._running:
            return
        if not self.nodes:
            messagebox.showinfo(
                "Нет данных",
                "Сначала просканируйте структуру (кнопка «🔍 Сканировать»)."
            )
            return
        server_nodes = self._server_root_nodes()
        if not server_nodes:
            messagebox.showwarning(
                "Нет серверов",
                "Отметьте хотя бы один корневой раздел как «Сервер»."
            )
            return
        selected = self._ask_selected_servers(server_nodes, "Выполнить всё (2→3)")
        if selected is None:
            self._log("↩ «Выполнить всё» отменено", "warn")
            return
        self._log("=" * 50, "head")
        self._log("▶ ВЫПОЛНИТЬ ВСЁ: Этап 2 → Этап 3", "head")
        self._do_scan_deep(list(selected), _chain=True)

    def _chain_next_after_stage2(self):
        """v1.27: продолжение цепочки «Выполнить всё» после Этапа 2."""
        chain = getattr(self, "_chain", None)
        self._chain = None
        if not chain:
            return
        try:
            if self._abort.is_set():
                self._log("↩ Цепочка «Выполнить всё» остановлена пользователем", "warn")
                return
        except Exception:
            pass
        self._log("▶ Цепочка: Этап 2 готов → запускаю Этап 3", "head")
        try:
            self.after(100, lambda: self._do_generate(chain.get("servers")))
        except Exception:
            pass

    def _prune_unchecked_topics(self, topics_dirs, active_files_by_dir=None):
        """v1.30: в папках «Темы» удаляются старые .json файлы, которые не были спарсены

        в текущем запуске Этапа 3, а также любые legacy-файлы (.docx).
        Если передан active_files_by_dir (dict {dir_path_resolved: set(filenames)}),
        чистка является строгой: сохраняются только те файлы, которые реально
        были спарсены/использованы в текущем сеансе.
        """
        try:
            checked = set(self._checked_thread_urls())
        except Exception:
            checked = set()
        expected_stems = set()
        try:
            for node in flatten_nodes(self.nodes or []):
                try:
                    checks = node.thread_checks or {}
                except Exception:
                    continue
                for t in (node.threads or []):
                    try:
                        u = t.get("url", "")
                        if u and checks.get(u) and norm_thread_url(u) in checked:
                            expected_stems.add(safe_name(t.get("title", "") or "thread"))
                    except Exception:
                        continue
        except Exception:
            pass

        active_map = active_files_by_dir
        if active_map is None and hasattr(self, "_active_topic_files"):
            active_map = self._active_topic_files

        removed = []
        for d in topics_dirs or []:
            try:
                td_path = Path(d)
                if not td_path.is_dir():
                    continue
                files = sorted(td_path.glob("*"))
            except Exception:
                continue

            td_key = str(td_path.resolve())
            active_set = None
            if isinstance(active_map, dict):
                active_set = active_map.get(td_key)
                if active_set is None:
                    # Попробуем нестрогий ключ по имени папки
                    for k, v in active_map.items():
                        if Path(k).resolve() == td_path.resolve():
                            active_set = v
                            break

            for p in files:
                try:
                    if not p.is_file():
                        continue
                    ext = p.suffix.lower()
                    if ext == ".json":
                        try:
                            payload = json.loads(p.read_text(encoding="utf-8"))
                        except Exception:
                            continue  # битый/чужой — не трогаем
                        if not isinstance(payload, dict):
                            continue
                        ours = str(payload.get("format", "")).startswith("ultiparser-topic") or "posts" in payload
                        if not ours:
                            continue

                        # v1.30: строгий режим по списку фактически спарсенных файлов текущего запуска
                        if active_set is not None:
                            if p.name in active_set:
                                continue
                            p.unlink()
                            removed.append(f"{td_path.name}/{p.name}")
                            continue

                        # Резервный режим (если active_set не сформирован): по checked URL и expected_stems
                        try:
                            u = norm_thread_url(payload.get("url", "") or "")
                        except Exception:
                            u = ""
                        if u and u in checked:
                            continue
                        if not u and p.stem in expected_stems:
                            continue
                        p.unlink()
                        removed.append(f"{td_path.name}/{p.name}")
                    elif ext == ".docx":
                        # Legacy-файлы прошлых версий удаляем всегда
                        p.unlink()
                        removed.append(f"{td_path.name}/{p.name}")
                except Exception:
                    continue
        if removed:
            self._log(f"🧹 Удалено неспарсенных/устаревших файлов тем: {len(removed)}", "warn")
            for r in removed[:20]:
                self._log(f"    • {r}", "warn")
        return len(removed)

    def _guarded_after_build(self, fn, stage_label):
        """v1.27-правка: перестроение дерева с видимой ошибкой (не молча)."""
        def run():
            try:
                fn()
            except Exception as e:
                self._log(f"❌ Ошибка перестроения дерева ({stage_label}): {e}", "err")
                get_logger().exception(e)
        return run

    def _do_stop(self):
        self._abort.set()
        if self._scanner:
            self._scanner.abort.set()
        self._log("⏹ Остановка...", "warn")
        if self._emitter:
            self._emitter.process_finished("cancelled")

    def _do_load(self):
        nodes = self.project.load_struct()
        if not nodes:
            messagebox.showinfo("Нет данных", "Структура не найдена.\nСначала выполните сканирование.")
            return
        self.nodes = nodes
        self._build_tree(nodes)
        self._restore_checks()  # ← без этого «Выбор» сбрасывался
        cnt = len(flatten_nodes(nodes))
        self._status(f"✅ Загружено. Разделов: {cnt}")
        self._log(f"💾 Загружено {cnt} разделов из файла", "ok")

    def _fetch_image_bytes(self, url: str, proxy_url: str = ""):
        t0 = time.monotonic()
        deadline = min(IMAGE_DOWNLOAD_DEADLINE, 8)
        cookies = self.http.get_cookies()

        def time_left():
            return deadline - (time.monotonic() - t0)

        def attempt(name, fn, budget):
            if time_left() <= 0.5:
                return None, ""
            try:
                data = fn(int(min(budget, max(2, time_left()))))
            except Exception:
                data = None
            if data:
                return data, name
            return None, ""

        if proxy_url and proxy_url.startswith("/"):
            proxy_url = urljoin(FORUM_BASE_URL, proxy_url)

        host = (urlparse(url).netloc or "").lower()
        is_forum_host = host.endswith(FORUM_HOST.lower())

        if not is_forum_host:
            # v1.37: Оптимизированный прямой сетевой запрос без каскадного зависания на мёртвых хостингах
            data, m = attempt("requests_direct",
                              lambda b: _download_image_bytes(url, cookies=cookies, timeout=b), 3)
            if data:
                return data, m

            data, m = attempt("requests_firefox_ua",
                              lambda b: _download_image_bytes(url, cookies=cookies, timeout=b, ua_variant=1), 2)
            if data:
                return data, m

            # Для сторонних хостингов не тратим время на curl и эмуляцию браузера, если прямой HTTP не ответил
            return None, ""

        if is_forum_host and self.http.fast_enabled:
            data, m = attempt("cookies_session",
                              lambda b: self.http.download_bytes(url, timeout=b), 5)
            if data:
                return data, m
            if proxy_url:
                data, m = attempt("cookies_session_proxy",
                                  lambda b: self.http.download_bytes(proxy_url, timeout=b), 4)
                if data:
                    return data, m

        if proxy_url:
            data, m = attempt("forum_proxy",
                              lambda b: _download_image_via_proxy(proxy_url, cookies=cookies, timeout=b), 5)
            if data:
                return data, m

        if not self._fetch_browser_lock.acquire(timeout=IMAGE_LOCK_WAIT):
            return None, ""

        try:
            browser = self._fetch_browser
            if browser and browser.driver:
                drv = browser.driver

                if proxy_url:
                    data, m = attempt("browser_tab_proxy",
                                      lambda b: _download_image_browser_tab(drv, proxy_url, timeout=b), 8)
                    if data:
                        return data, m

                data, m = attempt("browser_tab",
                                  lambda b: _download_image_browser_tab(drv, url, timeout=b), 8)
                if data:
                    return data, m
        finally:
            self._fetch_browser_lock.release()

        return None, ""

    def _open_keyword_config(self):
        KeywordConfigWindow(self, self)

    def _open_topic_filter(self):
        TopicFilterWindow(self, self)

    def _do_generate(self, _servers=None, _mode=None):
        if self._running:
            return
        # v1.47: пауза из полей панели «Конвейер» (общая для Этапов 2/3)
        self._apply_delay_settings(save=True, log=False)
        general_nodes = find_marked_nodes(self.nodes, "general")
        server_nodes = self._server_root_nodes()
        if not server_nodes:
            messagebox.showwarning(
                "Нет серверов",
                "Отметьте хотя бы один корневой раздел как «Сервер»."
            )
            return
        stage3_mode = _mode
        # v1.27: цепочка «Выполнить всё» передаёт серверы, выбранные один раз.
        if _servers is None:
            selected_servers, chosen_mode = self._ask_selected_servers(server_nodes, "Сформировать", show_stage3_mode=True)
            if selected_servers is None:
                self._log("↩ Выбор серверов/режима отменён", "warn")
                return
            if stage3_mode is None:
                stage3_mode = chosen_mode
        else:
            selected_servers = list(_servers)
        if stage3_mode is None:
            cfg = self.project.load_config()
            stage3_mode = str(cfg.get("stage3_mode", STAGE3_MODE_WEB) or STAGE3_MODE_WEB).strip().lower()
        if stage3_mode not in (STAGE3_MODE_WEB, STAGE3_MODE_JSON):
            stage3_mode = STAGE3_MODE_WEB
        general_nodes = self._filter_nodes_by_selected_servers(general_nodes, selected_servers)
        server_nodes = selected_servers
        if not server_nodes:
            messagebox.showwarning(
                "Нет серверов",
                "Выберите хотя бы один сервер."
            )
            return
        if stage3_mode == STAGE3_MODE_WEB:
            self.http.fast_enabled = self.v_fast.get()
            if not (self.http.fast_enabled and self.http.get_cookies()) and not self._ensure_fetch_browser():
                messagebox.showerror(
                    "Нет транспорта",
                    "Нет cookies для быстрого пути и браузер недоступен.\n"
                    "Сначала нажмите «🔑 Войти»."
                )
                return
        self._abort.clear()
        self._set_busy(True)
        self._active_topic_files = {}
        self._log("=" * 50, "head")
        mode_title = STAGE3_MODE_LABELS.get(stage3_mode, stage3_mode)
        self._log(
            f"🚀 Формирование документов [{mode_title}]: "
            f"{len(general_nodes)} {plural(len(general_nodes), 'общий раздел', 'общих раздела', 'общих разделов')}, "
            f"{len(server_nodes)} {plural(len(server_nodes), 'сервер', 'сервера', 'серверов')}", "head"
        )

        def worker():
            t0 = time.monotonic()
            pid = self._start_emitter(f"🚀 Сформировать документы [{STAGE3_MODE_LABELS.get(stage3_mode, stage3_mode)}]")
            em = self._emitter
            try:
                if stage3_mode == STAGE3_MODE_WEB:
                    self.http.fast_enabled = self.v_fast.get()
                    self.http.ensure_real_ua()
                    s_tr = em.step_added(pid, "Выбор транспорта", "⚡")
                    em.step_state(s_tr, "running")
                    if self.http.fast_enabled and self.http.get_cookies():
                        em.step_state(s_tr, "done", "⚡ cookies, браузер — по требованию")
                        self._log("⚡ Быстрый режим: темы качаются через cookies, браузер — только при блокировках",
                                  "info")
                    else:
                        self._ensure_fetch_browser(emitter=em, parent_id=s_tr)
                        em.step_state(s_tr, "done", "🌐 браузер")
                else:
                    s_tr = em.step_added(pid, "Режим источника", "📁")
                    em.step_state(s_tr, "done", "📁 Чтение из имеющихся .json файлов (без сети)")
                    self._log("📁 Режим: парсер уже имеющихся .json файлов (без обращения к сайту)", "info")
                s_collect = em.step_added(pid, "Сбор выбранных тем", "📜")
                em.step_state(s_collect, "running")
                general_threads = self._collect_checked_threads(general_nodes)
                server_data = []
                for sn in server_nodes:
                    lst = self._collect_checked_threads([sn])
                    server_data.append((sn, lst))
                    self._log(f"🖥 «{sn.title}»: тем {len(lst)}", "info")
                # v1.27: приоритет сервера — темы, отмеченные и в общих, и в
                # сервере (кросс-листинг + автоотметка по названию), уходят
                # только в сервер: иначе они попадают в «Общие» (файл, документ,
                # история) без ведома пользователя.
                def _nk(u):
                    try:
                        return norm_thread_url(u or "")
                    except Exception:
                        return ""
                _srv_urls = {_nk(_t.get("url", "")) for _sn, _lst in server_data for _t in _lst} - {""}
                _dropped = [x for x in general_threads if _nk(x.get("url", "")) in _srv_urls]
                if _dropped:
                    general_threads = [x for x in general_threads if x not in _dropped]
                    self._log(f"⛔ Приоритет сервера: {len(_dropped)} из общих (есть и в сервере)", "warn")
                    for _t in _dropped[:20]:
                        self._log(f"    • {_t.get('title', '')}", "warn")
                self._log(f"📜 Тем в «Общих правилах»: {len(general_threads)}", "info")
                em.step_state(s_collect, "done", f"Общих: {len(general_threads)}, {len(server_data)} {plural(len(server_data), 'сервер', 'сервера', 'серверов')}")

                s_dirs = em.step_added(pid, "Создание выходных директорий", "📂")
                em.step_state(s_dirs, "running")
                out = self.project.out
                out.mkdir(parents=True, exist_ok=True)
                common_dir = out / COMMON_OUTPUT_SUBDIR
                common_dir.mkdir(parents=True, exist_ok=True)
                servers_dir = out / SERVERS_OUTPUT_SUBDIR
                servers_dir.mkdir(parents=True, exist_ok=True)
                server_dir_names = self._server_dir_names(server_nodes)
                common_topics_dir = common_dir / TOPICS_SUBDIR
                common_topics_dir.mkdir(parents=True, exist_ok=True)
                server_topics_dirs = {}
                for sn in server_nodes:
                    dir_name = server_dir_names.get(id(sn), safe_name(sn.title) or "server")
                    server_dir = servers_dir / dir_name
                    server_dir.mkdir(parents=True, exist_ok=True)
                    server_topics_dir = server_dir / TOPICS_SUBDIR
                    server_topics_dir.mkdir(parents=True, exist_ok=True)
                    server_topics_dirs[id(sn)] = server_topics_dir
                em.step_state(s_dirs, "done")

                thread_target_dirs = {}

                def add_thread_target(url, target_dir):
                    k = norm_thread_url(url)
                    if k not in thread_target_dirs:
                        thread_target_dirs[k] = []
                    if target_dir not in thread_target_dirs[k]:
                        thread_target_dirs[k].append(target_dir)

                for t in general_threads:
                    add_thread_target(t.get("url", ""), common_topics_dir)
                for sn, lst in server_data:
                    server_topics_dir = server_topics_dirs[id(sn)]
                    for t in lst:
                        add_thread_target(t.get("url", ""), server_topics_dir)
                # v1.19: привязка тем к слоям для «Истории» (общие/сервер).
                scope_map = {}
                for t in general_threads:
                    _k = norm_thread_url(t.get("url", ""))
                    if _k and "general" not in scope_map.setdefault(_k, []):
                        scope_map[_k].append("general")
                for sn, lst in server_data:
                    _stag = f"server:{sn.title}"
                    for t in lst:
                        _k = norm_thread_url(t.get("url", ""))
                        if _k and _stag not in scope_map.setdefault(_k, []):
                            scope_map[_k].append(_stag)
                # v1.27: слой темы для JSON-карточки (сервер приоритетнее общих).
                _layer_by_url = {}
                for _k, _sc in scope_map.items():
                    _srv = [s for s in (_sc or []) if str(s).startswith("server:")]
                    _layer_by_url[_k] = _srv[0] if _srv else ("general" if "general" in (_sc or []) else "")
                all_needed = {}
                for t in general_threads:
                    k = norm_thread_url(t["url"])
                    if k not in all_needed:
                        all_needed[k] = t
                for _, lst in server_data:
                    for t in lst:
                        k = norm_thread_url(t["url"])
                        if k not in all_needed:
                            all_needed[k] = t
                thread_dates = load_thread_dates_cached(self.project.dir)
                cfg_kw = _autocheck_thread_keywords
                # v1.28: АЗБ по слою темы (сервер темы; общие — без фильтра).
                _gen_azb = load_azb_map(self.project.dir)
                _azb_by_layer = {}
                for _sn, _lst in server_data:
                    try:
                        _azb_by_layer[f"server:{_sn.title}"] = (_gen_azb.get(_sn.url, {}) or {}).get("azb", "") or ""
                    except Exception:
                        pass
                filtered_needed = {}
                pre_skipped = []
                for k, t in all_needed.items():
                    cached_date = thread_dates.get(k, '')
                    _lay_az = _azb_by_layer.get(_layer_by_url.get(k, ""), "")
                    kw_eval = evaluate_thread_keyword_match(t.get("title", ""), cached_date, cfg_kw, azb_date=_lay_az)
                    if kw_eval == 'uncheck':
                        pre_skipped.append(t)
                    else:
                        filtered_needed[k] = t
                if pre_skipped:
                    self._log(f"⏭ Пропущено тем (дата до фильтра): {len(pre_skipped)}", "warn")
                    for t in pre_skipped:
                        self._log(f"  • {t.get('title', '')}", "warn")
                all_needed = filtered_needed
                total = len(all_needed)
                self._log(f"📊 Итого уникальных тем для парсинга: {total}", "info")
                if total == 0:
                    self._log(
                        "⚠ Нет тем. Убедитесь что галочки стоят на "
                        "разделах которые уже прошли Этап 2.", "warn"
                    )
                    em.process_finished("warn", time.monotonic() - t0)
                    return

                if stage3_mode == STAGE3_MODE_JSON:
                    s_parse = em.step_added(pid, f"Загрузка тем из .json файлов ({total} шт)", "📁")
                    em.step_state(s_parse, "running")
                    self._log(
                        f"📁 Загрузка тем из сохранённых .json файлов ({total} {plural(total, 'тема', 'темы', 'тем')})...",
                        "head"
                    )
                    cache = {}
                    missing_topics = []
                    loaded_count = 0
                    for k, t in all_needed.items():
                        if self._abort.is_set():
                            break
                        title = t.get("title", "").strip() or "(без названия)"
                        url = t.get("url", "")
                        target_dirs = thread_target_dirs.get(k, []) or [common_topics_dir]
                        s_thr = em.step_added(s_parse, f"📄 {title}", "📄")
                        em.step_state(s_thr, "running")
                        found_path, data = find_topic_json_for_thread(target_dirs, t)
                        if not data:
                            try:
                                old_c = self.project.load_thread_cache(url)
                                if old_c and isinstance(old_c.get("data"), dict):
                                    data = load_topic_json_data(old_c)
                            except Exception:
                                data = None
                        if data:
                            cache[norm_thread_url(url or t.get("url", ""))] = data
                            loaded_count += 1
                            if found_path:
                                for td in target_dirs:
                                    try:
                                        self._active_topic_files.setdefault(str(Path(td).resolve()), set()).add(found_path.name)
                                    except Exception:
                                        pass
                                em.step_state(s_thr, "done", f"из {found_path.name}")
                                self._log(f"    ✅ Загружена тема из JSON: «{title}» ({found_path.name})", "debug")
                            else:
                                # v1.32: если тема взята из кэша проекта, но в целевой папке "Темы" её нет — сохраняем её туда
                                self._ensure_topic_json_present(t, data, layer=_layer_by_url.get(k, ""), target_dirs=target_dirs)
                                em.step_state(s_thr, "cached", "из кэша проекта")
                                self._log(f"    ℹ Загружена тема из кэша проекта: «{title}»", "info")
                        else:
                            missing_topics.append(title)
                            em.step_state(s_thr, "warn", "файл .json не найден")
                            self._log(f"    ⚠ Файл .json не найден для темы: «{title}»", "warn")
                        em.step_progress(s_parse, loaded_count, total)
                    em.step_state(s_parse, "done", f"{loaded_count}/{total} загружено")
                    if missing_topics:
                        self._log(
                            f"⚠ ВНИМАНИЕ: не найдены .json файлы для {len(missing_topics)} {plural(len(missing_topics), 'темы', 'тем', 'тем')} "
                            f"(для них выполните «Парсер сайта»):",
                            "warn"
                        )
                        for mt in missing_topics[:20]:
                            self._log(f"    • {mt}", "warn")
                else:
                    s_parse = em.step_added(pid, f"Парсинг содержимого тем ({total} шт)", "⬇")
                    em.step_state(s_parse, "running")
                    self._log(
                        f"⬇ Парсинг содержимого {total} {plural(total, 'уникальная тема', 'уникальные темы', 'уникальных тем')} "
                        f"({self.v_workers.get()} {plural(self.v_workers.get(), 'поток', 'потока', 'потоков')})...", "head"
                    )
                    cache = {}
                    cache_lock = threading.Lock()
                    done = [0]
                    done_lock = threading.Lock()
                    fpo = self.v_fpo.get()
                    failed_threads = []
                    failed_lock = threading.Lock()
                    new_topics = []
                    changed_topics = []
                    unchanged_count = [0]
                    report_lock = threading.Lock()
                    new_dates = {}
                    new_dates_lock = threading.Lock()
                    skipped_old_urls = []
                    skipped_old_lock = threading.Lock()
    
                    def work(item):
                        k, t = item
                        if self._abort.is_set():
                            return
                        title = t.get("title", "").strip() or "(без названия)"
                        url = t.get("url", "")
                        if "page could not be loaded" in title.lower():
                            self._log(f"    ⏩ Пропущена обработка битой ссылки из конфига: {url}", "warn")
                            with done_lock:
                                done[0] += 1
                                d = done[0]
                            em.step_progress(s_parse, d, total)
                            return
                        s_thr = em.step_added(s_parse, f"📄 {title}", "📄")
                        em.step_state(s_thr, "running")
                        self._log(f"    📄 Парсинг темы: «{title}» → {url}", "debug")
                        t_thr_start = time.monotonic()
                        unified_telemetry_event("stage3", "thread_start", title=title, url=url)
                        try:
                            s_cache = em.step_added(s_thr, "Чтение кэша", "📂")
                            em.step_state(s_cache, "running")
                            old_cache = self.project.load_thread_cache(url)
                            if old_cache:
                                em.step_state(s_cache, "cached", "кэш найден")
                            else:
                                em.step_state(s_cache, "done", "нет кэша")
    
                            s_content = em.step_added(s_thr, "Загрузка и парсинг контента", "🌐")
                            em.step_state(s_content, "running")
                            raw_html = self.http.get(url, emitter=em, parent_id=s_content)
                            thread_date = extract_thread_creation_date(raw_html) if raw_html else ''
                            if thread_date:
                                with new_dates_lock:
                                    new_dates[norm_thread_url(url)] = thread_date
                                _k_az = _azb_by_layer.get(_layer_by_url.get(norm_thread_url(url), ""), "")
                                kw_eval = evaluate_thread_keyword_match(title, thread_date, cfg_kw, azb_date=_k_az)
                                if kw_eval == 'uncheck':
                                    self._log(
                                        f"    ⏭ Тема пропущена (создана до фильтра даты): «{title}» ({thread_date})",
                                        "warn")
                                    em.step_state(s_thr, "skipped", f"дата {thread_date}")
                                    em.step_state(s_content, "skipped", "дата до фильтра")
                                    with skipped_old_lock:
                                        skipped_old_urls.append(norm_thread_url(url))
                                    with done_lock:
                                        done[0] += 1
                                        d = done[0]
                                    em.step_progress(s_parse, d, total)
                                    return
                            data = parse_thread_content(self.http, t, fpo, emitter=em, parent_id=s_content, initial_html=raw_html)
                            if not data.get("ok", True):
                                em.step_state(s_content, "error", "таймаут/блок")
                                em.step_state(s_thr, "error", "не удалось загрузить")
                                self._log(
                                    f"    ❌ НЕ УДАЛОСЬ загрузить «{title}»: "
                                    f"сервер не ответил (timeout/блок после всех попыток). "
                                    f"Тема будет ПРОПУЩЕНА в документе!", "err"
                                )
                                with failed_lock:
                                    failed_threads.append(title)
                                with done_lock:
                                    done[0] += 1
                                    d = done[0]
                                em.step_progress(s_parse, d, total)
                                return
                            post_count = len(data.get("posts", []))
                            em.step_state(s_content, "done", f"{post_count} {plural(post_count, 'пост', 'поста', 'постов')}")
    
                            s_img = em.step_added(s_thr, "Обработка изображений", "🖼")
                            em.step_state(s_img, "running")
                            try:
                                data = enrich_thread_data_with_images(
                                    data,
                                    project_dir=self.project.dir,
                                    cookies=self.http.get_cookies(),
                                    base_url=data.get("url", "") or url,
                                    fetcher=self._fetch_image_bytes,
                                    emitter=em, parent_id=s_img,
                                )
                                em.step_state(s_img, "done")
                            except Exception as img_e:
                                em.step_state(s_img, "warn", str(img_e)[:60])
                                self._log(
                                    f"    ⚠ Ошибка обработки изображений в «{title}»: {img_e}",
                                    "warn"
                                )
    
                            s_sum = em.step_added(s_thr, "Контрольная сумма контента", "🧮")
                            em.step_state(s_sum, "running")
                            new_checksum = compute_content_checksum(data)
                            em.step_state(s_sum, "done", f"sha256: {new_checksum[:12]}...")
    
                            with cache_lock:
                                cache[norm_thread_url(url)] = data
                            target_dirs = thread_target_dirs.get(k, [])
    
                            s_cmp = em.step_added(s_thr, "Сравнение с кэшем", "📊")
                            em.step_state(s_cmp, "running")
                            if old_cache is None:
                                em.step_state(s_cmp, "new", "новая тема")
                                self.project.save_thread_cache(url, data, new_checksum, fpo=fpo)
                                self._save_topic_json(t, data, None, True, checksum=new_checksum, layer=_layer_by_url.get(k, ""), target_dirs=target_dirs)
                                with report_lock:
                                    new_topics.append((title, url))
                                self._log(f"    🆕 Новая тема сохранена: «{title}»", "ok")
                                em.step_state(s_thr, "new", "новая тема")
                            elif old_cache.get("fpo") is not None and old_cache.get("fpo") != fpo:
                                em.step_state(s_cmp, "done", "режим парсинга изменён")
                                self.project.save_thread_cache(url, data, new_checksum, fpo=fpo)
                                self._ensure_topic_json_present(t, data, checksum=new_checksum, layer=_layer_by_url.get(k, ""), target_dirs=target_dirs)
                                self._log(f"    ℹ Изменился режим парсинга, база обновлена без диффа: «{title}»", "info")
                                with report_lock:
                                    unchanged_count[0] += 1
                                em.step_state(s_thr, "done")
                            elif old_cache.get("checksum") != new_checksum:
                                diff_lines = diff_thread_blocks(old_cache.get("data", {}), data)
                                em.step_state(s_cmp, "changed", f"{len(diff_lines)} {plural(len(diff_lines), 'изменение', 'изменения', 'изменений')}")
                                self.project.save_thread_cache(url, data, new_checksum, fpo=fpo)
                                self._save_topic_json(t, data, diff_lines, False, checksum=new_checksum, layer=_layer_by_url.get(k, ""), target_dirs=target_dirs)
                                with report_lock:
                                    changed_topics.append((title, url, diff_lines))
                                self._log(f"    ♻ Тема ИЗМЕНИЛАСЬ: «{title}» ({len(diff_lines)} изм.)", "warn")
                                em.step_state(s_thr, "changed", f"{len(diff_lines)} изм.")
                            else:
                                em.step_state(s_cmp, "done", "без изменений")
                                # v1.32: гарантируем, что файл .json существует и зарегистрирован в активных
                                self._ensure_topic_json_present(t, data, checksum=new_checksum, layer=_layer_by_url.get(k, ""), target_dirs=target_dirs)
                                with report_lock:
                                    unchanged_count[0] += 1
                                self._log(f"    ✅ Без изменений: «{title}»", "debug")
                                em.step_state(s_thr, "done")
                        except Exception as e:
                            self._log(f"    ⚠ Ошибка парсинга «{title}»: {e}", "warn")
                            get_logger().warning(f"parse {t['url']}: {e}")
                            with failed_lock:
                                failed_threads.append(title)
                            em.step_state(s_thr, "error", str(e)[:60])
                        with done_lock:
                            done[0] += 1
                            d = done[0]
                        dur_thr = time.monotonic() - t_thr_start
                        get_logger().info(f"[STAGE3] [THREAD_FINISH] «{title}» ({d}/{total}) за {dur_thr:.2f}с")
                        unified_telemetry_event("stage3", "thread_finish", title=title, url=url, duration_sec=dur_thr, done_index=d, total=total)
                        em.step_progress(s_parse, d, total)
                        if d % 3 == 0 or d == total:
                            self._status(f"Парсинг тем: {d}/{total}")
    
                    list(self.executor.map(work, all_needed.items()))
                    if new_dates:
                        save_thread_dates(self.project.dir, new_dates)
                        self._log(f"💾 {len(new_dates)} {plural(len(new_dates), 'дата темы сохранена', 'даты тем сохранены', 'дат тем сохранено')}", "info")
                    if skipped_old_urls:
                        self.after(0, lambda urls=list(skipped_old_urls): self._uncheck_threads_by_url(urls))
                    em.step_state(s_parse, "done", f"{done[0]}/{total}")
                    self._record_generate_history(new_topics, changed_topics, unchanged_count[0], scope_map)
                    self._save_history()
                    self.after(0, self._update_history_badge)
                    if failed_threads:
                        self._log(
                            f"⚠ ВНИМАНИЕ: не удалось загрузить {len(failed_threads)} {plural(len(failed_threads), 'тему', 'темы', 'тем')} "
                            f"(будут отсутствовать в документе):", "warn"
                        )
                        for ft in failed_threads:
                            self._log(f"    • {ft}", "warn")
    
                s_lines = em.step_added(pid, "Формирование текстовых строк", "📝")
                em.step_state(s_lines, "running")
                cfg = self.project.load_config()
                # v1.56: один общий документ на сервер или отдельные уставы/регламенты.
                docs_mode = str(cfg.get("documents_mode", DOCUMENTS_MODE_SINGLE) or "").strip().lower()
                if docs_mode not in (DOCUMENTS_MODE_SINGLE, DOCUMENTS_MODE_SPLIT):
                    docs_mode = DOCUMENTS_MODE_SINGLE
                plan_cfg = document_plan_from_config(cfg)
                doc_markup = bool(cfg.get("doc_markup", True))
                # v1.56: промт в «Общие правила» (по умолчанию — да).
                prompt_in_common = bool(cfg.get("prompt_in_common", True))
                self._abbreviations = cfg.get("abbreviations", {})
                self._telegraph = cfg.get("telegraph_replacements", {})
                self._topic_filters = cfg.get("topic_filters", [])
                ocr_min_global = int(cfg.get("ocr_min_chars", 0))
                general_lines = threads_to_lines(
                    general_threads, cache,
                    topic_filters=self._topic_filters,
                    abbreviations=self._abbreviations,
                    telegraph=self._telegraph,
                    ocr_min_global=ocr_min_global,
                )
                # v1.54: аудит целостности (пропуски в нумерации «ч. N»).
                check_and_report_integrity(general_lines, "Общие правила")
                prompt_text = self._load_prompt_text()
                if prompt_text:
                    self._log(
                        f"📝 Промт: {len(prompt_text):,} симв. "
                        f"({self._prompt_loaded_path})".replace(",", " "), "info")
                else:
                    self._log(
                        "⚠ Промт не загружен — документы будут без промта "
                        "(проверьте prompt_path в config.json)", "warn")
                em.step_state(s_lines, "done", f"{len(general_lines)} {plural(len(general_lines), 'общая строка', 'общие строки', 'общих строк')}")

                s_docx = em.step_added(pid, "Формирование DOCX-файлов", "📄")
                em.step_state(s_docx, "running")
                ok_count = 0
                if prompt_text or general_lines:
                    s_common = em.step_added(s_docx, "Общие правила.docx", "📄")
                    em.step_state(s_common, "running")
                    common_path = common_dir / "Общие правила.docx"
                    common_doc = build_common_docx(
                        prompt_text if prompt_in_common else "", general_lines)
                    common_doc.save(common_path)
                    self._log(f"✅ Сохранён: {common_path}", "ok")
                    # v1.27: чистая копия без форматирования (без ^p^p->^p и ^p->" ").
                    clean_common_path = common_dir / "clean_Общие правила.docx"
                    build_common_docx(
                        prompt_text if prompt_in_common else "", general_lines,
                        flat=False).save(clean_common_path, clean=True)
                    self._log(f"✅ Сохранён clean: {clean_common_path}", "ok")
                    em.step_state(s_common, "done")
                    ok_count += 1
                for sn, lst in server_data:
                    dir_name = server_dir_names.get(id(sn), safe_name(sn.title) or "server")
                    server_dir = servers_dir / dir_name
                    server_dir.mkdir(parents=True, exist_ok=True)

                    # ── v1.56: отдельный документ на каждый устав/регламент ──
                    if docs_mode == DOCUMENTS_MODE_SPLIT:
                        s_srv = em.step_added(s_docx, f"{sn.title}: документы", "📚")
                        em.step_state(s_srv, "running")
                        groups, rest = group_threads_into_documents(lst, plan_cfg, sn.title)
                        docs_dir = server_dir / DOCUMENTS_DIRNAME
                        docs_dir.mkdir(parents=True, exist_ok=True)
                        manifest_items = []   # v1.56: состав для этапа 4
                        for g in groups:
                            g_lines = threads_to_lines(
                                g["threads"], cache,
                                topic_filters=self._topic_filters,
                                abbreviations=self._abbreviations,
                                telegraph=self._telegraph,
                                ocr_min_global=ocr_min_global,
                            )
                            # v1.54: аудит целостности по каждому документу.
                            check_and_report_integrity(g_lines, g["name"])
                            header = [g["name"], f"СЕРВЕР: {sn.title}", ""]
                            doc_lines = header + g_lines
                            if doc_markup:
                                doc_lines = markup_document_lines(doc_lines)
                            # v1.56: промт — только в «Законодательную базу».
                            g_prompt = prompt_text if g.get("prompt") else ""
                            base = safe_name(g["name"])
                            # Основная копия — «куча»: все абзацы в один (как в 1.52).
                            doc = build_selective_docx(
                                g_prompt, doc_lines, flat=True)
                            gpath = docs_dir / (base + ".docx")
                            doc.save(gpath)
                            # Чистая копия — с абзацами и без чистки «=»/«_».
                            clean = build_selective_docx(
                                g_prompt, doc_lines, flat=False)
                            cpath = docs_dir / ("clean_" + base + ".docx")
                            clean.save(cpath, clean=True)
                            self._log(
                                f"✅ Сохранён: {gpath} — тем {len(g['threads'])}", "ok")
                            self._log(f"✅ Сохранён: {cpath}", "ok")
                            manifest_items.append({
                                "name": g["name"],
                                "file": gpath.name,
                                "prompt": bool(g.get("prompt")),
                                "threads": [
                                    {"title": t.get("title", ""),
                                     "url": t.get("url", ""),
                                     "section": t.get("section", "")}
                                    for t in (g.get("threads") or [])
                                ],
                            })
                            ok_count += 1
                        if manifest_items:
                            if save_documents_manifest(docs_dir, sn.title, manifest_items):
                                self._log(
                                    f"🧾 Состав документов: {documents_manifest_path(docs_dir)}",
                                    "debug")
                        built = {g["name"] for g in groups}
                        for it in plan_cfg["items"]:
                            if it["name"] not in built:
                                self._log(
                                    f"ℹ Документ «{it['name']}» не собран: "
                                    f"нет отмеченных подходящих тем", "info")
                        if rest:
                            self._log(
                                f"⚠ «{sn.title}»: {len(rest)} тем вне плана документов "
                                f"(в отдельные файлы не попали):", "warn")
                            for rt in rest[:30]:
                                self._log(f"    • {rt.get('title', '')}", "warn")
                        em.step_state(s_srv, "done", f"{len(groups)} док.")
                        continue

                    # ── режим single: один общий документ на сервер ──
                    s_srv = em.step_added(s_docx, f"{sn.title}.docx", "📄")
                    em.step_state(s_srv, "running")
                    server_lines = threads_to_lines(
                        lst, cache,
                        topic_filters=self._topic_filters,
                        abbreviations=self._abbreviations,
                        telegraph=self._telegraph,
                        ocr_min_global=ocr_min_global,
                    )
                    # v1.54: аудит целостности по серверному документу.
                    check_and_report_integrity(server_lines, sn.title)
                    doc = build_server_docx(
                        prompt_text, general_lines, sn.title, server_lines
                    )
                    fname = safe_name(sn.title) + ".docx"
                    server_path = server_dir / fname
                    doc.save(server_path)
                    self._log(f"✅ Сохранён: {server_path}", "ok")
                    clean_doc = build_server_docx(prompt_text, general_lines, sn.title, server_lines, flat=False)
                    clean_path = server_dir / ("clean_" + fname)
                    clean_doc.save(clean_path, clean=True)
                    self._log(f"✅ Сохранён clean: {clean_path}", "ok")
                    em.step_state(s_srv, "done")
                    ok_count += 1
                em.step_state(s_docx, "done", f"{ok_count} {plural(ok_count, 'файл', 'файла', 'файлов')}")

                s_prune = em.step_added(pid, "Чистка неспарсенных тем", "🧹")
                em.step_state(s_prune, "running")
                _prune_dirs = [common_topics_dir] + [server_topics_dirs.get(id(sn)) for sn, _ in server_data]
                _pruned = self._prune_unchecked_topics([d for d in _prune_dirs if d], active_files_by_dir=self._active_topic_files)
                em.step_state(s_prune, "done", f"удалено: {_pruned}")
                self._log(f"🏁 Готово! {plural(ok_count, 'Файл', 'Файла', 'Файлов')}: {ok_count}", "ok")
                total_dur = time.monotonic() - t0
                self._status(f"✅ Готово. {plural(ok_count, 'Файл', 'Файла', 'Файлов')}: {ok_count}")
                get_logger().info(f"[STAGE3] [SUMMARY] Успешно сформировано {ok_count} документов за {total_dur:.2f}с")
                unified_telemetry_event("stage3", "summary", ok_count=ok_count, total_duration_sec=total_dur)
                em.process_finished("done", total_dur)
                self.after(800, lambda: self._open_folder(out))
            except Exception as e:
                self._log(f"❌ {e}", "err")
                get_logger().exception(e)
                if em:
                    em.process_finished("error", time.monotonic() - t0)
            finally:
                self._set_busy(False)
                self._chain = None

        threading.Thread(target=worker, daemon=True).start()

    # ── v1.17: журнал «История» ──────────────────────────────────
    def _ensure_history_loaded(self):
        try:
            dkey = str(self.project.dir)
        except Exception:
            return
        if self._history_loaded_for == dkey:
            return
        with self._history_lock:
            if self._history_loaded_for == dkey:
                return
            try:
                self._history = load_history(self.project.dir)
            except Exception:
                self._history = {"topics": {}}
            self._history_loaded_for = dkey

    def _save_history(self):
        try:
            with self._history_lock:
                data = self._history
            save_history(self.project.dir, data)
        except Exception:
            pass

    def _history_record(self, url, kind, title="", section="", checksum="", diff=None, scopes=None):
        try:
            self._ensure_history_loaded()
            with self._history_lock:
                return history_append(
                    self._history, url, kind, title=title, section=section,
                    checksum=checksum, diff=diff, first_url=url, scopes=scopes,
                )
        except Exception:
            return False

    def _record_generate_history(self, new_topics, changed_topics, unchanged_count, scope_map=None):
        n_new = 0
        for title, url in new_topics or []:
            _sc = (scope_map or {}).get(norm_thread_url(url), [])
            if self._history_record(url, "new", title=title, scopes=_sc):
                n_new += 1
        n_ch = 0
        for title, url, diff_lines in changed_topics or []:
            _sc = (scope_map or {}).get(norm_thread_url(url), [])
            if self._history_record(url, "changed", title=title, diff=diff_lines or [], scopes=_sc):
                n_ch += 1
        self._log(
            f"📜 История обновлена: {n_new} {plural(n_new, 'новая тема', 'новые темы', 'новых тем')}, "
            f"{n_ch} {plural(n_ch, 'изменённая тема', 'изменённые темы', 'изменённых тем')}, "
            f"{unchanged_count} {plural(unchanged_count, 'тема без изменений', 'темы без изменений', 'тем без изменений')}. "
            f"Подробности — кнопка «📜 История».",
            "ok" if (n_new or n_ch) else "info",
        )

    def _checked_thread_urls(self) -> set:
        """Норм. URL всех отмеченных тем (v1.23: и текущих, и исчезнувших)."""
        out = set()
        try:
            roots = self.nodes or []
        except Exception:
            return out
        for node in flatten_nodes(roots):
            try:
                checks = node.thread_checks or {}
            except Exception:
                continue
            for u, v in checks.items():
                if v and u:
                    try:
                        out.add(norm_thread_url(u))
                    except Exception:
                        pass
        return out

    def _apply_exclusions_to_checks(self) -> int:
        """Снимает галочки со всех тем под исключениями, без рескана (v1.23)."""
        try:
            excl = list(_autocheck_thread_exclude or [])
        except Exception:
            excl = []
        if not excl:
            return 0
        n = 0
        try:
            roots = self.nodes or []
        except Exception:
            roots = []
        for node in flatten_nodes(roots):
            try:
                threads = node.threads or []
            except Exception:
                continue
            for t in threads:
                try:
                    u = t.get("url", "")
                    if not u or not node.thread_checks.get(u, False):
                        continue
                    # v1.29: снимаем галочку, только если тема не входит в белый список исключения
                    thr_t = t.get("title", "")
                    ex_rule = find_matching_exclusion(thr_t, node.title, excl)
                    if ex_rule is not None:
                        allowed = ex_rule.get("allowed_threads", []) or []
                        if not (allowed and should_autocheck_new_thread(thr_t, allowed)):
                            node.thread_checks[u] = False
                            n += 1
                except Exception:
                    continue
        try:
            for thr_iid, var in list((self._thread_checks or {}).items()):
                try:
                    niid = self.tree.parent(thr_iid)
                except Exception:
                    continue
                node = (self._nmap or {}).get(niid)
                thr = (self._thread_map or {}).get(thr_iid)
                if node is None or not thr:
                    continue
                if not node.thread_checks.get(thr.get("url", ""), False):
                    try:
                        var.set(False)
                        vals = list(self.tree.item(thr_iid, "values"))
                        vals[0] = "☐"
                        self.tree.item(thr_iid, values=vals)
                    except Exception:
                        pass
        except Exception:
            pass
        if n:
            try:
                self._save_state()
            except Exception:
                pass
            self._log(f"🚫 Исключения применены: снято {n} {plural(n, 'отметка', 'отметки', 'отметок')}", "info")
        return n

    def _thread_scopes_by_url(self) -> dict:
        """Слои тем по пометкам структуры (v1.26): {norm_url: [scopes]}.

        Тема под разделом с пометкой «Общие» → general; под корневым
        «Сервером» → server:<имя>. Может быть в обоих сразу.
        """
        out = {}

        def add(url, scope):
            try:
                k = norm_thread_url(url or "")
            except Exception:
                return
            if not k or not scope:
                return
            lst = out.setdefault(k, [])
            if scope not in lst:
                lst.append(scope)

        try:
            roots = self.nodes or []
        except Exception:
            return out
        try:
            for n in find_marked_nodes(roots, "general"):
                for d in flatten_nodes([n]):
                    for t in (d.threads or []):
                        add(t.get("url", ""), "general")
        except Exception:
            pass
        try:
            for sn in self._server_root_nodes():
                tag = f"server:{sn.title}"
                for d in flatten_nodes([sn]):
                    for t in (d.threads or []):
                        add(t.get("url", ""), tag)
        except Exception:
            pass
        # v1.27: приоритет сервера — чистим кросс-листинг.
        for _k in list(out.keys()):
            out[_k] = drop_general_when_server(out[_k])
        return out

    def _record_scan_history(self, disappeared, new_found):
        # v1.23: в историю пишутся только отмеченные («Выбор») темы.
        try:
            _checked = self._checked_thread_urls()
        except Exception:
            _checked = set()
        # v1.26: события found/gone тоже несут слои (раньше были без слоёв
        # и падали в «Общие» все подряд).
        try:
            _scopes = self._thread_scopes_by_url()
        except Exception:
            _scopes = {}
        n_f = 0
        skipped = 0
        for _section, _title, _url in new_found or []:
            try:
                _k = norm_thread_url(_url)
                _ok = _k in _checked
            except Exception:
                _k, _ok = "", False
            if not _ok:
                skipped += 1
                continue
            if self._history_record(_url, "found", title=_title, section=_section,
                                    scopes=_scopes.get(_k, [])):
                n_f += 1
        n_g = 0
        for _section, _title, _url in disappeared or []:
            try:
                _kk = norm_thread_url(_url)
                _ok = _kk in _checked
            except Exception:
                _kk, _ok = "", False
            if not _ok:
                skipped += 1
                continue
            if self._history_record(_url, "gone", title=_title, section=_section,
                                    scopes=_scopes.get(_kk, [])):
                n_g += 1
        if n_f or n_g:
            self._log(
                f"📜 История: {n_f} {plural(n_f, 'найденная тема', 'найденные темы', 'найденных тем')}, "
                f"{n_g} {plural(n_g, 'пропавшая тема', 'пропавшие темы', 'пропавших тем')}"
                f"{f', пропущено неотмеченных: {skipped}' if skipped else ''}. "
                f"Подробности — кнопка «📜 История» (только отмеченные темы).",
                "warn" if n_g else "ok",
            )

    def _log_state_diff(self, diff_lines, stage_label):
        if diff_lines:
            self._log(f"⚠ Изменения состояния ({stage_label}), строк: {len(diff_lines)}:", "warn")
            for ln in (diff_lines or [])[:15]:
                self._log(f"    {ln}", "warn")
        else:
            self._log(
                f"✅ Состояние галочек «Выбор» и пометок ({stage_label}) корректно — сохранено.",
                "info",
            )

    def _update_history_badge(self):
        btn = getattr(self, "btn_history", None)
        if btn is None:
            return
        try:
            self._ensure_history_loaded()
            with self._history_lock:
                topics = (self._history or {}).get("topics", {})
                n = sum(1 for t in topics.values() if (t or {}).get("events"))
            btn.config(text=f"📜 История ({n})" if n else "📜 История")
        except Exception:
            pass

    def _clear_history_topic(self, key):
        try:
            with self._history_lock:
                (self._history.get("topics", {}) or {}).pop(key, None)
            self._save_history()
            self._update_history_badge()
        except Exception:
            pass

    def _clear_history_all(self):
        try:
            with self._history_lock:
                self._history = {"topics": {}}
            self._save_history()
            self._update_history_badge()
        except Exception:
            pass

    def _show_history(self):
        try:
            self._ensure_history_loaded()
            HistoryWindow(self)
        except Exception as e:
            try:
                messagebox.showerror("История", str(e))
            except Exception:
                pass

    @staticmethod
    def _speed_summary(cfg):
        ad = "адаптив ВКЛ" if cfg.get("adaptive") else "адаптив ВЫКЛ"
        return (f"запрос {cfg['request_min']:g}–{cfg['request_max']:g} с · "
                f"страницы {cfg['page_min']:g}–{cfg['page_max']:g} с · "
                f"разделы {cfg['topic_min']:g}–{cfg['topic_max']:g} с · {ad}")

    def _set_speed(self, raw, save=True, log=True):
        """v1.52: применяет настройки скорости ко всем этапам."""
        cfg = apply_speed_raw(raw)
        self._speed_cfg = cfg
        a, b = self.http.apply_speed(cfg)
        try:
            self.v_delay_min.set(f"{cfg['request_min']:g}")
            self.v_delay_max.set(f"{cfg['request_max']:g}")
            self.v_speed_info.set(self._speed_summary(cfg))
        except Exception:
            pass
        if save:
            try:
                self.project.save_config({"speed": dict(cfg),
                                          "request_delay_min": a,
                                          "request_delay_max": b})
            except Exception:
                pass
        if log:
            try:
                self._log(f"⏱ Скорость: {self._speed_summary(cfg)}", "info")
            except Exception:
                pass
        return cfg

    def _show_speed_window(self):
        try:
            if getattr(self, "_speed_win", None) is not None and self._speed_win.winfo_exists():
                self._speed_win.lift()
                self._speed_win.focus_force()
                return
        except Exception:
            pass
        try:
            self._speed_win = SpeedWindow(self)
        except Exception as e:
            self._log(f"⚠ Не удалось открыть окно скорости: {e}", "warn")

    def _apply_delay_settings(self, save=True, log=True):
        """v1.52: применяет скорость; поля «пауза перед запросом» тоже учитываются."""
        raw = dict(self._speed_cfg)
        try:
            raw["request_min"] = float(str(self.v_delay_min.get()).replace(",", "."))
            raw["request_max"] = float(str(self.v_delay_max.get()).replace(",", "."))
        except Exception:
            pass
        cfg = self._set_speed(raw, save=save, log=log)
        return cfg["request_min"], cfg["request_max"]

    def _show_ocr_lab(self):
        """v1.47: отдельное окно калибровки OCR по эталонному тексту."""
        try:
            if getattr(self, "_ocr_lab", None) is not None and self._ocr_lab.winfo_exists():
                self._ocr_lab.lift()
                self._ocr_lab.focus_force()
                return
        except Exception:
            pass
        try:
            self._ocr_lab = OcrLabWindow(self, self)
        except Exception as e:
            try:
                messagebox.showerror("OCR-лаборатория", str(e))
            except Exception:
                pass

    def _show_selective_parser(self):
        """v1.33: Открывает отдельное модальное окно «Выборочный парсер» со своим деревом."""
        if not self.nodes:
            messagebox.showinfo(
                "Нет структуры",
                "Сначала выполните сканирование структуры (кнопка «🔍 Сканировать»)."
            )
            return
        SelectiveParserWindow(self, self)

    def _save_topic_json(self, thread: dict, data: dict, diff_lines, is_new: bool,
                         checksum="", layer="", target_dirs=None):
        fname = safe_name(thread.get("title", "") or "thread") + ".json"

        if not target_dirs:
            target_dirs = [self.project.out / TOPICS_SUBDIR]

        try:
            parsed_at = time.strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            parsed_at = ""
        payload = build_topic_json(thread, data, diff_lines, is_new,
                                   checksum=checksum, layer=layer, parsed_at=parsed_at)
        try:
            text = json.dumps(payload, ensure_ascii=False, indent=2)
        except Exception:
            text = json.dumps(payload, ensure_ascii=False, indent=2, default=str)

        saved_path = None

        for topics_dir in target_dirs:
            topics_dir.mkdir(parents=True, exist_ok=True)
            path = topics_dir / fname
            path.write_text(text, encoding="utf-8")
            # v1.30/v1.32: регистрируем сохранённый файл в active_topic_files
            try:
                td_key = str(Path(topics_dir).resolve())
                if hasattr(self, "_active_topic_files") and isinstance(self._active_topic_files, dict):
                    self._active_topic_files.setdefault(td_key, set()).add(path.name)
            except Exception:
                pass
            # Переход с 1.26: одноимённый legacy .docx удаляем (замена 1:1).
            try:
                legacy = path.with_suffix(".docx")
                if legacy.exists():
                    legacy.unlink()
            except Exception:
                pass
            self._log(f"    💾 Тема сохранена: {path}", "ok")

            if saved_path is None:
                saved_path = path

        return saved_path

    def _ensure_topic_json_present(self, thread: dict, data: dict, checksum="", layer="", target_dirs=None):
        """v1.32: Гарантирует наличие .json файла темы в папках «Темы».

        Если тема без изменений на форуме, но её .json отсутствует на диске
        (например, удалён или первый запуск с готовым кэшем) — создаёт файл.
        Если файл уже есть — регистрирует его в _active_topic_files, чтобы строгая
        очистка не удалила его.
        """
        fname = safe_name(thread.get("title", "") or "thread") + ".json"
        if not target_dirs:
            target_dirs = [self.project.out / TOPICS_SUBDIR]

        for topics_dir in target_dirs:
            topics_dir.mkdir(parents=True, exist_ok=True)
            path = topics_dir / fname
            td_key = str(Path(topics_dir).resolve())

            if not path.is_file():
                try:
                    parsed_at = time.strftime("%Y-%m-%d %H:%M:%S")
                except Exception:
                    parsed_at = ""
                payload = build_topic_json(thread, data, diff_lines=None, is_new=False,
                                           checksum=checksum, layer=layer, parsed_at=parsed_at)
                try:
                    text = json.dumps(payload, ensure_ascii=False, indent=2)
                except Exception:
                    text = json.dumps(payload, ensure_ascii=False, indent=2, default=str)
                path.write_text(text, encoding="utf-8")
                self._log(f"    💾 Тема восстановлена в JSON: {path}", "ok")

            # Вносим имя файла в список активных для этой папки
            try:
                if hasattr(self, "_active_topic_files") and isinstance(self._active_topic_files, dict):
                    self._active_topic_files.setdefault(td_key, set()).add(fname)
            except Exception:
                pass


    def _collect_checked_threads(self, mark_nodes: list):
        result = []
        seen = set()

        # v1.56: ключ — id(node), как и при поиске ниже.
        section_paths = build_section_paths(mark_nodes)
        target_node_ids = set(section_paths)

        for thr_iid, thr_var in self._thread_checks.items():
            if not thr_var.get():
                continue

            parent_iid = self.tree.parent(thr_iid)
            node = self._nmap.get(parent_iid)

            if node is None or id(node) not in target_node_ids:
                continue

            t = self._thread_map.get(thr_iid)
            if not t:
                continue

            thr_url = t.get("url", "")
            k = norm_thread_url(thr_url)

            if k in seen:
                continue

            seen.add(k)

            clean_url = re.sub(
                r'/post-\d+$', '',
                re.sub(
                    r'/(unread|latest)$', '',
                    thr_url.split("?")[0].split("#")[0]
                )
            ).rstrip("/")

            sec_titles = section_paths.get(id(node)) or ()
            result.append({
                "title": t.get("title", ""),
                "url": clean_url,
                "sticky": t.get("sticky", False),
                # v1.56: раздел нужен, чтобы раскладывать темы по отдельным документам.
                "section": sec_titles[-1] if sec_titles else "",
                "section_path": " / ".join(sec_titles),
            })

        self._log(
            f"    📊 _collect_checked_threads: "
            f"найдено {len(result)} {plural(len(result), 'СТРОГО выбранная тема', 'СТРОГО выбранные темы', 'СТРОГО выбранных тем')} "
            f"из {len(mark_nodes)} корневых узлов (по чекбоксу темы)",
            "info"
        )

        return result

    @staticmethod
    def _open_folder(path: Path):
        try:
            if sys.platform == "win32":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.run(["open", str(path)])
            else:
                subprocess.run(["xdg-open", str(path)])
        except Exception:
            pass

    def _on_close(self):
        try:
            self._abort.set()
            if self._login_browser:
                self._login_browser.close()
            with self._fetch_browser_lock:
                if self._fetch_browser:
                    self._fetch_browser.close()
                    self._fetch_browser = None
        except Exception:
            pass
        try:
            self.executor.shutdown(wait=False)
        except Exception:
            pass
        self.destroy()


if __name__ == "__main__":
    try:
        get_logger().info("=" * 60)
        get_logger().info(f"СТАРТ СЕАНСА ФОРУМ-МЕНЕДЖЕР v{PARSER_VERSION}")
        get_logger().info(f"Python: {platform.python_version()} | Платформа: {platform.platform()}")
        get_logger().info(f"Рабочая директория: {SERVERS_ROOT}")
        get_logger().info("=" * 60)
        unified_telemetry_event("session", "start", version=PARSER_VERSION, python=platform.python_version(), platform=platform.platform())
        app = App()
        app.mainloop()
    except Exception as e:
        get_logger().exception(e)
        unified_telemetry_event("session", "error", error=str(e))
        print(f"\n❌ {e}")
    finally:
        get_logger().info(f"ЗАВЕРШЕНИЕ СЕАНСА v{PARSER_VERSION}")
        unified_telemetry_event("session", "finish")
        print("\n🏁 Завершено.")
