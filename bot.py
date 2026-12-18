#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
بوت كتالوج الآلات على تلغرام - الواجهة الجديدة (Préparation).

البنية: القائمة الرئيسية ← Préparation ← الأقسام (اثنان في السطر) ← الآلات ← ملفات الآلة
تُرسل الملفات كمستندات حقيقية (PDF وغيرها) بعد تحميلها من Google Drive.

التشغيل:  python3 bot.py
الإعدادات: متغيرات البيئة BOT_TOKEN و ADMIN_CHAT_ID (أو config.json)
المنتجات: products.json

كتالوج الويب: نفس الخدمة تفتح صفحة هاتف على $PORT (افتراضيا 8080) في خيط مستقل،
بدون أي تأثير على البوت. إيقافها: WEB_CATALOG=0
"""

import asyncio
import csv
import hashlib
import html
import io
import json
import logging
import logging.handlers
import os
import re
import shutil
import struct
import sys
import threading
import time
import unicodedata
import warnings
import zlib
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import parse_qs, quote, unquote, urlsplit

import requests
from telegram import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
    Update,
)
from telegram.constants import ParseMode
from telegram.error import BadRequest, Conflict, InvalidToken, RetryAfter
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    ConversationHandler,
    MessageHandler,
    filters,
)

BASE_DIR = Path(__file__).resolve().parent

CONFIG_PATH = Path(os.environ.get("CONFIG_FILE") or (BASE_DIR / "config.json"))
PRODUCTS_PATH = Path(os.environ.get("PRODUCTS_FILE") or (BASE_DIR / "products.json"))
LOG_PATH = Path(os.environ.get("LOG_FILE") or (BASE_DIR / "bot.log"))

# شكل رمز البوت: 123456789:AAE...
_TOKEN_RE = re.compile(r"\b\d{5,15}:[A-Za-z0-9_-]{20,}\b")


class RedactTokens(logging.Filter):
    """يمنع ظهور الرمز في السجل حتى لو طبّعته مكتبة خارجية داخل خطأ."""

    def filter(self, record: logging.LogRecord) -> bool:
        try:
            message = record.getMessage()
        except Exception:
            return True
        clean = _TOKEN_RE.sub("<hidden>", message)
        if clean != message:
            record.msg, record.args = clean, ()
        if record.exc_info:
            text = logging.Formatter().formatException(record.exc_info)
            record.exc_text = _TOKEN_RE.sub("<hidden>", text)
            record.exc_info = None
        return True


def _log_handlers() -> List[logging.Handler]:
    handlers: List[logging.Handler] = [logging.StreamHandler(sys.stdout)]
    try:
        handlers.insert(
            0,
            logging.handlers.RotatingFileHandler(
                LOG_PATH, maxBytes=1_000_000, backupCount=3, encoding="utf-8"
            ),
        )
    except OSError as exc:  # نظام ملفات للقراءة فقط: نكتفي بالشاشة
        print(f"تنبيه: تعذر فتح ملف السجل {LOG_PATH} ({exc}). سأكتب السجل على الشاشة فقط.")
    for handler in handlers:
        handler.addFilter(RedactTokens())
    return handlers


logging.basicConfig(
    format="%(asctime)s - %(levelname)s - %(message)s",
    level=logging.INFO,
    handlers=_log_handlers(),
)
logging.getLogger("httpx").setLevel(logging.WARNING)
logging.getLogger("urllib3").setLevel(logging.WARNING)

warnings.filterwarnings("ignore", message=".*per_message=False.*")
log = logging.getLogger("catalog-bot")


# ---------------------------------------------------------------------------
# الإعدادات
# ---------------------------------------------------------------------------
def _env(name: str) -> str:
    """قيمة متغير بيئة نظيفة (فارغ إذا لم يوجد)."""
    return str(os.environ.get(name, "") or "").strip()


def load_config() -> Dict[str, Any]:
    """الإعدادات: متغيرات البيئة أولا (BOT_TOKEN و ADMIN_CHAT_ID)، ثم config.json."""
    file_config: Dict[str, Any] = {}
    if CONFIG_PATH.exists():
        try:
            with CONFIG_PATH.open(encoding="utf-8") as f:
                loaded = json.load(f)
        except json.JSONDecodeError as exc:
            raise SystemExit(f"ملف config.json فيه خطأ في الكتابة: {exc}")
        if not isinstance(loaded, dict):
            raise SystemExit("config.json لازم يحتوي على {...}.")
        file_config = loaded

    config: Dict[str, Any] = dict(file_config)
    token = _env("BOT_TOKEN") or str(file_config.get("bot_token", "") or "").strip()
    admin = _env("ADMIN_CHAT_ID") or file_config.get("admin_chat_id", "")

    if not token:
        raise SystemExit(
            "الرمز (bot_token) فارغ.\n"
            "على Railway: أضف المتغير BOT_TOKEN في تبويب Variables.\n"
            "على الراسبيري: الصق الرمز في config.json عند bot_token."
        )
    if ":" not in token:
        raise SystemExit(
            "الرمز (bot_token) لا يبدو صحيحا. لازم يكون شكله مثل:\n"
            "123456789:AAExxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx"
        )
    config["bot_token"] = token

    if admin in ("", None):
        raise SystemExit(
            "رقم البائع (admin_chat_id) فارغ.\n"
            "على Railway: أضف المتغير ADMIN_CHAT_ID في تبويب Variables.\n"
            "على الراسبيري: ضعه في config.json عند admin_chat_id.\n"
            "لتعرف رقمك: أرسل رسالة إلى @userinfobot في تلغرام."
        )
    try:
        config["admin_chat_id"] = int(str(admin).strip())
    except ValueError:
        raise SystemExit(
            "admin_chat_id لازم يكون رقم فقط (بدون علامات). مثال: 123456789"
        )

    if _env("BOT_TOKEN") and str(file_config.get("bot_token", "") or "").strip():
        log.warning(
            "الرمز موجود في config.json رغم وجود المتغير BOT_TOKEN. "
            "إذا رفعت هذا الملف إلى GitHub فاحذف الرمز منه واتركه في Variables فقط."
        )

    config["shop_name"] = str(_env("SHOP_NAME") or file_config.get("shop_name") or "Aounik2").strip() or "Aounik2"
    config.setdefault("currency", "درهم")
    config.setdefault("contact_intro", "اكتب سؤالك أو طلبك هنا وسيصل إلى البائع مباشرة.")
    return config


# ---------------------------------------------------------------------------
# المنتجات
# ---------------------------------------------------------------------------
def id_key(product_id: Any) -> str:
    """مفتاح قصير للمنتج داخل أزرار تلغرام (الحد 64 بايت). المعرفات الطويلة تُختصر."""
    pid = str(product_id)
    return pid if len(pid) <= 40 else "k" + hashlib.md5(pid.encode("utf-8")).hexdigest()[:16]


def clean_docs(raw: Any) -> List[Dict[str, str]]:
    """ينظف قائمة ملفات المنتج: [{"title": "...", "url": "...", "ext": "pdf"}]."""
    if not isinstance(raw, list):
        return []
    docs: List[Dict[str, str]] = []
    for item in raw:
        if not isinstance(item, dict):
            continue
        url = str(item.get("url", "") or "").strip()
        if not url.lower().startswith(("http://", "https://")):
            continue
        title = " ".join(str(item.get("title", "") or "").split()) or "ملف"
        doc = {"title": title[:60], "url": url}
        ext = str(item.get("ext", "") or "").strip().lower()[:5]
        if ext.isalnum():
            doc["ext"] = ext
        docs.append(doc)
    return docs


def clean_folder(raw: Any) -> str:
    """رابط مجلد الملفات (اختياري) إن كان رابطا صحيحا."""
    url = str(raw or "").strip()
    return url if url.lower().startswith(("http://", "https://")) else ""


class Store:
    """قراءة وحفظ products.json بشكل آمن."""

    def __init__(self, path: Path):
        self.path = path
        self.products: List[Dict[str, Any]] = []
        self.load()

    def load(self) -> None:
        if not self.path.exists():
            log.warning("لم أجد products.json، سأبدأ بقائمة فارغة.")
            self.products = []
            return
        try:
            with self.path.open(encoding="utf-8") as f:
                data = json.load(f)
        except json.JSONDecodeError as exc:
            raise SystemExit(f"ملف products.json فيه خطأ في الكتابة: {exc}")
        if isinstance(data, dict):
            data = data.get("products", [])
        if not isinstance(data, list):
            raise SystemExit("products.json لازم يحتوي على قائمة [...] من المنتجات.")
        self.products = [p for p in data if isinstance(p, dict) and p.get("name")]
        for p in self.products:
            p.setdefault("id", self._new_id(p.get("name", "item")))
            p.setdefault("category", "غير مصنف")
            p.setdefault("description", "")
            p.setdefault("price", "")
            p.setdefault("image", "")
            p["docs"] = clean_docs(p.get("docs"))
            p["folder"] = clean_folder(p.get("folder"))

    def save(self) -> None:
        tmp = self.path.with_suffix(".json.tmp")
        with tmp.open("w", encoding="utf-8") as f:
            json.dump(self.products, f, ensure_ascii=False, indent=2)
        os.replace(tmp, self.path)

    def _new_id(self, name: str) -> str:
        slug = re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")[:30] or "item"
        existing = {str(p.get("id")) for p in self.products}
        candidate, n = slug, 2
        while candidate in existing:
            candidate = f"{slug}-{n}"
            n += 1
        return candidate

    def all(self) -> List[Dict[str, Any]]:
        return self.products

    def get(self, product_id: str) -> Optional[Dict[str, Any]]:
        """يقبل المعرف الكامل أو المفتاح المختصر المستعمل في أزرار تلغرام."""
        wanted = str(product_id)
        for p in self.products:
            if str(p.get("id")) == wanted or id_key(p.get("id")) == wanted:
                return p
        return None

    def add(self, product: Dict[str, Any]) -> Dict[str, Any]:
        product["id"] = self._new_id(product.get("name", "item"))
        self.products.append(product)
        self.save()
        return product

    def delete(self, product_id: str) -> bool:
        target = self.get(product_id)
        if target is None:
            return False
        before = len(self.products)
        self.products = [p for p in self.products if p is not target]
        if len(self.products) != before:
            self.save()
            return True
        return False

    def categories(self) -> List[str]:
        seen: List[str] = []
        for p in self.products:
            cat = str(p.get("category") or "غير مصنف")
            if cat not in seen:
                seen.append(cat)
        return seen

    def ordered_categories(self) -> List[str]:
        """ترتيب أقسام البائع كما يريدها، وأي قسم جديد يظهر في الآخر."""
        present = self.categories()
        ordered = [c for c in CATEGORY_ORDER if c in present]
        ordered += [c for c in present if c not in ordered]
        return ordered

    def in_category(self, category: str) -> List[Dict[str, Any]]:
        return [p for p in self.products if str(p.get("category") or "غير مصنف") == category]

    def search(self, query: str) -> List[Dict[str, Any]]:
        """بحث متسامح: يتجاهل «ال» التعريف والتشكيل واختلاف الحروف."""
        wanted = [_strip_al(t) for t in normalize(query).split()]
        if not wanted:
            return []
        hits = []
        for p in self.products:
            words = [
                _strip_al(t)
                for t in normalize(
                    " ".join(
                        [str(p.get(k, "")) for k in ("name", "description", "category")]
                        + [d["title"] for d in p.get("docs", [])]
                    )
                ).split()
            ]
            if all(any(q in word for word in words) for q in wanted):
                hits.append(p)
        return hits


# ---------------------------------------------------------------------------
# أدوات نصية
# ---------------------------------------------------------------------------
_AR_DIACRITICS = re.compile(r"[\u0617-\u061A\u064B-\u0652\u0670\u06D6-\u06ED]")
_TATWEEL = "\u0640"


def _strip_al(word: str) -> str:
    """يزيل «ال» التعريف من أول الكلمة: الضواغط -> ضواغط."""
    if word.startswith("ال") and len(word) > 3:
        return word[2:]
    return word


def normalize(text: str) -> str:
    """توحيد الحروف العربية حتى يجد البحث الكلمة مهما كتبها العميل."""
    text = unicodedata.normalize("NFKC", str(text)).lower()
    text = _AR_DIACRITICS.sub("", text)
    text = text.replace(_TATWEEL, "")
    for src, dst in (("أ", "ا"), ("إ", "ا"), ("آ", "ا"), ("ى", "ي"), ("ة", "ه"), ("ؤ", "و"), ("ئ", "ي")):
        text = text.replace(src, dst)
    return re.sub(r"\s+", " ", text).strip()


def esc(text: Any) -> str:
    return html.escape(str(text if text is not None else ""), quote=False)


def short_name(product: Dict[str, Any], limit: int = 40) -> str:
    name = str(product.get("name", "بدون اسم")).strip()
    return name if len(name) <= limit else name[: limit - 1] + "…"


# ---------------------------------------------------------------------------
# أزرار الواجهة
# ---------------------------------------------------------------------------
BTN_PREP = "Préparation"
BTN_CATALOG = "📂 الكتالوج"
BTN_STOCK = "📦 Gestion de stock"
BTN_CONTACT = "تواصل معنا"
BTN_HELP = "ℹ️ مساعدة"
BTN_MENU = "Menu Principal"
STOCK_Q = 20

# أقسام الكتالوج الكبرى في الويب (Préparation الآن، ثم La coupe وFormation).
# كل آلة تنتمي لقسم عبر المفتاح "section" في products.json، والافتراضي Préparation.
SECTION_ORDER = ["Préparation", "La coupe", "Formation"]
SECTION_DEFAULT = BTN_PREP

# أقسام البائع بترتيبه هو (اثنان في السطر). أي قسم جديد يظهر تلقائيا في الآخر.
CATEGORY_ORDER = [
    "Catalog Press",
    "SCHUNK-RAYCHEM",
    "WINDWS STRIP-center strip",
    "BT 288-188",
    "kappa 350-330",
    "SILICONE-TIPNG",
    "Ulmer -C.O.M.I.L",
    "end weld",
    "waterprof(kapp5et kapp3)",
    "dénudage US2600",
    "KAPATIC",
    "Skil",
]

DOC_ICONS = {
    "pdf": "📄",
    "xls": "📊",
    "xlsx": "📊",
    "csv": "📊",
    "doc": "📝",
    "docx": "📝",
    "ppt": "📽️",
    "pptx": "📽️",
    "pps": "📽️",
    "zip": "🗜️",
}

# حدود تلغرام: 50 ميغابايت للملف الواحد عبر البوت.
MAX_FILE_BYTES = 50 * 1024 * 1024
DOWNLOAD_TIMEOUT = (10, 120)
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/122.0 Safari/537.36"
    )
}


def main_menu_keyboard() -> ReplyKeyboardMarkup:
    """القائمة الرئيسية: Préparation ثم تواصل معنا (تبقى ظاهرة دائما)."""
    return ReplyKeyboardMarkup(
        [[KeyboardButton(BTN_CATALOG)], [KeyboardButton(BTN_STOCK)], [KeyboardButton(BTN_CONTACT)]],
        resize_keyboard=True,
        is_persistent=True,
    )


def menu_kb(rows: Optional[List[List[InlineKeyboardButton]]] = None) -> InlineKeyboardMarkup:
    """كل رسالة تحمل زر «Menu Principal» للرجوع إلى القائمة الرئيسية."""
    out: List[List[InlineKeyboardButton]] = [list(r) for r in (rows or []) if r]
    out.append([InlineKeyboardButton(f"🏠 {BTN_MENU}", callback_data="menu")])
    return InlineKeyboardMarkup(out)


def categories_keyboard(store: Store) -> InlineKeyboardMarkup:
    """الأقسام: زرّان في كل سطر."""
    rows: List[List[InlineKeyboardButton]] = []
    row: List[InlineKeyboardButton] = []
    for idx, cat in enumerate(store.ordered_categories()):
        row.append(InlineKeyboardButton(cat, callback_data=f"cat:{idx}"))
        if len(row) == 2:
            rows.append(row)
            row = []
    if row:
        rows.append(row)
    if not rows:
        rows.append([InlineKeyboardButton("لا توجد أقسام بعد", callback_data="noop")])
    return menu_kb(rows)


def machines_keyboard(store: Store, cat_idx: int) -> Tuple[str, Optional[InlineKeyboardMarkup]]:
    """آلات قسم واحد: زر لكل آلة، ثم رجوع للأقسام."""
    cats = store.ordered_categories()
    if cat_idx < 0 or cat_idx >= len(cats):
        return "", None
    cat = cats[cat_idx]
    items = store.in_category(cat)
    rows: List[List[InlineKeyboardButton]] = []
    for p in items:
        docs = len(p.get("docs") or [])
        label = short_name(p, 34)
        if docs:
            label = f"{label} · {docs} 📄"
        rows.append([InlineKeyboardButton(label, callback_data=f"m:{id_key(p['id'])}")])
    rows.append([InlineKeyboardButton("⬅️ الأقسام", callback_data="cats")])
    text = f"<b>{esc(cat)}</b>\n{len(items)} آلة. اضغط على الآلة لتصلك ملفاتها."
    return text, menu_kb(rows)


def is_admin(update: Update, config: Dict[str, Any]) -> bool:
    chat = update.effective_chat
    return bool(chat and chat.id == config.get("admin_chat_id"))


def get_config(context: ContextTypes.DEFAULT_TYPE) -> Dict[str, Any]:
    return context.application.bot_data["config"]


def get_store(context: ContextTypes.DEFAULT_TYPE) -> Store:
    return context.application.bot_data["store"]


async def deny(update: Update) -> None:
    if update.callback_query:
        await update.callback_query.answer("هذا الأمر خاص بالبائع فقط.", show_alert=True)
    elif update.effective_message:
        await update.effective_message.reply_text("هذا الأمر خاص بالبائع فقط.")


# ---------------------------------------------------------------------------
# تحميل الملفات من Google Drive
# ---------------------------------------------------------------------------
_DRIVE_ID_RE = re.compile(r"/d/([A-Za-z0-9_-]{10,})|/folders/([A-Za-z0-9_-]{10,})|id=([A-Za-z0-9_-]{10,})")


def drive_file_id(url: str) -> Optional[str]:
    """يستخرج معرف الملف من رابط Drive من شكل .../file/d/<ID>/view."""
    match = _DRIVE_ID_RE.search(str(url or ""))
    if not match:
        return None
    return next((g for g in match.groups() if g), None)


def drive_candidates(url: str) -> List[str]:
    """روابط التحميل المباشر: الأول يغطي الملفات الكبيرة (صفحة التأكيد)، ثم الرابط كما هو."""
    fid = drive_file_id(url)
    urls: List[str] = []
    if fid:
        urls.append(f"https://drive.usercontent.google.com/download?id={fid}&export=download&confirm=t")
        urls.append(f"https://drive.google.com/uc?export=download&id={fid}&confirm=t")
    urls.append(str(url))
    return urls


def download_bytes(url: str, max_bytes: int = MAX_FILE_BYTES) -> Tuple[Optional[bytes], str]:
    """يحمل ملفا من Drive إلى الذاكرة. يرجع (البيانات، رسالة الخطأ)."""
    last_error = "تعذر التحميل"
    for candidate in drive_candidates(url):
        try:
            with requests.get(
                candidate, headers=HEADERS, stream=True, timeout=DOWNLOAD_TIMEOUT, allow_redirects=True
            ) as resp:
                if resp.status_code != 200:
                    last_error = f"HTTP {resp.status_code}"
                    continue
                ctype = (resp.headers.get("content-type") or "").lower()
                if "text/html" in ctype or "application/json" in ctype:
                    last_error = "الرابط يعيد صفحة وليس ملفا"
                    continue
                length = (resp.headers.get("content-length") or "").strip()
                if length.isdigit() and int(length) > max_bytes:
                    return None, f"الحجم {int(length) // (1024 * 1024)} ميغا أكبر من حد تلغرام"
                buf = bytearray()
                for chunk in resp.iter_content(256 * 1024):
                    if not chunk:
                        continue
                    buf.extend(chunk)
                    if len(buf) > max_bytes:
                        return None, "الحجم أكبر من حد تلغرام"
                if not buf:
                    last_error = "الملف فارغ"
                    continue
                return bytes(buf), ""
        except requests.RequestException as exc:
            last_error = f"{type(exc).__name__}: {str(exc)[:80]}"
    return None, last_error


def doc_extension(doc: Dict[str, Any]) -> str:
    ext = str(doc.get("ext") or "").strip().lower()
    if ext in DOC_ICONS:
        return ext
    title = str(doc.get("title") or "")
    tail = title.rsplit(".", 1)[-1].strip().lower() if "." in title else ""
    return tail if tail in DOC_ICONS else "pdf"


def doc_filename(doc: Dict[str, Any]) -> str:
    """اسم الملف المرسل = عنوان المستند (منظف) + الامتداد الصحيح."""
    ext = doc_extension(doc)
    title = str(doc.get("title") or "document")
    title = re.sub(r"[\\/:*?\"<>|\r\n\t]+", "-", title)
    title = re.sub(r"\s+", " ", title).strip(" .-")
    title = title.rstrip("…").strip(" .-")  # عناوين مقصوصة في products.json
    if title.lower().endswith("." + ext):
        title = title[: -(len(ext) + 1)].strip(" .-")
    title = title[:70].strip(" .-") or "document"
    return f"{title}.{ext}"


def doc_icon(doc: Dict[str, Any]) -> str:
    return DOC_ICONS.get(doc_extension(doc), "📄")


# ذاكرة مؤقتة داخل التشغيل فقط: نفس الملف لا ينزل مرتين، ونفس المستند لا يُرفع مرتين.
DOC_CACHE: Dict[str, bytes] = {}
DOC_CACHE_BYTES = 64 * 1024 * 1024
FILE_ID_CACHE: Dict[str, str] = {}


def _fetch_cached(doc: Dict[str, Any]) -> Tuple[Optional[bytes], str]:
    """تحميل مع ذاكرة مؤقتة صغيرة حتى لا ننزل نفس الملف مرتين."""
    url = str(doc.get("url"))
    if url in DOC_CACHE:
        return DOC_CACHE[url], ""
    data, error = download_bytes(url)
    if data is not None:
        if sum(len(v) for v in DOC_CACHE.values()) + len(data) > DOC_CACHE_BYTES:
            DOC_CACHE.clear()
        DOC_CACHE[url] = data
    return data, error


async def send_document_message(
    context: ContextTypes.DEFAULT_TYPE,
    chat_id: int,
    product: Dict[str, Any],
    doc: Dict[str, Any],
    position: int,
    total: int,
) -> bool:
    """يرسل مستندا واحدا. إذا فشل التحميل يرسل الرابط بدل أن يفشل المعالج."""
    title = str(doc.get("title") or "ملف")
    caption = f"{doc_icon(doc)} <b>{esc(title)}</b>\n{esc(product.get('name'))} · {position}/{total}"
    markup = menu_kb()

    url = str(doc.get("url"))
    file_id = FILE_ID_CACHE.get(url)

    if file_id:
        try:
            await context.bot.send_document(
                chat_id=chat_id,
                document=file_id,
                caption=caption,
                parse_mode=ParseMode.HTML,
                reply_markup=markup,
            )
            return True
        except RetryAfter as exc:
            await asyncio.sleep(float(getattr(exc, "retry_after", 3)) + 0.5)
            try:
                await context.bot.send_document(
                    chat_id=chat_id,
                    document=file_id,
                    caption=caption,
                    parse_mode=ParseMode.HTML,
                    reply_markup=markup,
                )
                return True
            except Exception as exc2:  # noqa: BLE001
                log.warning("تعذر إعادة إرسال الملف المخزن %s: %s", title, exc2)
                FILE_ID_CACHE.pop(url, None)
        except Exception as exc:  # noqa: BLE001
            log.info("معرف الملف المخزن لم يعد صالحا (%s): %s", title, exc)
            FILE_ID_CACHE.pop(url, None)

    data, error = await asyncio.to_thread(_fetch_cached, doc)
    if data is None:
        log.warning("تعذر تحميل %s (%s): %s", title, doc.get("url"), error)
        await send_link_fallback(context, chat_id, product, doc, error, position, total)
        return False

    filename = doc_filename(doc)
    try:
        message = await context.bot.send_document(
            chat_id=chat_id,
            document=io.BytesIO(data),
            filename=filename,
            caption=caption,
            parse_mode=ParseMode.HTML,
            reply_markup=markup,
        )
    except RetryAfter as exc:
        await asyncio.sleep(float(getattr(exc, "retry_after", 3)) + 0.5)
        try:
            message = await context.bot.send_document(
                chat_id=chat_id,
                document=io.BytesIO(data),
                filename=filename,
                caption=caption,
                parse_mode=ParseMode.HTML,
                reply_markup=markup,
            )
        except Exception as exc2:  # noqa: BLE001
            log.error("تعذر إرسال الملف %s: %s", filename, exc2)
            await send_link_fallback(context, chat_id, product, doc, str(exc2), position, total)
            return False
    except Exception as exc:  # noqa: BLE001
        log.error("تعذر إرسال الملف %s: %s", filename, exc)
        await send_link_fallback(context, chat_id, product, doc, str(exc), position, total)
        return False

    document = getattr(message, "document", None)
    if document is not None and getattr(document, "file_id", None):
        FILE_ID_CACHE[url] = document.file_id
    return True


async def send_link_fallback(
    context: ContextTypes.DEFAULT_TYPE,
    chat_id: int,
    product: Dict[str, Any],
    doc: Dict[str, Any],
    reason: str,
    position: int,
    total: int,
) -> None:
    """بدل الفشل: نرسل رابط الملف مع وصف قصير."""
    title = str(doc.get("title") or "ملف")
    text = (
        f"⚠️ تعذر تحميل «{esc(title)}» من الدرايف ({esc(reason)}).\n"
        f"{esc(product.get('name'))} · {position}/{total}\n"
        "افتحه من الرابط تحت:"
    )
    rows = [[InlineKeyboardButton(f"{doc_icon(doc)} {title[:40]}", url=str(doc.get("url")))]]
    try:
        await context.bot.send_message(
            chat_id=chat_id,
            text=text,
            parse_mode=ParseMode.HTML,
            disable_web_page_preview=True,
            reply_markup=menu_kb(rows),
        )
    except Exception as exc:  # noqa: BLE001
        log.error("تعذر إرسال رسالة بديلة عن %s: %s", title, exc)


# ---------------------------------------------------------------------------
# واجهة الكتالوج
# ---------------------------------------------------------------------------
def welcome_text(config: Dict[str, Any], store: Store) -> str:
    return (
        f"أهلا بك في <b>{esc(config.get('shop_name'))}</b> 👋\n\n"
        f"عندنا {len(store.all())} آلة في {len(store.ordered_categories())} قسم.\n"
        f"اضغط <b>{BTN_CATALOG}</b> لتصفح المجلدات، أو <b>{BTN_CONTACT}</b> للتواصل معنا."
    )


async def send_main_menu(update: Update, context: ContextTypes.DEFAULT_TYPE, text: Optional[str] = None) -> None:
    """القائمة الرئيسية: لوحة الأزرار الثابتة + زر Menu Principal."""
    config = get_config(context)
    store = get_store(context)
    message = update.effective_message
    if message is None and update.callback_query is not None:
        message = update.callback_query.message
    await message.reply_text(
        text or welcome_text(config, store),
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu_keyboard(),
    )


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await send_main_menu(update, context)


async def show_categories(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    store = get_store(context)
    text = (
        f"<b>{BTN_PREP}</b>\nاختر القسم 👇"
        if store.all()
        else "الكتالوج فارغ حاليا. أضف آلات من لوحة البائع."
    )
    markup = categories_keyboard(store)
    query = update.callback_query
    if query:
        await query.answer()
        try:
            await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=markup)
            return
        except BadRequest as exc:
            log.info("تعذر تعديل الرسالة (%s)، سأرسل قائمة جديدة.", exc)
    await update.effective_message.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=markup)


async def show_category(update: Update, context: ContextTypes.DEFAULT_TYPE, cat_idx: int) -> None:
    store = get_store(context)
    text, markup = machines_keyboard(store, cat_idx)
    query = update.callback_query
    if markup is None:
        if query:
            await query.answer("القائمة تغيرت، افتح Préparation من جديد.", show_alert=True)
        else:
            await update.effective_message.reply_text("القائمة تغيرت، أرسل /start من جديد.")
        return
    if query:
        await query.answer()
        try:
            await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=markup)
            return
        except BadRequest as exc:
            log.info("تعذر تعديل الرسالة (%s)، سأرسل قائمة جديدة.", exc)
    await update.effective_message.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=markup)


async def send_machine_docs(update: Update, context: ContextTypes.DEFAULT_TYPE, product: Dict[str, Any]) -> None:
    """يرسل ملفات الآلة كلها كمستندات حقيقية."""
    query = update.callback_query
    chat_id = update.effective_chat.id
    if query:
        await query.answer("جاري إرسال الملفات…")
    docs = product.get("docs") or []
    name = str(product.get("name") or "آلة")
    if not docs:
        rows = [[InlineKeyboardButton("📞 تواصل معنا", callback_data="ask:0")]]
        await context.bot.send_message(
            chat_id=chat_id,
            text=f"<b>{esc(name)}</b>\nلا توجد ملفات لهذه الآلة حاليا. تواصل معنا وسنرسلها لك.",
            parse_mode=ParseMode.HTML,
            reply_markup=menu_kb(rows),
        )
        return

    cat = str(product.get("category") or "")
    header_rows: List[List[InlineKeyboardButton]] = []
    folder = str(product.get("folder") or "")
    if folder:
        header_rows.append([InlineKeyboardButton("📂 كل الملفات في المجلد", url=folder)])
    header_rows.append([InlineKeyboardButton("📞 تواصل معنا", callback_data="ask:0")])
    await context.bot.send_message(
        chat_id=chat_id,
        text=(
            f"<b>{esc(name)}</b>\n<i>{esc(cat)}</i>\n\n"
            f"جاري إرسال {len(docs)} ملف…"
        ),
        parse_mode=ParseMode.HTML,
        reply_markup=menu_kb(header_rows),
        disable_web_page_preview=True,
    )

    sent = 0
    for position, doc in enumerate(docs, 1):
        if await send_document_message(context, chat_id, product, doc, position, len(docs)):
            sent += 1
        await asyncio.sleep(0.4)  # تهدئة بسيطة حتى لا يرفض تلغرام الدفعة

    log.info("أرسلت %d من %d ملفا للآلة %s", sent, len(docs), name)


# ---------------------------------------------------------------------------
# توجيه أزرار الواجهة (inline)
# ---------------------------------------------------------------------------
async def show_drive(update: Update, context: ContextTypes.DEFAULT_TYPE, folder_id: str) -> None:
    """يعرض محتوى مجلد Drive كأزرار (نفس شجرة الموقع)."""
    query = update.callback_query
    try:
        text, markup = await asyncio.to_thread(drive_keyboard, folder_id)
    except Exception as exc:  # noqa: BLE001 - لا نُسقط البوت
        log.warning("Drive: تعذر عرض المجلد %s: %s", folder_id, exc)
        text = "تعذر الوصول إلى الكتالوج الآن. أعد المحاولة بعد قليل."
        markup = menu_kb()
    if query:
        await query.answer()
        try:
            await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=markup)
            return
        except BadRequest as exc:
            log.info("تعذر تعديل رسالة الكتالوج (%s)، سأرسل رسالة جديدة.", exc)
    await update.effective_message.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=markup)


async def send_drive_file(update: Update, context: ContextTypes.DEFAULT_TYPE, file_id: str) -> None:
    """يحمّل ملف Drive ويرسله كمستند (أو يرسل الرابط إذا كان أكبر من حد تلغرام)."""
    query = update.callback_query
    meta = _FILE_META.get(file_id)
    if not meta:
        meta = {
            "title": "ملف",
            "ext": "",
            "url": "https://drive.google.com/file/d/%s/view" % file_id,
        }
    await query.answer("كنصيفط ليك الملف…")
    chat_id = query.message.chat_id if query.message else update.effective_chat.id
    await send_document_message(context, chat_id, {"name": _WEB_META.get("name") or "الكتالوج"}, meta, 1, 1)


async def catalog_router(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    data = query.data or ""
    if data == "noop":
        await query.answer()
        return
    if data == "menu":
        await query.answer()
        await send_main_menu(update, context)
        return
    if data == "cats":
        await show_categories(update, context)
        return
    if data.startswith("cat:"):
        try:
            cat_idx = int(data.split(":", 1)[1])
        except (IndexError, ValueError):
            await query.answer("زر غير معروف.", show_alert=True)
            return
        await show_category(update, context, cat_idx)
        return
    if data.startswith("d:"):
        await show_drive(update, context, data[2:])
        return
    if data.startswith("f:"):
        await send_drive_file(update, context, data[2:])
        return
    if data.startswith("m:"):
        product = get_store(context).get(data.split(":", 1)[1])
        if not product:
            await query.answer("هذه الآلة لم تعد موجودة.", show_alert=True)
            return
        await send_machine_docs(update, context, product)
        return
    await query.answer()


# ---------------------------------------------------------------------------
# البحث
# ---------------------------------------------------------------------------
async def do_search(update: Update, context: ContextTypes.DEFAULT_TYPE, query_text: str) -> None:
    store = get_store(context)
    message = update.effective_message
    hits = store.search(query_text)
    if not hits:
        await message.reply_text(
            f"لم أجد أي آلة فيها «{query_text}».\n"
            f"جرب كلمة أقصر، أو اضغط {BTN_PREP} لتصفح الأقسام.",
            reply_markup=main_menu_keyboard(),
        )
        return
    rows = [[InlineKeyboardButton(short_name(p, 34), callback_data=f"m:{id_key(p['id'])}")] for p in hits[:20]]
    await message.reply_text(
        f"وجدت {len(hits)} آلة. اختر واحدة لتصلك ملفاتها:",
        reply_markup=menu_kb(rows),
    )


async def search_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    text = " ".join(context.args).strip() if context.args else ""
    if not text:
        await update.effective_message.reply_text(
            "اكتب اسم الآلة الذي تبحث عنه، مثال:\n/search Minic\n\n"
            "أو اكتب الاسم مباشرة هنا بدون الأمر.",
            reply_markup=main_menu_keyboard(),
        )
        return
    await do_search(update, context, text)


# ---------------------------------------------------------------------------
# المخزون: بحث بالمرجع أو بالوصف
# ---------------------------------------------------------------------------
def stock_matches(query: str, limit: int = 12) -> Tuple[int, List[List[str]]]:
    """يرجع (عدد النتائج الكلي، أول limit نتيجة) مرتبة: مرجع مطابق، ثم يبدأ به، ثم يحتويه."""
    q = " ".join((query or "").split()).lower()
    if not q:
        return 0, []
    exact: List[List[str]] = []
    starts: List[List[str]] = []
    contains: List[List[str]] = []
    for row in stock_rows():
        ref = row[0] if len(row) > 0 else ""
        desc = row[1] if len(row) > 1 else ""
        loc = row[2] if len(row) > 2 else ""
        ref_l, desc_l = ref.lower(), desc.lower()
        item = [ref, desc, loc]
        if ref_l == q:
            exact.append(item)
        elif ref_l.startswith(q):
            starts.append(item)
        elif q in ref_l or q in desc_l:
            contains.append(item)
    all_rows = exact + starts + contains
    return len(all_rows), all_rows[:limit]


def stock_lines(rows: List[List[str]]) -> List[str]:
    out: List[str] = []
    for row in rows:
        ref = row[0] if len(row) > 0 else ""
        desc = row[1] if len(row) > 1 else ""
        loc = row[2] if len(row) > 2 else ""
        qty = (row[3] if len(row) > 3 else "").strip()
        if qty == "":
            state = "✅ متوفر"
        else:
            digits = "".join(ch for ch in qty if ch.isdigit() or ch == "-")
            if digits.lstrip("-").isdigit():
                num = int(digits)
                state = f"📦 باقي {num}" if num > 0 else "❌ 0 · ما كاينش"
            else:
                state = f"📦 {qty}"
        line = f"<b>{html.escape(ref)}</b>"
        if desc:
            line += f"\n{html.escape(desc)}"
        line += f"\n📍 <code>{html.escape(loc)}</code> · {state}"
        out.append(line)
    return out


async def stock_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    await update.effective_message.reply_text(
        "<b>📦 المخزون</b>\n"
        "اكتب المرجع ولا كلمة من الوصف، وأنا نقول ليك فين كاينة القطعة.\n"
        "مثال: <code>0037634</code> ولا <code>insulation</code>",
        parse_mode=ParseMode.HTML,
        reply_markup=menu_kb(),
    )
    return STOCK_Q


async def stock_search(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    text = (update.effective_message.text or "").strip()
    if not text:
        return STOCK_Q
    try:
        total, rows = stock_matches(text)
    except Exception as exc:  # noqa: BLE001
        log.warning("Stock: فشل البحث: %s", exc)
        await update.effective_message.reply_text(
            "تعذر تحميل المخزون دابا. عاود المحاولة من بعد شوية.", reply_markup=menu_kb()
        )
        return STOCK_Q
    if not total:
        await update.effective_message.reply_text(
            f"ما لقيتش <b>{html.escape(text)}</b> فالمخزون.\n"
            "جرب مرجع آخر ولا كلمة أخرى من الوصف.",
            parse_mode=ParseMode.HTML,
            reply_markup=menu_kb(),
        )
        return STOCK_Q
    head = f"<b>{total}</b> نتيجة" if total <= 12 else f"<b>{total}</b> نتيجة، هاك أول 12:"
    body = head + "\n\n" + "\n\n".join(stock_lines(rows))
    await update.effective_message.reply_text(
        body, parse_mode=ParseMode.HTML, reply_markup=menu_kb(), disable_web_page_preview=True
    )
    return STOCK_Q


async def stock_exit(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    text = (update.effective_message.text or "").strip() if update.effective_message else ""
    if text == BTN_CONTACT:
        await ask_start(update, context)
    else:
        await menu_router(update, context)
    return ConversationHandler.END


async def stock_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    args = context.args or []
    query = " ".join(args).strip()
    if not query:
        await update.effective_message.reply_text(
            "استعمل: <code>/stock 0037634</code> ولا <code>/stock insulation</code>",
            parse_mode=ParseMode.HTML,
            reply_markup=menu_kb(),
        )
        return
    total, rows = stock_matches(query)
    if not total:
        await update.effective_message.reply_text(
            f"ما لقيتش <b>{html.escape(query)}</b> فالمخزون.",
            parse_mode=ParseMode.HTML,
            reply_markup=menu_kb(),
        )
        return
    head = f"<b>{total}</b> نتيجة" if total <= 12 else f"<b>{total}</b> نتيجة، هاك أول 12:"
    await update.effective_message.reply_text(
        head + "\n\n" + "\n\n".join(stock_lines(rows)),
        parse_mode=ParseMode.HTML,
        reply_markup=menu_kb(),
        disable_web_page_preview=True,
    )


async def text_search(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    text = (update.effective_message.text or "").strip()
    if not text:
        return
    await do_search(update, context, text)


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    config = get_config(context)
    lines = [
        "<b>كيف تستعمل البوت</b>",
        f"<b>{BTN_CATALOG}</b> - تصفح المجلدات ثم الملفات.",
        f"<b>{BTN_STOCK}</b> - بحث في المخزون بالمرجع ولا بالوصف (/stock).",
        f"<b>{BTN_CONTACT}</b> - أرسل سؤالك للبائع.",
        f"<b>{BTN_MENU}</b> - الرجوع إلى القائمة الرئيسية من أي شاشة.",
        "/search - بحث سريع باسم الآلة (أو اكتب الاسم مباشرة).",
        "/start - إعادة القائمة من البداية.",
    ]
    if is_admin(update, config):
        lines += [
            "",
            "<b>لوحة البائع</b>",
            "/addproduct - إضافة آلة جديدة.",
            "/delproduct - حذف آلة.",
            "/myid - يظهر رقم محادثتك (لـ admin_chat_id).",
            "/export - يرسل لك ملف products.json (نسخة احتياطية).",
        ]
    await update.effective_message.reply_text(
        "\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=menu_kb()
    )


async def myid(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat = update.effective_chat
    user = update.effective_user
    lines = [f"رقم هذه المحادثة (chat_id): <code>{chat.id}</code>"]
    if user:
        lines.append(f"رقم حسابك (user_id): <code>{user.id}</code>")
        if user.username:
            lines.append(f"معرفك: @{esc(user.username)}")
    await update.effective_message.reply_text(
        "\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=menu_kb()
    )


async def export_products(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """يرسل ملف المنتجات للبائع (نسخة احتياطية)."""
    if not is_admin(update, get_config(context)):
        await deny(update)
        return
    store = get_store(context)
    store.save()
    try:
        with store.path.open("rb") as handle:
            await update.effective_message.reply_document(
                document=handle,
                filename="products.json",
                caption="هذه نسخة من منتجاتك الحالية. احتفظ بها، أو استعملها لتحديث الملف على GitHub.",
                reply_markup=menu_kb(),
            )
    except Exception as exc:  # noqa: BLE001
        log.error("تعذر إرسال ملف المنتجات: %s", exc)
        await update.effective_message.reply_text(
            "تعذر إرسال الملف. حاول مرة أخرى.", reply_markup=menu_kb()
        )


# ---------------------------------------------------------------------------
# التواصل مع البائع
# ---------------------------------------------------------------------------
(ASK_MESSAGE,) = range(1)

MENU_TEXTS = {BTN_CATALOG, BTN_PREP, BTN_CONTACT, BTN_MENU, BTN_HELP}


async def ask_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    config = get_config(context)
    store = get_store(context)
    product = None
    if update.callback_query:
        data = update.callback_query.data or ""
        await update.callback_query.answer()
        if data.startswith("ask:") and len(data) > 4:
            product = store.get(data.split(":", 1)[1])
    context.user_data["ask_product"] = product.get("name") if product else None
    intro = config.get("contact_intro")
    head = f"بخصوص: <b>{esc(product.get('name'))}</b>\n\n" if product else ""
    await update.effective_message.reply_text(
        f"{head}{esc(intro)}\n\nأرسل رسالتك الآن، أو /cancel للرجوع.",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(
            [[InlineKeyboardButton("❌ إلغاء", callback_data="ask_cancel")]]
        ),
    )
    return ASK_MESSAGE


async def ask_receive(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    config = get_config(context)
    message = update.effective_message
    user = update.effective_user
    text = (message.text or "").strip()

    # لو ضغط العميل زر قائمة أثناء الكتابة، نخرجه من محادثة البائع بدل إرسال كلمة الزر.
    if text == BTN_CONTACT:
        await message.reply_text("أرسل رسالتك الآن، أو /cancel للرجوع.")
        return ASK_MESSAGE
    if text in MENU_TEXTS:
        context.user_data.pop("ask_product", None)
        if text in (BTN_CATALOG, BTN_PREP):
            await show_drive(update, context, DRIVE_ROOT_ID)
        elif text == BTN_HELP:
            await help_command(update, context)
        else:
            await send_main_menu(update, context)
        return ConversationHandler.END

    if not text:
        await message.reply_text("أرسل رسالة نصية من فضلك، أو /cancel للرجوع.")
        return ASK_MESSAGE

    product_name = context.user_data.get("ask_product")
    username = f"@{user.username}" if user.username else "(لا يوجد معرف)"
    lines = [
        "📩 <b>رسالة جديدة من عميل</b>",
        "",
        f"👤 الاسم: {esc(user.full_name)}",
        f"🔗 المعرف: {esc(username)}",
        f"🆔 رقم الحساب: <code>{user.id}</code>",
    ]
    if product_name:
        lines.append(f"🚜 الآلة: {esc(product_name)}")
    lines += [
        "",
        "💬 <b>الرسالة:</b>",
        esc(text),
        "",
        f'للرد مباشرة: <a href="tg://user?id={user.id}">افتح محادثة العميل</a>',
    ]
    admin_text = "\n".join(lines)

    sent = False
    try:
        await context.bot.send_message(config["admin_chat_id"], admin_text, parse_mode=ParseMode.HTML)
        sent = True
    except Exception as exc:  # noqa: BLE001
        log.error("تعذر إرسال رسالة العميل للبائع: %s", exc)

    if sent:
        await message.reply_text(
            "✅ وصلت رسالتك إلى البائع، وسيتواصل معك قريبا. شكرا لك!",
            reply_markup=menu_kb(),
        )
    else:
        await message.reply_text(
            "⚠️ لم أتمكن من إيصال رسالتك الآن. تحقق أن البائع ضبط admin_chat_id بشكل صحيح، أو حاول بعد قليل.",
            reply_markup=menu_kb(),
        )
    context.user_data.pop("ask_product", None)
    return ConversationHandler.END


async def ask_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    if update.callback_query:
        await update.callback_query.answer()
        await update.callback_query.message.reply_text("تم الإلغاء.", reply_markup=menu_kb())
    else:
        await update.effective_message.reply_text("تم الإلغاء.", reply_markup=menu_kb())
    context.user_data.pop("ask_product", None)
    return ConversationHandler.END


# ---------------------------------------------------------------------------
# لوحة البائع: إضافة وحذف الآلات
# ---------------------------------------------------------------------------
NAME, CATEGORY, PRICE, DESC, PHOTO, CONFIRM = range(1, 7)


async def add_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    if not is_admin(update, get_config(context)):
        await deny(update)
        return ConversationHandler.END
    context.user_data["new"] = {}
    await update.effective_message.reply_text(
        "➕ <b>آلة جديدة</b>\n\nالخطوة 1 من 5: اكتب <b>اسم</b> الآلة.\n"
        "للتوقف في أي وقت: /cancel",
        parse_mode=ParseMode.HTML,
    )
    return NAME


async def add_name(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    name = (update.effective_message.text or "").strip()
    if not name:
        await update.effective_message.reply_text("اكتب اسما نصيا من فضلك.")
        return NAME
    if len(name) > 120:
        await update.effective_message.reply_text("الاسم طويل جدا (120 حرفا كحد أقصى). اختصره.")
        return NAME
    context.user_data["new"]["name"] = name
    cats = get_store(context).ordered_categories()
    hint = ("الأقسام الموجودة: " + "، ".join(cats)) if cats else "لا توجد أقسام بعد."
    await update.effective_message.reply_text(
        f"الخطوة 2 من 5: اكتب <b>القسم</b> (نفس اسم أحد الأقسام حتى تصير الآلة في مكانها).\n{hint}",
        parse_mode=ParseMode.HTML,
    )
    return CATEGORY


async def add_category(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    cat = (update.effective_message.text or "").strip() or "غير مصنف"
    context.user_data["new"]["category"] = cat[:60]
    await update.effective_message.reply_text(
        "الخطوة 3 من 5: اكتب <b>السعر</b> (مثال: 2500).\n"
        "أو أرسل /skip بدون سعر (لن يظهر سطر السعر).",
        parse_mode=ParseMode.HTML,
    )
    return PRICE


async def add_price(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data["new"]["price"] = (update.effective_message.text or "").strip()[:40]
    await update.effective_message.reply_text(
        "الخطوة 4 من 5: اكتب <b>وصفا قصيرا</b> (سطر أو سطران).\nأو /skip لتخطيها.",
        parse_mode=ParseMode.HTML,
    )
    return DESC


async def add_desc(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data["new"]["description"] = (update.effective_message.text or "").strip()[:800]
    await update.effective_message.reply_text(
        "الخطوة 5 من 5: أرسل <b>صورة</b> الآلة.\n"
        "أو أرسل رابط صورة، أو /skip بدون صورة.",
        parse_mode=ParseMode.HTML,
    )
    return PHOTO


async def add_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    message = update.effective_message
    image = ""
    if message.photo:
        image = message.photo[-1].file_id
    elif (message.text or "").startswith(("http://", "https://")):
        image = message.text.strip()
    context.user_data["new"]["image"] = image
    return await add_show_confirm(update, context)


async def skip_price(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data.setdefault("new", {})["price"] = ""
    await update.effective_message.reply_text(
        "تمام، بدون سعر (لن يظهر سطر السعر).\n\nالخطوة 4 من 5: اكتب <b>وصفا قصيرا</b>، أو /skip.",
        parse_mode=ParseMode.HTML,
    )
    return DESC


async def skip_desc(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data.setdefault("new", {})["description"] = ""
    await update.effective_message.reply_text(
        "تمام.\n\nالخطوة 5 من 5: أرسل <b>صورة</b> الآلة، أو رابط صورة، أو /skip.",
        parse_mode=ParseMode.HTML,
    )
    return PHOTO


async def skip_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data.setdefault("new", {})["image"] = ""
    return await add_show_confirm(update, context)


def item_caption(product: Dict[str, Any], currency: str) -> str:
    """نص بطاقة الآلة (يستعمله التأكيد في لوحة البائع)."""
    parts = [f"<b>{esc(product.get('name'))}</b>"]
    price = str(product.get("price", "") or "").strip()
    if price:
        parts.append(f"السعر: {price} {currency}" if currency and currency not in price else f"السعر: {price}")
    desc = str(product.get("description", "") or "").strip()
    if desc:
        parts.append(esc(desc))
    docs = product.get("docs") or []
    if docs:
        parts.append(f"📄 الملفات: {len(docs)}")
    cat = str(product.get("category", "") or "").strip()
    if cat:
        parts.append(f"<i>القسم: {esc(cat)}</i>")
    return "\n\n".join(parts)


async def add_show_confirm(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    config = get_config(context)
    product = context.user_data.get("new", {})
    preview = item_caption(product, config.get("currency", "درهم"))
    has_photo = "نعم" if product.get("image") else "لا"
    await update.effective_message.reply_text(
        f"هذا ما سأحفظه:\n\n{preview}\n\nصورة: {has_photo}",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(
            [
                [InlineKeyboardButton("💾 حفظ", callback_data="add_save")],
                [InlineKeyboardButton("❌ إلغاء", callback_data="add_cancel")],
            ]
        ),
    )
    return CONFIRM


async def add_save(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    query = update.callback_query
    await query.answer()
    if not is_admin(update, get_config(context)):
        await deny(update)
        return ConversationHandler.END
    product = context.user_data.get("new") or {}
    if not product.get("name"):
        await query.message.reply_text("ضاع السياق، ابدأ من جديد بالأمر /addproduct.")
        return ConversationHandler.END
    saved = get_store(context).add(product)
    context.user_data.pop("new", None)
    await query.message.reply_text(
        f"✅ تم حفظ الآلة «{saved['name']}».\nستظهر للعملاء في قسمها مباشرة.",
        reply_markup=menu_kb(),
    )
    return ConversationHandler.END


async def add_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    if update.callback_query:
        await update.callback_query.answer()
        await update.callback_query.message.reply_text("تم الإلغاء، لم أحفظ شيئا.")
    else:
        await update.effective_message.reply_text("تم الإلغاء، لم أحفظ شيئا.")
    context.user_data.pop("new", None)
    return ConversationHandler.END


async def del_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not is_admin(update, get_config(context)):
        await deny(update)
        return
    store = get_store(context)
    if not store.all():
        await update.effective_message.reply_text("لا توجد آلات لحذفها.")
        return
    rows = [
        [InlineKeyboardButton(f"❌ {short_name(p, 34)}", callback_data=f"del:{id_key(p['id'])}")]
        for p in store.all()
    ]
    await update.effective_message.reply_text(
        "اختر الآلة التي تريد حذفها:", reply_markup=InlineKeyboardMarkup(rows)
    )


async def del_confirm(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer()
    if not is_admin(update, get_config(context)):
        await deny(update)
        return
    product = get_store(context).get(query.data.split(":", 1)[1])
    if not product:
        await query.message.reply_text("هذه الآلة غير موجودة أصلا.")
        return
    await query.message.reply_text(
        f"تأكيد حذف «{product['name']}»؟",
        reply_markup=InlineKeyboardMarkup(
            [
                [
                    InlineKeyboardButton("نعم، احذفها", callback_data=f"delok:{id_key(product['id'])}"),
                    InlineKeyboardButton("لا، رجوع", callback_data="delno:0"),
                ]
            ]
        ),
    )


async def del_do(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer()
    if not is_admin(update, get_config(context)):
        await deny(update)
        return
    product_id = query.data.split(":", 1)[1]
    product = get_store(context).get(product_id)
    name = product["name"] if product else product_id
    if get_store(context).delete(product_id):
        await query.message.reply_text(f"🗑️ تم حذف «{name}».", reply_markup=menu_kb())
    else:
        await query.message.reply_text("لم أجد الآلة، ربما حُذفت من قبل.")


async def del_no(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.callback_query.answer()
    await update.callback_query.message.reply_text("تمام، لم أحذف شيئا.")


# ---------------------------------------------------------------------------
# توجيه أزرار لوحة المفاتيح (نص)
# ---------------------------------------------------------------------------
async def menu_router(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    text = (update.effective_message.text or "").strip()
    if text in (BTN_CATALOG, BTN_PREP):
        await show_drive(update, context, DRIVE_ROOT_ID)
    elif text == BTN_MENU:
        await send_main_menu(update, context)
    elif text == BTN_HELP:
        await help_command(update, context)
    elif text == BTN_STOCK:
        await update.effective_message.reply_text(
            "<b>📦 المخزون</b>\nاكتب المرجع ولا كلمة من الوصف.",
            parse_mode=ParseMode.HTML,
            reply_markup=menu_kb(),
        )
    else:  # BTN_CONTACT يدخل محادثة البائع قبل هذا المعالج
        await send_main_menu(update, context)


# ---------------------------------------------------------------------------
# تجميع البوت
# ---------------------------------------------------------------------------
async def on_error(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    log.error("خطأ غير متوقع: %s", context.error, exc_info=context.error)
    try:
        if isinstance(update, Update) and update.effective_message:
            await update.effective_message.reply_text(
                "حدث خطأ غير متوقع. حاول مرة أخرى أو اكتب /start.",
                reply_markup=menu_kb(),
            )
    except Exception:  # noqa: BLE001
        pass


def register_handlers(application: Application) -> None:
    """كل الأوامر والأزرار في مكان واحد."""

    contact_conv = ConversationHandler(
        entry_points=[
            CallbackQueryHandler(ask_start, pattern=r"^ask:"),
            MessageHandler(filters.Regex(f"^{re.escape(BTN_CONTACT)}$"), ask_start),
        ],
        states={ASK_MESSAGE: [MessageHandler(filters.TEXT & ~filters.COMMAND, ask_receive)]},
        fallbacks=[
            CommandHandler("cancel", ask_cancel),
            CallbackQueryHandler(ask_cancel, pattern=r"^ask_cancel$"),
        ],
        name="contact",
        persistent=False,
    )

    add_conv = ConversationHandler(
        entry_points=[CommandHandler("addproduct", add_start)],
        states={
            NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, add_name)],
            CATEGORY: [MessageHandler(filters.TEXT & ~filters.COMMAND, add_category)],
            PRICE: [
                CommandHandler("skip", skip_price),
                MessageHandler(filters.TEXT & ~filters.COMMAND, add_price),
            ],
            DESC: [
                CommandHandler("skip", skip_desc),
                MessageHandler(filters.TEXT & ~filters.COMMAND, add_desc),
            ],
            PHOTO: [
                MessageHandler(filters.PHOTO, add_photo),
                CommandHandler("skip", skip_photo),
                MessageHandler(filters.Regex(r"^https?://\S+$"), add_photo),
            ],
            CONFIRM: [
                CallbackQueryHandler(add_save, pattern=r"^add_save$"),
                CallbackQueryHandler(add_cancel, pattern=r"^add_cancel$"),
            ],
        },
        fallbacks=[CommandHandler("cancel", add_cancel)],
        name="addproduct",
        persistent=False,
    )

    application.add_handler(CommandHandler("start", start))
    application.add_handler(CommandHandler("menu", start))
    application.add_handler(CommandHandler("help", help_command))
    application.add_handler(CommandHandler("search", search_command))
    application.add_handler(CommandHandler("stock", stock_command))
    stock_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.Regex(f"^{re.escape(BTN_STOCK)}$"), stock_start)],
        states={STOCK_Q: [MessageHandler(filters.TEXT & ~filters.COMMAND, stock_search)]},
        fallbacks=[
            MessageHandler(
                filters.Regex(
                    "^(?:"
                    + "|".join(re.escape(b) for b in (BTN_CATALOG, BTN_PREP, BTN_MENU, BTN_HELP, BTN_CONTACT))
                    + ")$"
                ),
                stock_exit,
            ),
            CommandHandler("start", stock_exit),
        ],
        name="stock",
        allow_reentry=True,
        persistent=False,
    )
    application.add_handler(stock_conv)
    application.add_handler(CommandHandler("myid", myid))
    application.add_handler(CommandHandler("export", export_products))
    application.add_handler(contact_conv)
    application.add_handler(add_conv)
    application.add_handler(CommandHandler("delproduct", del_start))
    application.add_handler(CallbackQueryHandler(del_confirm, pattern=r"^del:"))
    application.add_handler(CallbackQueryHandler(del_do, pattern=r"^delok:"))
    application.add_handler(CallbackQueryHandler(del_no, pattern=r"^delno:"))
    application.add_handler(CallbackQueryHandler(catalog_router))
    application.add_handler(
        MessageHandler(
            filters.Regex(
                "^(?:"
                + "|".join(re.escape(b) for b in (BTN_CATALOG, BTN_PREP, BTN_MENU, BTN_HELP))
                + ")$"
            ),
            menu_router,
        )
    )
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, text_search))


def build_application(config: Dict[str, Any], store: Optional[Store] = None) -> Application:
    """ينشئ التطبيق ويضيف كل المعالجات (بدون اتصال بتلغرام)."""
    store = store or Store(PRODUCTS_PATH)
    application = Application.builder().token(config["bot_token"]).concurrent_updates(False).build()
    application.bot_data["config"] = config
    application.bot_data["store"] = store
    register_handlers(application)
    return application


def _seed_products_file() -> None:
    """إذا كان PRODUCTS_FILE يشير إلى مكان جديد (مثل قرص مثبت)، نبدأ من المنتجات المرفقة."""
    bundled = BASE_DIR / "products.json"
    if PRODUCTS_PATH == bundled or PRODUCTS_PATH.exists() or not bundled.exists():
        return
    try:
        PRODUCTS_PATH.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(bundled, PRODUCTS_PATH)
        log.info("نسخت المنتجات إلى %s", PRODUCTS_PATH)
    except OSError as exc:
        log.warning("تعذر نسخ المنتجات إلى %s: %s", PRODUCTS_PATH, exc)


# ---------------------------------------------------------------------------
# كتالوج الويب: خادم HTTP صغير في خيط مستقل داخل نفس العملية
# يعرض صفحة واحدة للهاتف (بحث + أقسام + آلات + ملفات Drive).
# لا يمس منطق تلغرام: أي خطأ هنا يُسجّل فقط والبوت يكمل عمله.
# ---------------------------------------------------------------------------
WEB_DEFAULT_PORT = 8080

_WEB_META: Dict[str, Any] = {"name": "Catalogue", "server": None}
_WEB_LOCK = threading.Lock()
_WEB_CACHE: Dict[str, Any] = {"key": None, "payload": None}
_ICON_CACHE: Dict[int, bytes] = {}

SERVICE_WORKER = """
const CACHE = "catalog-v10";
const SHELL = ["/", "/manifest.webmanifest", "/icon-192.png", "/icon.svg"];
self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return;
  if (url.pathname.indexOf("/api/") === 0) return;
  if (req.mode === "navigate") {
    e.respondWith(fetch(req).then((r) => { const cp = r.clone(); caches.open(CACHE).then((c) => c.put("/", cp)); return r; }).catch(() => caches.match("/")));
    return;
  }
  e.respondWith(caches.match(req).then((hit) => hit || fetch(req)));
});
"""


def web_port() -> int:
    """منفذ الخادم: PORT من Railway، وإلا 8080."""
    raw = _env("PORT")
    if not raw:
        return WEB_DEFAULT_PORT
    try:
        port = int(raw)
    except ValueError:
        log.warning("PORT غير رقمي (%s) - سأستعمل %s", raw, WEB_DEFAULT_PORT)
        return WEB_DEFAULT_PORT
    return port if 0 < port < 65536 else WEB_DEFAULT_PORT


def _read_products_file() -> Tuple[List[Dict[str, Any]], Optional[float]]:
    """يقرأ products.json من القرص في كل طلب (مع كاش حسب تاريخ التعديل)."""
    try:
        stat = PRODUCTS_PATH.stat()
    except OSError:
        return [], None
    try:
        with PRODUCTS_PATH.open(encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, json.JSONDecodeError) as exc:
        log.warning("تعذر قراءة %s للكتالوج: %s", PRODUCTS_PATH, exc)
        return [], None
    if isinstance(data, dict):
        data = data.get("products", [])
    if not isinstance(data, list):
        return [], None
    items = [p for p in data if isinstance(p, dict) and p.get("name")]
    return items, stat.st_mtime


def catalog_payload() -> Dict[str, Any]:
    """بيانات الكتالوج للواجهة: أقسام مرتّبة + آلات + ملفات. يتجدد تلقائيا عند تعديل products.json."""
    key: Any = None
    try:
        stat = PRODUCTS_PATH.stat()
        key = (str(PRODUCTS_PATH), stat.st_mtime_ns, stat.st_size)
    except OSError:
        key = None
    with _WEB_LOCK:
        if key is not None and _WEB_CACHE["key"] == key and _WEB_CACHE["payload"] is not None:
            return _WEB_CACHE["payload"]

    items, mtime = _read_products_file()
    machines: List[Dict[str, Any]] = []
    for p in items:
        docs = clean_docs(p.get("docs"))
        machines.append(
            {
                "id": str(p.get("id") or p.get("name")),
                "name": " ".join(str(p.get("name", "")).split())[:80],
                "category": str(p.get("category") or "غير مصنف"),
                "section": str(p.get("section") or SECTION_DEFAULT),
                "folder": clean_folder(p.get("folder")),
                "docs": docs,
            }
        )

    present: List[str] = []
    for m in machines:
        if m["category"] not in present:
            present.append(m["category"])
    ordered = [c for c in CATEGORY_ORDER if c in present]
    ordered += [c for c in present if c not in ordered]

    categories = []
    for cat in ordered:
        in_cat = [m for m in machines if m["category"] == cat]
        categories.append(
            {"name": cat, "machines": len(in_cat), "docs": sum(len(m["docs"]) for m in in_cat)}
        )

    sections: List[Dict[str, Any]] = []
    known_sections = list(SECTION_ORDER)
    for sec in known_sections:
        inside = [m for m in machines if m["section"] == sec]
        sections.append(
            {
                "name": sec,
                "machines": len(inside),
                "docs": sum(len(m["docs"]) for m in inside),
                "ready": bool(inside),
            }
        )
    for m in machines:
        if m["section"] not in known_sections:
            known_sections.append(m["section"])
            inside = [x for x in machines if x["section"] == m["section"]]
            sections.append(
                {
                    "name": m["section"],
                    "machines": len(inside),
                    "docs": sum(len(x["docs"]) for x in inside),
                    "ready": True,
                }
            )

    payload = {
        "name": _WEB_META.get("name") or "Catalogue",
        "updated": int(mtime or 0),
        "totalMachines": len(machines),
        "totalDocs": sum(len(m["docs"]) for m in machines),
        "categories": categories,
        "sections": sections,
        "machines": machines,
    }
    with _WEB_LOCK:
        _WEB_CACHE["key"] = key
        _WEB_CACHE["payload"] = payload
    return payload


STOCK_CSV_URL = _env("STOCK_CSV_URL") or (
    "https://docs.google.com/spreadsheets/d/13su20kaSo1tpG-U4v8Zx1LTibX8DgcxO/export?format=csv"
)
STOCK_TTL = 600
_STOCK_CACHE: Dict[str, Any] = {"ts": 0.0, "rows": []}
_STOCK_LOCK = threading.Lock()


STOCK_HEADER_HINTS = {
    "ref": ("part", "ref", "code", "article", "\u0645\u0631\u062c\u0639", "\u0631\u0645\u0632"),
    "desc": ("desc", "discr", "design", "libel", "libell", "nom", "\u0648\u0635\u0641", "\u0627\u0633\u0645"),
    "loc": ("emp", "empl", "location", "emplacement", "blas", "\u0628\u0644\u0627\u0635", "\u0645\u0648\u0642\u0639", "magasin", "rayon"),
    "qty": ("qte", "qt\u00e9", "quant", "qty", "stock", "\u0643\u0645\u064a", "\u0639\u062f\u062f", "dispo"),
}


def _stock_header_map(cells: List[str]) -> Optional[Dict[str, int]]:
    """إذا كان السطر الأول عناوين، يرجع مكان كل عمود. وإلا None."""
    found: Dict[str, int] = {}
    for idx, cell in enumerate(cells):
        low = cell.strip().lower()
        if not low:
            continue
        for key, hints in STOCK_HEADER_HINTS.items():
            if key in found:
                continue
            if any(hint in low for hint in hints):
                found[key] = idx
                break
    if "ref" in found and ("desc" in found or "loc" in found):
        return found
    return None


def _parse_stock_csv(text: str) -> List[List[str]]:
    """[المرجع، الوصف، البلاصة، الكمية] - الكمية فارغة إذا ما كانتش فالجدول."""
    raw_rows = [r for r in csv.reader(io.StringIO(text)) if r and any(str(c).strip() for c in r)]
    if not raw_rows:
        return []
    cells0 = [" ".join(str(c).split()) for c in raw_rows[0]]
    mapping = _stock_header_map(cells0)
    rows: List[List[str]] = []
    data = raw_rows[1:] if mapping else raw_rows
    for raw in data:
        cells = [" ".join(str(c).split()) for c in raw]
        if not cells or not cells[0]:
            continue
        if mapping:
            def pick(key: str, limit: int) -> str:
                idx = mapping.get(key)
                if idx is None or idx >= len(cells):
                    return ""
                return cells[idx][:limit]
            ref = pick("ref", 80)
            desc = pick("desc", 120)
            loc = pick("loc", 40)
            qty = pick("qty", 20)
        else:
            ref = cells[0][:80]
            desc = (cells[1] if len(cells) > 1 else "")[:120]
            loc = (cells[2] if len(cells) > 2 else "")[:40]
            qty = (cells[3] if len(cells) > 3 else "")[:20]
        if not ref:
            continue
        rows.append([ref, desc, loc, qty])
    return rows


def stock_rows() -> List[List[str]]:
    """جدول المخزون من Google Sheets: [المرجع، الوصف، البلاصة، الكمية]. كاش 10 دقائق."""
    now = time.time()
    with _STOCK_LOCK:
        if _STOCK_CACHE["rows"] and now - float(_STOCK_CACHE["ts"]) < STOCK_TTL:
            return _STOCK_CACHE["rows"]
    try:
        resp = requests.get(STOCK_CSV_URL, headers={"User-Agent": DRIVE_UA}, timeout=30)
        resp.raise_for_status()
        rows = _parse_stock_csv(resp.text)
    except Exception as exc:  # noqa: BLE001 - الشبكة لا تُسقط الكتالوج
        log.warning("Stock: تعذر تحميل جدول المخزون: %s", exc)
        with _STOCK_LOCK:
            return _STOCK_CACHE["rows"] or []
    with _STOCK_LOCK:
        _STOCK_CACHE["ts"] = now
        _STOCK_CACHE["rows"] = rows
    return rows


_DRIVE_FILES: Dict[str, str] = {}
_DRIVE_PARENT: Dict[str, str] = {}
_DRIVE_NAME: Dict[str, str] = {}
_FILE_META: Dict[str, Dict[str, str]] = {}


def drive_keyboard(folder_id: str) -> Tuple[str, InlineKeyboardMarkup]:
    """أزرار تلغرام لمجلد Drive واحد: مجلدات فرعية + ملفات + رجوع."""
    folder_id = folder_id or DRIVE_ROOT_ID
    data = drive_children(folder_id)
    rows: List[List[InlineKeyboardButton]] = []
    for sub in data.get("folders") or []:
        _DRIVE_PARENT[sub["id"]] = folder_id
        _DRIVE_NAME[sub["id"]] = sub["name"]
        rows.append([InlineKeyboardButton("📁 " + sub["name"][:58], callback_data="d:" + sub["id"])])
    for fl in data.get("files") or []:
        _FILE_META[fl["id"]] = {
            "title": fl["title"],
            "ext": fl.get("ext") or "",
            "url": "https://drive.google.com/file/d/%s/view" % fl["id"],
        }
        rows.append([InlineKeyboardButton("📄 " + fl["title"][:58], callback_data="f:" + fl["id"])])
    parent = _DRIVE_PARENT.get(folder_id)
    if parent:
        rows.append([InlineKeyboardButton("⬅️ رجوع", callback_data="d:" + parent)])
    rows.append([InlineKeyboardButton(f"🏠 {BTN_MENU}", callback_data="menu")])
    name = _DRIVE_NAME.get(folder_id) or _WEB_META.get("name") or "الكتالوج"
    folders = len(data.get("folders") or [])
    files = len(data.get("files") or [])
    text = (
        f"<b>{esc(name)}</b>\n"
        f"{folders} مجلد · {files} ملف\n"
        "اختر ما تريد 👇"
    )
    return text, InlineKeyboardMarkup(rows)


def _rrect(px: bytearray, size: int, x0: int, y0: int, x1: int, y1: int, rad: int, color: Tuple[int, int, int, int]) -> None:
    x0, y0 = max(0, x0), max(0, y0)
    x1, y1 = min(size, x1), min(size, y1)
    rad = max(0, min(rad, (x1 - x0) // 2, (y1 - y0) // 2))
    color_bytes = bytes(color)
    for y in range(y0, y1):
        for x in range(x0, x1):
            if rad:
                cx = min(max(x, x0 + rad), x1 - 1 - rad)
                cy = min(max(y, y0 + rad), y1 - 1 - rad)
                if (x - cx) ** 2 + (y - cy) ** 2 > rad * rad:
                    continue
            i = (y * size + x) * 4
            px[i:i + 4] = color_bytes


def _png_bytes(px: bytearray, size: int) -> bytes:
    stride = size * 4
    raw = bytearray()
    for y in range(size):
        raw.append(0)
        raw += px[y * stride:(y + 1) * stride]

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(bytes(raw), 9))
        + chunk(b"IEND", b"")
    )


def icon_png(size: int = 192) -> bytes:
    """أيقونة PNG بسيطة (قائمة/كتالوج) تُولّد داخليا بدون أي مكتبة خارجية."""
    size = int(size)
    if size in _ICON_CACHE:
        return _ICON_CACHE[size]
    bg = (11, 18, 32, 255)
    accent = (56, 189, 248, 255)
    white = (232, 240, 250, 255)
    px = bytearray(bytes(bg) * (size * size))
    pad = int(round(size * 0.24))
    inner = size - 2 * pad
    th = max(4, int(round(size * 0.10)))
    gap = max(2, int(round(size * 0.085)))
    top = int(round((size - (3 * th + 2 * gap)) / 2.0))
    for idx, (wf, color) in enumerate(((1.0, accent), (0.70, white), (0.46, white))):
        y0 = top + idx * (th + gap)
        _rrect(px, size, pad, y0, pad + max(int(inner * wf), th), y0 + th, th // 2, color)
    data = _png_bytes(px, size)
    _ICON_CACHE[size] = data
    return data


ASSETLINKS_JSON = (
    '[{"relation":["delegate_permission/common.handle_all_urls"],'
    '"target":{"namespace":"android_app","package_name":"com.aouni.aounik2",'
    '"sha256_cert_fingerprints":["41CBD0243920E1ECFB4D5A072B302B524BE314060477FB5296F199DAEFAE3BAA"]}}]'
)


ICON_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="64" height="64">'
    '<rect width="64" height="64" rx="14" fill="#0b1220"/>'
    '<rect x="15" y="18" width="34" height="7" rx="3.5" fill="#38bdf8"/>'
    '<rect x="15" y="29" width="24" height="7" rx="3.5" fill="#e8f0fa"/>'
    '<rect x="15" y="40" width="16" height="7" rx="3.5" fill="#e8f0fa"/>'
    "</svg>"
)

CATALOG_HTML = r"""<!DOCTYPE html>
<html lang="fr" dir="ltr">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>__NAME__</title>
<meta name="description" content="__NAME__ — catalogue des machines et des documents">
<meta name="theme-color" content="#0b1220">
<link rel="manifest" href="/manifest.webmanifest">
<link rel="icon" href="/icon.svg" type="image/svg+xml">
<link rel="apple-touch-icon" href="/icon-192.png">
<meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
<meta name="apple-mobile-web-app-title" content="__NAME__">
<style>
:root{
  --bg:#f4f6f8; --card:#ffffff; --ink:#0f172a; --muted:#5b6b7c; --line:#e2e8ee;
  --brand:#0b1220; --accent:#0e7490; --accent-soft:#e0f2fe; --tap:46px;
}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html,body{margin:0;padding:0}
body{
  background:var(--bg); color:var(--ink); min-height:100vh;
  font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,"Helvetica Neue",Arial,"Noto Sans Arabic",sans-serif;
  font-size:16px; line-height:1.45; -webkit-text-size-adjust:100%;
  padding-bottom:env(safe-area-inset-bottom);
}
header{
  position:sticky; top:0; z-index:20; background:var(--brand); color:#fff;
  padding:calc(12px + env(safe-area-inset-top)) 16px 12px;
  box-shadow:0 2px 12px rgba(2,8,20,.22);
}
.brand{display:flex; align-items:center; gap:10px}
.brand h1{font-size:19px; margin:0; font-weight:700; letter-spacing:.2px}
.brand p{margin:2px 0 0; font-size:12.5px; color:#9fb3c8}
.logo{width:34px;height:34px;flex:0 0 34px;border-radius:9px;background:#132133;display:grid;place-items:center}
.logo svg{width:20px;height:20px;display:block}
.search{position:relative; margin-top:11px}
.search svg{position:absolute; left:13px; top:50%; transform:translateY(-50%); width:18px; height:18px; color:#7d90a4; pointer-events:none}
#q{
  width:100%; height:var(--tap); border-radius:12px; border:1px solid #1e2d42; outline:none;
  background:#132133; color:#fff; padding:0 40px 0 40px; font-size:16px; font-family:inherit;
}
#q::placeholder{color:#8296aa}
#q:focus{border-color:#2a86a8; background:#16273b}
#clear{
  position:absolute; right:6px; top:6px; width:34px; height:34px; border:0; border-radius:9px;
  background:transparent; color:#9fb3c8; font-size:20px; line-height:1; display:none; cursor:pointer;
}
#clear.on{display:block}
main{padding:14px 14px 40px; max-width:820px; margin:0 auto}
h2.sec{font-size:13px; text-transform:uppercase; letter-spacing:.09em; color:var(--muted); margin:6px 2px 10px; font-weight:700}
.grid{display:grid; grid-template-columns:1fr 1fr; gap:10px; margin-bottom:22px}
.cat{
  display:block; text-align:left; width:100%; border:1px solid var(--line); background:var(--card);
  border-radius:14px; padding:12px 12px 11px; color:var(--ink); font-family:inherit; cursor:pointer;
  min-height:74px; box-shadow:0 1px 2px rgba(15,23,42,.05); transition:border-color .15s, transform .06s;
}
.cat:active{transform:scale(.985)}
.cat b{display:block; font-size:14px; font-weight:700; line-height:1.3; word-break:break-word}
.cat small{display:block; margin-top:6px; font-size:11.5px; color:var(--muted)}
.cat.on{border-color:var(--accent); background:var(--accent-soft)}
.cat.hide{display:none}
.machine{
  background:var(--card); border:1px solid var(--line); border-radius:14px; margin-bottom:9px;
  overflow:hidden; box-shadow:0 1px 2px rgba(15,23,42,.05);
}
.machine>summary{
  list-style:none; cursor:pointer; display:flex; align-items:center; gap:10px;
  padding:13px 14px; min-height:var(--tap);
}
.machine>summary::-webkit-details-marker{display:none}
.machine>summary::after{
  content:""; width:8px; height:8px; flex:0 0 8px; margin-left:2px;
  border-right:2px solid #94a3b8; border-bottom:2px solid #94a3b8;
  transform:rotate(45deg); transition:transform .18s; margin-top:-4px;
}
.machine[open]>summary::after{transform:rotate(-135deg); margin-top:2px}
.mname{flex:1 1 auto; font-weight:650; font-size:15px; word-break:break-word}
.count{
  flex:0 0 auto; font-size:11.5px; font-weight:700; color:#0e7490; background:var(--accent-soft);
  border-radius:999px; padding:3px 9px; white-space:nowrap;
}
.docs{border-top:1px solid var(--line); padding:6px 6px 8px}
.doc{
  display:flex; align-items:center; gap:10px; text-decoration:none; color:var(--ink);
  padding:11px 9px; min-height:var(--tap); border-radius:10px;
}
.doc:active{background:#eef4f8}
.ext{
  flex:0 0 auto; font-size:9.5px; font-weight:800; letter-spacing:.04em; text-align:center;
  width:38px; padding:4px 0; border-radius:6px; background:#eef2f6; color:#475569;
}
.ext.pdf{background:#fee2e2; color:#b91c1c}
.ext.xls,.ext.xlsx,.ext.csv{background:#dcfce7; color:#15803d}
.ext.doc,.ext.docx{background:#dbeafe; color:#1d4ed8}
.ext.ppt,.ext.pptx,.ext.pps{background:#ffedd5; color:#c2410c}
.ext.zip{background:#ede9fe; color:#6d28d9}
.dtitle{flex:1 1 auto; font-size:14px; line-height:1.35; word-break:break-word}
.go{flex:0 0 auto; color:#94a3b8; font-size:15px}
.ficon{width:16px;height:16px;flex:0 0 16px}
.folder{
  display:flex; align-items:center; gap:8px; margin:2px 8px 8px; padding:10px;
  font-size:13px; color:#0e7490; text-decoration:none; border-radius:10px; background:#f1f7fa;
}
.empty{text-align:center; color:var(--muted); font-size:14px; padding:26px 10px}
.foot{text-align:center; color:#8a99a8; font-size:11.5px; padding:10px 16px 26px}
.load{text-align:center; color:var(--muted); padding:40px 10px; font-size:14px}
.backbtn{
  flex:0 0 auto; width:36px; height:36px; border-radius:10px; border:1px solid #22344a;
  background:#132133; color:#fff; font-size:18px; line-height:1; display:none; cursor:pointer; padding:0;
}
.backbtn.on{display:block}
.secgrid{display:grid; grid-template-columns:1fr; gap:12px; margin-bottom:22px}
.sec-card{padding:18px 16px; min-height:98px}
.sec-card b{font-size:19px}
.sec-card small{margin-top:8px; font-size:12.5px}
.sec-card.off{opacity:.7}
.cathead{display:flex; align-items:baseline; justify-content:space-between; gap:10px;
  margin:18px 2px 10px; padding-top:8px; border-top:1px solid var(--line)}
.cathead:first-child{border-top:0; margin-top:2px; padding-top:0}
.cathead span{font-size:11.5px; font-weight:600; letter-spacing:0; text-transform:none; color:var(--muted); white-space:nowrap}
.stockcard{display:flex;align-items:center;gap:11px;margin:0 0 14px;padding:15px 16px;
  border:1px solid var(--line);background:var(--card);border-radius:14px;width:100%;cursor:pointer;
  font-family:inherit;color:var(--ink);text-align:left}
.stockcard .fico{width:42px;height:42px;flex:0 0 42px;border-radius:12px;background:#f59e0b22;color:#f59e0b;display:grid;place-items:center}
.stockcard b{font-size:17px;display:block;flex:1 1 auto}
.stockcard small{display:block;margin-top:3px;font-size:12px;color:var(--muted);font-weight:400}
.stockrow{background:var(--card);border:1px solid var(--line);border-left:3px solid #22c55e;border-radius:12px;padding:12px 13px;margin-bottom:8px}
.stockrow .pn{font-weight:700;font-size:15px;word-break:break-all}
.stockrow .ds{font-size:13px;color:var(--muted);margin-top:3px}
.stockrow .meta{display:flex;gap:8px;align-items:center;margin-top:8px;flex-wrap:wrap}
.chip{font-size:11.5px;font-weight:700;border-radius:999px;padding:3px 10px}
.chip.ok{background:#22c55e22;color:#16a34a}
.chip.loc{background:#38bdf822;color:#0284c7}
.chip.out{background:#ef444422;color:#dc2626}
.grid.one{grid-template-columns:1fr}
.fcard.big{padding:20px 18px;min-height:86px}
.fcard.big b{font-size:20px}
.fico.big{width:46px;height:46px;flex:0 0 46px;border-radius:14px}
.fico.big svg{width:24px;height:24px}
.fcard{display:flex;align-items:center;gap:11px;text-align:left}
.fcard b{font-size:15px;flex:1 1 auto}
.fico{width:36px;height:36px;flex:0 0 36px;border-radius:11px;display:grid;place-items:center}
.fico svg{width:19px;height:19px}
.fchev{flex:0 0 auto;color:#94a3b8;font-size:16px;line-height:1}
.doc.col{border-left:3px solid transparent}

.fcard small{margin-top:4px}
.crumb{font-size:11.5px; color:var(--muted); margin:0 2px 12px; word-break:break-word}
.fileshead{margin:18px 2px 8px}
@media (min-width:620px){ .grid{grid-template-columns:repeat(3,1fr)} }
@media (prefers-color-scheme:dark){
  :root{--bg:#0d1420; --card:#141d2b; --ink:#e8eef6; --muted:#93a4b7; --line:#243246; --accent-soft:#0f2b38}
  .doc:active{background:#1b2637}
  .ext{background:#1e2a3b; color:#c2ceda}
  .folder{background:#132230}
}
</style>
</head>
<body>
<header>
  <div class="brand">
    <button id="back" class="backbtn" type="button" aria-label="Retour">&#8592;</button>
    <span class="logo" aria-hidden="true">
      <svg viewBox="0 0 24 24" fill="none" stroke="#38bdf8" stroke-width="2" stroke-linecap="round"><path d="M4 6h16M4 12h11M4 18h7"/></svg>
    </span>
    <div>
      <h1>__NAME__</h1>
      <p id="sub">Chargement…</p>
    </div>
  </div>
  <div class="search" id="searchWrap">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
    <input id="q" type="search" inputmode="search" autocomplete="off" autocorrect="off" spellcheck="false" placeholder="Rechercher…" aria-label="Rechercher">
    <button id="clear" type="button" aria-label="Effacer">×</button>
  </div>
</header>
<main>
  <h2 class="sec" id="title">Sections</h2>
  <div class="crumb" id="crumb"></div>
  <section class="grid" id="folders" aria-label="dossiers"></section>
  <h2 class="sec fileshead" id="filesTitle" hidden>Fichiers</h2>
  <section id="files" aria-live="polite"></section>
</main>
<div class="foot">__FOOT__</div>
<noscript><div class="empty">Activez JavaScript pour voir le catalogue.</div></noscript>
<script>
(function(){
  "use strict";
  var stack = [], cache = Object.create(null), openFiles = Object.create(null);
  var mode = "browse", stockRows = null, stockLimit = 40;
  var qEl = document.getElementById("q"),
      clearEl = document.getElementById("clear"),
      backEl = document.getElementById("back"),
      subEl = document.getElementById("sub"),
      titleEl = document.getElementById("title"),
      crumbEl = document.getElementById("crumb"),
      foldersEl = document.getElementById("folders"),
      filesEl = document.getElementById("files"),
      filesTitle = document.getElementById("filesTitle"),
      searchWrap = document.getElementById("searchWrap");

  function esc(s){
    return String(s == null ? "" : s).replace(/[&<>"']/g, function(c){
      return ({"&":"&amp;","<":"&lt;",">":"&gt;","\"":"&quot;","'":"&#39;"})[c];
    });
  }
  function norm(s){
    return String(s == null ? "" : s).toLowerCase()
      .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
      .replace(/[أإآٱ]/g, "ا").replace(/[ىی]/g, "ي").replace(/ة/g, "ه")
      .replace(/[’'`´]/g, " ");
  }
  var PALETTE = ["#38bdf8", "#a78bfa", "#f472b6", "#34d399", "#fbbf24", "#60a5fa", "#22d3ee", "#c084fc", "#fb7185", "#4ade80"];
  function palette(name){
    var s = 0, i;
    for (i = 0; i < name.length; i++) s = (s * 31 + name.charCodeAt(i)) % 100000;
    return PALETTE[s % PALETTE.length];
  }
  function typeColor(ext){
    ext = String(ext || "").toLowerCase();
    if (ext === "pdf") return "#ef4444";
    if (ext === "xls" || ext === "xlsx" || ext === "csv") return "#22c55e";
    if (ext === "doc" || ext === "docx") return "#3b82f6";
    if (ext === "ppt" || ext === "pptx" || ext === "pps") return "#f97316";
    if (ext === "zip" || ext === "rar") return "#a855f7";
    return "#64748b";
  }

  function extClass(e){
    e = String(e || "").toLowerCase();
    return /^[a-z0-9]{1,5}$/.test(e) ? " " + e : "";
  }
  function extLabel(e){
    e = String(e || "").toUpperCase().slice(0, 4);
    return e || "FILE";
  }
  function currentId(){ return stack.length ? stack[stack.length - 1].id : ""; }

  function render(){
    if (mode === "stock"){ renderStock(); return; }
    var node = cache[currentId()];
    if (!node) return;
    var q = norm(qEl.value.trim());
    var folders = node.folders || [], files = node.files || [], i;
    if (q){
      folders = folders.filter(function(f){ return norm(f.name).indexOf(q) !== -1; });
      files = files.filter(function(f){ return norm(f.title).indexOf(q) !== -1; });
    }

    var big = stack.length === 0;
    foldersEl.className = big ? "grid one" : "grid";
    var fh = big && !q ? stockCardHtml() : "";
    for (i = 0; i < folders.length; i++){
      var col = palette(folders[i].name);
      fh += '<button class="cat fcard' + (big ? " big" : "") + '" type="button" data-id="' + esc(folders[i].id) + '" data-name="' + esc(folders[i].name) + '">'
        + '<span class="fico' + (big ? " big" : "") + '" style="background:' + col + '22;color:' + col + '">'
        + '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>'
        + '</span><b>' + esc(folders[i].name) + '</b><span class="fchev">›</span></button>';
    }
    foldersEl.innerHTML = fh;
    foldersEl.hidden = !folders.length;

    var docHtml = "";
    for (i = 0; i < files.length; i++){
      var fc = typeColor(files[i].ext);
      docHtml += '<a class="doc col" style="background:var(--card);border:1px solid var(--line);border-left:3px solid ' + fc + ';border-radius:12px;margin-bottom:8px" href="' + esc(files[i].url) + '" target="_blank" rel="noopener noreferrer">'
        + '<span class="ext' + extClass(files[i].ext) + '" style="background:' + fc + '1f;color:' + fc + '">' + esc(extLabel(files[i].ext)) + '</span>'
        + '<span class="dtitle">' + esc(files[i].title) + '</span><span class="go">↗</span></a>';
    }
    filesEl.innerHTML = docHtml;
    filesTitle.hidden = !files.length;
    if (!folders.length && !files.length){
      filesEl.innerHTML = '<div class="empty">' + (q ? "Aucun résultat." : "Ce dossier est vide.") + '</div>';
      filesTitle.hidden = true;
    }

    var node2 = stack.length ? stack[stack.length - 1] : null;
    titleEl.textContent = node2 ? node2.name : "Sections";
    titleEl.hidden = false;
    crumbEl.textContent = stack.map(function(s){ return s.name; }).join("  ›  ");
    crumbEl.hidden = !stack.length;
    backEl.classList.toggle("on", stack.length > 0);
    var nf = (node.folders || []).length, nd = (node.files || []).length;
    subEl.textContent = nf + " dossier" + (nf > 1 ? "s" : "") + " · " + nd + " fichier" + (nd > 1 ? "s" : "");
    if (q) subEl.textContent = folders.length + " dossier(s) · " + files.length + " fichier(s)";
  }

  function stockCardHtml(){
    return '<button class="stockcard" type="button" id="openStock">'
      + '<span class="fico"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M3 8l9-4 9 4v8l-9 4-9-4z"/><path d="M3 8l9 4 9-4M12 12v8"/></svg></span>'
      + '<span style="flex:1 1 auto"><b>Gestion de stock</b>'
      + '<small>\u0627\u0644\u0645\u0631\u062c\u0639\u060c \u0627\u0644\u0648\u0635\u0641\u060c \u0627\u0644\u0628\u0644\u0627\u0635\u0629\u060c \u0627\u0644\u0643\u0645\u064a\u0629</small></span>'
      + '<span class="fchev">\u203a</span></button>';
  }

  function compact(s){
    return String(s == null ? "" : s).toLowerCase().replace(/[^a-z0-9\u0600-\u06ff]+/g, "");
  }

  function openStock(){
    mode = "stock";
    stockLimit = 40;
    backEl.classList.add("on");
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = "\u0627\u0644\u0645\u0631\u062c\u0639 \u0648\u0644\u0627 \u0627\u0644\u0648\u0635\u0641\u2026";
    foldersEl.hidden = true; foldersEl.innerHTML = "";
    filesTitle.hidden = true;
    try { history.pushState({s: 1}, "", "#stock"); } catch (e) {}
    setTimeout(function(){ try { qEl.focus(); } catch (e) {} }, 80);
    if (stockRows){ renderStock(); return; }
    filesEl.innerHTML = '<div class="load">\u0627\u0644\u062a\u062d\u0645\u064a\u0644\u2026</div>';
    subEl.textContent = "\u0627\u0644\u0645\u062e\u0632\u0648\u0646";
    fetch("/api/stock", {cache: "no-store"})
      .then(function(r){ if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(json){ stockRows = json.rows || []; renderStock(); })
      .catch(function(){
        stockRows = null;
        filesEl.innerHTML = '<div class="empty">\u062a\u0639\u0630\u0631 \u062a\u062d\u0645\u064a\u0644 \u0627\u0644\u0645\u062e\u0632\u0648\u0646. \u0623\u0639\u062f \u0627\u0644\u0645\u062d\u0627\u0648\u0644\u0629.<br><button class="cat" style="margin-top:12px" onclick="location.reload()">R\u00e9essayer</button></div>';
        subEl.textContent = "Hors ligne";
      });
  }

  function closeStock(){
    mode = "browse";
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = "Rechercher\u2026";
    filesTitle.hidden = true;
    foldersEl.hidden = false;
    render();
  }

  window.__moreStock = function(){ stockLimit += 80; renderStock(); };

  function renderStock(){
    if (!stockRows){
      filesEl.innerHTML = '<div class="load">\u0627\u0644\u062a\u062d\u0645\u064a\u0644\u2026</div>';
      return;
    }
    var raw = (qEl.value || "").trim();
    var qc = compact(raw), qn = norm(raw);
    if (!raw){
      filesEl.innerHTML = '<div class="empty">\u0643\u062a\u0628 \u0627\u0644\u0645\u0631\u062c\u0639 \u062f\u064a\u0627\u0644 \u0627\u0644\u0642\u0637\u0639\u0629 (\u0645\u062b\u0644\u0627 0037634) \u0648\u0644\u0627 \u0643\u0644\u0645\u0629 \u0645\u0646 \u0627\u0644\u0648\u0635\u0641\u060c \u0648\u0623\u0646\u0627 \u0646\u0642\u0648\u0644 \u0644\u064a\u0643 \u0627\u0644\u0628\u0644\u0627\u0635\u0629 \u0648\u0627\u0644\u0643\u0645\u064a\u0629.</div>';
      titleEl.textContent = "Gestion de stock";
      titleEl.hidden = false;
      crumbEl.hidden = true;
      subEl.textContent = stockRows.length + " \u0642\u0637\u0639\u0629 \u0641\u0627\u0644\u0645\u062e\u0632\u0648\u0646";
      return;
    }
    var hits = [], i, r, shown;
    for (i = 0; i < stockRows.length; i++){
      r = stockRows[i];
      if ((qc && compact(r[0]).indexOf(qc) !== -1) || (qn && norm(r[1]).indexOf(qn) !== -1)) hits.push(r);
    }
    shown = hits.slice(0, stockLimit);
    var html = "";
    for (i = 0; i < shown.length; i++){
      r = shown[i];
      var qtyRaw = (r[3] == null ? "" : String(r[3]).trim());
      var qchip;
      if (qtyRaw === ""){
        qchip = '<span class="chip ok">\u0645\u062a\u0648\u0641\u0631 \u2713</span>';
      } else {
        var qnum = parseInt(qtyRaw.replace(/[^0-9-]/g, ""), 10);
        if (isNaN(qnum)){
          qchip = '<span class="chip loc">' + esc(qtyRaw) + '</span>';
        } else if (qnum > 0){
          qchip = '<span class="chip ok">\u0628\u0627\u0642\u064a ' + qnum + '</span>';
        } else {
          qchip = '<span class="chip out">0 \u00b7 \u0645\u0627 \u0643\u0627\u064a\u0646\u0634</span>';
        }
      }
      html += '<div class="stockrow"><div class="pn">' + esc(r[0]) + '</div>'
        + (r[1] ? '<div class="ds">' + esc(r[1]) + '</div>' : '')
        + '<div class="meta">' + qchip
        + '<span class="chip loc">' + esc(r[2] || "\u2014") + '</span></div></div>';
    }
    if (hits.length > shown.length){
      html += '<button class="cat" type="button" style="margin:14px auto 0;display:block" onclick="window.__moreStock()">'
        + '\u0632\u064a\u062f \u0627\u0644\u0642\u0637\u0639 (' + (hits.length - shown.length) + ' \u0628\u0627\u0642\u064a\u0646)</button>';
    }
    if (!raw && !shown.length){
      filesEl.innerHTML = '<div class="empty">\u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u0641\u0627\u0631\u063a \u062d\u0627\u0644\u064a\u0627.</div>';
      return;
    }
    if (raw && !shown.length){
      filesEl.innerHTML = '<div class="empty">\u0645\u0627 \u0643\u0627\u064a\u0646\u0634 \u0641\u064a \u0627\u0644\u0645\u062e\u0632\u0648\u0646: \u00ab ' + esc(raw) + ' \u00bb</div>';
    } else {
      filesEl.innerHTML = html;
    }
    titleEl.textContent = "Gestion de stock";
    titleEl.hidden = false;
    crumbEl.hidden = true;
    if (raw){
      subEl.textContent = hits.length + " \u0646\u062a\u064a\u062c\u0629" + (hits.length > shown.length ? " (\u0646\u0628\u064a\u0646 " + shown.length + ")" : "");
    } else {
      subEl.textContent = "\u0643\u0644 \u0627\u0644\u0642\u0637\u0639: " + stockRows.length + " \u00b7 \u0633\u0643\u0631\u0648\u0644\u064a \u0648\u0644\u0627 \u0643\u062a\u0628 \u0644\u0644\u0628\u062d\u062b";
    }
  }

  function load(id, cb){
    if (cache[id]){ render(); if (cb) cb(); return; }
    foldersEl.innerHTML = "";
    filesEl.innerHTML = '<div class="load">Chargement…</div>';
    filesTitle.hidden = true;
    fetch("/api/list?id=" + encodeURIComponent(id), {cache: "no-store"})
      .then(function(r){ if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(json){ cache[id] = json; render(); if (cb) cb(); })
      .catch(function(){
        filesEl.innerHTML = '<div class="empty">تعذر تحميل هذا المجلد. تحقق من الاتصال ثم أعد المحاولة. تحقق من الاتصال ثم أعد المحاولة.<br><button class="cat" style="margin-top:12px" onclick="location.reload()">Réessayer</button></div>';
        subEl.textContent = "Hors ligne";
      });
  }

  foldersEl.addEventListener("click", function(ev){
    if (ev.target.closest("#openStock")){ openStock(); return; }
    var btn = ev.target.closest("[data-id]");
    if (!btn) return;
    stack.push({id: btn.dataset.id, name: btn.dataset.name});
    qEl.value = ""; clearEl.classList.remove("on");
    try { history.pushState({d: stack.length}, "", "#" + encodeURIComponent(btn.dataset.id)); } catch (e) {}
    window.scrollTo(0, 0);
    load(currentId());
  });

  window.addEventListener("popstate", function(){
    if (mode === "stock"){ closeStock(); return; }
    if (!stack.length) return;
    stack.pop();
    qEl.value = ""; clearEl.classList.remove("on");
    window.scrollTo(0, 0);
    load(currentId());
  });

  backEl.addEventListener("click", function(){
    if (mode === "stock"){ closeStock(); try { history.replaceState(null, "", location.pathname); } catch (e) {} return; }
    if (!stack.length) return;
    stack.pop();
    qEl.value = ""; clearEl.classList.remove("on");
    try { history.pushState({d: stack.length}, "", stack.length ? "#" + encodeURIComponent(currentId()) : location.pathname); } catch (e) {}
    window.scrollTo(0, 0);
    load(currentId());
  });

  var t = null;
  qEl.addEventListener("input", function(){
    clearEl.classList.toggle("on", qEl.value.length > 0);
    if (t) clearTimeout(t);
    t = setTimeout(function(){ if (mode === "stock") renderStock(); else render(); }, 120);
  });
  clearEl.addEventListener("click", function(){
    qEl.value = ""; clearEl.classList.remove("on"); if (mode === "stock") renderStock(); else render(); qEl.focus();
  });

  load("");
  if ("serviceWorker" in navigator){
    window.addEventListener("load", function(){
      navigator.serviceWorker.register("/sw.js").catch(function(){});
    });
  }
})();
</script>
</body>
</html>
"""


def page_html() -> bytes:
    """الصفحة الواحدة (CSS و JS داخليان، بدون أي CDN أو خط خارجي)."""
    name = html.escape(str(_WEB_META.get("name") or "Catalogue"))
    foot = (
        "Catalogue interne · mis à jour automatiquement. "
        "Pour l'installer : Chrome ⋮ → « Ajouter à l'écran d'accueil »."
    )
    return CATALOG_HTML.replace("__NAME__", name).replace("__FOOT__", foot).encode("utf-8")


def manifest_json() -> str:
    name = str(_WEB_META.get("name") or "Catalogue")
    short = name if len(name) <= 12 else name[:12]
    manifest = {
        "id": "/",
        "name": name,
        "short_name": short,
        "description": name + " — catalogue des machines et documents",
        "start_url": "/",
        "scope": "/",
        "display": "standalone",
        "display_override": ["standalone", "minimal-ui"],
        "orientation": "portrait-primary",
        "background_color": "#0b1220",
        "theme_color": "#0b1220",
        "lang": "fr",
        "dir": "ltr",
        "categories": ["business", "productivity", "utilities"],
        "icons": [
            {"src": "/icon-192.png", "sizes": "192x192", "type": "image/png", "purpose": "any"},
            {"src": "/icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "any"},
            {"src": "/icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "maskable"},
            {"src": "/icon.svg", "sizes": "any", "type": "image/svg+xml", "purpose": "any"},
        ],
    }
    return json.dumps(manifest, ensure_ascii=False)


class CatalogHTTPServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


# ---------------------------------------------------------------------------
# Google Drive مباشرة: نقرأ مجلد الكتالوج كما هو منظّم عند البائع.
# المستوى الأول = الأقسام، ثم المجموعات، ثم الآلات، والملفات تظهر داخل مجلدها فقط.
# بدون مفاتيح API: قراءة صفحة المجلد العمومي مع كاش قصير.
# ---------------------------------------------------------------------------
DRIVE_ROOT_ID = _env("DRIVE_ROOT_ID") or "1oTacvtQslsR7IP5-Ve4ATr0cC42SlZfx"
DRIVE_FOLDER_MIME = "application/vnd.google-apps.folder"
DRIVE_TTL = 300
DRIVE_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/122.0 Safari/537.36"
)
_DRIVE_CACHE: Dict[str, Dict[str, Any]] = {}
_DRIVE_KNOWN = {DRIVE_ROOT_ID}
_DRIVE_LOCK = threading.Lock()

_GOOGLE_DOC_URLS = {
    "application/vnd.google-apps.document": ("https://docs.google.com/document/d/%s/edit", "doc"),
    "application/vnd.google-apps.spreadsheet": ("https://docs.google.com/spreadsheets/d/%s/edit", "xls"),
    "application/vnd.google-apps.presentation": ("https://docs.google.com/presentation/d/%s/edit", "ppt"),
}


def _drive_list_raw(folder_id: str) -> List[Dict[str, str]]:
    """أبناء مجلد واحد من صفحته العمومية (اسم + معرّف + نوع)."""
    url = "https://drive.google.com/drive/folders/" + folder_id
    resp = requests.get(
        url,
        headers={"User-Agent": DRIVE_UA, "Accept-Language": "fr,en;q=0.8"},
        timeout=20,
    )
    resp.raise_for_status()
    page = resp.text
    key = "window['_DRIVE_ivd'] = '"
    start = page.find(key)
    if start < 0:
        raise ValueError("Drive: صفحة غير متوقعة (لا توجد بيانات)")
    start += len(key)
    end = page.find("';", start)
    if end < 0:
        raise ValueError("Drive: بيانات ناقصة في الصفحة")
    raw = page[start:end].replace("\\/", "/")
    text = bytes(raw, "utf-8").decode("unicode_escape").encode("latin1").decode("utf-8")
    data = json.loads(text)
    out: List[Dict[str, str]] = []
    for item in data[0]:
        try:
            out.append({"id": str(item[0]), "name": str(item[2]), "mime": str(item[3])})
        except (IndexError, TypeError):
            continue
    return out


def _drive_file_ref(item: Dict[str, str]) -> Tuple[str, str]:
    mime = item.get("mime") or ""
    fid = item.get("id") or ""
    if mime in _GOOGLE_DOC_URLS:
        tpl, ext = _GOOGLE_DOC_URLS[mime]
        return tpl % fid, ext
    name = item.get("name") or ""
    ext = ""
    if "." in name:
        ext = name.rsplit(".", 1)[1].lower()[:5]
    return "/f/%s/%s" % (fid, quote(name or "document", safe="")), ext or "file"


def drive_children(folder_id: str) -> Dict[str, Any]:
    """محتوى مجلد: مجلدات فرعية + ملفات. كاش 5 دقائق، ويبقى آخر نسخة عند أي خطأ."""
    folder_id = folder_id or DRIVE_ROOT_ID
    with _DRIVE_LOCK:
        allowed = folder_id == DRIVE_ROOT_ID or folder_id in _DRIVE_KNOWN
    if not allowed:
        raise PermissionError("مجلد خارج الكتالوج")
    now = time.time()
    with _DRIVE_LOCK:
        hit = _DRIVE_CACHE.get(folder_id)
        if hit and now - float(hit.get("ts") or 0) < DRIVE_TTL:
            return hit["data"]
    try:
        raw = _drive_list_raw(folder_id)
    except Exception as exc:  # noqa: BLE001 - الشبكة لا تُسقط الكتالوج
        log.warning("Drive: تعذر قراءة المجلد %s: %s", folder_id, exc)
        if hit:
            return hit["data"]
        raise
    folders: List[Dict[str, str]] = []
    files: List[Dict[str, str]] = []
    for item in raw:
        name = " ".join(str(item.get("name") or "").split())
        if item.get("mime") == DRIVE_FOLDER_MIME:
            folders.append({"id": item["id"], "name": name[:80]})
            continue
        url, ext = _drive_file_ref(item)
        files.append({"id": item["id"], "title": name[:120], "url": url, "ext": ext})
    data = {"id": folder_id, "folders": folders, "files": files}
    with _DRIVE_LOCK:
        _DRIVE_CACHE[folder_id] = {"ts": now, "data": data}
        for fl in files:
            if fl.get("id"):
                _DRIVE_FILES[str(fl["id"])] = str(fl.get("ext") or "")
        _DRIVE_KNOWN.add(folder_id)
        for sub in folders:
            _DRIVE_KNOWN.add(sub["id"])
    return data


class CatalogHandler(BaseHTTPRequestHandler):
    server_version = "CatalogBot"
    sys_version = ""
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt: str, *args: Any) -> None:
        log.debug("web %s %s", self.address_string(), fmt % args)

    def do_GET(self) -> None:  # noqa: N802
        self._respond(True)

    def do_HEAD(self) -> None:  # noqa: N802
        self._respond(False)

    def _send(self, body: bytes, ctype: str, send_body: bool, cache: str = "no-cache", status: int = 200) -> None:
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", cache)
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        if ctype.startswith("text/javascript"):
            self.send_header("Service-Worker-Allowed", "/")
        self.end_headers()
        if send_body and body:
            self.wfile.write(body)

    def _send_drive_file(self, path: str, send_body: bool) -> None:
        """يمرّر الملف من Drive عبر نطاقنا بالتدفق: بلا شاشة اختيار حساب وبلا انتظار طويل."""
        rest = path[len("/f/"):]
        parts = rest.split("/", 1)
        fid = parts[0].strip()
        fname = unquote(parts[1]) if len(parts) > 1 else "document"
        fname = " ".join(fname.split())[:120] or "document"
        if not re.fullmatch(r"[A-Za-z0-9_-]{10,80}", fid):
            self._send(b"bad id", "text/plain; charset=utf-8", send_body, cache="no-store", status=400)
            return
        try:
            upstream = requests.get(
                "https://drive.usercontent.google.com/download",
                params={"id": fid, "export": "download"},
                headers={"User-Agent": DRIVE_UA},
                stream=True,
                timeout=(15, 180),
            )
            upstream.raise_for_status()
        except Exception as exc:  # noqa: BLE001
            log.warning("Drive: تعذر تمرير الملف %s: %s", fid, exc)
            self._send(b"unavailable", "text/plain; charset=utf-8", send_body, cache="no-store", status=502)
            return

        with _DRIVE_LOCK:
            known_ext = _DRIVE_FILES.get(fid)
        ext = (known_ext or "").strip().lower()
        inline_ok = ext == "pdf" and known_ext is not None
        if not ext:
            ext = fname.rsplit(".", 1)[-1].lower() if "." in fname else ""
        ctype = {
            "pdf": "application/pdf",
            "doc": "application/msword",
            "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "xls": "application/vnd.ms-excel",
            "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "ppt": "application/vnd.ms-powerpoint",
            "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            "zip": "application/zip",
        }.get(ext) or upstream.headers.get("Content-Type") or "application/octet-stream"

        ascii_name = re.sub(r"[^A-Za-z0-9._ -]", "_", fname) or "document"
        length = upstream.headers.get("Content-Length") or ""
        try:
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            if length.isdigit():
                self.send_header("Content-Length", length)
            else:
                self.close_connection = True
                self.send_header("Connection", "close")
            self.send_header(
                "Content-Disposition",
                '%s; filename="%s"; filename*=UTF-8\'\'%s'
                % ("inline" if inline_ok else "attachment", ascii_name, quote(fname, safe="")),
            )
            self.send_header("Cache-Control", "public, max-age=300")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.end_headers()
            if send_body:
                for chunk in upstream.iter_content(64 * 1024):
                    if chunk:
                        self.wfile.write(chunk)
        except (BrokenPipeError, ConnectionResetError):
            pass
        finally:
            try:
                upstream.close()
            except Exception:  # noqa: BLE001
                pass

    def _respond(self, send_body: bool) -> None:
        try:
            path = urlsplit(self.path).path or "/"
            if path in ("/", "/index.html", "/catalog", "/catalog/"):
                self._send(page_html(), "text/html; charset=utf-8", send_body, cache="no-cache")
            elif path.startswith("/f/"):
                self._send_drive_file(path, send_body)
            elif path == "/.well-known/assetlinks.json":
                self._send(ASSETLINKS_JSON.encode("utf-8"), "application/json", send_body, cache="public, max-age=3600")
            elif path == "/api/stock":
                rows = stock_rows()
                body = json.dumps({"count": len(rows), "rows": rows}, ensure_ascii=False).encode("utf-8")
                self._send(body, "application/json; charset=utf-8", send_body, cache="no-store")
            elif path == "/api/list":
                query = parse_qs(urlsplit(self.path).query)
                folder_id = (query.get("id") or [""])[0].strip() or DRIVE_ROOT_ID
                try:
                    payload = drive_children(folder_id)
                except PermissionError:
                    self._send(b'{"error":"forbidden"}', "application/json; charset=utf-8", send_body, cache="no-store", status=403)
                    return
                except Exception as exc:  # noqa: BLE001
                    log.warning("Drive: تعذر تحضير المجلد %s: %s", folder_id, exc)
                    self._send(b'{"error":"unavailable"}', "application/json; charset=utf-8", send_body, cache="no-store", status=502)
                    return
                body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                self._send(body, "application/json; charset=utf-8", send_body, cache="no-store")
            elif path == "/api/catalog":
                body = json.dumps(catalog_payload(), ensure_ascii=False).encode("utf-8")
                self._send(body, "application/json; charset=utf-8", send_body, cache="no-store")
            elif path == "/manifest.webmanifest":
                self._send(manifest_json().encode("utf-8"), "application/manifest+json; charset=utf-8", send_body, cache="public, max-age=600")
            elif path == "/sw.js":
                self._send(SERVICE_WORKER.encode("utf-8"), "text/javascript; charset=utf-8", send_body, cache="no-cache")
            elif path == "/icon.svg":
                self._send(ICON_SVG.encode("utf-8"), "image/svg+xml", send_body, cache="public, max-age=86400")
            elif path in ("/icon-192.png", "/icon.png"):
                self._send(icon_png(192), "image/png", send_body, cache="public, max-age=86400")
            elif path == "/icon-512.png":
                self._send(icon_png(512), "image/png", send_body, cache="public, max-age=86400")
            elif path == "/favicon.ico":
                self._send(icon_png(64), "image/png", send_body, cache="public, max-age=86400")
            elif path in ("/healthz", "/health"):
                self._send(b"ok", "text/plain; charset=utf-8", send_body, cache="no-store")
            else:
                self._send(
                    b"<!DOCTYPE html><meta charset=utf-8><title>404</title><p>Page introuvable.</p>",
                    "text/html; charset=utf-8",
                    send_body,
                    cache="no-store",
                    status=404,
                )
        except (BrokenPipeError, ConnectionResetError):
            pass
        except Exception as exc:  # noqa: BLE001 - الخادم لا يسقط أبدا
            log.warning("خطأ في كتالوج الويب (%s): %s", self.path, exc)
            try:
                self._send(b"Internal error", "text/plain; charset=utf-8", send_body, cache="no-store", status=500)
            except Exception:  # noqa: BLE001
                pass


def web_enabled() -> bool:
    """يمكن إيقاف الكتالوج بمتغير WEB_CATALOG=0 إن أراد البائع."""
    return _env("WEB_CATALOG").lower() not in ("0", "off", "false", "no")


def start_web_server(port: Optional[int] = None, name: str = "") -> Optional[CatalogHTTPServer]:
    """يشغّل الكتالوج في خيط خفي. إذا كان المنفذ مشغولا: تحذير فقط، والبوت يكمل."""
    existing = _WEB_META.get("server")
    if isinstance(existing, CatalogHTTPServer):
        return existing
    if name:
        _WEB_META["name"] = name
    port = web_port() if port is None else int(port)
    try:
        server = CatalogHTTPServer(("0.0.0.0", port), CatalogHandler)
    except OSError as exc:
        log.warning(
            "تعذر تشغيل كتالوج الويب على المنفذ %s (%s). البوت سيكمل عمله بدون الكتالوج.",
            port,
            exc,
        )
        return None
    thread = threading.Thread(target=server.serve_forever, name="catalog-web", daemon=True)
    thread.start()
    _WEB_META["server"] = server
    log.info("كتالوج الويب يعمل على 0.0.0.0:%s (خيط مستقل - البوت غير متأثر).", port)
    return server


def main() -> None:
    config = load_config()
    _seed_products_file()
    store = Store(PRODUCTS_PATH)
    log.info(
        "بدء %s - %d آلة في %d قسم. البائع: %s",
        config.get("shop_name"),
        len(store.all()),
        len(store.ordered_categories()),
        config.get("admin_chat_id"),
    )
    if web_enabled():
        try:
            start_web_server(name=str(config.get("shop_name") or "Catalogue"))
        except Exception as exc:  # noqa: BLE001 - كتالوج الويب لا يعطّل البوت أبدا
            log.warning("كتالوج الويب لم يبدأ (%s) - البوت يكمل عمله.", exc)
    else:
        log.info("كتالوج الويب متوقف (WEB_CATALOG=0).")
    application = build_application(config, store)
    log.info("البوت يعمل الآن. (للإيقاف: Ctrl+C، أو أوقف الخدمة من لوحة الاستضافة)")
    try:
        application.run_polling(allowed_updates=Update.ALL_TYPES, drop_pending_updates=True)
    except InvalidToken:
        log.error(
            "الرمز (bot_token) غير صحيح. راجع المتغير BOT_TOKEN في تبويب Variables على Railway، "
            "أو bot_token في config.json."
        )
        raise SystemExit(1)
    except Conflict:
        log.error(
            "البوت يعمل في نسخة أخرى بنفس الرمز.\n"
            "أوقف النسخة القديمة أولا، ثم أعد التشغيل."
        )
        raise SystemExit(1)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log.info("تم إيقاف البوت.")
