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

# بيانات الأبليكاتور: [رقم الأبليكاتور، النوع، 14 نوع قطعة] - مأخوذة من فيشيه الإكسل
APPLICATEURS_JSON = r'''[["S14100546.30268","Standard","6870-0102-PTA","6872-0102F","6871-0102-PTA","6873-0102F","","","6344/6344-0005","","","","","","",""],["A82404092.30449","Standard","6870-0031-PTA","6872-0031F","133-100-2P-100-PTA","133-125-2A-000F","","","2083-0006A","","","","","","",""],["S14001524.24227","Standard","108-125-1P-103-PTA","108-150-1A-000F","167-100-2P-203-PTA","167-150-2A-SPBF","","","6344-0005","","","","","","",""],["A14005220.18990","Standard","1060-0112-PTA","1062-0112F","1061-0112-PTA","1063-0112F","","","6344-0005","","","","","","",""],["A18002685.L102012","Standard","98.1.46.3821","98.1.27.6107","98.1.45.3838","98.1.27.6108","","","91.1.33.0369","","","","","","",""],["A18002684.L102014","Standard","98.1.46.3823","98.1.27.6113","98.1.45.3436","98.1.27.6114","","","91.1.33.0369","","","","","","",""],["S14004862.7256","Standard","1060-0045-PTA","1062-0045F","1061-0045-PTA","1063-0045F","","","2083-0016A/6344-0004","","","","","","",""],["S14004406.L54923","Standard","98.1.46.2203","98.1.27.3027","98.1.45.2009","98.1.27.3028","","","91.1.33.0356","","","","","","",""],["S14008950.24230","Standard","1060-0130-PTA","1062-0130F","1061-0130-PTA","1063-0130F","","","6344-0005","","","","","","",""],["A14006190.22311","Extend","1060-0110-PTA","1062-0110F","1061-0055-PTA","1063-0055F","","","6344-0005","","","","","","",""],["A14007028.F26140","Standard","99.1.46.2919","99.1.27.4221","99.1.45.1871","99.1.27.4222","","","","","","","","","",""],["A14006234.F21398","Standard","98.1.46.2545","98.1.27.3141","98.1.45.2076","98.1.27.3142","90.1.33.0216","90.1.35.0201","","90.1.35.0305","","","","","",""],["A14005520.F27418","Extend","98.1.46.3180","98.1.27.4528","98.1.45.2866","98.1.27.4529","90.1.35.0201","90.1.35.0224","","90.1.33.0305","","","","","",""],["A14006204.15808","Standard","1060-0138-PTA/B","1062-0138F","1061-0138-PTA/B","1063-0138F","","2017-0009/2017-0001","","4116-0003/4166-0023","","","","","",""],["A14006202.18166","Standard","197-175-1P-100-PTA","197-200-1A-000","6871-0201-PTA","6873-0201","","2017-0006","","4116-0017","","","","","",""],["A14005516.F18322","Extend","99.1.46.0417","99.1.27.0761","99.1.45.0532","99.1.27.0609","90.1.35.0201","90.1.35.0224","","90.1.33.0305","","","","","",""],["S18003715.26479","Standard","6870-0694-PTB","6872-0694F","6871-0694-PTB","6873-0694F","","","6344-0005","","","","","","",""],["A14005441.18524","Standard","1060-0032-PTA","1062-0032F","1061-0032-PTA","1063-0032F","","","6344-0005","","","","","","",""],["A14002404.16607","Standard","6870-0193-PTA","6872-0164F","6871-0193-PTA","6873-0164F","","","6344-0005","","","","","","",""],["S81003456.18624","Standard","6870-0360-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6184/6344-0005","","","","","","",""],["A82404912.2839","Standard","6870-0442-PTA","6872-0442F","6871-0442-PTA","6873-0442F","","","2083-0006A/6344-0005","","","","","","",""],["A14002434.12667","Standard","6870-0194-PTA","6872-0165F","6871-0194-PTA","6873-0165F","","","6184/6344-0005","","","","","","",""],["A18002680.8794","Standard","6870-0228-PTA","6872-0228F","6871-0228-PTA","6873-0228F","","","6184/6344-0005","","","","","","",""],["A82400029.13970","Standard","6870-0142-PTA","6872-0142","6871-0142-PTA","6873-0142","","","6184/6344-0004","","","","","","",""],["A82400029.13946","Standard","6870-0142-PTA","6872-0142","6871-0142-PTA","6873-0142","","","6184/6344-0004","","","","","","",""],["S81001344.15187","Standard","6870-0227-PTA","6872-0227F","6871-0266-PTA","6873-0266F","","","6344-0005","","","","","","",""],["A81004029.16612","Standard","6870-0164-PTA","6872-0164F","6871-0164-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A82400154.23728","Standard","6870-0217-PTA","6872-0217F","6871-0217-PTA","6873-0217F","","","5259","","","","","","",""],["S15000110.24918","Standard","6870-0202-PTA","6872-0007F","6871-0007-PTA","6873-0007F","","","6344/6344-0005","","","","","","",""],["A18003457.L54234","Standard","98.1.46.0832","98.1.27.1042","98.1.45.0802","98.1.27.1043","","","91.1.33.0493","","","","","","",""],["A18003457.L54235","Standard","98.1.46.0832","98.1.27.1042","98.1.45.0802","98.1.27.1043","","","91.1.33.0493","","","","","","",""],["A14007437.31644","Standard","1060-0141-PTA","1062-0141F","1061-0141-PTA","1063-0141F","","","6344-0005","","","","","","",""],["A14006955.31649","Standard","6870-0677-PTB","6872-0677F","11416-0062-PTB","6873-0677F","","","6344-0005","","","","","","",""],["A14004851.26765","Standard","085-150-1P-100-PTA","085-175-1A-000","102-100-2P-000-PTA","102-125-2A-000","2016-0022","2017-0006","","2121-0062","","","","","",""],["A14007367.L109747","Extend","98.1.46.3191","98.1.27.4545","98.1.45.2878","98.1.27.4546","","","91.1.33.0493","","","","","","",""],["A14006580.L52465","Standard","98.1.46.2022","99.1.27.2247","98.1.45.1850","98.1.27.2771","","","91.1.33.0493","","","","","","",""],["S14006277.L82871","Standard","98.1.46.2575","98.1.27.3573","98.1.45.2334","98.1.27.3574","","","91.1.33.0356","","","","","","",""],["S18003935.L75173","Standard","98.1.46.2566","98.1.27.3551","98.1.45.2325","98.1.27.3552","","","91.1.33.0369","","","","","","",""],["A14007141.L52793","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14007141.L52799","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14008667.31625","Standard","050-125-1P-306-PTA","052-150-1A-011F","059-100-2P-SPB-PTA","061-100-2A-010F","","","6344-0005","","","","","","",""],["A14007141.L62024","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14008667.31626","Standard","050-125-1P-306-PTA","052-150-1A-011F","059-100-2P-SPB-PTA","061-100-2A-010F","","","6344-0005","","","","","","",""],["A14008666.31630","Standard","050-125-1P-306-PTA","052-150-1A-011F","059-100-2P-SPB-PTA","061-100-2A-010F","","","6344-0005","","","","","","",""],["A14008666.31627","Standard","050-125-1P-306-PTA","052-150-1A-011F","059-100-2P-SPB-PTA","061-100-2A-010F","","","6344-0005","","","","","","",""],["A14008666.31628","Standard","050-125-1P-306-PTA","052-150-1A-011F","059-100-2P-SPB-PTA","061-100-2A-010F","","","6344-0005","","","","","","",""],["A14007141.L66943","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14007141.L66890","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14007141.L66891","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14007141.L82872","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14100051.L55214","Extend","98.1.46.2215","98.1.27.3047","98.1.45.2020","98.1.27.3048","","","91.1.33.0369","","","","","","",""],["A82400165.31267","Standard","6870-0336-PTA","5725-0004","6871-0336-PTA","","Check log sheet","","","Check log sheet","","","","","",""],["A14007367.L109746","Extend","98.1.46.3191","98.1.27.4545","98.1.45.2878","98.1.27.4546","","","91.1.33.0493","","","","","","",""],["A14004883.18416","Standard","1060-0112-PTA","1062-0112F","1061-0112-PTA","1063-0112F","","","6344-0005/6344-0014","","","","","","",""],["A14004884.9435","Standard","088-150-1P-100-PTA","088-175-1A-002F","123-100-2P-100-PTA","123-125-2A-020F","","","2083-0006A/6344-0005","","","","","","",""],["S14002429.30776","Standard","073-125-1P-103-PTA","073-125-1A-000","123-100-2P-203-PTA","123-125-2A-SP","","","6344","","","","","","",""],["A14008668.26502","Fragile","1060-0168-PTB","1062-0168F","1061-0168-PTB","1063-0168F","","","6344-0005","","","","","","",""],["A82304742.23246","Standard","6870-0384-PTA","6872-0222F","6871-0222-PTA","6873-0222F","","","6344-0005","","","","","","",""],["A14008668.26619","Fragile","1060-0168-PTB","1062-0168F","1061-0168-PTB","1063-0168F","","","6344-0005","","","","","","",""],["J14004883.24737","Standard","6870-0509-PTA","6872-0509F","6871-0509-PTA","6873-0509F","","","6344-0005","","","","","","",""],["A14008668.26620","Fragile","1060-0168-PTB","1062-0168F","1061-0168-PTB","1063-0168F","","","6344-0005","","","","","","",""],["A18004298.L122000","Extend","98.1.46.0833","98.1.27.1040","98.1.45.0803","98.1.27.1041","","","91.1.33.0493","","","","","","",""],["A81000622.S03501","Heavy_STD","98.1.46.3827","98.1.27.6116","98.1.45.3428","98.1.27.6117","","","91.1.33.0439","","","","","","",""],["A81004867.S03499","Heavy_STD","98.1.46.3824","98.1.27.4858","98.1.45.3437","98.1.27.4859","","","","","","","","","",""],["A14004883.18704","Standard","1060-0112-PTA","1062-0112F","1061-0112-PTA","1063-0112F","","","6344-0005/6344-0014","","","","","","",""],["A14004883.18854","Standard","1060-0112-PTA","1062-0112F","1061-0112-PTA","1063-0112F","","","6344-0005/6344-0014","","","","","","",""],["A14004883.18855","Standard","1060-0112-PTA","1062-0112F","1061-0112-PTA","1063-0112F","","","6344-0005/6344-0014","","","","","","",""],["A14007071.24252","Standard","1060-0132-PTA","1062-0132F","1061-0132-PTA","1063-0132F","","","6344-0005","","","","","","",""],["A14007437.24561","Standard","1060-0141-PTA","1062-0141F","1061-0141-PTA","1063-0141F","","","6344-0005","","","","","","",""],["A14007444.24833","Standard","1060-0143-PTA","1062-0143F","1061-0143-PTA","1063-0143F","","","6344-0005","","","","","","",""],["S18003818.L104903","Standard","98.1.46.2561","98.1.27.4659","98.1.45.2947","98.1.27.4660","","","91.1.33.0404","","","","","","",""],["S18003822.L66881","Standard","99.1.46.0187","99.1.27.2546","99.1.45.2204","99.1.27.2891","","","91.1.33.0356","","","","","","",""],["A18004234.23676","Standard","1060-0080-PTA","1062-0080F","1061-0080-PTA","1063-0080F","","","6344-0005","","","","","","",""],["A18004020.L55035","Standard","98.1.46.0833","98.1.27.1040","98.1.45.0803","98.1.27.1041","","","91.1.33.0493","","","","","","",""],["S18002834.L68030","Airbag","98.1.46.2091","98.1.27.2871","98.1.45.1913","98.1.27.2872","","","91.1.33.0369","","","","","","",""],["A18003458.L68684","Standard","98.1.46.0833","98.1.27.1040","98.1.45.0803","98.1.27.1041","","","91.1.33.0493","","","","","","",""],["A14005930.20167","Standard","065-125-1P-302","065-150-1A-011F","076-125-2P-209","076-125-2A-020F","","","6344-0005","","","","","","",""],["A14005931.18114","Standard","100-150-1P-303-PTA","100-175-1A-011F","118-125-2P-209-PTA","118-125-2A-020F","","","6344-0005","","","","","","",""],["A14006197.L61821","Standard","98.1.46.2576","98.1.27.3575","98.1.45.2335","98.1.27.3576","","","91.1.33.0369","","","","","","",""],["A14007073.24154","Standard","1060-0125-PTA","1062-0125F","1061-0125-PTA","1063-0125F","","","6344-0005","","","","","","",""],["A14007061.L39537","Standard","98.1.46.3009","98.1.27.4276","98.1.45.2723","98.1.27.4277","","","91.1.33.0493","","","","","","",""],["A14007070.24153","Standard","1060-0128-PTA","12194F","1061-0128-PTA","1063-0128F","","","6344-0005","","","","","","",""],["A14007368.L83721","Standard","98.1.46.3190","98.1.27.4543","98.1.45.2722","98.1.27.4544","","","91.1.33.0493","","","","","","",""],["A14007437.22877","Standard","1060-0141-PTA","1062-0141F","1061-0141-PTA","1063-0141F","","","6344-0005","","","","","","",""],["A81004029.17514","Standard","6870-0164-PTA","6872-0164F","6871-0164-PTA","6873-0164F","","","6344-0005","","","","","","",""],["S18003818.L86681","Standard","98.1.46.2561","98.1.27.4659","98.1.45.2947","98.1.27.4660","","","91.1.33.0404","","","","","","",""],["S18003790.L91157","Standard","98.1.46.2566","98.1.27.4676","98.1.45.2959","98.1.27.4677","","","91.1.33.0493","","","","","","",""],["S18003935.L66916","Standard","98.1.46.2566","98.1.27.3551","98.1.45.2325","98.1.27.3552","","","91.1.33.0369","","","","","","",""],["S18003822.L75012","Standard","99.1.46.0187","99.1.27.2546","99.1.45.2204","99.1.27.2891","","","91.1.33.0356","","","","","","",""],["A14000817.27839","Standard","6870-0549","6872-0549F","6871-0458","6873-0458F","","","6344-0005","","","","","","",""],["A14101041.31437","Standard","6870-0350-PTA","5725-0005","6871-0350-PTA","","10904-0003","","","6786-0004 /0009","","","","","",""],["A14000955.30082","Standard","6870-0422-PTA","6872-0422F","6871-0422-PTA","6873-0422F","","","2083-0006A/6344-0005","","","","","","",""],["A14000957.30081","Standard","6870-0423-PTA","6872-0423F","6871-0423-PTA","6873-0423F","","","2083-0006A/6344-0005","","","","","","",""],["A82304925.30075","Standard","6870-0390-PTA","6872-0390F","6871-0390-PTA","6873-0390F","","","6344-0005","","","","","","",""],["A82304923.30076","Standard","6870-0491-PTA","6872-0491F","6871-0491-PTA","6873-0393F","","","6344-0004/6344-0005","","","","","","",""],["A16001627.30070","Standard","6870-0531-PTB","6872-0531F","6871-0531-PTB","6873-0531F","","","6344-0005","","","","","","",""],["A16001627.30071","Standard","6870-0531-PTB","6872-0531F","6871-0531-PTB","6873-0531F","","","6344-0005","","","","","","",""],["A81000973.30078","Standard","6870-0394-PTA","6872-0394F","6871-0394-PTA","6873-0394F","","","5259","","","","","","",""],["A81003412.S03446","Heavy_STD","98.1.46.3681","98.1.27.5916","98.1.45.3331","98.1.27.5917","","","","","","","","","",""],["A14007253.30069","Standard","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0005","","","","","","",""],["A81003625.30116","Airbag","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A81004030.30148","Standard","6870-0311-PTA","6872-0311F","6871-0165-PTA","6873-0165F","","","6344-0005","","","","","","",""],["A15000163.26015","Standard","Refer to log sheet","Refer to log sheet","","","","","Refer to log sheet","","","","","","",""],["A81000799.26011","Standard","Refer to log sheet","Refer to log sheet","","","","","Refer to log sheet","","","","","","",""],["W18003935.L66917","Standard","98.1.46.3293","98.1.27.4729","98.1.45.2977","98.1.27.4730","","","91.1.33.0356","","","","","","",""],["A81102062.26170","Standard","6870-0295-PTA/B","6872-0295F","6871-0295-PTA/B","6873-0295F","2016-0050/2015-0004","2017-0001","","2121-0005/11975-0005","","","","","",""],["A14007062.L93477","Standard","98.1.46.3010","98.1.27.4278","98.1.45.2724","98.1.27.4279","","","91.1.33.0493","","","","","","",""],["A14002176.F25754","Standard","99.1.46.0191","99.1.27.0612","99.1.45.0754","99.1.27.0927","90.1.35.0242","90.1.34.0101","","90.1.33.0215","","","","","",""],["S18003830.L93480","Standard","98.1.46.2582","98.1.27.3586","98.1.45.2953","98.1.27.3587","","","91.1.33.0493","","","","","","",""],["A14101040.30672","Standard","6870-0350-PTA","5725-0005","6871-0350-PTA","","","","","","","","","","",""],["A14006817.18858","Standard","1060-0127-PTA","1062-0127F","1061-0127-PTA","1063-0127F","","","6344-0005","","","","","","",""],["A14006204.26876","Standard","1060-0138-PTA/B","1062-0138F","1061-0138-PTA/B","1063-0138F","","2017-0009/2017-0001","","4116-0003/4166-0023","","","","","",""],["A14006202.26875","Standard","197-175-1P-100-PTA","197-200-1A-000","6871-0201-PTA","6873-0201","","2017-0006","","4116-0017","","","","","",""],["A14006955.31821","Standard","6870-0677-PTB","6872-0677F","11416-0062-PTB","6873-0677F","","","6344-0005","","","","","","",""],["A14006956.31819","Standard","6870-0676-PTA","11417-0065F","6871-0676-PTA","6873-0676F","","","6344-0005","","","","","","",""],["A81003623.31820","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344-0004/6344-0005","","","","","","",""],["A14007007.L89293","Extend","98.1.46.3409","98.1.27.4910","98.1.45.3078","98.1.27.4911","","","91.1.33.0369","","","","","","",""],["A81003625.30457","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["S18003790.L93803","Standard","98.1.46.2566","98.1.27.4676","98.1.45.2959","98.1.27.4677","","","91.1.33.0493","","","","","","",""],["S14100147.21856","Standard","6870-0473-PTA","6872-0038F","6871-0473-PTA","6873-0038F","","","6750","","","","","","",""],["A81102062.5228","Standard","6870-0295-PTA/B","6872-0295F","6871-0295-PTA/B","6873-0295F","2016-0050/2015-0004","2017-0001","","2121-0005/11975-0005","","","","","",""],["A18003078.L58459","Standard","98.1.46.2052","98.1.27.2817","98.1.45.1875","98.1.27.2818","","","91.1.33.0493","","","","","","",""],["A18003078.L60894","Standard","98.1.46.2052","98.1.27.2817","98.1.45.1875","98.1.27.2818","","","91.1.33.0493","","","","","","",""],["A18003174.L60857","Standard","98.1.46.2024","98.1.27.2773","98.1.45.1851","98.1.27.2774","","","91.1.33.0285","","","","","","",""],["A81003623.16626","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344-0004/6344-0005","","","","","","",""],["S82400157.18631","Standard","6870-0277-PTA","6872-0037F","6871-0037-PTA","6873-0037F","","","6344-0005","","","","","","",""],["A82400141.23451","Standard","6870-0339-PTA","6872-0339F","6871-0271-PTA","6873-0271F","","","2083-0006A/6344-0005","","","","","","",""],["A81001549.17990","Standard","6870-0407-PTA/B","6872-0407F","6871-0697-PTA/B","6873-0407F","","","6344-0005","","","","","","",""],["A82404140.3106","Standard","6870-0014-PTA","6872-0400","6871-0400-PTA","6873-0400","2016-0001","2017-0001","","2121-0005","","","","","",""],["A82404140.97","Standard","6870-0014-PTA","6872-0400","6871-0400-PTA","6873-0400","2016-0001","2017-0001","","2121-0005","","","","","",""],["A82404242.5224","Standard","6870-0014-PTA/B","6872-0294F","6871-0294-PTA/B","6873-0294F","2015-0003","2017-0001","","2121-0003/11975-0006","","","","","",""],["A82404262.2845","Standard","6870-0034-PTB","6872-0405F","6871-0405-PTB","6873-0405F","2015-0005","2017-0006","","2121-0005","","","","","",""],["A82404262.12580","Standard","6870-0034-PTB","6872-0405F","6871-0405-PTB","6873-0405F","2015-0005","2017-0006","","2121-0005","","","","","",""],["A82404262.25087","Extend","6870-0034-PTB","6872-0405F","6871-0405-PTB","6873-0405F","2015-0005","2017-0006","","2121-0005","","","","","",""],["A18003615.L60751","Standard","98.1.46.2259","98.1.27.3109","98.1.45.2053","98.1.27.3110","","","91.1.33.0369","","","","","","",""],["A82404262.25377","Standard","6870-0034-PTB","6872-0405F","6871-0405-PTB","6873-0405F","2015-0005","2017-0006","","2121-0005","","","","","",""],["S15000110.5008","Standard","6870-0202-PTA","6872-0007F","6871-0007-PTA","6873-0007F","","","6344/6344-0005","","","","","","",""],["A14001744.18849","Extend","6870-0198","6872-0065F","6871-0065","6873-0065F","","","6184 / 6344-0005","","","","","","",""],["S14006866.24037","Standard","6870-0561-PTA","6872-0561F","6871-0561-PTA","6873-0561F","","","6344-0005","","","","","","",""],["A18004234.23675","Standard","1060-0080-PTA","1062-0080F","1061-0080-PTA","1063-0080F","","","6344-0005","","","","","","",""],["S14001534.31633","Standard","157-225-1P-100-PTA","157-250-1A-000F","256-150-2P-200-PTA","256-200-2A-SPF","","","5028/6750-0002","","","","","","",""],["S14001484.31631","Standard","085-150-1P-300-PTA","085-175-1A-000F","157-100-2P-200-PTA","157-125-2A-SPF","","","2083-0016A/6344-0005","","","","","","",""],["A14100530.S03500","Heavy_STD","98.1.46.3362","98.1.27.4832","98.1.45.3041","98.1.27.4833","","","","","","","","","",""],["S14001532.31632","Standard","1060-0164-PTA","1062-0164F","1061-0164-PTA","1063-0164F","","","6344-0005","","","","","","",""],["S14003861.31060","Standard","6870-0668-PTA","6872-0668F","6871-0668-PTA","6873-0668F","","","6344-0005","","","","","","",""],["A81002753.31059","Standard","6870-0594-PTA","6872-0594F","6871-0594-PTA","6873-0594F","","","6344-0005","","","","","","",""],["A16001577.30468","Airbag","6870-0148-PTA","6872-0148F","6871-0148-PTA","6873-0148F","","","2083-6A/6344-0005","","","","","","",""],["S81000594.30490","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344/6344-0005","","","","","","",""],["S81000461.30472","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344-0005","","","","","","",""],["S81000461.30473","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344-0005","","","","","","",""],["A16001627.30471","Fragile","6870-0531-PTB","6872-0531F","6871-0531-PTB","6873-0531F","","","6344-0005","","","","","","",""],["A81001548.22265","Standard","6870-0406-PTA/B","6872-0406F","6871-0406-PTA/B","6873-0406F","","","2083-0006A/6344-0005","","","","","","",""],["A82404242.22285","Standard","6870-0014-PTA/B","6872-0294F","6871-0294-PTA/B","6873-0294F","2015-0003","2017-0001","","2121-0003/11975-0006","","","","","",""],["A81002493.20991","Standard","6870-0080-PTA","6872-0080F","6871-0410-PTA","6873-0080F","","","2083-0006A/6344-0004","","","","","","",""],["S14100678.13813","Standard","6870-0204-PTA","6872-0128F","6871-0128-PTA","6873-0128F","","","6344 / 6344-0005","","","","","","",""],["S14100678.25005","Standard","6870-0204-PTA","6872-0128F","6871-0128-PTA","6873-0128F","","","6344 / 6344-0005","","","","","","",""],["A82304924.20387","Standard","6870-0393-PTA","6872-0393F","6871-0393-PTA","6873-0393F","","","6344-0005","","","","","","",""],["W14017878.30494","Standard","6870-0473-PTA","6872-0038F","6871-0473-PTA","6873-0038F","","","6750-0008","","","","","","",""],["A81000479.31269","Standard","6870-0072-PTA","6872-0072F","6871-0072-PTA","6873-0072F","","","6344-0005","","","","","","",""],["A18002724.31270","Standard","6870-0453","6872-0453F","6871-0453","6873-0453F","","","6344-0005","","","","","","",""],["S14007649.31622","Standard","1060-0135-PTA","1062-0135F","1061-0135-PTA","1063-0135F","","","6344-0005","","","","","","",""],["S14007650.31623","Standard","1060-0135-PTA","1062-0135F","1061-0135-PTA","1063-0135F","","","6344-0005","","","","","","",""],["S18002953.L93778","Standard","98.1.46.2513","98.1.27.3466","98.1.45.2275","98.1.27.3467","","","91.1.33.0404","","","","","","",""],["S82400288.30049","Standard","6870-0387-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6344-0005","","","","","","",""],["S14006506.31494","Standard","6870-0627-PTA","6872-0627F","6871-0627-PTA","6873-0627F","","","6344-0005","","","","","","",""],["S81003822.31040","Standard","6870-0227-PTA","6872-0227F","6871-0266-PTA","6873-0266F","","","6344-0005","","","","","","",""],["A18002089.F36555","Standard","98.1.46.3380","98.1.27.1080","98.1.45.3054","98.1.27.1081","90.1.35.0121","90.1.34.0100","","901.1.33.0335","","","","","",""],["A81003623.32033","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344-0004/6344-0005","","","","","","",""],["A81003623.32031","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344-0004/6344-0005","","","","","","",""],["A81003623.32032","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344-0004/6344-0005","","","","","","",""],["S18004141.L45117","Standard","98.1.46.2171","99.1.27.5624","98.1.45.3488","98.1.27.6246","","","91.1.33.0404","","","","","","",""],["J14005543.22772","Standard","6870-0478-PTA","6872-0478F","6871-0478-PTA","6873-0478F","","","6344-0005","","","","","","",""],["S14005542.20731","Standard","6870-0445-PTA","6872-0445F","6871-0445-PTA","6873-0445F","","","6344-0005","","","","","","",""],["A14007141.L93804","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14007141.L68681","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14007141.L68953","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14007141.L82869","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14007141.L82870","Fragile","99.1.46.1353","99.1.27.0769","99.1.45.0849","99.1.27.1984","","","91.1.33.0369","","","","","","",""],["A14007142.L48028","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L48029","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L52934","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L52935","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L52936","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L52937","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L93485","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L95689","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L98932","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L99638","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L52938","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L82860","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["S81004309.31268","Standard","6870-0338-PTA","6872-0338F","6871-0338-PTA","6873-0036F","","","6344-0004","","","","","","",""],["A14101359.31271","Standard","6870-0483-PTA","6872-0483F","6871-0483-PTA","6873-0479F","","","6344-0005","","","","","","",""],["A14101358.31272","Standard","6870-0481-PTA","6872-0481F","6871-0479-PTA","6873-0479F","","","2083-6A/6344-0005","","","","","","",""],["S81000457.7389","Standard","6870-0227-PTA","6872-0227F","6871-0470-PTA","6873-0470F","","","6344-0004/6344-0005","","","","","","",""],["S81003455.30194","Standard","6870-0360-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6184 / 6344-0005","","","","","","",""],["S81003455.30195","Standard","6870-0360-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6184 / 6344-0005","","","","","","",""],["A16001627.30192","Standard","6870-0531-PTB","6872-0531F","6871-0531-PTB","6873-0531F","","","6344-0005","","","","","","",""],["A16001627.30193","Standard","6870-0531-PTB","6872-0531F","6871-0531-PTB","6873-0531F","","","6344-0005","","","","","","",""],["A81005027.27241","Standard","6870-0047-PTA","10758","6871-0047-PTA","6873-0047F","","","4166/6344-0005","","","","","","",""],["S82400287.13948","Standard","6870-0387-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6344-0005","","","","","","",""],["J82404932.12818","Standard","6870-0230-PTA","6872-0230F","6871-0409-PTA","6873-0230F","","","6344-0004/6344-0005","","","","","","",""],["A82404182.2545","Standard","6870-0014-PTA/B","6872-0400F","6871-0400-PTA/B","6873-0400F","2015-0004","2017-0001","","2121-0005/11975-0005","","","","","",""],["A82400215.27246","Standard","6870-0392-PTA","6872-0392F","6871-0392-PTA","6873-0392F","","","6344-0005","","","","","","",""],["S18002878.L60856","Standard","99.1.46.0495","99.1.27.0124","99.1.45.0765","99.1.27.0084","","","91.1.33.0369","","","","","","",""],["A82400215.27245","Standard","6870-0392-PTA","6872-0392F","6871-0392-PTA","6873-0392F","","","6344-0005","","","","","","",""],["A82404422.12218","Extend","6870-0275-PTA","6872-0275F","6871-0275-PTA","6873-0275F","","","2083-0006A/6344-0005","","","","","","",""],["A82404942.20356","Extend","6870-0339-PTA","6872-0339F","6871-0271-PTA","6873-0278F","","","6344-0005","","","","","","",""],["A14101066.24148","Extend","6771-0088-PTB","10884-0017","","","","","","","","","","","",""],["A14007142.L93486","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A14007142.L93483","Fragile","99.1.46.0116","99.1.27.0913","99.1.45.1896","99.1.27.1847","","","91.1.33.0493","","","","","","",""],["A81003623.21261","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344-0004/6344-0005","","","","","","",""],["A81003625.21922","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A81003625.21923","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A81003625.24820","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A81001547.7459","Standard","6870-0296-PTA","6872-0296F","6871-0296-PTA","6873-0296F","","","2083-0006A/6344-0005","","","","","","",""],["A14000548.8179","Standard","6870-0412-PTA","6872-0412F","6871-0412-PTA","6873-0412F","","","2083-6A/6344-0005","","","","","","",""],["A14000548.8181","Standard","6870-0412-PTA","6872-0412F","6871-0412-PTA","6873-0412F","","","2083-6A/6344-0005","","","","","","",""],["A81000717.30375","Standard","6870-0269-PTA","6872-0403F","6871-0403-PTA","6873-0403F","","","5259","","","","","","",""],["A18002637.F30472","Standard","98.1.46.2160","98.1.27.2954","98.1.45.1969","98.1.27.2955","90.1.35.0228","90.1.34.0148","","90.1.33.0332","","","","","",""],["S14006281.L52931","Standard","99.1.46.1386","99.1.27.4278","99.1.45.1427","99.1.27.4279","","","91.1.33.0321","","","","","","",""],["A14100540.13787","Airbag","6870-0094-PTA","6872-0094F","6871-0094-PTA","6873-0094F","","","2083-0022A","","","","","","",""],["A81000715.9480","Standard","6870-0395-PTA","6872-0395F","6871-0395-PTA","6873-0395F","","","5259","","","","","","",""],["A81000717.9479","Standard","6870-0269-PTA","6872-0403F","6871-0403-PTA","6873-0403F","","","5259","","","","","","",""],["A81002730.13949","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["A81002730.16604","Airbag","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["A81002730.16621","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["A81002730.16622","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["A81002730.16623","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["A81003623.14319","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344-0004/6344-0005","","","","","","",""],["A81003623.16625","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344-0004/6344-0005","","","","","","",""],["A82304502.3355","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0278F","","","2083-006A/6344-0005","","","","","","",""],["A82404140.19056","Standard","6870-0014-PTA","6872-0400","6871-0400-PTA","6873-0400","2016-0001","2017-0001","","2121-0005","","","","","",""],["A82404882.2584","Standard","6870-0276-PTA","6872-0276F","6871-0374-PTA","6873-0276F","","","6344-0005","","","","","","",""],["A82404882.3847","Standard","6870-0276-PTA","6872-0276F","6871-0374-PTA","6873-0276F","","","6344-0005","","","","","","",""],["A82404882.5218","Airbag","6870-0276-PTA","6872-0276F","6871-0374-PTA","6873-0276F","","","6344-0005","","","","","","",""],["A82404942.5220","Standard","6870-0339-PTA","6872-0339F","6871-0271-PTA","6873-0278F","","","6344-0005","","","","","","",""],["A81005033.27240","Extend","6870-0153","6872-0153F","6871-0046","6873-0046F","","","6344-0005","","","","","","",""],["A18003711.L47910","Standard","99.1.46.1387","99.1.27.3109","99.1.45.0299","99.1.27.3991","","","91.1.33.0369","","","","","","",""],["A18003945.L93482","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L93481","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L95687","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L99791","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L82863","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L82864","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L82865","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L82866","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L68682","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L75182","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A81000975.S2636","Heavy_STD","98.1.46.3327","98.1.27.4777","98.1.45.3009","98.1.27.4778","","","","","","","","","",""],["A18003945.L82862","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L93478","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L93479","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L50388","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L54184","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003945.L54185","Standard","98.1.46.3022","98.1.27.4300","98.1.45.2733","98.1.27.4301","","","91.1.33.0369","","","","","","",""],["A18003946.L75180","Standard","98.1.46.2426","98.1.27.3341","98.1.45.2197","98.1.27.3342","","","91.1.33.0369","","","","","","",""],["A14000965.30377","Airbag","6870-0070-PTA","6872-0435F","6871-0435-PTA","6873-0435F","","","2083-0006A/6344-0005","","","","","","",""],["A14000965.30378","Fragile","6870-0070-PTA","6872-0435F","6871-0435-PTA","6873-0435F","","","2083-0006A/6344-0005","","","","","","",""],["A14000965.30380","Fragile","6870-0070-PTA","6872-0435F","6871-0435-PTA","6873-0435F","","","2083-0006A/6344-0005","","","","","","",""],["A81000973.30381","Standard","6870-0394-PTA","6872-0394F","6871-0394-PTA","6873-0394F","","","5259","","","","","","",""],["A14004849.30376","Standard","6870-0638-PTA","6872-0638F","6871-0638-PTA","6873-0638F","","","6344-0005","","","","","","",""],["A81102062.26007","Standard","6870-0295-PTA/B","6872-0295F","6871-0295-PTA/B","6873-0295F","2016-0050/2015-0004","2017-0001","","2121-0005/11975-0005","","","","","",""],["S18002834.L87610","Airbag","98.1.46.2091","98.1.27.2871","98.1.45.1913","98.1.27.2872","","","91.1.33.0369","","","","","","",""],["S14003904.L129455","Standard","98.1.46.1924","98.1.27.2626","98.1.45.1772","98.1.27.2627","","","91.1.33.0356","","","","","","",""],["S81003455.30613","Standard","6870-0360-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6184 / 6344-0005","","","","","","",""],["A81000522.24926","Standard","6870-0123-PTA","6872-0123F","6871-0123-PTA","6873-0123F","","","4166/6344-0005","","","","","","",""],["A82404412.12213","Standard","6870-0231-PTA","6872-0231F","6871-0328-PTA","6873-0231F","","","6344-0005","","","","","","",""],["A81002730.16605","Airbag","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["S14100003.4298","Standard","6870-0437-PTA","6872-0437F","6871-0437-PTA","6873-0437F","","","2083-0016A/6344-0005","","","","","","",""],["A18003523.L42097","Standard","99.1.46.0212","99.1.27.0437","98.1.45.1602","98.1.27.2341","","","91.1.33.0369","","","","","","",""],["A18002331.F20884","Standard","98.1.46.2133","98.1.27.2914","98.1.45.1946","98.1.27.2915","90.1.35.0107","90.1.34.0101","","90.1.33.0102","","","","","",""],["A14000955.23706","Standard","6870-0422-PTA","6872-0422F","6871-0422-PTA","6873-0422F","","","2083-0006A/6344-0005","","","","","","",""],["A18002849.L105920","Standard","98.1.46.2062","98.1.27.2832","98.1.45.1885","98.1.27.2833","","","91.1.33.0369","","","","","","",""],["A81105504.S2805","Heavy_STD","98.1.46.3194","98.1.27.4551","","","","","","","","","","","",""],["A14100051.L132028","Standard","98.1.46.2215","98.1.27.3047","98.1.45.2020","98.1.27.3048","","","91.1.33.0369","","","","","","",""],["A14006758.27840","Standard","6870-0650-PTA","6872-0650F","6871-0650-PTA","6873-0650F","","","6344-0005","","","","","","",""],["A14101703.27841","Standard","6870-0696-PTB","6872-0696F","6871-0696-PTB","6873-0696F","","","6344-0005","","","","","","",""],["A18004217.L131848","Standard","99.1.46.4694","98.1.27.6760","99.1.45.0465","98.1.27.6761","","","91.1.33.0493","","","","","","",""],["S18003790.L63527","Standard","98.1.46.2566","98.1.27.4676","98.1.45.2959","98.1.27.4677","","","91.1.33.0493","","","","","","",""],["A84101516.26498","Standard","6870-0493-PTB","6872-0493F","6871-0493-PTB","6873-0493F","","","6344-0005","","","","","","",""],["A14004883.31642","Standard","1060-0112-PTA","1062-0112F","1061-0112-PTA","1063-0112F","","","6344-0005/6344-0014","","","","","","",""],["A14004883.31643","Standard","1060-0112-PTA","1062-0112F","1061-0112-PTA","1063-0112F","","","6344-0005/6344-0014","","","","","","",""],["A14007444.31646","Standard","1060-0143-PTA","1062-0143F","1061-0143-PTA","1063-0143F","","","6344-0005","","","","","","",""],["A14007444.31647","Standard","1060-0143-PTA","1062-0143F","1061-0143-PTA","1063-0143F","","","6344-0005","","","","","","",""],["A18003946.L99794","Standard","98.1.46.2426","98.1.27.3341","98.1.45.2197","98.1.27.3342","","","91.1.33.0369","","","","","","",""],["S14006277.L67362","Standard","98.1.46.2575","98.1.27.3573","98.1.45.2334","98.1.27.3574","","","91.1.33.0356","","","","","","",""],["A81000800.26010","Standard","Refer to log sheet","Refer to log sheet","","","","","Refer to log sheet","","","","","","",""],["S81000462.30143","Standard","6870-0277-PTA","6872-0037F","6871-0037-PTA","6873-0037F","","","6344/6344-0004","","","","","","",""],["A81101062.26009","Standard","6870-0310-PTA/B","6872-0310F","6871-0310-PTA/B","6873-0310F","2016-0019","2017-0001/2017-0008","","2121-0005/11975-0004","","","","","",""],["A82304492.30152","Standard","6870-0276-PTA","6872-0276F","6871-0358-PTA","6873-0276F","","","2083-0006A/6344-0005","","","","","","",""],["S81000458.30156","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","2083-0013A/6344-0005","","","","","","",""],["S82304472.30153","Standard","6870-0280-PTA","6872-0280F","6871-0280-PTA","6873-0280F","","","6344/6344-0005","","","","","","",""],["A82400154.30146","Standard","6870-0217-PTA","6872-0217F","6871-0217-PTA","6873-0217F","","","5259","","","","","","",""],["W14005545.30149","Standard","6870-0443-PTA","6872-0443F","6871-0443-PTA","6873-0443F","","","4044-0003","","","","","","",""],["S14005543.30098","Standard","6870-0478-PTA","6872-0478F","6871-0478-PTA","6873-0478F","","","6344-0005","","","","","","",""],["S14100253.30101","Standard","6870-0401-PTA","6872-0401F","6871-0401-PTA","6873-0401F","","","6344-0009","","","","","","",""],["A14101357.30151","Standard","6870-0482-PTA","6872-0482F","6871-0482-PTA","6873-0482F","","","6344-0005","","","","","","",""],["A81005027.26016","Standard","6870-0047-PTA","10758","6871-0047-PTA","6873-0047F","","","4166/6344-0005","","","","","","",""],["A15000511.26014","Standard","6870-0622 / 10711","10712","","","","","4166","","","","","","",""],["A15000511.26012","Extend","6870-0622 / 10711","10712","","","","","4166","","","","","","",""],["A15000511.26013","Extend","6870-0622 / 10711","10712","","","","","4166","","","","","","",""],["A81104882.S02752","Heavy_STD","98.1.46.3382","98.1.27.4862","98.1.45.3056","98.1.27.4863","90.1.35.0501","90.1.34.0347","","90.1.33.1130","","","","","",""],["A81104882.S02753","Heavy_STD","98.1.46.3382","98.1.27.4862","98.1.45.3056","98.1.27.4863","90.1.35.0501","90.1.34.0347","","90.1.33.1130","","","","","",""],["S14006279.L53259","Standard","98.1.46.2549","98.1.27.3514","98.1.45.2307","98.1.27.3515","","","91.1.33.0356","","","","","","",""],["S14006279.L60867","Standard","98.1.46.2549","98.1.27.3514","98.1.45.2307","98.1.27.3515","","","91.1.33.0356","","","","","","",""],["S14006278.L60754","Standard","98.1.46.2578","98.1.27.3578","98.1.45.2336","98.1.27.3579","","","91.1.33.0356","","","","","","",""],["S14006278.L62068","Standard","98.1.46.2578","98.1.27.3578","98.1.45.2336","98.1.27.3579","","","91.1.33.0356","","","","","","",""],["S14006278.L82856","Standard","98.1.46.2578","98.1.27.3578","98.1.45.2336","98.1.27.3579","","","91.1.33.0356","","","","","","",""],["S14006282.L64946","Standard","98.1.46.2679","98.1.27.3762","98.1.45.2330","98.1.27.3561","","","91.1.33.0356","","","","","","",""],["S14006280.L66937","Standard","98.1.46.2570","98.1.27.3560","98.1.45.2330","98.1.27.3561","","","91.1.133.0356","","","","","","",""],["S18003927.L63563","Standard","98.1.46.2566","98.1.27.3551","98.1.45.2325","98.1.27.3552","","","91.1.33.0356","","","","","","",""],["S18003927.L63562","Standard","98.1.46.2566","98.1.27.3551","98.1.45.2325","98.1.27.3552","","","91.1.33.0356","","","","","","",""],["S18003927.L82874","Standard","98.1.46.2566","98.1.27.3551","98.1.45.2325","98.1.27.3552","","","91.1.33.0356","","","","","","",""],["S18003927.L82875","Standard","98.1.46.2566","98.1.27.3551","98.1.45.2325","98.1.27.3552","","","91.1.33.0356","","","","","","",""],["A15000511.18644","Standard","6870-0622 / 10711","10712","","","","","4166","","","","","","",""],["S18003927.L92120","Standard","98.1.46.2566","98.1.27.3551","98.1.45.2325","98.1.27.3552","","","91.1.33.0356","","","","","","",""],["S18004014.L54453","Standard","99.1.46.3628","99.1.27.2565","99.1.45.1732","99.1.27.1914","","","91.1.33.0404","","","","","","",""],["S14007855.L76175","Standard","99.1.46.0985","99.1.27.0703","99.1.45.0982","99.1.27.1056","","","91.1.33.0356","","","","","","",""],["S14007855.L100212","Standard","99.1.46.0985","99.1.27.0703","99.1.45.0982","99.1.27.1056","","","91.1.33.0356","","","","","","",""],["W18003928.L86766","Standard","98.1.46.3243","98.1.27.4632","98.1.45.2927","98.1.27.4633","","","91.1.33.0356","","","","","","",""],["S14006951.L62015","Standard","99.1.46.3628","99.1.27.2565","99.1.45.1732","99.1.27.1914","","","91.1.33.0404","","","","","","",""],["S18003823.L102475","Standard","99.1.46.0187","99.1.27.2546","99.1.45.2204","99.1.27.2891","","","91.1.33.0356","","","","","","",""],["A81104967.S03498","Heavy_STD","98.1.46.3820","98.1.27.6109","98.1.45.3434","98.1.27.6110","","","","","","","","","",""],["A14101374.S03502","Heavy_STD","98.1.46.3826","98.1.27.6115","","","","","","","","","","","",""],["A14000548.22612","Standard","6870-0412-PTA","6872-0412F","6871-0412-PTA","6873-0412F","","","2083-6A/6344-0005","","","","","","",""],["S18003928.L67359","Standard","98.1.46.2754","98.1.27.3877","98.1.45.2495","98.1.27.3878","","","91.1.33.0356","","","","","","",""],["S18003928.L67360","Standard","98.1.46.2754","98.1.27.3877","98.1.45.2495","98.1.27.3878","","","91.1.33.0356","","","","","","",""],["S18003928.L82867","Standard","98.1.46.2754","98.1.27.3877","98.1.45.2495","98.1.27.3878","","","91.1.33.0356","","","","","","",""],["A81003625.30117","Airbag","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["W14005544.30114","Standard","6870-0444-PTA","6872-0444F","6871-0444-PTA","6873-0444F","","","6344-0005","","","","","","",""],["S82400417.30133","Standard","6870-0508-PTA","6872-0508F","6871-0508-PTA","6873-0508F","","","6344-0005","","","","","","",""],["A14101196.30104","Standard","6870-0624-PTA","6872-0624F","6871-0624-PTA","6873-0624F","","","6750-0004","","","","","","",""],["S18003928.L82868","Standard","98.1.46.2754","98.1.27.3877","98.1.45.2495","98.1.27.3878","","","91.1.33.0356","","","","","","",""],["S18003928.L92119","Standard","98.1.46.2754","98.1.27.3877","98.1.45.2495","98.1.27.3878","","","91.1.33.0356","","","","","","",""],["A82404882.13390","Standard","6870-0276-PTA","6872-0276F","6871-0374-PTA","6873-0276F","","","6344-0005","","","","","","",""],["A18003342.L52797","Standard","98.1.46.1886","98.1.27.2574","98.1.45.1740","98.1.27.2575","","","91.1.33.0369","","","","","","",""],["S18003928.L94090","Standard","98.1.46.2754","98.1.27.3877","98.1.45.2495","98.1.27.3878","","","91.1.33.0356","","","","","","",""],["S18003928.L95691","Standard","98.1.46.2754","98.1.27.3877","98.1.45.2495","98.1.27.3878","","","91.1.33.0356","","","","","","",""],["S18003928.L99660","Standard","98.1.46.2754","98.1.27.3877","98.1.45.2495","98.1.27.3878","","","91.1.33.0356","","","","","","",""],["S14007860.L75248","Standard","99.1.46.1599","99.1.27.1822","99.1.45.1106","99.1.27.1823","","","91.1.33.0356","","","","","","",""],["A14006680.L74655","Standard","98.1.46.3002","98.1.27.4264","98.1.45.2718","98.1.27.4265","","","91.1.33.0493","","","","","","",""],["A14007109.14492","Standard","1060-0126-PTA","1062-0126F","1061-0126-PTA","1063-0126F","","","6344-0005","","","","","","",""],["A14006878.14494","Standard","1060-0122-PTA","1062-0122F","1061-0122-PTA","1063-0122F","","","6344-0005","","","","","","",""],["A14007804.30832","Standard","054-100-1P-305 PTB","056-150-1A-013F","070-125-2P-205 PTB","070-125-2A-020F","","","6344-0005","","","","","","",""],["S14006283.24229","Standard","1060-0131-PTA","1062-0131F","1061-0131-PTA","1063-0131F","","","6344-0005","","","","","","",""],["S18003972.24334","Standard","060-125-1P-306-PTB","12021-1928F","128-175-2P-206-PTB","128-150-2A-SP-F","","","6344-0005","","","","","","",""],["S18003973.24335","Extend","078-125-1P-306-PTB","12021-1625F","128-175-2P-206-PTB","128-150-2A-SP-F","","","6344-0005","","","","","","",""],["S81002686.L75175","Standard","98..1.46.3019","98.1.27.4295","98.1.45.2731","98.1.27.4296","","","91.1.33.0404","","","","","","",""],["S81002686.L82906","Standard","98..1.46.3019","98.1.27.4295","98.1.45.2731","98.1.27.4296","","","91.1.33.0404","","","","","","",""],["D14004883.18945","Standard","073-150-1P-100-PTA","073-175-1A-001F","102-100-2P-100-PTA","102-125-2A-020F","","","2083-0006A/6344-0005","","","","","","",""],["A14005441.23569","Standard","1060-0032-PTA","1062-0032F","1061-0032-PTA","1063-0032F","","","6344-0005","","","","","","",""],["A14004884.18947","Standard","088-150-1P-100-PTA","088-175-1A-002F","123-100-2P-100-PTA","123-125-2A-020F","","","2083-0006A/6344-0005","","","","","","",""],["A82404922.17719","Standard","6870-0267-PTA","6872-0297F","6871-0297-PTA","6873-0297F","","","6267/6344-0005","","","","","","",""],["S14008067.31062","Extend","055-100-1P-407-PTA","057-125-1A-000F","118-150-2P-208-PTA","118-150-2A-SPAF","","","6344-0005","","","","","","",""],["S81000459.11228","Standard","6870-0277-PTA","6872-0037","6871-0037-PTA","6873-0037","","","6344-0005","","","","","","",""],["S81000468.15952","Standard","6870-0207-PTA","6872-0207F","6871-0263-PTA","6873-0263F","","","6344-0001/6344-0005","","","","","","",""],["S81000594.11539","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344/6344-0005","","","","","","",""],["J14000818.14937","Standard","6870-0533-PTA","6872-0533F","6871-0533-PTA","6873-0533F","","","2083-0006A/6344-0005","","","","","","",""],["A82400215.30417","Standard","6870-0392-PTA","6872-0392F","6871-0392-PTA","6873-0392F","","","6344-0005","","","","","","",""],["S82400288.30452","Standard","6870-0387-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6344-0005","","","","","","",""],["W14007649.30671","Standard","6870-0584-PTA","6872-0584F","6871-0584-PTA","6873-0584F","","","6344-0005","","","","","","",""],["A14006205.26513","Standard","10955-0005-PTA","10903F","11000-0004-PTA","133-125-2A-000F","2016-0022","2017-0001","","2121-0048 /4116-0024","","","","","",""],["A82404892.30127","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["A82404892.30128","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["A82404892.30129","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["A82404892.30130","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["A18002637.F28927","Standard","98.1.46.2160","98.1.27.2954","98.1.45.1969","98.1.27.2955","90.1.35.0228","90.1.34.0148","","90.1.33.0332","","","","","",""],["A83150136.S2747","Extend","98.1.46.2928","98.1.27.4154","98.1.45.2656","98.1.27.4155","","","","","","","","","",""],["A81004864.S2746","Heavy_STD","98.1.46.3379","98.1.27.4858","98.1.45.3053","98.1.27.4859","","","","","","","","","",""],["A81004863.S2748","Heavy_STD","98.1.46.3379","98.1.27.4858","98.1.45.3053","98.1.27.4859","","","","","","","","","",""],["A81003625.21507","Extend","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A18003125.23713","Extend","6870-0532-PTA","6872-0532F","6871-0532-PTA","6873-0362F","","","6344-0005","","","","","","",""],["A18003228.23544","Airbag","6870-0532-PTA","6872-0532F","6871-0532-PTA","6873-0362F","","","6344-0005","","","","","","",""],["A14100404.30064","Standard","6870-0004-PTA","6872-0004F","6871-0004-PTA","6873-0004F","","","5542-0001","","","","","","",""],["A81003625.20270","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A81003625.30073","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A15000163.26001","Standard","Refer to log sheet","Refer to log sheet","","","","","Refer to log sheet","","","","","","",""],["A81000056.11217","Standard","6870-0269-PTA","6872-0403F","6871-0403-PTA","6873-0403F","","","4454","","","","","","",""],["A81001548.12948","Standard","6870-0406-PTA/B","6872-0406F","6871-0406-PTA/B","6873-0406F","","","2083-0006A/6344-0005","","","","","","",""],["A81000544.30079","Standard","6870-0073-PTA","6872-0073F","6871-0073-PTA","6873-0073F","","","6344-0005","","","","","","",""],["A82404262.18003","Standard","6870-0034-PTB","6872-0405F","6871-0405-PTB","6873-0405F","2015-0005","2017-0006","","2121-0005","","","","","",""],["S81000594.15954","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344/6344-0005","","","","","","",""],["A81103062.7391","Standard","6870-0428-PTA/B","6872-0428F","6871-0224-PTA/B","6873-0428F","2015-0019","2017-0008","","2121-0043/11975-0012","","","","","",""],["A81103062.25997","Standard","6870-0428-PTA/B","6872-0428F","6871-0224-PTA/B","6873-0428F","2015-0019","2017-0008","","2121-0043/11975-0012","","","","","",""],["S81000461.24342","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344-0005","","","","","","",""],["A81000522.13701","Standard","6870-0123-PTA","6872-0123F","6871-0123-PTA","6873-0123F","","","4166/6344-0005","","","","","","",""],["A82400140.23244","Extend","6870-0270-PTA","6872-0270F","6871-0358-PTA","6873-0270F","","","6344-0005","","","","","","",""],["A18003125.23543","Standard","6870-0532-PTA","6872-0532F","6871-0532-PTA","6873-0362F","","","6344-0005","","","","","","",""],["A14006560.F038173","Standard","98.1.46.2638","98.1.27.3693","98.1.45.2390","98.1.27.3694","90.1.35.0322","90.1.34.0148","","90.1.33.0552","","","","","",""],["S81003655.24088","Standard","6870-0273-PTA","6872-0118F","6871-0118-PTA","6873-0266F","","","6344-0005","","","","","","",""],["A82404202.26499","Standard","6870-0051-PTA","6872-0051F","6871-0375-PTA","6873-0375F","2015-0005","2017-0001","","2121-0005","","","","","",""],["A81005027.8528","Standard","6870-0047-PTA","10758","6871-0047-PTA","6873-0047F","","","4166/6344-0005","","","","","","",""],["A81103062.19111","Standard","6870-0428-PTA/B","6872-0428F","6871-0224-PTA/B","6873-0428F","2015-0019","2017-0008","","2121-0043/11975-0012","","","","","",""],["S14006553.31055","Standard","6870-0681-PTA","6872-0681F","6871-0681-PTA","6873-0681F","","","6344-0005","","","","","","",""],["A82304502.5214","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0278F","","","2083-006A/6344-0005","","","","","","",""],["A14000965.12426","Fragile","6870-0070-PTA","6872-0435F","6871-0435-PTA","6873-0435F","","","2083-0006A/6344-0005","","","","","","",""],["A18002559.L50526","Standard","98.1.46.2061","98.1.27.2830","98.1.45.1884","98.1.27.2831","","","91.1.33.0369","","","","","","",""],["A18002858.L50527","Airbag","98.1.46.2062","98.1.27.2832","98.1.45.1885","98.1.27.2833","","","91.1.33.0369","","","","","","",""],["A82404050.22283","Standard","6870-0031-PTA","6872-0031F","6871-0411-PTA","6873-0411F","","","2083-0006A/6344-0005","","","","","","",""],["S14006554.31054","Standard","6870-0683-PTA","6872-0683F","6871-0683-PTA","6873-0683F","","","6344-0005","","","","","","",""],["A14006556.31053","Standard","6870-0680-PTA","6872-0680F","6871-0680-PTA","6873-0680F","","","6344-0005","","","","","","",""],["A81003625.32093","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A14004883.18698","Standard","1060-0112-PTA","1062-0112F","1061-0112-PTA","1063-0112F","","","6344-0005/6344-0014","","","","","","",""],["A82400214.20384","Standard","6870-0389-PTA","6872-0389F","6871-0389-PTA","6873-0389F","","","6344-0004/6344-0005","","","","","","",""],["A82400215.23651","Standard","6870-0392-PTA","6872-0392F","6871-0392-PTA","6873-0392F","","","6344-0005","","","","","","",""],["A14007438.30273","Standard","1060-0142-PTA","1062-0142F","1061-0142-PTA","1063-0142F","","","6344-0005","","","","","","",""],["S81003807.23989","Standard","6870-0177-PTA","6872-0177F","6871-0177-PTA","6873-0177F","","","6344-0005","","","","","","",""],["A82404892.30422","Airbag","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["S81000460.23090","Standard","6870-0227-PTA","6872-0227F","6871-0161-PTA","6873-0161F","","","6344-0001/6344-0005","","","","","","",""],["A82404892.30423","Airbag","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["A82404892.30424","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["A82304492.3846","Standard","6870-0276-PTA","6872-0276F","6871-0358-PTA","6873-0276F","","","2083-0006A/6344-0005","","","","","","",""],["A14000957.30425","Standard","6870-0423-PTA","6872-0423F","6871-0423-PTA","6873-0423F","","","2083-0006A/6344-0005","","","","","","",""],["A82304925.30418","Standard","6870-0390-PTA","6872-0390F","6871-0390-PTA","6873-0390F","","","6344-0005","","","","","","",""],["A82304492.32097","Standard","6870-0276-PTA","6872-0276F","6871-0358-PTA","6873-0276F","","","2083-0006A/6344-0005","","","","","","",""],["S81003822.32096","Standard","6870-0227-PTA","6872-0227F","6871-0266-PTA","6873-0266F","","","6344-0005","","","","","","",""],["S81003822.32095","Standard","6870-0227-PTA","6872-0227F","6871-0266-PTA","6873-0266F","","","6344-0005","","","","","","",""],["S81003655.32094","Standard","6870-0273-PTA","6872-0118F","6871-0118-PTA","6873-0266F","","","6344-0005","","","","","","",""],["S18003818.L53261","Standard","98.1.46.2561","98.1.27.4659","98.1.45.2947","98.1.27.4660","","","91.1.33.0404","","","","","","",""],["S18003818.L65328","Standard","98.1.46.2561","98.1.27.4659","98.1.45.2947","98.1.27.4660","","","91.1.33.0404","","","","","","",""],["A14006557.31052","Standard","6870-0679-PTB","6872-0679F","11416-0063-PTA","6873-0679F","","","6344-0005","","","","","","",""],["S14008949.30288","Standard","1060-0133-PTB","1062-0133F","1061-0133-PTB","1063-0133F","","","6344-0005","","","","","","",""],["A18003759.L53025","Standard","98.1.46.2013","98.1.27.2753","98.1.45.1841","98.1.27.2754","","","91.1.33.0369","","","","","","",""],["A18003759.L132030","Standard","98.1.46.2013","98.1.27.2753","98.1.45.1841","98.1.27.2754","","","91.1.33.0369","","","","","","",""],["A18003754.L68073","Airbag","98.1.46.2204","98.1.27.3029","98.1.45.2010","98.1.27.3030","","","91.1.33.0285","","","","","","",""],["A14007060.L131854","Standard","98.1.46.3027","98.1.27.4310","98.1.45.2736","98.1.27.4311","","","91.1.33.0493","","","","","","",""],["A14006924.31051","Standard","6870-0678-PTA","6872-0678F","6871-0678-PTA","6873-0678F","","","6344-0005","","","","","","",""],["A14006955.31050","Standard","6870-0677-PTB","6872-0677F","11416-0062-PTB","6873-0677F","","","6344-0005","","","","","","",""],["A14006956.31049","Standard","6870-0676-PTA","11417-0065F","6871-0676-PTA","6873-0676F","","","6344-0005","","","","","","",""],["A99614751.L131842","Standard","99.1.46.4286","99.1.27.3418","99.1.45.2540","99.1.27.3229","","","91.1.33.0510","","","","","","",""],["A99614751.L131841","Standard","99.1.46.4286","99.1.27.3418","99.1.45.2540","99.1.27.3229","","","91.1.33.0510","","","","","","",""],["A14004421.23985","Standard","6870-0560-PTA","6872-0560F","6871-0560-PTA","6873-0560F","","","6344-0005","","","","","","",""],["A14004421.30275","Standard","6870-0560-PTA","6872-0560F","6871-0560-PTA","6873-0560F","","","6344-0005","","","","","","",""],["A18002162.8148","Standard","6870-0415-PTA","6872-0415F","6871-0415-PTA","6873-0415F","2015-0003","2017-0001","","2121-0003","","","","","",""],["A14006679.L66922","Standard","98.1.46.2605","99.1.27.3454","98.1.45.2360","98.1.27.3645","","","91.1.33.0355","","","","","","",""],["A81000478.8474","Standard","6870-0547-PTA","6872-0547F","6871-0547-PTA","6873-0547F","","","6344-0005","","","","","","",""],["A14100535.13274","Standard","6870-0103-PTA","6872-0103F","6871-0103-PTA","6873-0103F","","","2083-0022A/6344-0004","","","","","","",""],["A81000973.32092","Extend","6870-0394-PTA","6872-0394F","6871-0394-PTA","6873-0394F","","","5259","","","","","","",""],["S81003177.31058","Standard","6870-0021-PTA","6872-0021F","6871-0050-PTA","6873-0050F","","","6344/6344-0004","","","","","","",""],["S14100521.12832","Standard","6870-0558-PTA","6872-0558F","6871-0558-PTA","6873-0558F","","","6344-0005","","","","","","",""],["S18003790.L54945","Standard","98.1.46.2566","98.1.27.4676","98.1.45.2959","98.1.27.4677","","","91.1.33.0493","","","","","","",""],["A82400552.22994","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A82400552.23077","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A82400552.23089","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["W18003928.L83316","Standard","98.1.46.3243","98.1.27.4632","98.1.45.2927","98.1.27.4633","","","91.1.33.0356","","","","","","",""],["S18003822.L44263","Standard","99.1.46.0187","99.1.27.2546","99.1.45.2204","99.1.27.2891","","","91.1.33.0356","","","","","","",""],["A18002858.L86971","Airbag","98.1.46.2062","98.1.27.2832","98.1.45.1885","98.1.27.2833","","","91.1.33.0369","","","","","","",""],["J82404932.30074","Standard","6870-0230-PTA","6872-0230F","6871-0409-PTA","6873-0230F","","","6344-0004/6344-0005","","","","","","",""],["A82404942.30072","Standard","6870-0339-PTA","6872-0339F","6871-0271-PTA","6873-0278F","","","6344-0005","","","","","","",""],["A82400213.32101","Standard","6870-0391-PTA","6872-0391F","6871-0391-PTA","6873-0389F","","","6344-0005","","","","","","",""],["A14008667.31489","Standard","050-125-1P-306-PTA","052-150-1A-011F","059-100-2P-SPB-PTA","061-100-2A-010F","","","6344-0005","","","","","","",""],["A14008666.31488","Standard","050-125-1P-306-PTA","052-150-1A-011F","059-100-2P-SPB-PTA","061-100-2A-010F","","","6344-0005","","","","","","",""],["A18003760.L86942","Fragile","98.1.46.1295","98.1.27.1709","98.1.45.1208","98.1.27.1710","","","91.1.33.0493","","","","","","",""],["A18003672.L86946","Standard","98.1.46.2209","98.1.27.3036","98.1.45.2015","98.1.27.3037","","","91.1.33.0369","","","","","","",""],["A18003673.L86945","Standard","98.1.46.2228","98.1.27.3069","98.1.45.2032","98.1.27.3070","","","91.1.33.0369","","","","","","",""],["J14017878.18419","Standard","6870-0469-PTA","6872-0469F","6871-0469-PTA","6873-0469F","","","4454-0002","","","","","","",""],["A82400181.32099","Standard","6870-0222-PTA","6872-0222F","6871-0222-PTA","6873-0222F","","","6344-0005","","","","","","",""],["A82400181.32100","Standard","6870-0222-PTA","6872-0222F","6871-0222-PTA","6873-0222F","","","6344-0005","","","","","","",""],["A82304923.32098","Standard","6870-0491-PTA","6872-0491F","6871-0491-PTA","6873-0393F","","","6344-0004/6344-0005","","","","","","",""],["A15000511.4551","Standard","6870-0622 / 10711","10712","","","","","4166","","","","","","",""],["A15000511.15800","Standard","6870-0622 / 10711","10712","","","","","4166","","","","","","",""],["A14005467.31640","Standard","1060-0159-PTA","1062-0159F","1061-0159-PTA","1063-0159F","","","6344-0005","","","","","","",""],["S81000298.30105","Standard","6870-0036-PTA","6872-0036F","6871-0036-PTA","6873-0036F","","","6344/6344-0004","","","","","","",""],["S81000298.30106","Standard","6870-0036-PTA","6872-0036F","6871-0036-PTA","6873-0036F","","","6344/6344-0004","","","","","","",""],["S81000468.30137","Standard","6870-0207-PTA","6872-0207F","6871-0263-PTA","6873-0263F","","","6344-0001/6344-0005","","","","","","",""],["S81000461.30138","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344-0005","","","","","","",""],["S81000461.30139","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344-0005","","","","","","",""],["A14100527.30102","Standard","6870-0474-PTA","6872-0474F","6871-0474-PTA","6873-0474F","","","6344-0005","","","","","","",""],["A14100527.30103","Standard","6870-0474-PTA","6872-0474F","6871-0474-PTA","6873-0474F","","","6344-0005","","","","","","",""],["S82400287.30134","Standard","6870-0387-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6344-0005","","","","","","",""],["A81002643.S004821","Heavy_STD","98.1.46.4686","98.1.27.7535","","","","","","","","","","","",""],["A14100403.30097","Standard","11433-0027-PTB","11435-0029","11434-0021-PTB","11436-0021","","","11331-0010","","","","","","",""],["A81000718.S004816","Heavy_STD","98.1.46.2443","98.1.27.7534","","","","","","","","","","","",""],["A81104774.S004817","Heavy_STD","98.1.46.4685","98.1.27.5980","98.1.45.4141","98.1.27.5981","","","","","","","","","",""],["A14004849.30096","Standard","6870-0638-PTA","6872-0638F","6871-0638-PTA","6873-0638F","","","6344-0005","","","","","","",""],["S14005478.30095","Standard","6870-0636-PTA","6872-0636F","6871-0636-PTA","6873-0636F","","","6344-0005","","","","","","",""],["A14101147.S004812","Heavy_STD","98.1.46.3813","98.1.27.4777","98.1.45.3428","98.1.27.4850","","","","","","","","","",""],["S14001524.30715","Standard","108-125-1P-103-PTA","108-150-1A-000F","167-100-2P-203-PTA","167-150-2A-SPBF","","","6344-0005","","","","","","",""],["A81003582.30094","Standard","6870-0637-PTA","6872-0053F","6871-0637-PTA","6873-0053F","","","6344-0005","","","","","","",""],["S18003928.L99654","Standard","98.1.46.2754","98.1.27.3877","98.1.45.2495","98.1.27.3878","","","91.1.33.0356","","","","","","",""],["S18003928.L99655","Standard","98.1.46.2754","98.1.27.3877","98.1.45.2495","98.1.27.3878","","","91.1.33.0356","","","","","","",""],["S18004140.L103437","Standard","98.1.46.2202","98.1.27.3025","98.1.45.3487","99.1.27.1073","","","91.1.33.0356","","","","","","",""],["S18004141.L103447","Standard","98.1.46.2171","99.1.27.5624","98.1.45.3488","98.1.27.6246","","","91.1.33.0404","","","","","","",""],["A14008327.L66921","Standard","98.1.46.2605","99.1.27.3454","98.1.45.2360","98.1.27.3645","","","91.1.33.0355","","","","","","",""],["S14006506.31780","Standard","6870-0627-PTA","6872-0627F","6871-0627-PTA","6873-0627F","","","6344-0005","","","","","","",""],["S81003177.22268","Standard","6870-0021-PTA","6872-0021F","6871-0050-PTA","6873-0050F","","","6344/6344-0004","","","","","","",""],["S81000465.8685","Standard","6870-0268-PTA","6872-0492F","6871-0268-PTA","6873-0268F","","","6344-0004/6344-0005","","","","","","",""],["A18002162.22246","Standard","6870-0415-PTA","6872-0415F","6871-0415-PTA","6873-0415F","2015-0003","2017-0001","","2121-0003","","","","","",""],["S15000110.22239","Standard","6870-0202-PTA","6872-0007F","6871-0007-PTA","6873-0007F","","","6344/6344-0005","","","","","","",""],["A82304542.31874","Standard","6870-0230-PTA","6872-0230F","6871-0409-PTA","6873-0230F","","","2083-0006A/6344-0005","","","","","","",""],["A81000715.31870","Standard","6870-0395-PTA","6872-0395F","6871-0395-PTA","6873-0395F","","","5259","","","","","","",""],["A82304522.31875","Standard","6870-0442-PTA","6872-0442F","6871-0442-PTA","6873-0442F","","","2083-0006A/6344-0005","","","","","","",""],["A82400181.31872","Standard","6870-0222-PTA","6872-0222F","6871-0222-PTA","6873-0222F","","","6344-0005","","","","","","",""],["A82400181.31873","Standard","6870-0222-PTA","6872-0222F","6871-0222-PTA","6873-0222F","","","6344-0005","","","","","","",""],["A18002089.F29046","Standard","98.1.46.3380","98.1.27.1080","98.1.45.3054","98.1.27.1081","90.1.35.0121","90.1.34.0100","","901.1.33.0335","","","","","",""],["A14100535.12759","Standard","6870-0103-PTA","6872-0103F","6871-0103-PTA","6873-0103F","","","2083-0022A/6344-0004","","","","","","",""],["S18003107.24842","Standard","098-150-1P-300-PTA","100-200-1A-011F","161-150-2P-200-PTA","165-125-2A-SP-F","","","6344-0005","","","","","","",""],["S14008644.24228","Standard","079-125-1P-100-PTA/B","081-150-1A-001F","157-125-2P-102-PTA/B","157-125-2A-SPEF","","","6344-0005","","","","","","",""],["A81001549.25378","Standard","6870-0407-PTA/B","6872-0407F","6871-0697-PTA/B","6873-0407F","","","6344-0005","","","","","","",""],["J82404932.5541","Standard","6870-0230-PTA","6872-0230F","6871-0409-PTA","6873-0230F","","","6344-0004/6344-0005","","","","","","",""],["A82304392.1506","Standard","6870-0275","6872-0275F","6871-0275","6873-0275F","","","2083-6A","","","","","","",""],["A82404242.10671","Standard","6870-0014-PTA/B","6872-0294F","6871-0294-PTA/B","6873-0294F","2015-0003","2017-0001","","2121-0003/11975-0006","","","","","",""],["A82404242.10802","Standard","6870-0014-PTA/B","6872-0294F","6871-0294-PTA/B","6873-0294F","2015-0003","2017-0001","","2121-0003/11975-0006","","","","","",""],["A82404242.12432","Standard","6870-0014-PTA/B","6872-0294F","6871-0294-PTA/B","6873-0294F","2015-0003","2017-0001","","2121-0003/11975-0006","","","","","",""],["A82404262.22577","Standard","6870-0034-PTB","6872-0405F","6871-0405-PTB","6873-0405F","2015-0005","2017-0006","","2121-0005","","","","","",""],["A14000818.18529","Standard","6870-0533-PTA","6872-0533F","6871-0533-PTA","6873-0533F","","","2083-0006A/6344-0005","","","","","","",""],["J14000818.18531","Standard","6870-0533-PTA","6872-0533F","6871-0533-PTA","6873-0533F","","","2083-0006A/6344-0005","","","","","","",""],["A82400151.21795","Standard","6870-0320-PTA","6872-0320F","6871-0320-PTA","6873-0320F","","","6344-0004/6344-0005","","","","","","",""],["A82400151.22600","Standard","6870-0320-PTA","6872-0320F","6871-0320-PTA","6873-0320F","","","6344-0004/6344-0005","","","","","","",""],["S14008644.31745","Standard","079-125-1P-100-PTA/B","081-150-1A-001F","157-125-2P-102-PTA/B","157-125-2A-SPEF","","","6344-0005","","","","","","",""],["A14100156.12830","Standard","6870-0438-PTA","6872-0438F","6871-0438-PTA","6873-0438F","","","6344-0004/6344-0005","","","","","","",""],["A81002730.15098","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["A81002730.15099","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["S18003838.L123001","Standard","98.1.46.3291","98.1.27.4725","98.1.45.2978","98.1.27.4726","","","91.1.33.0356","","","","","","",""],["S14006452.L123002","Standard","98.1.46.4550","98.1.27.7314","98.1.45.4030","98.1.27.7315","","","91.1.33.0404","","","","","","",""],["A81002730.16606","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["S14006779.32034","Standard","6870-0577-PTA","6872-0577F","6871-0577-PTA","6873-0577F","","","6344-0005","","","","","","",""],["A14008666.31629","Standard","050-125-1P-306-PTA","052-150-1A-011F","059-100-2P-SPB-PTA","061-100-2A-010F","","","6344-0005","","","","","","",""],["A14001653.30150","Standard","6870-0188-PTA","6872-0188F","6871-0188-PTA","6873-0188F","","","2083-0006A/6344-0005","","","","","","",""],["A14101040.30145","Standard","6870-0350-PTA","5725-0005","6871-0350-PTA","","","","","","","","","","",""],["A82304925.30135","Standard","6870-0390-PTA","6872-0390F","6871-0390-PTA","6873-0390F","","","6344-0005","","","","","","",""],["A16001627.30140","Standard","6870-0531-PTB","6872-0531F","6871-0531-PTB","6873-0531F","","","6344-0005","","","","","","",""],["A82400552.30131","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A14006507.L71278","Standard","98.1.46.2063","98.1.27.2834","98.1.45.1886","98.1.27.2835","","","91.1.33.0493","","","","","","",""],["S14008950.30290","Standard","1060-0130-PTA","1062-0130F","1061-0130-PTA","1063-0130F","","","6344-0005","","","","","","",""],["A82400552.30132","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["S14008949.25825","Standard","1060-0133-PTB","1062-0133F","1061-0133-PTB","1063-0133F","","","6344-0005","","","","","","",""],["A18003228.27842","Airbag","6870-0532-PTA","6872-0532F","6871-0532-PTA","6873-0362F","","","6344-0005","","","","","","",""],["S14003904.L132000","Standard","98.1.46.1924","98.1.27.2626","98.1.45.1772","98.1.27.2627","","","91.1.33.0356","","","","","","",""],["A81003622.27843","Standard","6870-0383-PTA","6872-0235F","6871-0383-PTA","6873-0235F","","","6344-0005","","","","","","",""],["A81003622.27844","Standard","6870-0383-PTA","6872-0235F","6871-0383-PTA","6873-0235F","","","6344-0005","","","","","","",""],["S81003807.24530","Standard","6870-0177-PTA","6872-0177F","6871-0177-PTA","6873-0177F","","","6344-0005","","","","","","",""],["S81000462.15950","Standard","6870-0277-PTA","6872-0037F","6871-0037-PTA","6873-0037F","","","6344/6344-0004","","","","","","",""],["A18002351.F26871","Standard","98.1.46.2064","98.1.27.2836","98.1.45.1887","98.1.27.2837","90.1.35.0105","90.1.34.0100","","90.1.33.0103","","","","","",""],["A81003624.27845","Standard","6870-0383-PTA","6872-0235F","6871-0383-PTA","6873-0235F","","","6344-0005","","","","","","",""],["A14001745.20172","Extend","088-150-1P-100-PTA","088-175-1A-002F","123-100-2P-100-PTA","123-125-2A-040F","","","2083-0006A/6344-0005","","","","","","",""],["A81003624.27846","Standard","6870-0383-PTA","6872-0235F","6871-0383-PTA","6873-0235F","","","6344-0005","","","","","","",""],["S82404862.22292","Standard","6870-0162-PTA","6872-0162F","6871-0162-PTA","6873-0162F","","","2083-0016A/6344-0005","","","","","","",""],["S81000460.17037","Standard","6870-0227-PTA","6872-0227F","6871-0161-PTA","6873-0161F","","","6344-0001/6344-0005","","","","","","",""],["A81000716.23593","Standard","6870-0269-PTA","6872-0403F","6871-0403-PTA","6873-0403F","","","5259","","","","","","",""],["S82404992.4336","Standard","6870-0203-PTA","6872-0035","6871-0035-PTA","6873-0035","","","2083-0016A","","","","","","",""],["S81000461.21511","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344-0005","","","","","","",""],["S81000461.24332","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344-0005","","","","","","",""],["W14100680.24330","Standard","6870-0368-PTA","6872-0368F","6871-0368-PTA","6873-0368F","","","6344-0005","","","","","","",""],["S14100521.24529","Standard","6870-0558-PTA","6872-0558F","6871-0558-PTA","6873-0558F","","","6344-0005","","","","","","",""],["S14003896.24539","Standard","6870-0252-PTA","6872-0252F","6871-0252-PTA","6873-0252F","","","6344-0005","","","","","","",""],["A18003342.L49223","Standard","98.1.46.1886","98.1.27.2574","98.1.45.1740","98.1.27.2575","","","91.1.33.0369","","","","","","",""],["A18003342.L65340","Standard","98.1.46.1886","98.1.27.2574","98.1.45.1740","98.1.27.2575","","","91.1.33.0369","","","","","","",""],["A14004935.20357","Standard","6870-0399-PTA","6872-0399F","6871-0399-PTA","6873-0399F","","","6344-0005","","","","","","",""],["A14004935.23072","Standard","6870-0399-PTA","6872-0399F","6871-0399-PTA","6873-0399F","","","6344-0005","","","","","","",""],["A14005201.20358","Standard","6870-0398-PTA","6872-0398F","6871-0398-PTA","6873-0398F","","","6344-0005","","","","","","",""],["S81003067.18281","Standard","6870-0240-PTA","6872-0021F","6871-0021-PTA","6873-0021F","","","6344-0005","","","","","","",""],["A16001577.30080","Airbag","6870-0148-PTA","6872-0148F","6871-0148-PTA","6873-0148F","","","2083-6A/6344-0005","","","","","","",""],["S81003617.16890","Standard","6870-0242-PTA","6872-0242F","6871-0242-PTA","6873-0242F","","","6344-0005","","","","","","",""],["A81003625.EM1103","Standard","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A14004881.14945","Extend","082-150-1P-100-PTA","082-175-1A-011","102-100-2P-100-PTA","102-125-2A-030","","","2083-0006A/6344-0004","","","","","","",""],["A82400310.20211","Extend","","","","","","","","","","","","","",""],["A82305085.20210","Extend","","","","","","","","","","","","","",""],["A82400328.20223","Extend","","","","","","","","","","","","","",""],["A82400332.20267","Extend","","","","","","","","","","","","","",""],["A14009046.L119924","Standard","98.1.46.4180","98.1.27.4908","98.1.45.3077","98.1.27.4909","","","91.1.33.0369","","","","","","",""],["A14004935.23083","Standard","6870-0399-PTA","6872-0399F","6871-0399-PTA","6873-0399F","","","6344-0005","","","","","","",""],["A14004935.23073","Standard","6870-0399-PTA","6872-0399F","6871-0399-PTA","6873-0399F","","","6344-0005","","","","","","",""],["A15000511.26000","Standard","6870-0622 / 10711","10712","","","","","4166","","","","","","",""],["A81000974.30077","Standard","6870-0101-PTA","6872-0101F","6871-0534-PTA","6873-0101F","","","5259","","","","","","",""],["S81003455.30118","Standard","6870-0360-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6184 / 6344-0005","","","","","","",""],["A81001549.30108","Standard","6870-0407-PTA/B","6872-0407F","6871-0697-PTA/B","6873-0407F","","","6344-0005","","","","","","",""],["A81609872.30122","Standard","6870-0269-PTA","6872-0403F","6871-0403-PTA","6873-0403F","","","4454/5259","","","","","","",""],["A81001547.30107","Standard","6870-0296-PTA","6872-0296F","6871-0296-PTA","6873-0296F","","","2083-0006A/6344-0005","","","","","","",""],["S81000465.30120","Standard","6870-0268-PTA","6872-0492F","6871-0268-PTA","6873-0268F","","","6344-0004/6344-0005","","","","","","",""],["A82404422.30119","Standard","6870-0275-PTA","6872-0275F","6871-0275-PTA","6873-0275F","","","2083-0006A/6344-0005","","","","","","",""],["J14001745.30113","Standard","6870-0641-PTA","6872-0641F","6871-0641-PTA","6873-0641F","","","6344-0005","","","","","","",""],["S82404862.30121","Standard","6870-0162-PTA","6872-0162F","6871-0162-PTA","6873-0162F","","","2083-0016A/6344-0005","","","","","","",""],["A82404242.26003","Standard","6870-0014-PTA/B","6872-0294F","6871-0294-PTA/B","6873-0294F","2015-0003","2017-0001","","2121-0003/11975-0006","","","","","",""],["A82404242.26004","Standard","6870-0014-PTA/B","6872-0294F","6871-0294-PTA/B","6873-0294F","2015-0003","2017-0001","","2121-0003/11975-0006","","","","","",""],["A82404220.26005","Standard","6870-0051-PTA/B","6872-0051F","6871-0375-PTA/B","6873-0375F","2015-0005","2017-0001/2017-0008","","2121-0005/11975-0005","","","","","",""],["A18002350.F28983","Standard","98.1.46.2064","98.1.27.2836","98.1.45.1887","98.1.27.2837","90.1.35.0105","90.1.34.0100","","90.1.33.0103","","","","","",""],["J18002983.L87457","Standard","98.1.46.3426","98.1.27.4933","98.1.45.3087","98.1.27.4934","","","91.1.33.0369","","","","","","",""],["A82400150.30109","Standard","6870-0319-PTA","6872-0319F","6871-0352-PTA","6873-0319F","","","6344-0005","","","","","","",""],["A82400150.30110","Standard","6870-0319-PTA","6872-0319F","6871-0352-PTA","6873-0319F","","","6344-0005","","","","","","",""],["A18003480.L87458","Standard","98.1.46.1717","99.1.27.1175","98.1.45.1601","98.1.27.2339","","","91.1.33.0369","","","","","","",""],["S14005542.30115","Standard","6870-0445-PTA","6872-0445F","6871-0445-PTA","6873-0445F","","","6344-0005","","","","","","",""],["W14005710.30112","Standard","6870-0642-PTA","6872-0642F","6871-0642-PTA","6873-0642F","","","6344-0005","","","","","","",""],["A81002519.S2725","Heavy_STD","98.1.46.3373","98.1.27.4849","98.1.45.3048","98.1.27.4850","","","","","","","","","",""],["A14100218.30100","Standard","6870-0064-PTA","6872-0064F","6871-0064-PTA","6873-0064F","","","6344-0004/6344-0005","","","","","","",""],["S14100118.30099","Standard","6870-0305-PTA","6872-0305","6871-0305-PTA","6873-0305","","","5281","","","","","","",""],["S82304472.30276","Standard","6870-0280-PTA","6872-0280F","6871-0280-PTA","6873-0280F","","","6344/6344-0005","","","","","","",""],["S14005542.5217","Standard","6870-0445-PTA","6872-0445F","6871-0445-PTA","6873-0445F","","","6344-0005","","","","","","",""],["A14005201.30272","Standard","6870-0398-PTA","6872-0398F","6871-0398-PTA","6873-0398F","","","6344-0005","","","","","","",""],["A14005201.30274","Standard","6870-0398-PTA","6872-0398F","6871-0398-PTA","6873-0398F","","","6344-0005","","","","","","",""],["A82404182.26006","Standard","6870-0014-PTA/B","6872-0400F","6871-0400-PTA/B","6873-0400F","2015-0004","2017-0001","","2121-0005/11975-0005","","","","","",""],["A81001014.S2724","Heavy_STD","98.1.46.3372","98.1.27.4847","98.1.45.3046","98.1.27.4848","","","","","","","","","",""],["A18004146.27874","Standard","1060-0083-PTA","1062-0083F","1061-0083-PTA","1063-0083F","","","6344-0005","","","","","","",""],["A81002754.16967","Standard","6870-0044-PTA","6872-0044","6871-0044-PTA","6873-0044","","","2083-0006A/6344-0004","","","","","","",""],["A14002434.22232","Standard","6870-0194-PTA","6872-0165F","6871-0194-PTA","6873-0165F","","","6184/6344-0005","","","","","","",""],["A14002434.23711","Standard","6870-0194-PTA","6872-0165F","6871-0194-PTA","6873-0165F","","","6184/6344-0005","","","","","","",""],["A14002404.21302","Standard","6870-0193-PTA","6872-0164F","6871-0193-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A14002404.22579","Standard","6870-0193-PTA","6872-0164F","6871-0193-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A14002404.22696","Standard","6870-0193-PTA","6872-0164F","6871-0193-PTA","6873-0164F","","","6344-0005","","","","","","",""],["W14100679.21722","Standard","6870-0262-PTA","6872-0262F","6871-0262-PTA","6873-0262F","","","6184/6344-0004","","","","","","",""],["S14100678.23086","Standard","6870-0204-PTA","6872-0128F","6871-0128-PTA","6873-0128F","","","6344 / 6344-0005","","","","","","",""],["A82304742.20379","Standard","6870-0384-PTA","6872-0222F","6871-0222-PTA","6873-0222F","","","6344-0005","","","","","","",""],["A14005201.20592","Standard","6870-0398-PTA","6872-0398F","6871-0398-PTA","6873-0398F","","","6344-0005","","","","","","",""],["A14005201.23084","Standard","6870-0398-PTA","6872-0398F","6871-0398-PTA","6873-0398F","","","6344-0005","","","","","","",""],["A82400140.12415","Standard","6870-0270-PTA","6872-0270F","6871-0358-PTA","6873-0270F","","","6344-0005","","","","","","",""],["A82400139.13866","Standard","6870-0139-PTA","6872-0139F","6871-0357-PTA","6873-0139F","","","6344-0005","","","","","","",""],["S14100480.9365","Standard","6870-0425-PTA","6872-0425F","6871-0425-PTA","6873-0425F","","","6344-0005","","","","","","",""],["A81001547.10666","Standard","6870-0296-PTA","6872-0296F","6871-0296-PTA","6873-0296F","","","2083-0006A/6344-0005","","","","","","",""],["A81001547.22264","Standard","6870-0296-PTA","6872-0296F","6871-0296-PTA","6873-0296F","","","2083-0006A/6344-0005","","","","","","",""],["A81002730.10551","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["A81002730.10668","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["A81002730.12418","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["A81001553.30142","Standard","6870-0123-PTA","6872-0123F","6871-0123-PTA","6873-0123F","","","6430/6344-0005","","","","","","",""],["S14003816.30147","Standard","6870-0253-PTA/B","6872-0253F","6871-0253-PTA/B","6873-0252F","","","6344-0005","","","","","","",""],["A81005033.26008","Standard","6870-0153","6872-0153F","6871-0046","6873-0046F","","","6344-0005","","","","","","",""],["A14005201.24344","Standard","6870-0398-PTA","6872-0398F","6871-0398-PTA","6873-0398F","","","6344-0005","","","","","","",""],["S14005293.24536","Standard","6870-0397-PTA","6872-0397F","6871-0397-PTA","6873-0397F","","","6344-0005","","","","","","",""],["S14100253.20360","Standard","6870-0401-PTA","6872-0401F","6871-0401-PTA","6873-0401F","","","6344-0009","","","","","","",""],["S14001984.23986","Standard","6870-0252-PTA","6872-0252F","6871-0252-PTA","6873-0252F","","","6344-0005","","","","","","",""],["S14001984.24540","Standard","6870-0252-PTA","6872-0252F","6871-0252-PTA","6873-0252F","","","6344-0005","","","","","","",""],["A14004421.24537","Standard","6870-0560-PTA","6872-0560F","6871-0560-PTA","6873-0560F","","","6344-0005","","","","","","",""],["S14100096.24532","Standard","6870-0559-PTA","6872-0559F","6871-0559-PTA","6873-0559F","","","6344-0005","","","","","","",""],["S81003808.24526","Standard","6870-0175-PTA","6872-0175F","6871-0175-PTA","6873-0175F","","","6344-0005","","","","","","",""],["S14006866.24533","Standard","6870-0561-PTA","6872-0561F","6871-0561-PTA","6873-0561F","","","6344-0005","","","","","","",""],["S15000105.22237","Standard","6870-0202-PTA","6872-0007F","6871-0007-PTA","6873-0007F","","","6344-0005/2083-0016A","","","","","","",""],["A81002971.23100","Standard","6870-0009-PTA","6872-0009F","6871-0009-PTA","6873-0264F","","","2083-0007A/6344-0005","","","","","","",""],["J82404932.16009","Standard","6870-0230-PTA","6872-0230F","6871-0409-PTA","6873-0230F","","","6344-0004/6344-0005","","","","","","",""],["A81104062.13731","Standard","6870-0013-PTA","6872-0013","6871-0013-PTA","6873-0013","2016-0054","2017-0001","","2121-0005","","","","","",""],["S81000461.2588","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344-0005","","","","","","",""],["S81000298.11234","Standard","6870-0036-PTA","6872-0036F","6871-0036-PTA","6873-0036F","","","6344/6344-0004","","","","","","",""],["A82404252.22286","Standard","6870-0408-PTA","6872-0408F","6871-0408-PTA","6873-0408F","2015-0005","2017-0008","","2121-0005","","","","","",""],["A82304272.13546","Standard","6870-0231-PTA","6872-0231F","6871-0328-PTA","6873-0231F","","","2083-0006A/6344-0005","","","","","","",""],["A82404882.3354","Airbag","6870-0276-PTA","6872-0276F","6871-0374-PTA","6873-0276F","","","6344-0005","","","","","","",""],["A82304512.5239","Standard","6870-0339-PTA","6872-0339F","6871-0271-PTA","6873-0278F","","","2083-0006A/6344-0004","","","","","","",""],["S82400157.30215","Standard","6870-0277-PTA","6872-0037F","6871-0037-PTA","6873-0037F","","","6344-0005","","","","","","",""],["A18003760.L44191","Fragile","98.1.46.1295","98.1.27.1709","98.1.45.1208","98.1.27.1710","","","91.1.33.0493","","","","","","",""],["S14007930.30547","Standard","6870-0654-PTA","6872-0654F","6871-0654-PTA","6873-0654F","","","4044-0003","","","","","","",""],["A18003760.L49224","Fragile","98.1.46.1295","98.1.27.1709","98.1.45.1208","98.1.27.1710","","","91.1.33.0493","","","","","","",""],["A16001627.25607","Fragile","6870-0531-PTB","6872-0531F","6871-0531-PTB","6873-0531F","","","6344-0005","","","","","","",""],["A81104511.26932","Standard","6870-0428-PTB","6872-0428F","6871-0224-PTB","6873-0428F","2015-0019","2017-0008","","2121-0019","","","","","",""],["A82400552.23730","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A82400552.24221","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A82400552.24222","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A81000974.24470","Standard","6870-0101-PTA","6872-0101F","6871-0534-PTA","6873-0101F","","","5259","","","","","","",""],["A82400695.31871","Standard","6870-0651-PTA","6872-0651F","6871-0651-PTA","6873-0651F","","","6344-0005","","","","","","",""],["A16001794.27604","Standard","6870-0715-PTB","6872-0715F","6871-0715-PTB","6873-0715F","","","6344-0005","","","","","","",""],["A82404922.2828","Standard","6870-0267-PTA","6872-0297F","6871-0297-PTA","6873-0297F","","","6267/6344-0005","","","","","","",""],["A82404922.2840","Standard","6870-0267-PTA","6872-0297F","6871-0297-PTA","6873-0297F","","","6267/6344-0005","","","","","","",""],["A82404922.8096","Standard","6870-0267-PTA","6872-0297F","6871-0297-PTA","6873-0297F","","","6267/6344-0005","","","","","","",""],["A14009153.27603","Standard","1060-0176-PTB","1062-0176F","1061-0176-PTB","1063-0176F","","","6344-0005","","","","","","",""],["S14007931.31876","Standard","6870-0655-PTA","6872-0655F","6871-0655-PTA","6873-0655F","","","4044-0003","","","","","","",""],["A82400696.26930","Standard","6870-0690-PTB","6872-0690F","6871-0690-PTB","6873-0690F","","","6344-0005","","","","","","",""],["A81105110.26931","Standard","6870-0295-PTB","6872-0295F","6871-0295-PTB","6873-0295F","2015-0004","2017-0001","","11975-0005","","","","","",""],["A81000056.23715","Standard","6870-0269-PTA","6872-0403F","6871-0403-PTA","6873-0403F","","","4454","","","","","","",""],["A81001548.25379","Standard","6870-0406-PTA/B","6872-0406F","6871-0406-PTA/B","6873-0406F","","","2083-0006A/6344-0005","","","","","","",""],["J82404932.20414","Standard","6870-0230-PTA","6872-0230F","6871-0409-PTA","6873-0230F","","","6344-0004/6344-0005","","","","","","",""],["A14000548.8182","Standard","6870-0412-PTA","6872-0412F","6871-0412-PTA","6873-0412F","","","2083-6A/6344-0005","","","","","","",""],["A82404892.20413","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["S81000460.12806","Standard","6870-0227-PTA","6872-0227F","6871-0161-PTA","6873-0161F","","","6344-0001/6344-0005","","","","","","",""],["A14000955.6643","Standard","6870-0422-PTA","6872-0422F","6871-0422-PTA","6873-0422F","","","2083-0006A/6344-0005","","","","","","",""],["S82304562.9904","Standard","6870-0279-PTA","6872-0279","6871-0279-PTA","6873-0279","","","2083-0006A","","","","","","",""],["S81000461.2827","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344-0005","","","","","","",""],["S81000461.23091","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","6344-0005","","","","","","",""],["S81003067.17648","Standard","6870-0240-PTA","6872-0021F","6871-0021-PTA","6873-0021F","","","6344-0005","","","","","","",""],["A14000957.8051","Standard","6870-0423-PTA","6872-0423F","6871-0423-PTA","6873-0423F","","","2083-0006A/6344-0005","","","","","","",""],["S81003617.22270","Standard","6870-0242-PTA","6872-0242F","6871-0242-PTA","6873-0242F","","","6344-0005","","","","","","",""],["A14001184.F19771","Standard","98.1.46.2026","98.1.27.2777","98.1.45.1853","98.1.27.2778","90.1.35.0102","90.1.34.0100","","90.1.33.0102","","","","","",""],["A14007881.L130304","Standard","98.1.46.2063","98.1.27.2834","98.1.45.1886","98.1.27.2835","","","91.1.33.0493","","","","","","",""],["S81000458.5619","Standard","6870-0273-PTA","6872-0273F","6871-0118-PTA","6873-0287F","","","2083-0013A/6344-0005","","","","","","",""],["A81000717.20355","Standard","6870-0269-PTA","6872-0403F","6871-0403-PTA","6873-0403F","","","5259","","","","","","",""],["S81003068.12298","Standard","6870-0241-PTA","6872-0293F","6871-0023-PTA","6873-0293F","","","6344/6344-0005","","","","","","",""],["A14100619.S2814","Heavy_STD","98.1.46.3416","98.1.27.4921","98.1.45.3083","98.1.27.4922","","","","","","","","","",""],["A14100620.S2813","Heavy_STD","98.1.46.3415","98.1.27.4920","","","","","","","","","","","",""],["A81000812.S2812","Heavy_STD","98.1.46.3414","98.1.27.4918","98.1.45.3082","98.1.27.4919","","","91.1.33..358","","","","","","",""],["A18003617.L120837","Standard","98.1.46.2260","99.1.27.0329","98.1.45.2054","98.1.27.3112","","","91.1.33.0369","","","","","","",""],["A18003797.L120835","Standard","98.1.46.3187","98.1.27.4538","98.1.45.2874","98.1.27.4539","","","91.1.33.0493","","","","","","",""],["A14007233.26921","Standard","1060-0177-PTB","1062-0177F","1061-0177-PTB","1063-0177F","","","6344-0005","","","","","","",""],["A18003615.L74723","Standard","98.1.46.2259","98.1.27.3109","98.1.45.2053","98.1.27.3110","","","91.1.33.0369","","","","","","",""],["A18003615.L80787","Standard","98.1.46.2259","98.1.27.3109","98.1.45.2053","98.1.27.3110","","","91.1.33.0369","","","","","","",""],["A99615681.L130306","Standard","99.1.46.2700","99.1.27.3568","99.1.45.1202","99.1.27.4697","","","","","","","","","",""],["A18002637.F20978","Standard","98.1.46.2160","98.1.27.2954","98.1.45.1969","98.1.27.2955","90.1.35.0228","90.1.34.0148","","90.1.33.0332","","","","","",""],["A82404882.20353","Standard","6870-0276-PTA","6872-0276F","6871-0374-PTA","6873-0276F","","","6344-0005","","","","","","",""],["S14001661.12902","Standard","6870-0252-PTA","6872-0252F","6871-0252-PTA","6873-0252F","","","6344-0005","","","","","","",""],["A82400151.17441","Standard","6870-0320-PTA","6872-0320F","6871-0320-PTA","6873-0320F","","","6344-0004/6344-0005","","","","","","",""],["S14006801.24854","Standard","1060-0146-PTA","1062-0146F","1061-0146-PTA","1063-0146F","","","6344-0005","","","","","","",""],["A82400149.23079","Standard","6870-0337-PTA","6872-0337F","6871-0351-PTA","6873-0337F","","","6344-0005","","","","","","",""],["S14007215.24855","Standard","1060-0147-PTA","1062-0147F","1061-0147-PTA","1063-0147F","","","6344-0005","","","","","","",""],["A82304925.21564","Standard","6870-0390-PTA","6872-0390F","6871-0390-PTA","6873-0390F","","","6344-0005","","","","","","",""],["A81003625.27185","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A81003625.27186","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A82304923.21575","Standard","6870-0491-PTA","6872-0491F","6871-0491-PTA","6873-0393F","","","6344-0004/6344-0005","","","","","","",""],["A16001627.25542","Standard","6870-0531-PTB","6872-0531F","6871-0531-PTB","6873-0531F","","","6344-0005","","","","","","",""],["A82400552.24224","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A14005467.30006","Standard","1060-0159-PTA","1062-0159F","1061-0159-PTA","1063-0159F","","","6344-0005","","","","","","",""],["S18003714.L84069","Standard","98.1.46.3291","98.1.27.4725","98.1.45.2978","98.1.27.4726","","","91.1.33.0356","","","","","","",""],["A82400140.12573","Standard","6870-0270-PTA","6872-0270F","6871-0358-PTA","6873-0270F","","","6344-0005","","","","","","",""],["A82400139.15056","Standard","6870-0139-PTA","6872-0139F","6871-0357-PTA","6873-0139F","","","6344-0005","","","","","","",""],["A81003625.27187","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A81003625.27184","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A82400140.32023","Standard","6870-0270-PTA","6872-0270F","6871-0358-PTA","6873-0270F","","","6344-0005","","","","","","",""],["A82400552.30284","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A14100218.21483","Standard","6870-0064-PTA","6872-0064F","6871-0064-PTA","6873-0064F","","","6344-0004/6344-0005","","","","","","",""],["A14100535.23157","Standard","6870-0103-PTA","6872-0103F","6871-0103-PTA","6873-0103F","","","2083-0022A/6344-0004","","","","","","",""],["A18003342.L68964","Standard","98.1.46.1886","98.1.27.2574","98.1.45.1740","98.1.27.2575","","","91.1.33.0369","","","","","","",""],["A18003342.L66944","Standard","98.1.46.1886","98.1.27.2574","98.1.45.1740","98.1.27.2575","","","91.1.33.0369","","","","","","",""],["A14007253.13947","Standard","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0005","","","","","","",""],["A81001015.S03055","Heavy_STD","98.1.46.2928","98.1.27.4154","98.1.45.2656","98.1.27.4155","","","","","","","","","",""],["A14101402.S03035","Heavy_STD","98.1.46.2933","98.1.27.4162","98.1.45.2660","98.1.27.4163","","","","","","","","","",""],["A14101335.S03054","Heavy_STD","98.1.46.3544","98.1.27.5705","","","","","","","","","","","",""],["A81000651.S03053","Heavy_STD","98.1.46.3543","98.1.27.5703","98.1.45.3207","98.1.27.5704","","","","","","","","","",""],["A81105356.S03056","Heavy_STD","98.1.46.3476","98.1.27.5712","98.1.45.3210","98.1.27.5713","","","","","","","","","",""],["A81105357.S03058","Heavy_STD","98.1.46.3631","98.1.27.5846","98.1.45.3289","98.1.27.5847","","","","","","","","","",""],["A81105359.S03061","Heavy_STD","98.1.46.3476","98.1.27.5724","98.1.45.3210","98.1.27.5725","","","","","","","","","",""],["A82305257.26922","Standard","6870-0728-PTB","6872-0728F","11416-0077-PTB","6873-0728F","","","6344-0005","","","","","","",""],["A82305258.26923","Standard","6870-0729-PTB","6872-0729F","11416-0078-PTB","6873-0729F","","","6344-0005","","","","","","",""],["A14006865.L125525","Standard","98.1.46.2813","98.1.27.3978","98.1.45.2550","98.1.27.3979","","","91.1.33.0493","","","","","","",""],["A14006681.L125518","Standard","98.1.46.3001","98.1.27.4262","98.1.45.2717","98.1.27.4263","","","91.1.33.0355","","","","","","",""],["A14007366.L125523","Standard","98.1.46.3192","98.1.27.4547","98.1.45.2879","98.1.27.4548","","","91.1.33.0493","","","","","","",""],["A18004230.L125517","Standard","99.1.46.3166","99.1.27.3006","99.1.45.2071","99.1.27.5450","","","91.1.33.0510","","","","","","",""],["A14009045.L125520","Standard","98.1.46.4241","98.1.27.6777","98.1.45.3775","98.1.27.6778","","","91.1.33.0369","","","","","","",""],["A82400140.32024","Standard","6870-0270-PTA","6872-0270F","6871-0358-PTA","6873-0270F","","","6344-0005","","","","","","",""],["A82400140.32025","Standard","6870-0270-PTA","6872-0270F","6871-0358-PTA","6873-0270F","","","6344-0005","","","","","","",""],["A82400140.32026","Standard","6870-0270-PTA","6872-0270F","6871-0358-PTA","6873-0270F","","","6344-0005","","","","","","",""],["S14007886.31916","Standard","6870-0655-PTA","6872-0655F","6871-0655-PTA","6873-0655F","","","4044-0003","","","","","","",""],["S81003822.32027","Standard","6870-0227-PTA","6872-0227F","6871-0266-PTA","6873-0266F","","","6344-0005","","","","","","",""],["S81003822.32028","Standard","6870-0227-PTA","6872-0227F","6871-0266-PTA","6873-0266F","","","6344-0005","","","","","","",""],["S81003655.32029","Standard","6870-0273-PTA","6872-0118F","6871-0118-PTA","6873-0266F","","","6344-0005","","","","","","",""],["S81003655.32030","Standard","6870-0273-PTA","6872-0118F","6871-0118-PTA","6873-0266F","","","6344-0005","","","","","","",""],["S82400287.32020","Standard","6870-0387-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6344-0005","","","","","","",""],["W18003822.L90714","Standard","98.1.46.3243","98.1.27.4632","98.1.45.2927","98.1.27.4633","","","91.1.33.0356","","","","","","",""],["S82400287.32006","Standard","6870-0387-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6344-0005","","","","","","",""],["A82400213.32021","Standard","6870-0391-PTA","6872-0391F","6871-0391-PTA","6873-0389F","","","6344-0005","","","","","","",""],["S82400288.32007","Standard","6870-0387-PTA","6872-0360F","6871-0360-PTA","6873-0360F","","","6344-0005","","","","","","",""],["A82400181.32022","Standard","6870-0222-PTA","6872-0222F","6871-0222-PTA","6873-0222F","","","6344-0005","","","","","","",""],["A18003615.L126202","Standard","98.1.46.2259","98.1.27.3109","98.1.45.2053","98.1.27.3110","","","91.1.33.0369","","","","","","",""],["S14005478.32008","Standard","6870-0636-PTA","6872-0636F","6871-0636-PTA","6873-0636F","","","6344-0005","","","","","","",""],["A82400695.32019","Standard","6870-0651-PTA","6872-0651F","6871-0651-PTA","6873-0651F","","","6344-0005","","","","","","",""],["S18003715.27188","Standard","6870-0694-PTB","6872-0694F","6871-0694-PTB","6873-0694F","","","6344-0005","","","","","","",""],["S81001427.30305","Standard","6870-0162-PTA","6872-0162F","6871-0162-PTA","6873-0162F","","","6344-0005","","","","","","",""],["A14101041.30307","Standard","6870-0350-PTA","5725-0005","6871-0350-PTA","","10904-0003","","","6786-0004 /0009","","","","","",""],["A15000511.5234","Standard","6870-0622 / 10711","10712","","","","","4166","","","","","","",""],["S81003822.17827","Standard","6870-0227-PTA","6872-0227F","6871-0266-PTA","6873-0266F","","","6344-0005","","","","","","",""],["S14006779.24964","Standard","6870-0577-PTA","6872-0577F","6871-0577-PTA","6873-0577F","","","6344-0005","","","","","","",""],["A14002404.17322","Standard","6870-0193-PTA","6872-0164F","6871-0193-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A15000163.4549","Standard","Refer to log sheet","Refer to log sheet","","","","","Refer to log sheet","","","","","","",""],["A15000163.5494","Standard","Refer to log sheet","Refer to log sheet","","","","","Refer to log sheet","","","","","","",""],["A82304502.2816","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0278F","","","2083-006A/6344-0005","","","","","","",""],["A81003625.23621","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A82404892.2585","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["A82404892.2822","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["A14006955.31746","Standard","6870-0677-PTB","6872-0677F","11416-0062-PTB","6873-0677F","","","6344-0005","","","","","","",""],["A82404922.10672","Standard","6870-0267-PTA","6872-0297F","6871-0297-PTA","6873-0297F","","","6267/6344-0005","","","","","","",""],["A82404922.16011","Standard","6870-0267-PTA","6872-0297F","6871-0297-PTA","6873-0297F","","","6267/6344-0005","","","","","","",""],["A82400150.15491","Standard","6870-0319-PTA","6872-0319F","6871-0352-PTA","6873-0319F","","","6344-0005","","","","","","",""],["A82400150.17689","Standard","6870-0319-PTA","6872-0319F","6871-0352-PTA","6873-0319F","","","6344-0005","","","","","","",""],["A82400150.23081","Standard","6870-0319-PTA","6872-0319F","6871-0352-PTA","6873-0319F","","","6344-0005","","","","","","",""],["A14101300.S03034","Heavy_STD","98.1.46.2444","98.1.27.3364","","","","","","","","","","","",""],["A81002754.30493","Standard","6870-0044-PTA","6872-0044","6871-0044-PTA","6873-0044","","","2083-0006A/6344-0004","","","","","","",""],["A81002730.30492","Fragile","6870-0426-PTA","6872-0009F","6871-0426-PTA","6873-0426F","","","6344-0004/6344-0005","","","","","","",""],["S18003818.L109748","Standard","98.1.46.2561","98.1.27.4659","98.1.45.2947","98.1.27.4660","","","91.1.33.0404","","","","","","",""],["S18003818.L109749","Standard","98.1.46.2561","98.1.27.4659","98.1.45.2947","98.1.27.4660","","","91.1.33.0404","","","","","","",""],["S18003822.L109745","Standard","99.1.46.0187","99.1.27.2546","99.1.45.2204","99.1.27.2891","","","91.1.33.0356","","","","","","",""],["S18003822.L109744","Standard","99.1.46.0187","99.1.27.2546","99.1.45.2204","99.1.27.2891","","","91.1.33.0356","","","","","","",""],["S81003822.32088","Standard","6870-0227-PTA","6872-0227F","6871-0266-PTA","6873-0266F","","","6344-0005","","","","","","",""],["A82404892.30474","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["A82404892.30475","Standard","6870-0040-PTA","6872-0040F","6871-0174-PTA","6873-0040F","","","6344-0005","","","","","","",""],["A82400552.30469","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["A82400552.30470","Standard","6870-0164-PTA","12288","12287-PTA","6873-0164F","","","6344-0005","","","","","","",""],["W14100679.22539","Standard","6870-0262-PTA","6872-0262F","6871-0262-PTA","6873-0262F","","","6184/6344-0004","","","","","","",""],["A82400214.22882","Standard","6870-0389-PTA","6872-0389F","6871-0389-PTA","6873-0389F","","","6344-0004/6344-0005","","","","","","",""],["A81003625.23786","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A81003625.24137","Fragile","6870-0430-PTA","6872-0235F","6871-0383-PTA","6873-0430F","","","6344_0005","","","","","","",""],["A14002434.17645","Standard","6870-0194-PTA","6872-0165F","6871-0194-PTA","6873-0165F","","","6184/6344-0005","","","","","","",""],["S14006951.L120258","Standard","99.1.46.3628","99.1.27.2565","99.1.45.1732","99.1.27.1914","","","91.1.33.0404","","","","","","",""],["W18002930.L65079","Standard","98.1.46.2051","98.1.27.2815","98.1.45.1874","98.1.27.2816","","","91.1.33.0404","","","","","","",""],["A82404242.S-BP-139","Standard","6870-0014","6872-0294F","6871-0294","6873-0294F","S-BPO 1,90-17,80","BPA 18,0","","SUK 27-1,90","","","","","",""],["A82400213.23259","Standard","6870-0391-PTA","6872-0391F","6871-0391-PTA","6873-0389F","","","6344-0005","","","","","","",""],["S18002957.L132027","Standard","98.1.46.2172","98.1.27.2973","98.1.45.1979","98.1.27.2974","","","91.1.33.0404","","","","","","",""],["A82404412.22288","Standard","6870-0231-PTA","6872-0231F","6871-0328-PTA","6873-0231F","","","6344-0005","","","","","","",""],["A18004217.L131849","Standard","99.1.46.4694","98.1.27.6760","99.1.45.0465","98.1.27.6761","","","91.1.33.0493","","","","","","",""],["A14006526.27327","Standard","1064-0014-PYB","044-100-1A-010F","1065-0007-PTB","1067-0142F","","","6344-0005","","","","","","",""],["A14002404.2001Q1303","Standard","3C-1.4-3.2-10-G","3AC-1.4-4.25-A","3I-1.4-2.6-10-A","3AI-1.37-2.1","","","YJM-S300A-04-19","","","","","","",""],["A14008667.2001Q2276","Standard","3C-1.27-3.175-11.4-A","3AC-1.321-3.56-A","3IO-1.499-2.54-11.428-A","3AI-1.549-2.54-0.15","","","YJM-S3315-01A","","","","","","",""],["A14008666.2001Q0493","Standard","3C-1.27-3.175-11.4-A","3AC-1.321-3.56-A","3IO-1.499-2.54-11.428-A","3AI-1.549-2.54-0.15","","","YJM-S3315-01A","","","","","","",""]]'''
_APPS_BODY = ('{"rows":' + APPLICATEURS_JSON + '}').encode("utf-8")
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
  var mode = "browse", stockRows = null, stockLimit = 40, appsRows = null, appsMap = null, stockIndex = null;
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
    if (mode === "apps"){ renderApps(); return; }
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
    var fh = big && !q ? stockCardHtml() + appCardHtml() : "";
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

  function appCardHtml(){
    return '<button class="stockcard" type="button" id="openApps">'
      + '<span class="fico"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M14 4l6 6-9 9H5v-6z"/><path d="M13 5l6 6"/></svg></span>'
      + '<span style="flex:1 1 auto"><b>Applicateur</b>'
      + '<small>\u0631\u0642\u0645 \u0627\u0644\u0623\u0628\u0644\u064a\u0643\u0627\u062a\u0648\u0631 \u2192 \u0627\u0644\u0642\u0637\u0639 \u0627\u0644\u0644\u064a \u0643\u062a\u062e\u062f\u0645 \u0628\u064a\u0647</small></span>'
      + '<span class="fchev">\u203a</span></button>';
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

  var PART_LABELS = [
    ["Lame conducteur", 2], ["Enclume conducteur", 3], ["Lame isolation", 4], ["Enclume isolation", 5],
    ["Ressort avant", 6], ["Ressort arri\u00e8re", 7], ["Ressort flottant", 8], ["Lame S", 9],
    ["Presseur de cisaille", 10], ["Entretoise de sertissage", 11], ["Entretoise tubulaire", 12],
    ["Bloc isolation", 13], ["Rondelle", 14], ["Autre", 15]
  ];

  function stockLookup(){
    if (!stockIndex && stockRows){
      stockIndex = {};
      for (var i = 0; i < stockRows.length; i++){ stockIndex[String(stockRows[i][0]).toLowerCase()] = stockRows[i]; }
    }
    return stockIndex || {};
  }

  function baseKey(s){ return String(s).toUpperCase().replace(/[\s_-]?(PTA|PTB|PT|PF|P|F|A|B)$/, ""); }

  var baseIndex = null;
  function stockLookupBase(){
    if (!baseIndex && stockRows){
      baseIndex = {};
      for (var i = 0; i < stockRows.length; i++){
        var b = baseKey(stockRows[i][0]);
        if (!(b in baseIndex)) baseIndex[b] = stockRows[i];
      }
    }
    return baseIndex || {};
  }

  function findStock(ref){
    var hit = stockLookup()[String(ref).toLowerCase()];
    if (hit) return {row: hit, approx: false};
    var hit2 = stockLookupBase()[baseKey(ref)];
    if (hit2) return {row: hit2, approx: true};
    return null;
  }

  function ensureStockForApps(){
    if (stockRows) return;
    fetch("/api/stock", {cache: "no-store"})
      .then(function(r){ if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(json){ stockRows = json.rows || []; stockIndex = null; baseIndex = null; if (mode === "apps") renderApps(); })
      .catch(function(){});
  }

  function loadApps(cb){
    if (appsMap){ cb(); return; }
    filesEl.innerHTML = '<div class="load">\u0627\u0644\u062a\u062d\u0645\u064a\u0644\u2026</div>';
    fetch("/api/applicateurs", {cache: "no-store"})
      .then(function(r){ if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(json){
        appsRows = json.rows || [];
        appsMap = {};
        for (var i = 0; i < appsRows.length; i++){ appsMap[String(appsRows[i][0]).toLowerCase()] = appsRows[i]; }
        cb();
      })
      .catch(function(){
        appsMap = null;
        filesEl.innerHTML = '<div class="empty">\u062a\u0639\u0630\u0631 \u062a\u062d\u0645\u064a\u0644 \u0627\u0644\u0623\u0628\u0644\u064a\u0643\u0627\u062a\u0648\u0631. \u0623\u0639\u062f \u0627\u0644\u0645\u062d\u0627\u0648\u0644\u0629.</div>';
      });
  }

  function openApps(){
    mode = "apps";
    backEl.classList.add("on");
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = "\u0631\u0642\u0645 \u0627\u0644\u0623\u0628\u0644\u064a\u0643\u0627\u062a\u0648\u0631\u2026";
    foldersEl.hidden = true; foldersEl.innerHTML = "";
    filesTitle.hidden = true;
    try { history.pushState({s: 1}, "", "#applicateur"); } catch (e) {}
    setTimeout(function(){ try { qEl.focus(); } catch (e) {} }, 80);
    ensureStockForApps();
    loadApps(function(){ renderApps(); });
  }

  function closeApps(){
    mode = "browse";
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = "Rechercher\u2026";
    filesTitle.hidden = true;
    foldersEl.hidden = false;
    render();
  }

  window.__pickApp = function(id){ qEl.value = id; renderApps(); };
  window.__searchApps = function(){ renderApps(); };

  function renderApps(){
    if (!appsMap){
      filesEl.innerHTML = '<div class="load">\u0627\u0644\u062a\u062d\u0645\u064a\u0644\u2026</div>';
      return;
    }
    titleEl.textContent = "Applicateur";
    titleEl.hidden = false;
    crumbEl.hidden = true;
    var raw = (qEl.value || "").trim();
    var q = raw.toLowerCase();
    if (!q){
      filesEl.innerHTML = '<div class="empty">\u0643\u062a\u0628 \u0631\u0642\u0645 \u0627\u0644\u0623\u0628\u0644\u064a\u0643\u0627\u062a\u0648\u0631 (\u0645\u062b\u0644\u0627 S14100546.30268) \u0648\u0643\u0644\u064a\u0643\u064a \u0639\u0644\u0649 Rechercher.</div>'
        + '<button class="cat" type="button" style="margin:14px auto 0;display:block" onclick="window.__searchApps()">Rechercher</button>';
      subEl.textContent = appsRows ? appsRows.length + " \u0623\u0628\u0644\u064a\u0643\u0627\u062a\u0648\u0631" : "";
      return;
    }
    var row = appsMap[q];
    if (!row){
      var sug = [], k;
      for (k in appsMap){ if (k.indexOf(q) !== -1){ sug.push(appsMap[k]); if (sug.length >= 15) break; } }
      if (sug.length){
        var sh = '<div class="empty">\u0645\u0627 \u0644\u0642\u064a\u062a\u0634 \u0647\u0627\u0630 \u0627\u0644\u0631\u0642\u0645 \u0628\u0627\u0644\u0636\u0628\u0637. \u0648\u0627\u0634 \u0642\u0635\u062f\u062a \u0648\u0627\u062d\u062f \u0645\u0646 \u0647\u0627\u062f\u0648\u061f</div>';
        for (var s = 0; s < sug.length; s++){
          sh += '<button class="cat" type="button" style="margin:8px auto 0;display:block" onclick="window.__pickApp(\'' + esc(sug[s][0]) + '\')">' + esc(sug[s][0]) + ' \u00b7 ' + esc(sug[s][1]) + '</button>';
        }
        filesEl.innerHTML = sh;
        subEl.textContent = sug.length + " \u0646\u062a\u064a\u062c\u0629 \u0642\u0631\u064a\u0628\u0629";
        return;
      }
      filesEl.innerHTML = '<div class="empty">\u0645\u0627 \u0644\u0642\u064a\u062a\u0634 \u0627\u0644\u0623\u0628\u0644\u064a\u0643\u0627\u062a\u0648\u0631: \u00ab ' + esc(raw) + ' \u00bb</div>';
      subEl.textContent = "";
      return;
    }
    var idx = stockLookup();
    var html = '<div class="stockrow" style="border-left-color:#38bdf8"><div class="pn">' + esc(row[0]) + '</div>'
      + '<div class="meta"><span class="chip loc">' + esc(row[1] || "\u2014") + '</span></div></div>';
    var count = 0;
    for (var p = 0; p < PART_LABELS.length; p++){
      var label = PART_LABELS[p][0], ref = (row[PART_LABELS[p][1]] || "").trim();
      if (!ref) continue;
      count++;
      var found = findStock(ref);
      var st = found ? found.row : null;
      var loc = st ? (st[2] || "") : "";
      var qty = st ? (st[3] || "") : "";
      var chips = "";
      if (qty !== ""){
        var num = parseInt(String(qty).replace(/[^0-9-]/g, ""), 10);
        chips += isNaN(num) ? '<span class="chip loc">' + esc(qty) + '</span>'
          : (num > 0 ? '<span class="chip ok">\u0628\u0627\u0642\u064a ' + num + '</span>' : '<span class="chip out">0 \u00b7 \u0645\u0627 \u0643\u0627\u064a\u0646\u0634</span>');
      } else if (st){
        chips += '<span class="chip ok">\u0645\u062a\u0648\u0641\u0631 \u2713</span>';
      } else {
        chips += '<span class="chip out">\u0645\u0627 \u0643\u0627\u064a\u0646\u0634 \u0641\u0627\u0644\u0645\u062e\u0632\u0648\u0646</span>';
      }
      if (loc) chips += '<span class="chip loc">' + esc(loc) + '</span>';
      if (found && found.approx) chips += '<span class="chip loc">\u2248 ' + esc(st[0]) + '</span>';
      html += '<div class="stockrow"><div class="pn">' + esc(ref) + '</div>'
        + '<div class="ds">' + esc(label) + '</div>'
        + '<div class="meta">' + chips + '</div></div>';
    }
    if (!count) html += '<div class="empty">\u0647\u0627\u062f \u0627\u0644\u0623\u0628\u0644\u064a\u0643\u0627\u062a\u0648\u0631 \u0645\u0627 \u0639\u0646\u062f\u0648 \u062d\u062a\u0649 \u0642\u0637\u0639\u0629 \u0645\u0633\u062c\u0644\u0629.</div>';
    filesEl.innerHTML = html;
    subEl.textContent = count + " \u0642\u0637\u0639\u0629";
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
    if (ev.target.closest("#openApps")){ openApps(); return; }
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
    if (mode === "apps"){ closeApps(); try { history.replaceState(null, "", location.pathname); } catch (e) {} return; }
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
    t = setTimeout(function(){ if (mode === "stock") renderStock(); else if (mode === "apps") renderApps(); else render(); }, 120);
  });
  clearEl.addEventListener("click", function(){
    qEl.value = ""; clearEl.classList.remove("on"); if (mode === "stock") renderStock(); else if (mode === "apps") renderApps(); else render(); qEl.focus();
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
            elif path == "/api/applicateurs":
                self._send(_APPS_BODY, "application/json; charset=utf-8", send_body, cache="public, max-age=600")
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
