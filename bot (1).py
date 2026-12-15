#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
بوت كتالوج الآلات على تلغرام - الواجهة الجديدة (Préparation).

البنية: القائمة الرئيسية ← Préparation ← الأقسام (اثنان في السطر) ← الآلات ← ملفات الآلة
تُرسل الملفات كمستندات حقيقية (PDF وغيرها) بعد تحميلها من Google Drive.

التشغيل:  python3 bot.py
الإعدادات: متغيرات البيئة BOT_TOKEN و ADMIN_CHAT_ID (أو config.json)
المنتجات: products.json
"""

import asyncio
import hashlib
import html
import io
import json
import logging
import logging.handlers
import os
import re
import shutil
import sys
import unicodedata
import warnings
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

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

    config.setdefault("shop_name", "متجر الآلات")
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
BTN_CONTACT = "تواصل معنا"
BTN_HELP = "ℹ️ مساعدة"
BTN_MENU = "Menu Principal"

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
        [[KeyboardButton(BTN_PREP)], [KeyboardButton(BTN_CONTACT)]],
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
        f"اضغط <b>{BTN_PREP}</b> لتصفح الأقسام، أو <b>{BTN_CONTACT}</b> للتواصل معنا."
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


async def text_search(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    text = (update.effective_message.text or "").strip()
    if not text:
        return
    await do_search(update, context, text)


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    config = get_config(context)
    lines = [
        "<b>كيف تستعمل البوت</b>",
        f"<b>{BTN_PREP}</b> - تصفح الأقسام ثم الآلات ثم ملفاتها.",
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

MENU_TEXTS = {BTN_PREP, BTN_CONTACT, BTN_MENU, BTN_HELP}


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
        if text == BTN_PREP:
            await show_categories(update, context)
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
    if text == BTN_PREP:
        await show_categories(update, context)
    elif text == BTN_MENU:
        await send_main_menu(update, context)
    elif text == BTN_HELP:
        await help_command(update, context)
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
                + "|".join(re.escape(b) for b in (BTN_PREP, BTN_MENU, BTN_HELP))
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
