#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
بوت كتالوج بسيط على تلغرام - يعرض المنتجات بالصور والأسعار مع بحث وتواصل مع البائع.

التشغيل:  python3 bot.py
الإعدادات في config.json · المنتجات في products.json
"""

import hashlib
import html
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
from typing import Any, Dict, List, Optional

from telegram import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
    Update,
)
from telegram.constants import ParseMode
from telegram.error import Conflict, InvalidToken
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

# على الاستضافة (Railway وغيرها) تُعطى المسارات عبر متغيرات البيئة،
# وعلى الراسبيري تعمل القيم الافتراضية كما هي.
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

# تحذير معروف من python-telegram-bot بخصوص ConversationHandler مع الأزرار.
# لا يعني مشكلة، نخفيه حتى تبقى شاشة التشغيل نظيفة.
warnings.filterwarnings("ignore", message=".*per_message=False.*")
log = logging.getLogger("catalog-bot")


# ---------------------------------------------------------------------------
# الإعدادات
# ---------------------------------------------------------------------------
def _env(name: str) -> str:
    """قيمة متغير بيئة نظيفة (فارغ إذا لم يوجد)."""
    return str(os.environ.get(name, "") or "").strip()


def load_config() -> Dict[str, Any]:
    """الإعدادات: متغيرات البيئة أولا (BOT_TOKEN و ADMIN_CHAT_ID)، ثم config.json.

    على Railway يكفي المتغيران، ولا حاجة لوجود config.json أبدا.
    على الراسبيري يعمل كل شيء من الملف كما كان.
    """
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
    """ينظف قائمة ملفات المنتج: [{"title": "...", "url": "..."}]."""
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


def price_line(product: Dict[str, Any], currency: str) -> str:
    """سطر السعر. فارغ إذا لم يكن للمنتج سعر (لا نعرض أي سطر)."""
    price = str(product.get("price", "") or "").strip()
    if not price:
        return ""
    if re.search(r"[\d]", price) and currency and currency not in price:
        return f"السعر: {price} {currency}"
    return f"السعر: {price}"


def item_caption(product: Dict[str, Any], currency: str) -> str:
    parts = [f"<b>{esc(product.get('name'))}</b>"]
    price = price_line(product, currency)
    if price:
        parts.append(price)
    desc = str(product.get("description", "") or "").strip()
    if desc:
        parts.append(esc(desc))
    docs = product.get("docs") or []
    if docs:
        parts.append(f"📄 الملفات: {len(docs)}")
    cat = str(product.get("category", "") or "").strip()
    if cat:
        parts.append(f"<i>التصنيف: {esc(cat)}</i>")
    return "\n\n".join(parts)


def item_button_label(product: Dict[str, Any]) -> str:
    """اسم المنتج، ومع السعر فقط إذا كان له سعر."""
    label = short_name(product)
    price = str(product.get("price", "") or "").strip()
    docs = len(product.get("docs") or [])
    extra = []
    if price:
        extra.append(price)
    if docs:
        extra.append(f"📄 {docs}")
    return f"{label} - {' · '.join(extra)}" if extra else label


def short_name(product: Dict[str, Any], limit: int = 26) -> str:
    name = str(product.get("name", "بدون اسم")).strip()
    return name if len(name) <= limit else name[: limit - 1] + "…"


def main_menu_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        [
            [KeyboardButton(BTN_CATALOG)],
            [KeyboardButton(BTN_SEARCH), KeyboardButton(BTN_CONTACT)],
            [KeyboardButton(BTN_HELP)],
        ],
        resize_keyboard=True,
        is_persistent=True,
    )


BTN_CATALOG = "🛒 الكتالوج"
BTN_SEARCH = "🔍 بحث"
BTN_CONTACT = "📞 تواصل معنا"
BTN_HELP = "ℹ️ مساعدة"

MENU_BUTTONS = [BTN_CATALOG, BTN_SEARCH, BTN_CONTACT, BTN_HELP]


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
# واجهة الكتالوج
# ---------------------------------------------------------------------------
def welcome_text(config: Dict[str, Any], store: Store) -> str:
    return (
        f"أهلا بك في <b>{esc(config.get('shop_name'))}</b> 👋\n\n"
        f"عندنا {len(store.all())} منتج في {len(store.categories())} تصنيف.\n"
        "اختر من القائمة تحت: الكتالوج للتصفح، أو بحث للوصول لمنتج بسرعة."
    )


def categories_keyboard(store: Store) -> InlineKeyboardMarkup:
    rows = []
    for idx, cat in enumerate(store.categories()):
        count = len(store.in_category(cat))
        rows.append([InlineKeyboardButton(f"{cat} ({count})", callback_data=f"c:{idx}")])
    if not rows:
        rows.append([InlineKeyboardButton("لا توجد منتجات بعد", callback_data="noop")])
    return InlineKeyboardMarkup(rows)


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    config = get_config(context)
    store = get_store(context)
    await update.effective_message.reply_text(
        welcome_text(config, store),
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu_keyboard(),
    )
    await show_categories(update, context)


async def show_categories(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    store = get_store(context)
    text = "اختر تصنيفا 👇" if store.all() else "الكتالوج فارغ حاليا. أضف منتجات من لوحة البائع."
    markup = categories_keyboard(store)
    if update.callback_query:
        try:
            await update.callback_query.edit_message_text(text, reply_markup=markup)
            await update.callback_query.answer()
            return
        except Exception:  # الرسالة السابقة كانت صورة مثلا
            await update.callback_query.answer()
    await update.effective_message.reply_text(text, reply_markup=markup)


async def show_category(update: Update, context: ContextTypes.DEFAULT_TYPE, index: int) -> None:
    query = update.callback_query
    store = get_store(context)
    cats = store.categories()
    if index < 0 or index >= len(cats):
        await query.answer("القائمة تغيرت، افتح الكتالوج من جديد.", show_alert=True)
        return
    cat = cats[index]
    items = store.in_category(cat)
    rows = [
        [InlineKeyboardButton(item_button_label(p), callback_data=f"p:{id_key(p['id'])}:{index}")]
        for p in items
    ]
    rows.append([InlineKeyboardButton("⬅️ رجوع للتصنيفات", callback_data="home")])
    text = f"<b>{esc(cat)}</b>\n{len(items)} منتج. اضغط على منتج لعرض صورته وتفاصيله."
    await query.answer()
    try:
        await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(rows))
    except Exception:
        await query.message.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(rows))


DOCS_PER_PAGE = 8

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


def docs_pages(product: Dict[str, Any]) -> int:
    total = len(product.get("docs") or [])
    return max(1, (total + DOCS_PER_PAGE - 1) // DOCS_PER_PAGE)


def item_markup(product: Dict[str, Any], back_index: Optional[int] = None, page: int = 0) -> InlineKeyboardMarkup:
    """أزرار بطاقة المنتج: ملفات PDF/الجداول كأزرار روابط، ثم التواصل والرجوع."""
    docs = product.get("docs") or []
    pages = docs_pages(product)
    page = max(0, min(page, pages - 1))
    back_token = "" if back_index is None else str(back_index)

    rows: List[List[InlineKeyboardButton]] = []
    if docs:
        chunk = docs[page * DOCS_PER_PAGE : (page + 1) * DOCS_PER_PAGE]
        for doc in chunk:
            icon = DOC_ICONS.get(str(doc.get("ext", "")).lower(), "📄")
            rows.append([InlineKeyboardButton(f"{icon} {doc['title']}", url=doc["url"])])
        if pages > 1:
            nav: List[InlineKeyboardButton] = []
            if page > 0:
                nav.append(
                    InlineKeyboardButton(
                        "⬅️ السابق", callback_data=f"d:{id_key(product['id'])}:{page - 1}:{back_token}"
                    )
                )
            if page < pages - 1:
                nav.append(
                    InlineKeyboardButton(
                        f"📄 المزيد ({page + 1}/{pages})",
                        callback_data=f"d:{id_key(product['id'])}:{page + 1}:{back_token}",
                    )
                )
            if nav:
                rows.append(nav)

    folder = str(product.get("folder", "") or "").strip()
    if folder:
        rows.append([InlineKeyboardButton("📂 كل الملفات في المجلد", url=folder)])

    rows.append([InlineKeyboardButton("📞 تواصل معنا", callback_data=f"ask:{id_key(product['id'])}")])
    back_cb = f"c:{back_index}" if back_index is not None else "home"
    rows.append([InlineKeyboardButton("⬅️ رجوع", callback_data=back_cb)])
    return InlineKeyboardMarkup(rows)


async def send_item_card(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
    product: Dict[str, Any],
    back_index: Optional[int] = None,
    page: int = 0,
) -> None:
    """يرسل بطاقة المنتج: صورة + اسم + وصف + سعر + ملفات + زر التواصل."""
    config = get_config(context)
    currency = config.get("currency", "درهم")
    caption = item_caption(product, currency)
    markup = item_markup(product, back_index, page)

    image = str(product.get("image", "") or "").strip()
    chat_id = update.effective_chat.id
    message = update.callback_query.message if update.callback_query else update.effective_message
    bot = context.bot

    async def fallback_text() -> None:
        await message.reply_text(caption, parse_mode=ParseMode.HTML, reply_markup=markup, disable_web_page_preview=True)

    if not image:
        await fallback_text()
        return

    try:
        if image.startswith(("http://", "https://")):
            await bot.send_photo(chat_id, photo=image, caption=caption, parse_mode=ParseMode.HTML, reply_markup=markup)
        elif "/" in image or image.endswith((".jpg", ".jpeg", ".png", ".webp")):
            path = Path(image) if Path(image).is_absolute() else BASE_DIR / image
            with path.open("rb") as photo_file:
                await bot.send_photo(chat_id, photo=photo_file, caption=caption, parse_mode=ParseMode.HTML, reply_markup=markup)
        else:  # file_id من تلغرام
            await bot.send_photo(chat_id, photo=image, caption=caption, parse_mode=ParseMode.HTML, reply_markup=markup)
    except Exception as exc:
        log.warning("تعذر إرسال صورة المنتج %s: %s", product.get("id"), exc)
        await fallback_text()


async def item_card_router(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """p:<id>:<back_index>  أو  p:<id>"""
    query = update.callback_query
    await query.answer()
    parts = (query.data or "").split(":")
    product = get_store(context).get(parts[1]) if len(parts) > 1 else None
    if not product:
        await query.message.reply_text("هذا المنتج لم يعد موجودا.")
        return
    back_index = int(parts[2]) if len(parts) > 2 and parts[2].isdigit() else None
    await send_item_card(update, context, product, back_index)


async def docs_page(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """تبديل صفحة الملفات على نفس البطاقة (المزيد / السابق)."""
    query = update.callback_query
    parts = (query.data or "").split(":")
    product_id = parts[1] if len(parts) > 1 else ""
    try:
        page = int(parts[2])
    except (IndexError, ValueError):
        page = 0
    back_token = parts[3] if len(parts) > 3 else ""

    product = get_store(context).get(product_id)
    if not product:
        await query.answer("هذا المنتج لم يعد موجودا.", show_alert=True)
        return
    await query.answer()
    back_index = int(back_token) if back_token.isdigit() else None
    markup = item_markup(product, back_index, page)
    try:
        await query.edit_message_reply_markup(reply_markup=markup)
    except Exception as exc:
        log.info("تعذر تحديث أزرار الملفات (%s)، سأرسل البطاقة من جديد.", exc)
        await send_item_card(update, context, product, back_index, page)


async def button_router(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    data = query.data or ""
    if data == "noop":
        await query.answer()
        return
    if data == "home":
        await show_categories(update, context)
        return
    if data.startswith("c:"):
        await show_category(update, context, int(data.split(":", 1)[1] or 0))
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
            f"لم أجد أي منتج فيه «{query_text}».\n"
            "جرب كلمة أقصر، أو تصفح الكتالوج من القائمة تحت."
        )
        return
    if len(hits) <= 3:
        await message.reply_text(f"وجدت {len(hits)} منتج:", reply_markup=main_menu_keyboard())
        for product in hits:
            await send_item_card(update, context, product)
        return
    rows = [[InlineKeyboardButton(short_name(p), callback_data=f"p:{id_key(p['id'])}")] for p in hits[:20]]
    await message.reply_text(
        f"وجدت {len(hits)} منتج. اختر واحدا:",
        reply_markup=InlineKeyboardMarkup(rows),
    )


async def search_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    text = " ".join(context.args).strip() if context.args else ""
    if not text:
        await update.effective_message.reply_text(
            "اكتب اسم المنتج الذي تبحث عنه، مثال:\n/search compressor\n\n"
            "أو اكتب الاسم مباشرة هنا بدون الأمر."
        )
        return
    await do_search(update, context, text)


async def text_search(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await do_search(update, context, update.effective_message.text or "")


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    config = get_config(context)
    lines = [
        "<b>كيف تستعمل البوت</b>",
        f"{BTN_CATALOG} - تصفح المنتجات حسب التصنيف.",
        f"{BTN_SEARCH} - ابحث باسم المنتج، أو اكتب الاسم مباشرة.",
        f"{BTN_CONTACT} - أرسل سؤالك للبائع.",
        "/start - إعادة القائمة من البداية.",
    ]
    if is_admin(update, config):
        lines += [
            "",
            "<b>لوحة البائع</b>",
            "/addproduct - إضافة منتج جديد.",
            "/delproduct - حذف منتج.",
            "/myid - يظهر رقم محادثتك (لـ admin_chat_id).",
            "/export - يرسل لك ملف products.json (نسخة احتياطية).",
        ]
    await update.effective_message.reply_text(
        "\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=main_menu_keyboard()
    )


async def myid(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat = update.effective_chat
    user = update.effective_user
    lines = [f"رقم هذه المحادثة (chat_id): <code>{chat.id}</code>"]
    if user:
        lines.append(f"رقم حسابك (user_id): <code>{user.id}</code>")
        if user.username:
            lines.append(f"معرفك: @{esc(user.username)}")
    await update.effective_message.reply_text("\n".join(lines), parse_mode=ParseMode.HTML)


async def export_products(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """يرسل ملف المنتجات للبائع (نسخة احتياطية، أو لنقلها إلى GitHub)."""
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
            )
    except Exception as exc:
        log.error("تعذر إرسال ملف المنتجات: %s", exc)
        await update.effective_message.reply_text("تعذر إرسال الملف. حاول مرة أخرى.")


# ---------------------------------------------------------------------------
# التواصل مع البائع
# ---------------------------------------------------------------------------
(ASK_MESSAGE,) = range(1)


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
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("❌ إلغاء", callback_data="ask_cancel")]]),
    )
    return ASK_MESSAGE


async def ask_receive(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    config = get_config(context)
    message = update.effective_message
    user = update.effective_user
    text = (message.text or "").strip()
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
        lines.append(f"📦 المنتج: {esc(product_name)}")
    lines += ["", "💬 <b>الرسالة:</b>", esc(text), "", f'للرد مباشرة: <a href="tg://user?id={user.id}">افتح محادثة العميل</a>']
    admin_text = "\n".join(lines)

    sent = False
    try:
        await context.bot.send_message(config["admin_chat_id"], admin_text, parse_mode=ParseMode.HTML)
        sent = True
    except Exception as exc:
        log.error("تعذر إرسال رسالة العميل للبائع: %s", exc)
    if message.text and len(message.text) > 3500:
        await message.reply_text("رسالتك طويلة، سأرسلها كما هي.")

    if sent:
        await message.reply_text(
            "✅ وصلت رسالتك إلى البائع، وسيتواصل معك قريبا. شكرا لك!",
            reply_markup=main_menu_keyboard(),
        )
    else:
        await message.reply_text(
            "⚠️ لم أتمكن من إيصال رسالتك الآن. تحقق أن البائع ضبط admin_chat_id بشكل صحيح، أو حاول بعد قليل.",
            reply_markup=main_menu_keyboard(),
        )
    context.user_data.pop("ask_product", None)
    return ConversationHandler.END


async def ask_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    if update.callback_query:
        await update.callback_query.answer()
        await update.callback_query.message.reply_text("تم الإلغاء.", reply_markup=main_menu_keyboard())
    else:
        await update.effective_message.reply_text("تم الإلغاء.", reply_markup=main_menu_keyboard())
    context.user_data.pop("ask_product", None)
    return ConversationHandler.END


# ---------------------------------------------------------------------------
# لوحة البائع: إضافة وحذف المنتجات
# ---------------------------------------------------------------------------
NAME, CATEGORY, PRICE, DESC, PHOTO, CONFIRM = range(1, 7)


async def add_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    if not is_admin(update, get_config(context)):
        await deny(update)
        return ConversationHandler.END
    context.user_data["new"] = {}
    await update.effective_message.reply_text(
        "➕ <b>منتج جديد</b>\n\nالخطوة 1 من 5: اكتب <b>اسم</b> المنتج.\n"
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
    cats = get_store(context).categories()
    hint = ("التصنيفات الموجودة: " + "، ".join(cats)) if cats else "لا توجد تصنيفات بعد."
    await update.effective_message.reply_text(
        f"الخطوة 2 من 5: اكتب <b>التصنيف</b> (مثال: ضواغط، مضخات، أدوات).\n{hint}",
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
        "الخطوة 5 من 5: أرسل <b>صورة</b> المنتج.\n"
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
        "تمام.\n\nالخطوة 5 من 5: أرسل <b>صورة</b> المنتج، أو رابط صورة، أو /skip.",
        parse_mode=ParseMode.HTML,
    )
    return PHOTO


async def skip_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data.setdefault("new", {})["image"] = ""
    return await add_show_confirm(update, context)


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
        f"✅ تم حفظ المنتج «{saved['name']}».\nسيظهر للعملاء في الكتالوج مباشرة.",
        reply_markup=main_menu_keyboard(),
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
        await update.effective_message.reply_text("لا توجد منتجات لحذفها.")
        return
    rows = [
        [InlineKeyboardButton(f"❌ {short_name(p, 34)}", callback_data=f"del:{id_key(p['id'])}")]
        for p in store.all()
    ]
    await update.effective_message.reply_text(
        "اختر المنتج الذي تريد حذفه:", reply_markup=InlineKeyboardMarkup(rows)
    )


async def del_confirm(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer()
    if not is_admin(update, get_config(context)):
        await deny(update)
        return
    product = get_store(context).get(query.data.split(":", 1)[1])
    if not product:
        await query.message.reply_text("هذا المنتج غير موجود أصلا.")
        return
    await query.message.reply_text(
        f"تأكيد حذف «{product['name']}»؟",
        reply_markup=InlineKeyboardMarkup(
            [
                [
                    InlineKeyboardButton("نعم، احذفه", callback_data=f"delok:{id_key(product['id'])}"),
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
        await query.message.reply_text(f"🗑️ تم حذف «{name}».")
    else:
        await query.message.reply_text("لم أجد المنتج، ربما حُذف من قبل.")


async def del_no(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.callback_query.answer()
    await update.callback_query.message.reply_text("تمام، لم أحذف شيئا.")


# ---------------------------------------------------------------------------
# توجيه أزرار القائمة
# ---------------------------------------------------------------------------
async def menu_router(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    text = (update.effective_message.text or "").strip()
    if text == BTN_CATALOG:
        await show_categories(update, context)
    elif text == BTN_SEARCH:
        await update.effective_message.reply_text(
            "اكتب اسم المنتج الذي تبحث عنه في الرسالة التالية.", reply_markup=main_menu_keyboard()
        )
    elif text == BTN_HELP:
        await help_command(update, context)


# ---------------------------------------------------------------------------
# تجميع البوت
# ---------------------------------------------------------------------------
async def on_error(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    log.error("خطأ غير متوقع: %s", context.error, exc_info=context.error)
    try:
        if isinstance(update, Update) and update.effective_message:
            await update.effective_message.reply_text(
                "حدث خطأ غير متوقع. حاول مرة أخرى أو اكتب /start."
            )
    except Exception:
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
    application.add_handler(CallbackQueryHandler(item_card_router, pattern=r"^p:"))
    application.add_handler(CallbackQueryHandler(docs_page, pattern=r"^d:"))
    application.add_handler(CallbackQueryHandler(button_router))
    application.add_handler(
        MessageHandler(
            filters.Regex(
                "^(?:"
                + "|".join(re.escape(b) for b in (BTN_CATALOG, BTN_SEARCH, BTN_HELP))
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
        "بدء %s - %d منتج في %d تصنيف. البائع: %s",
        config.get("shop_name"),
        len(store.all()),
        len(store.categories()),
        config.get("admin_chat_id"),
    )
    application = build_application(config, store)
    log.info("البوت يعمل الآن. (للإيقاف: Ctrl+C، أو أوقف الخدمة من لوحة الاستضافة)")
    try:
        application.run_polling(allowed_updates=Update.ALL_TYPES, drop_pending_updates=True)
    except InvalidToken:
        log.error(
            "الرمز (bot_token) غير صحيح. افتح config.json وتأكد أنك لصقت الرمز كاملا "
            "من BotFather، بدون فراغات وبدون علامات تنصيص.\n"
            "إذا كنت على Railway، راجع المتغير BOT_TOKEN في تبويب Variables."
        )
        raise SystemExit(1)
    except Conflict:
        log.error(
            "البوت يعمل في نسخة أخرى بنفس الرمز.\n"
            "أوقف النسخة القديمة أولا: systemctl stop catalog-bot  أو اخرج من screen، ثم أعد التشغيل."
        )
        raise SystemExit(1)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log.info("تم إيقاف البوت.")
