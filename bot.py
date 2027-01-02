#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# v63: لافتات الأقسام الثابتة (Préparation، La coupe، Formation، المخزون...)
#      كتبع لغة الواجهة فـ كل بلاصة كتبان فيها: بطاقات المجلدات،
#      الخبز، العنوان، وصناديق Équipe. أسماء مجلدات Drive والمفاتيح
#      الداخلية ما تبدلاتش (العرض فقط).
# v62: سجل كل مستعمل: البحث اللي دار والملفات/الصفحات اللي حل، فـ ملف
#      صغير حدا ملف المستخدمين، خاص بيه وحدو، وكيتصفى بالصلاحيات
#      (اللي ما بقاش كيشوفو ما كيبانش وما كيتحلش من السجل).
# v61: مبدل اللغة (FR / EN / AR) فـ الواجهة كاملة: الفرنسية هي الافتراضية، العربية
#      من اليمين للشمال (التخطيط معكوس)، والاختيار كيتسجل فـ الجهاز. أسماء القطع
#      والآلات من الكاتالوج ما كتترجمش (غير الواجهة). زائد: زر الرجوع ولّى واضح
#      ومكتوب، والوضع الليلي/النهاري أوتوماتيكي (تفضيل الجهاز وإلا الساعة المحلية)
#      مع زر تبديل. وسمّينا التطبيق فـ الويب «Spare» (تلغرام بقى بحالو).
# v37: تسجيل دخول للويب (اسم + كود قصير)، جلسة 30 يوما، /staff و /online للمدير.
# v37.1: البحث بالذكاء الاصطناعي: مهلة أطول مع إعادة محاولة، رجوع تلقائي للـ AI، قاموس ورشة.
# v38: الاسم فـ الدخول بلا نقط ولا شرطات ولا مسافات (والاسم المكرر كيفشل)، صفحة «الكود ديالي» (/me)، الكود من 3 أرقام.
# v39: حفظ لائحة المستخدمين فـ ملف محلي (USERS_PATH) كبديل لـ Drive، كتابة ذرية، وكيتقرا قبل USERS_JSON.
# v40: قبول Origin: null (تطبيق WebView) فـ /me/code و /staff/* — كان كيرجع Accès refusé.
# v41: رابط «الكود ديالي» والصفحة وليو «Changer le code» بالفرنسية.
# v42: صلاحيات الأقسام لكل شخص: كل واحد كيشوف غير الأقسام المسموحة ليه
#      (الكتالوج، البحث، المخزون، الأبليكاتور، السيل). المدير كيشوف الكل.
# v43: صفحة Équipe: صناديق الأقسام مرتبطة بـ «Toutes les sections» (JS)،
#      والأقسام الفردية كتربح على «all» فـ الخادم، باش ما يبقاش تناقض.
# v44: حجب ملفات بعينها: المدير كيخبي ملف من الكتالوج، وكيبان غير ليه هو
#      (بعلامة «masqué»). كيتخبى من اللوائح، البحث، جواب الـ AI، والرابط المباشر.
# v45: صفحة Équipe: خانة بحث فـ الراس كتصفي اللائحة كيما كتكتب (الاسم ولا الكود)،
#      مع عدّاد «X sur N». كل فورم كيصيفط الاسم المخفي، إذن التصفية ما كتخلطش.
# v46: تحميل ملفات تلغرام بحساب الخدمة (_fetch_cached عبر _sa_download) قبل الرابط العمومي،
#      حيت الروابط العمومية تسدات فـ Drive. وإلا رجع للطريقة القديمة كاحتياط.
# v47: نقطة تشخيص مؤقتة /diag-<token> باش نشوفو علاش حساب الخدمة ما كيقراش Drive.
# v48: نفس النقطة ولكن كتجرب حتى سرد الكتالوج وتنزيل ملف، باش نتحققو بلا ما نجربو فـ التيليفون.
# v49: قسم Prévention للمدير فقط (ويب + تلغرام): قراءة planning préventif من Excel فـ Drive
#      (xlsx بالمعيار وحدو)، الأصفر = plan préventif والأخضر = Arrêts (fériés)، مع تواريخ كل أسبوع.
# v57: صفحة الكاتالوج بالتصويرة ديال الـ PDF (الدياجرام) ماشي النص: /pg/ كيرجع PNG
#      والريفيرونس عليه مربع، زووم وتنقّل، وزر «النص» للعرض القديم. نتائج الريفيرونس
#      غير اللي فيهم التطابق الكامل، بحد 12، والنسخ المكررة كتتجمع.
# v58: البحث بالتصويرة: زر 📷 فـ خانة البحث، وPOST /api/photo كيقرا التصويرة بـ Gemini
#      (الأرقام/المراجع + نوع القطعة)، والمراجع كيدوزو فـ نفس محرك البحث ديال الريفيرونس.
#      إلا ما كان حتى ريفيرونس: المستعمل كيختار الماكينة وكيبان ليه غير قطع داك النوع
#      اللي كاينة فـ الكاتالوج. التصويرة فـ الذاكرة غير: ما كتكتبش فـ القرص.
# v50: Prévention ولّى قسم بحال باقي الأقسام: كيتعطى من صفحة Équipe (خانة Prévention)،
#      والمدير كيشوفو دائما. اللي عندو القسم كيشوف آلات جميع التقنيين. تلغرام بقى للمدير وحدو.
# v34: بحث في نص جميع كتالوجات Drive (فهرس search_index.json.gz بجانب هذا الملف)
#      + طبقة ذكاء اصطناعي اختيارية عبر GEMINI_API_KEY.
"""
بوت كتالوج الآلات على تلغرام - الواجهة الجديدة (Préparation).

البنية: القائمة الرئيسية ← Préparation ← الأقسام (اثنان في السطر) ← الآلات ← ملفات الآلة
تُرسل الملفات كمستندات حقيقية (PDF وغيرها) بعد تحميلها من Google Drive.

التشغيل:  python3 bot.py
الإعدادات: متغيرات البيئة BOT_TOKEN و ADMIN_CHAT_ID (أو config.json)
المنتجات: products.json

كتالوج الويب: نفس الخدمة تفتح صفحة هاتف على $PORT (افتراضيا 8080) في خيط مستقل،
بدون أي تأثير على البوت. إيقافها: WEB_CATALOG=0

الدخول للويب (v37): كل صفحة تتطلب الاسم والكود.
  USERS_FILE_NAME  اسم ملف المستخدمين في مجلد الكتالوج على Drive (الافتراضي _users.json)
  USERS_JSON    قائمة أولية (تُستعمل مرة وحدة إذا ما كانش الملف فـ Drive)
  ADMIN_CODE    كود المدير وحده، إذا لم يكن USERS_JSON مضبوطا
  ADMIN_NAME    اسم المدير (اختياري، الافتراضي Admin)
  SESSION_SECRET مفتاح توقيع الجلسة (اختياري: يُشتق من المتغيرات إن غاب)
  SUPPORT_WHATSAPP رقم واتساب الدعم (الافتراضي +212665797208)
  SUPPORT_HOURS   ساعات الدعم بتوقيت المغرب (الافتراضي 08:00-18:00)
"""

import asyncio
import base64
import csv
import gzip
import hashlib
import hmac
import html
import io
import json
import logging
import logging.handlers
import math
import os
import re
import shutil
import struct
import sys
import threading
import time
import unicodedata
import warnings
import xml.etree.ElementTree as ET
import zipfile
import zlib
from array import array
from collections import Counter, OrderedDict, defaultdict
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

# قاموس الورشة: الكلمات العربية/الدارجة -> الفرنسية/الإنجليزية المستعملة في الملفات.
# زيد الكلمات اللي كتسمعها من العمال هنا، وحدة فالسطر: "الكلمة": "المقابل".
WORKSHOP_GLOSSARY = {
    "رولمان": "roulement",
    "رولمن": "roulement",
    "رولمة": "roulement",
    "نبدل": "changement",
    "كابل": "câble",
    "بلاصة": "plaquette",
    "بلايص": "plaquette",
    "حزام": "courroie",
    "شفرة": "lame",
    "بومبة": "pompe",
    "مضخة": "pompe",
    "موتور": "moteur",
    "محرك": "moteur",
    "فيرو": "fil",
    "بوتون": "bouton",
    "فوسيبل": "fusible",
}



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
BTN_PREV = "🗓️ Prévention"
STOCK_Q = 20

# أقسام الكتالوج الكبرى في الويب (Préparation الآن، ثم La coupe وFormation).
# كل آلة تنتمي لقسم عبر المفتاح "section" في products.json، والافتراضي Préparation.
SECTION_ORDER = ["Préparation", "La coupe", "Formation"]
SECTION_DEFAULT = BTN_PREP

# v42: صلاحيات الأقسام لكل شخص.
# مفتاح القسم = اسم مجلد المستوى الأول فـ Drive كما هو (Préparation، La coupe،
# Formation، وأي مجلد آخر كيبان فـ الجذر)، ولا مفاتيح البطاقات: stock / apps / seal / search.
SEC_STOCK = "stock"
SEC_APPS = "apps"
SEC_SEAL = "seal"
SEC_SEARCH = "search"
# v50: Prévention قسم بحال الباقي (كيتعطى من Équipe).
SEC_PREV = "prevention"
# v53: Down time (تحليل التوقفات) قسم بحال الباقي.
SEC_DT = "downtime"
FEATURE_SECTIONS: List[Tuple[str, str, str]] = [
    (SEC_STOCK, "Gestion de stock", "المخزون"),
    (SEC_APPS, "Applicateur", "الأبليكاتور"),
    (SEC_SEAL, "Accessoires seal", "أكسسوارات السيل"),
    (SEC_SEARCH, "Recherche IA", "البحث بالذكاء الاصطناعي"),
    (SEC_PREV, "Prévention", "الصيانة الوقائية"),
    (SEC_DT, "Down time", "تحليل التوقفات"),
]


def _sec_key(name: Any) -> str:
    """مفتاح مقارنة: بلا مسافات زايدة وبلا فرق فـ الحروف الكبيرة."""
    return " ".join(str(name or "").split()).casefold()


def _norm_sections(value: Any) -> Optional[List[str]]:
    """None = كل الأقسام (سجل قديم قبل ما يحدد المدير). لائحة = هادوك فقط.

    v42: الغياب أو null كيفسرو «الكل»، باش ما يتقفل حتى واحد ملي كيترفع التحديث.
    """
    if value is None:
        return None
    if isinstance(value, str):
        value = [value]
    if not isinstance(value, (list, tuple)):
        return None
    out: List[str] = []
    seen = set()
    for item in value:
        key = " ".join(str(item or "").split())[:60]
        low = key.casefold()
        if key and low not in seen:
            seen.add(low)
            out.append(key)
        if len(out) >= 30:
            break
    return out


def _root_folder_names() -> List[str]:
    """أسماء مجلدات الجذر فـ Drive (= أقسام الكتالوج). فشل الشبكة = لائحة خاوية."""
    try:
        data = drive_children(DRIVE_ROOT_ID)
    except Exception:  # noqa: BLE001 - /staff ما كيسقطش
        return []
    return [str(f.get("name") or "") for f in (data.get("folders") or []) if f.get("name")]


def catalog_section_names(extra: Optional[List[str]] = None) -> List[str]:
    """أسماء أقسام الكتالوج: SECTION_ORDER أولا، ثم أي مجلد آخر فـ الجذر."""
    names: List[str] = []
    for name in list(SECTION_ORDER) + list(extra or []):
        key = _sec_key(name)
        if key and all(_sec_key(n) != key for n in names):
            names.append(" ".join(str(name).split()))
    return names


def section_catalog() -> List[Tuple[str, str, str]]:
    """(المفتاح، الاسم بالفرنسية، الاسم بالعربية) لكل الأقسام: مجلدات + بطاقات."""
    rows: List[Tuple[str, str, str]] = [(n, n, "") for n in catalog_section_names(_root_folder_names())]
    return rows + list(FEATURE_SECTIONS)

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


def main_menu_keyboard(admin: bool = False) -> ReplyKeyboardMarkup:
    """القائمة الرئيسية: Préparation ثم تواصل معنا (تبقى ظاهرة دائما).

    v49: زر Prévention كيبان غير للمدير.
    """
    rows: List[List[KeyboardButton]] = [
        [KeyboardButton(BTN_CATALOG)],
        [KeyboardButton(BTN_STOCK)],
    ]
    if admin:
        rows.append([KeyboardButton(BTN_PREV)])
    rows.append([KeyboardButton(BTN_CONTACT)])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True, is_persistent=True)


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


def _sa_fetch(fid: str, ext: str, max_bytes: int = MAX_FILE_BYTES) -> Tuple[Optional[bytes], str]:
    """تحميل ملف Drive بحساب الخدمة (بلا رابط عمومي). يرجع (البيانات، رسالة الخطأ)."""
    try:
        resp = _sa_download(fid, ext)
    except Exception as exc:  # noqa: BLE001
        return None, "SA: %s: %s" % (type(exc).__name__, str(exc)[:80])
    try:
        length = (resp.headers.get("content-length") or "").strip()
        if length.isdigit() and int(length) > max_bytes:
            return None, "الحجم %d ميغا أكبر من حد تلغرام" % (int(length) // (1024 * 1024))
        buf = bytearray()
        for chunk in resp.iter_content(256 * 1024):
            if not chunk:
                continue
            buf.extend(chunk)
            if len(buf) > max_bytes:
                return None, "الحجم أكبر من حد تلغرام"
        if not buf:
            return None, "الملف فارغ"
        return bytes(buf), ""
    except Exception as exc:  # noqa: BLE001
        return None, "SA: %s: %s" % (type(exc).__name__, str(exc)[:80])
    finally:
        try:
            resp.close()
        except Exception:  # noqa: BLE001
            pass


def _fetch_cached(doc: Dict[str, Any]) -> Tuple[Optional[bytes], str]:
    """تحميل مع ذاكرة مؤقتة صغيرة حتى لا ننزل نفس الملف مرتين.

    v46: الأول بحساب الخدمة (Drive ولا ماشي عمومي)، ومن بعد الطريقة العمومية كاحتياط.
    """
    url = str(doc.get("url"))
    if url in DOC_CACHE:
        return DOC_CACHE[url], ""
    data = None
    error = "تعذر التحميل"
    fid = drive_file_id(url)
    if fid and _sa_on():
        data, error = _sa_fetch(fid, doc_extension(doc))
        if data is None:
            log.warning("Drive SA: تعذر تحميل %s (%s) - سأستعمل التحميل العمومي", doc.get("title"), error)
    if data is None:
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
        reply_markup=main_menu_keyboard(_tg_admin(update, config)),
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
    application.add_handler(CommandHandler("prevention", plan_command))
    application.add_handler(CommandHandler("planning", plan_command))
    application.add_handler(MessageHandler(filters.Regex(f"^{re.escape(BTN_PREV)}$"), plan_command))
    application.add_handler(CallbackQueryHandler(plan_callback, pattern=r"^pv:"))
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
# v61: اسم التطبيق فـ الويب (البوت فـ تلغرام كيبقى بـ shop_name).
WEB_NAME = (_env("WEB_NAME") or "Spare").strip() or "Spare"

_WEB_META: Dict[str, Any] = {"name": WEB_NAME, "server": None}
_WEB_LOCK = threading.Lock()
_WEB_CACHE: Dict[str, Any] = {"key": None, "payload": None}
_ICON_CACHE: Dict[int, bytes] = {}

SERVICE_WORKER = """
const CACHE = "catalog-v12";
const SHELL = ["/manifest.webmanifest", "/icon-192.png", "/icon-512.png", "/icon.svg"];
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
    e.respondWith(fetch(req).then((r) => { if (r.ok && !r.redirected) { const cp = r.clone(); caches.open(CACHE).then((c) => c.put("/", cp)).catch(() => {}); } return r; }).catch(() => caches.match("/").then((hit) => hit || new Response("Hors ligne \u00b7 \u0628\u0644\u0627 \u0627\u062a\u0635\u0627\u0644", {status: 503, headers: {"Content-Type": "text/plain; charset=utf-8"}}))));
    return;
  }
  e.respondWith(caches.match(req).then((hit) => hit || fetch(req)));
});
"""


# ---------------------------------------------------------------------------
# v61: مبدل اللغة (FR / EN / AR) + الوضع الليلي (auto / light / dark)
#   - اللغة كتجي من كوكي "lang"، الافتراضي الفرنسية. العربية = dir="rtl".
#   - النصوص كلها فـ UI_STR: (français, english, العربية).
#   - نفس القاموس كيتصيفط للصفحة (ui_i18n_js) باش الـ JS يستعمل T("key").
#   - الوضع الليلي: كوكي "theme" (auto/light/dark). auto = تفضيل الجهاز، وإلا
#     الساعة المحلية (الليل 19:00-07:00). الكلاسيك كيتصيفط فـ <head> بلا فلاش.
# ---------------------------------------------------------------------------
WEB_LANGS: Tuple[str, ...] = ("fr", "en", "ar")
LANG_COOKIE = "lang"
THEME_COOKIE = "theme"
_LANG_TLS = threading.local()


def set_lang(lang: Any) -> str:
    """كيحفظ لغة الطلب فـ الخيط الحالي (كل طلب فـ خيط، ThreadingHTTPServer)."""
    value = str(lang or "").strip().lower()[:2]
    if value not in WEB_LANGS:
        value = "fr"
    _LANG_TLS.lang = value
    return value


def cur_lang() -> str:
    value = getattr(_LANG_TLS, "lang", "")
    return value if value in WEB_LANGS else "fr"


def lang_dir(lang: str = "") -> str:
    return "rtl" if (lang or cur_lang()) == "ar" else "ltr"


# (français, english, العربية) — الترتيب بحال WEB_LANGS
UI_STR: Dict[str, Tuple[str, str, str]] = {
    # ---- الهيكل: الراس، الأزرار، الرسائل العامة ----
    "back": ("Retour", "Back", "رجوع"),
    "loading": ("Chargement…", "Loading…", "التحميل…"),
    "retry": ("Réessayer", "Try again", "عاود المحاولة"),
    "offline": ("Hors ligne", "Offline", "بلا اتصال"),
    "sections": ("Sections", "Sections", "الأقسام"),
    "files": ("Fichiers", "Files", "الملفات"),
    "folders_aria": ("Dossiers", "Folders", "المجلدات"),
    "search_ph": ("Rechercher…", "Search…", "بحث…"),
    "search_aria": ("Rechercher", "Search", "بحث"),
    "cam_aria": ("Rechercher avec une photo", "Search with a photo", "بحث بالتصويرة"),
    "cam_title": ("Rechercher avec une photo", "Search with a photo", "بحث بالتصويرة"),
    "clear_aria": ("Effacer", "Clear", "مسح"),
    "noscript": ("Activez JavaScript pour voir le catalogue.",
                 "Turn on JavaScript to see the catalogue.",
                 "شعّل JavaScript باش تشوف الكاتالوج."),
    "foot": ("Catalogue interne · mis à jour automatiquement. "
             "Pour l'installer : Chrome ⋮ → « Ajouter à l'écran d'accueil ».",
             "Internal catalogue · updated automatically. "
             "To install it: Chrome ⋮ → \"Add to Home screen\".",
             "الكاتالوج الداخلي · كيتحدث بوحدو. "
             "باش تنصبو: Chrome ⋮ → « زيدو للشاشة الرئيسية »."),
    "lang_label": ("Langue", "Language", "اللغة"),
    "theme_label": ("Thème", "Theme", "المظهر"),
    "theme_auto": ("Thème automatique", "Automatic theme", "المظهر الأوتوماتيكي"),
    "theme_light": ("Thème clair", "Light theme", "مظهر نهار"),
    "theme_dark": ("Thème sombre", "Dark theme", "مظهر ليل"),
    "empty_result": ("Aucun résultat.", "No results.", "ما كاينش نتيجة."),
    "empty_folder": ("Ce dossier est vide.", "This folder is empty.", "هاد المجلد خاوي."),
    "no_section": ("Aucune section ne vous est ouverte. Demandez à l'administrateur.",
                   "No section is open for you. Ask the administrator.",
                   "ما كاين حتى قسم محلول ليك. طلب من المدير."),
    "folders_one": ("{n} dossier", "{n} folder", "{n} مجلد"),
    "folders_many": ("{n} dossiers", "{n} folders", "{n} مجلدات"),
    "files_one": ("{n} fichier", "{n} file", "{n} ملف"),
    "files_many": ("{n} fichiers", "{n} files", "{n} ملفات"),
    "hidden_chip": ("masqué", "hidden", "محجوب"),
    "hide": ("Masquer", "Hide", "حجب"),
    "show": ("Afficher", "Show", "بيّن"),
    "err_label": ("Erreur", "Error", "خطأ"),
    "near_pick": ("Ce numéro exact n'existe pas. Vouliez-vous l'un de ceux-ci ?",
                  "That exact number does not exist. Did you mean one of these?",
                  "ما لقيتش هاذ الرقم بالضبط. واش قصدت واحد من هادو؟"),
    "stock_label": ("Stock", "Stock", "المخزون"),
    "folder_load_err": ("Impossible de charger ce dossier. Vérifiez la connexion puis "
                        "réessayez.",
                        "Could not load this folder. Check the connection and try again.",
                        "تعذر تحميل هذا المجلد. تحقق من الاتصال ثم أعد المحاولة."),
    "search_mode_ph": ("Mot-clé, référence ou question…", "Keyword, reference or question…",
                       "كلمة، ريفيرونس ولا سؤال…"),
    "ph_pick_type": ("Choisissez la machine : les pièces de ce type ({type}) dans le catalogue",
                      "Choose the machine: parts of this type ({type}) in the catalogue",
                      "اختار الماكينة باش نوريك قطع {type} اللي كاينة فـ الكاتالوج"),

    # ---- كارتات الأقسام ----
    "card_stock": ("Gestion de stock", "Stock management", "تسيير المخزون"),
    "card_stock_sub": ("Référence, description, emplacement, quantité",
                       "Reference, description, location, quantity",
                       "المرجع، الوصف، البلاصة، الكمية"),
    "card_apps": ("Applicateur", "Applicator", "الأبليكاتور"),
    "card_apps_sub": ("Référence applicateur → les pièces qui vont avec",
                      "Applicator reference → the matching parts",
                      "رقم الأبليكاتور → القطع اللي كتخدم بيه"),
    "card_seal": ("Accessoires seal", "Seal accessories", "أكسسوارات السيل"),
    "card_seal_sub": ("Référence applicateur → l'accessoire (Komax / Schleuniger)",
                      "Applicator reference → the accessory (Komax / Schleuniger)",
                      "رقم الأبليكاتور → الأكسسوار (Komax / Schleuniger)"),
    "card_prev": ("Prévention", "Preventive plan", "الصيانة الوقائية"),
    "card_prev_sub": ("Maintenance préventive · machines de la semaine",
                      "Preventive maintenance · this week's machines",
                      "الصيانة الوقائية · آلات الأسبوع"),
    "card_dt": ("Down time", "Down time", "التوقفات"),
    "card_dt_sub": ("Analyse des arrêts · causes et équipements",
                    "Downtime analysis · causes and equipment",
                    "تحليل التوقفات · الأسباب والمعدات"),
    "card_search": ("Recherche IA dans les catalogues",
                    "AI search in the catalogues",
                    "بحث بالذكاء الاصطناعي فـ الكتالوجات"),
    "card_search_sub": ("Recherche dans le texte de tous les fichiers — références, "
                        "machines, procédures",
                        "Search the text of every file — references, machines, procedures",
                        "بحث في نص جميع الملفات — مراجع، آلات، إجراءات"),

    # ---- المخزون ----
    "stock_ph": ("Référence ou description…", "Reference or description…",
                 "المرجع ولا الوصف…"),
    "stock_hint": ("Entrez la référence de la pièce (par ex. 0037634) ou un mot de la "
                   "description : je vous donne l'emplacement et la quantité.",
                   "Enter the part reference (e.g. 0037634) or a word from the description: "
                   "I'll give you the location and the quantity.",
                   "كتب المرجع ديال القطعة (مثلا 0037634) ولا كلمة من الوصف، "
                   "وأنا نقول ليك البلاصة والكمية."),
    "stock_load_err": ("Impossible de charger le stock. Réessayez.",
                       "Could not load the stock. Try again.",
                       "تعذر تحميل المخزون. أعد المحاولة."),
    "stock_empty": ("Le stock est vide pour le moment.", "The stock is empty right now.",
                    "المخزون فارغ حاليا."),
    "stock_notfound": ("Absent du stock : « {q} »", "Not in stock: \"{q}\"",
                       "ما كاينش في المخزون: « {q} »"),
    "stock_total": ("{n} pièces en stock", "{n} parts in stock",
                    "{n} قطعة فالمخزون"),
    "stock_all": ("Toutes les pièces : {n} · faites défiler ou tapez pour chercher",
                  "All parts: {n} · scroll or type to search",
                  "كل القطع: {n} · سكرولي ولا كتب للبحث"),
    "stock_hits": ("{n} résultat(s)", "{n} result(s)", "{n} نتيجة"),
    "stock_showing": (" (affichés : {m})", " (showing {m})", " (نبين {m})"),
    "stock_more": ("Plus de pièces ({n} restantes)", "More parts ({n} left)",
                   "زيد القطع ({n} باقين)"),
    "chip_left": ("reste {n}", "{n} left", "باقي {n}"),
    "chip_none": ("0 · absent", "0 · none", "0 · ما كاينش"),
    "chip_available": ("disponible ✓", "available ✓", "متوفر ✓"),
    "chip_out": ("absent du stock", "not in stock", "ما كاينش فالمخزون"),
    "chip_approx": ("≈ {ref}", "≈ {ref}", "≈ {ref}"),
    "parts_count": ("{n} pièce(s)", "{n} part(s)", "{n} قطعة"),
    "search_btn": ("Rechercher", "Search", "بحث"),

    # ---- الأبليكاتور ----
    "apps_ph": ("Référence applicateur…", "Applicator reference…", "رقم الأبليكاتور…"),
    "apps_hint": ("Entrez la référence de l'applicateur (par ex. S14100546.30268) "
                  "puis cliquez sur Rechercher.",
                  "Enter the applicator reference (e.g. S14100546.30268) then tap Search.",
                  "كتب رقم الأبليكاتور (مثلا S14100546.30268) وكليكي على Rechercher."),
    "apps_count": ("{n} applicateur(s)", "{n} applicator(s)", "{n} أبليكاتور"),
    "apps_near": ("{n} résultat(s) proche(s)", "{n} close match(es)", "{n} نتيجة قريبة"),
    "apps_notfound": ("Applicateur introuvable : « {q} »",
                      "Applicator not found: \"{q}\"", "ما لقيتش الأبليكاتور: « {q} »"),
    "apps_noparts": ("Cet applicateur n'a aucune pièce enregistrée.",
                     "This applicator has no recorded part.",
                     "هاد الأبليكاتور ما عندو حتى قطعة مسجلة."),
    "apps_load_err": ("Impossible de charger les applicateurs. Réessayez.",
                      "Could not load the applicators. Try again.",
                      "تعذر تحميل الأبليكاتور. أعد المحاولة."),

    # ---- أكسسوارات السيل ----
    "seal_ph": ("Référence applicateur…", "Applicator reference…", "رقم الأبليكاتور…"),
    "seal_hint": ("Entrez la référence de l'applicateur (Komax ou Schleuniger) "
                  "puis cliquez sur Rechercher.",
                  "Enter the applicator reference (Komax or Schleuniger) then tap Search.",
                  "كتب رقم الأبليكاتور (Komax ولا Schleuniger) وكليكي على Rechercher."),
    "seal_count": ("{komax} Komax · {schleuniger} Schleuniger",
                   "{komax} Komax · {schleuniger} Schleuniger",
                   "{komax} Komax · {schleuniger} Schleuniger"),
    "seal_near": ("{n} résultat(s) proche(s)", "{n} close match(es)", "{n} نتيجة قريبة"),
    "seal_notfound": ("Aucun accessoire pour cet applicateur : « {q} »",
                      "No accessory for this applicator: \"{q}\"",
                      "ما لقيتش أكسسوار لهاد الأبليكاتور: « {q} »"),
    "seal_load_err": ("Impossible de charger les accessoires. Réessayez.",
                      "Could not load the accessories. Try again.",
                      "تعذر تحميل الأكسسوار. أعد المحاولة."),
    "seal_copy": ("version {n}", "version {n}", "نسخة {n}"),

    # ---- البحث بالذكاء الاصطناعي ----
    "search_title": ("Recherche IA dans les catalogues", "AI search in the catalogues",
                     "بحث بالذكاء الاصطناعي فـ الكتالوجات"),
    "search_hint": ("Entrez une référence (PNOZ X2.1, 870340046), un nom de machine "
                    "(Zeta 633) ou un terme technique (hauteur de sertissage). "
                    "La recherche ignore les accents et tolère les fautes de frappe.",
                    "Enter a reference (PNOZ X2.1, 870340046), a machine name "
                    "(Zeta 633) or a technical term (crimp height). "
                    "The search ignores accents and tolerates typing mistakes.",
                    "كتب ريفيرونس (PNOZ X2.1، 870340046)، ولا اسم ماكينة (Zeta 633) "
                    "ولا كلمة تقنية (hauteur de sertissage). البحث كيتجاهل التشكيل "
                    "وكيتحمل الأخطاء فـ الكتابة."),
    "ai_busy": ("Recherche IA en cours…", "AI search running…", "كنتقلب بالـ AI…"),
    "ai_note": ("Après une longue inactivité, la première réponse peut prendre "
                "jusqu'à une minute.",
                "After a long idle period the first answer can take up to a minute.",
                "إلا كان التطبيق ساكت شي مدة، أول جواب يقدر ياخد دقيقة."),
    "ai_answer": ("Réponse IA", "AI answer", "جواب الـ AI"),
    "ai_ask": ("Demander à l'IA", "Ask the AI", "سول الـ AI"),
    "ai_ask_sub": ("Réponse basée sur ces résultats", "Answer based on these results",
                   "جواب مبني على هاد النتائج"),
    "ai_auto_note": ("Aucun fichier ne correspond à cette recherche : voici la réponse "
                     "de l'IA.",
                     "No file matches this search: here is the AI answer.",
                     "ما لقيتش فـ الملفات، هاد الجواب من الـ AI."),
    "ai_sources": ("Sources :", "Sources:", "المصادر:"),
    "ai_no_extract": ("Aucun extrait trouvé dans les catalogues pour cette question.",
                      "No excerpt found in the catalogues for this question.",
                      "ما لقيت حتى مقطع فـ الكتالوجات على هاد السؤال."),
    "ai_unreachable": ("Impossible de joindre l'IA. Les résultats restent affichés "
                       "ci-dessous.",
                       "The AI could not be reached. The results stay below.",
                       "ما قدرتش نوصل للـ AI. النتائج باقية تحت."),
    "search_loading": ("Recherche…", "Searching…", "جاري البحث…"),
    "search_err": ("Recherche impossible. Vérifiez la connexion et réessayez.",
                   "Search failed. Check the connection and try again.",
                   "تعذر البحث. تحقق من الاتصال وأعد المحاولة."),
    "index_missing": ("L'index de recherche n'est pas disponible sur le serveur.",
                      "The search index is not available on the server.",
                      "فهرس البحث غير متوفر على الخادم حاليا."),
    "ref_ok": ("Référence trouvée dans {n} catalogue(s)",
               "Reference found in {n} catalogue(s)",
               "الريفيرونس كاين في {n} كاتالوج"),
    "ref_missing": ("Référence « {q} » introuvable dans les catalogues. Vérifiez les "
                    "chiffres ; sinon elle n'est pas dans les catalogues auxquels vous "
                    "avez accès.",
                    "Reference \"{q}\" not found in the catalogues. Check the digits; "
                    "otherwise it is not in the catalogues you have access to.",
                    "ما لقيتش هاد الريفيرونس فـ الكاتالوج. تأكد من الأرقام، وإلا راه "
                    "ماكاينش في الكتالوجات اللي عندك صلاحية عليها."),
    "nothing_found": ("Rien trouvé dans le texte des catalogues pour : « {q} »",
                      "Nothing found in the catalogue text for: \"{q}\"",
                      "ما لقيتش والو في نص الكتالوجات على: « {q} »"),
    "near_results": ("résultats proches — la référence exacte n'est pas dedans",
                     "close results — the exact reference is not among them",
                     "نتائج قريبة، ولكن الريفيرونس ماشي فيها"),
    "page_chip": ("page {n}", "page {n}", "صفحة {n}"),
    "copies_chip": ("{n} copies", "{n} copies", "{n} نسخ"),
    "results_count": ("{n} résultat(s)", "{n} result(s)", "{n} نتيجة"),

    # ---- البحث بالتصويرة ----
    "ph_reading": ("Lecture de la photo…", "Reading the photo…", "كنقرا التصويرة…"),
    "ph_pick": ("Choisissez la machine : les pièces de ce type dans le catalogue",
                "Choose the machine: the parts of this type in the catalogue",
                "اختار الماكينة باش نوريك قطع هاد النوع اللي كاينة فـ الكاتالوج"),
    "ph_machine_ph": ("Nom de la machine…", "Machine name…", "اسم الماكينة…"),
    "ph_show": ("Afficher", "Show", "بيّن"),
    "ph_retry": ("Réessayer 📷", "Try again 📷", "عاود 📷"),
    "ph_close": ("Fermer", "Close", "سد"),
    "ph_type_label": ("{type} · {count} pièce(s)", "{type} · {count} part(s)",
                      "{type} · {count} قطعة"),
    "ph_no_key": ("Recherche photo non configurée (clé Gemini absente sur le serveur).",
                  "Photo search is not set up (no Gemini key on the server).",
                  "البحث بالتصويرة ما مفعّلش: مفتاح Gemini ناقص فـ السيرفر."),
    "ph_timeout": ("L'IA n'a pas répondu à temps. Réessayez.",
                   "The AI did not answer in time. Try again.",
                   "الـ IA ما جاوباتش فـ الوقت. عاود المحاولة."),
    "ph_gemini_failed": ("Impossible de lire la photo. Réessayez, avec une écriture nette.",
                         "Could not read the photo. Try again with clear writing.",
                         "ما قدرتش نقرا التصويرة. عاود، وخلي الكتابة واضحة."),
    "ph_bad_image": ("Ce fichier n'est pas une image (JPEG ou PNG).",
                     "This file is not an image (JPEG or PNG).",
                     "هاد الملف ماشي تصويرة (JPEG ولا PNG)."),
    "ph_too_big": ("Photo trop lourde : 8 Mo maximum.", "Photo too large: 8 MB maximum.",
                   "التصويرة كبيرة بزاف: أقصى 8 ميغا."),
    "ph_empty": ("Photo vide. Réessayez.", "Empty photo. Try again.", "التصويرة خاوية. عاود."),
    "ph_forbidden": ("Recherche non autorisée pour votre compte.",
                     "Search is not allowed for your account.",
                     "ما عندكش صلاحية البحث."),
    "ph_no_refs": ("Aucune référence lisible sur la photo. Rapprochez-vous de l'étiquette.",
                   "No readable reference on the photo. Move closer to the label.",
                   "ما لقيت حتى رقم مقروء فـ التصويرة. قرّب الكاميرا من اللاصقة وعاود."),
    "ph_machine_unknown": ("Machine introuvable dans le catalogue. Choisissez dans la liste.",
                           "Machine not found in the catalogue. Pick one from the list.",
                           "ما لقيتش هاد الماكينة فـ الكاتالوج. اختار واحدة من اللائحة."),
    "ph_no_parts": ("Ce type n'apparaît pas dans les pages de cette machine.",
                    "This type does not appear in this machine's pages.",
                    "هاد النوع ما لقيتوش فـ صفحات هاد الماكينة."),
    "ph_network": ("Connexion impossible. Vérifiez le réseau.",
                   "Cannot connect. Check the network.", "تعذر الاتصال. تحقق من الشبكة."),
    "ph_failed": ("Une erreur est survenue. Réessayez.", "Something went wrong. Try again.",
                  "ما قدرتش نكمل. عاود."),

    # ---- صفحة العرض (PDF) ----
    "pg_doc": ("Document", "Document", "ملف"),
    "pg_page": ("page {n}", "page {n}", "صفحة {n}"),
    "pg_text": ("Texte", "Text", "النص"),
    "pg_image": ("Image", "Image", "التصويرة"),
    "pg_prev": ("précédent", "previous", "اللي قبل"),
    "pg_next": ("suivant", "next", "اللي بعد"),
    "pg_zoom_out": ("zoom arrière", "zoom out", "تصغير"),
    "pg_zoom_in": ("zoom avant", "zoom in", "تكبير"),
    "pg_open_pdf": ("ouvrir le PDF", "open the PDF", "حل الـ PDF"),
    "pg_not_indexed": ("Cette page n'est pas dans l'index du texte : ouvrez le PDF.",
                       "This page is not in the text index: open the PDF.",
                       "هاد الصفحة ما كانتش في نص الفهرس: حل الـ PDF."),
    "pg_no_text": ("Cette page ne contient pas de texte (PDF scanné) : ouvrez le PDF.",
                   "This page has no text (scanned PDF): open the PDF.",
                   "هاد الصفحة ما فيهاش نص (PDF مصوّر/سكانّي): حل الـ PDF."),
    "pg_ref_absent": ("Référence « {q} » introuvable dans le texte de cette page : "
                      "ouvrez le PDF.",
                      "Reference \"{q}\" not found in this page's text: open the PDF.",
                      "الريفيرونس « {q} » ما لقيتوش في نص هاد الصفحة: حل الـ PDF."),
    "pg_occurrences": ("{n} occurrences · utilisez ‹ › pour vous déplacer",
                       "{n} occurrences · use ‹ › to move between them",
                       "{n} تكرارات · استعمل ‹ › للتنقّل"),
    "pg_ref_partial": ("Référence trouvée en partie seulement.",
                       "The reference was found only in part.",
                       "الريفيرونس كاملة ما تلقاتش: هادو المواضع اللي لقيت."),
    "pg_diagram": ("Le diagramme reste affiché.", "The diagram stays on screen.",
                   "الدياجرام باقي معروض."),
    "pg_printed": ("Édité le {when}", "Printed on {when}", "طُبع فـ {when}"),

    # ---- الدخول والحساب ----
    "login_title": ("Connexion", "Sign in", "الدخول"),
    "login_name": ("Nom", "Name", "الاسم"),
    "login_code": ("Code", "Code", "الكود"),
    "login_enter": ("Entrer", "Enter", "دخول"),
    "login_note": ("Chaque employé a son nom et son code. Demandez-les à l'administrateur.",
                   "Every employee has their own name and code. Ask the administrator.",
                   "كل واحد عندو السمية والكود ديالو. طلبهم من المدير."),
    "login_err1": ("Nom ou code incorrect. Vérifiez auprès de l'administrateur.",
                   "Wrong name or code. Check with the administrator.",
                   "السمية ولا الكود ماشي هو. تحقق مع المدير."),
    "login_err2": ("Trop de tentatives. Réessayez dans quelques minutes.",
                   "Too many attempts. Try again in a few minutes.",
                   "محاولات كثيرة. عاود من بعد شي دقائق."),
    "login_err3": ("Session expirée. Reconnectez-vous.", "Session expired. Sign in again.",
                   "الجلسة سالات. عاود الدخول."),
    "login_not_setup": ("Connexion non configurée", "Sign-in is not set up", "الدخول ما مضبوطش"),
    "login_not_setup_body": ("Aucun code n'est défini sur le serveur. Ajoutez la variable "
                             "USERS_JSON (ou ADMIN_CODE) dans Railway, puis rechargez "
                             "cette page.",
                             "No code is set on the server. Add the USERS_JSON variable "
                             "(or ADMIN_CODE) in Railway, then reload this page.",
                             "ما كاين حتى كود مضبوط فـ السيرفر. زيد USERS_JSON "
                             "(ولا ADMIN_CODE) فـ Railway، ومن بعد عاود حمل هاد الصفحة."),
    "staff_only": ("Accès réservé au personnel", "Staff only", "مخصص للموظفين"),
    "denied_title": ("Accès refusé", "Access denied", "الدخول ممنوع"),
    "denied_admin": ("Cette page est réservée à l'administrateur.",
                     "This page is for the administrator only.",
                     "هاد الصفحة مخصصة للمدير وحدو."),
    "back_catalogue": ("Retour au catalogue", "Back to the catalogue", "رجع للكاتالوج"),
    "switch_account": ("Changer de compte", "Switch account", "بدل الحساب"),
    "nav_catalogue": ("Catalogue", "Catalogue", "الكاتالوج"),
    "nav_staff": ("Équipe", "Team", "الفريق"),
    "nav_online": ("En ligne", "Online", "المتصلين"),
    "nav_logout": ("Sortir", "Sign out", "خروج"),
    "nav_me": ("Changer le code", "Change code", "بدل الكود"),
    "nav_prevention": ("Prévention", "Preventive plan", "الصيانة الوقائية"),
    "nav_downtime": ("Down time", "Down time", "التوقفات"),
    "badge_admin": ("Admin", "Admin", "مدير"),

    # ---- صفحة الكود ديالي ----
    "me_title": ("Changer le code", "Change the code", "بدل الكود"),
    "me_intro": ("Votre code personnel sert à vous connecter : changez-le ici quand "
                 "vous voulez.",
                 "Your personal code is what you sign in with: change it here whenever "
                 "you like.",
                 "الكود ديالك هو اللي كتدخل بيه للتطبيق: بدلو من هنا وقتما بغيتي."),
    "me_current": ("Code actuel", "Current code", "الكود الحالي"),
    "me_new": ("Nouveau code (3 à 6 chiffres)", "New code (3 to 6 digits)",
               "الكود الجديد (3 حتى 6 أرقام)"),
    "me_confirm": ("Confirmer le nouveau code", "Confirm the new code",
                   "أكد الكود الجديد"),
    "me_submit": ("Changer le code", "Change the code", "بدل الكود"),
    "me_after": ("Après le changement, connectez-vous avec le nouveau code.",
                 "After the change, sign in with the new code.",
                 "من بعد التبديل، الدخول كيولي بالكود الجديد."),
    "me_ok": ("Code modifié.", "Code changed.", "تبدل الكود ديالك."),
    "me_ecode": ("Le nouveau code doit être de 3 à 6 chiffres.",
                 "The new code must be 3 to 6 digits.",
                 "الكود الجديد خاصو يكون من 3 حتى 6 أرقام."),
    "me_ebadcode": ("Le code actuel est incorrect.", "The current code is wrong.",
                    "الكود الحالي ماشي هو."),
    "me_emismatch": ("Les deux nouveaux codes ne correspondent pas.",
                     "The two new codes do not match.", "الكودين الجديدين ما متطابقينش."),
    "me_edupcode": ("Ce code est déjà utilisé par quelqu'un d'autre.",
                    "That code is already used by someone else.",
                    "هاد الكود مستعمل من شي حد آخر."),
    "me_enouser": ("Compte introuvable : parlez-en à l'administrateur.",
                   "Account not found: talk to the administrator.",
                   "ما لقيتش الحساب ديالك: تواصل مع المدير."),

    # ---- صفحة الفريق (Équipe) ----
    "staff_title": ("Équipe", "Team", "الفريق"),
    "staff_added": ("Personne ajoutée.", "Person added.", "تزادت الشخص."),
    "staff_code_changed": ("Code modifié.", "Code changed.", "تبدل الكود."),
    "staff_removed": ("Personne retirée.", "Person removed.", "تحيدت الشخص."),
    "staff_ename": ("Le nom ne peut pas être vide.", "The name cannot be empty.",
                    "السمية ما تقدرش تكون خاوية."),
    "staff_ecode": ("Le code doit être de 3 à 6 chiffres.", "The code must be 3 to 6 digits.",
                    "الكود خاصو يكون من 3 حتى 6 أرقام."),
    "staff_edupname": ("Ce nom existe déjà.", "That name already exists.",
                       "هاد السمية كاينة من قبل."),
    "staff_edupcode": ("Ce code est déjà utilisé par quelqu'un d'autre.",
                       "That code is already used by someone else.",
                       "هاد الكود مستعمل من شي حد آخر."),
    "staff_enouser": ("Personne trouvée avec ce nom.", "No one found with that name.",
                      "ما لقيت حتى واحد بهاد السمية."),
    "staff_elastadmin": ("Impossible : c'est le dernier administrateur.",
                         "Not possible: this is the last administrator.",
                         "ما يمكنش: هادا آخر مدير."),
    "staff_sections_ok": ("Sections enregistrées.", "Sections saved.", "تسجلو الأقسام."),
    "staff_hidden": ("Fichier masqué.", "File hidden.", "تحجب الملف."),
    "staff_shown": ("Fichier affiché à nouveau.", "File shown again.", "رجع الملف كيبان."),
    "staff_ebadfile": ("Fichier inconnu.", "Unknown file.", "ملف ما معروفش."),
    "staff_not_saved": ("Non enregistré :", "Not saved:", "ما تسجلش:"),
    "staff_mem_only": ("Les changements restent en mémoire et seront perdus au redémarrage.",
                       "The changes stay in memory and will be lost on restart.",
                       "التبديلات كاينين غير فالذاكرة وغادي يضيعو من بعد إعادة التشغيل."),
    "staff_saved_in": ("Liste enregistrée dans", "List saved in", "اللائحة تسجلت فـ"),
    "staff_new_code": ("Nouveau code", "New code", "كود جديد"),
    "staff_change": ("Changer", "Change", "بدل"),
    "staff_remove": ("Retirer", "Remove", "حيّد"),
    "staff_visible_sections": ("Sections visibles :", "Visible sections:", "الأقسام اللي كيبان:"),
    "staff_admin_all": ("Administrateur : voit toutes les sections.",
                        "Administrator: sees every section.",
                        "المدير: كيشوف كل الأقسام."),
    "staff_save_sections": ("Enregistrer les sections", "Save the sections",
                            "سجل الأقسام"),
    "staff_none": ("Aucune personne.", "No one yet.", "ما كاين حتى واحد."),
    "staff_people": ("Équipe ({n})", "Team ({n})", "الفريق ({n})"),
    "staff_search_ph": ("Chercher un nom ou un matricule…",
                        "Search a name or a staff number…",
                        "قلب على سمية ولا ماتريكول…"),
    "staff_search_aria": ("Chercher une personne", "Search a person", "قلب على واحد"),
    "staff_search_count": ("{shown} sur {total}", "{shown} of {total}",
                           "{shown} من {total}"),
    "staff_search_none": ("Aucun nom ne correspond.", "No name matches.",
                          "ما كاين حتى سمية كتطابق."),
    "staff_add_title": ("Ajouter une personne", "Add a person", "زيد واحد"),
    "staff_code_field": ("Code (3 à 6 chiffres)", "Code (3 to 6 digits)",
                         "الكود (3 حتى 6 أرقام)"),
    "staff_is_admin": ("Administrateur", "Administrator", "مدير"),
    "staff_add_btn": ("Ajouter", "Add", "زيد"),
    "staff_source": ("Source :", "Source:", "المصدر:"),
    "staff_codes_here": ("Les codes ne s'affichent que sur cette page.",
                         "The codes only show on this page.",
                         "الأكواد كيبانو غير فـ هاد الصفحة."),
    "staff_hidden_title": ("Fichiers masqués ({n})", "Hidden files ({n})",
                           "الملفات المحجوبة ({n})"),
    "staff_hidden_note": ("Invisibles pour tout le monde sauf vous.",
                          "Invisible to everyone except you.",
                          "ما كيبانوش لحتى واحد غير ليك."),
    "staff_all_sections": ("Toutes les sections", "All sections", "كل الأقسام"),
    "staff_local_file": ("le fichier local", "the local file", "الملف المحلي"),

    # ---- صفحة المتصلين ----
    "online_title": ("En ligne", "Online", "المتصلين"),
    "online_now": ("En ligne maintenant ({n})", "Online now ({n})", "متصلين دابا ({n})"),
    "online_note": ("Actifs dans les 10 dernières minutes.",
                    "Active in the last 10 minutes.", "نشيطين فـ آخر 10 دقايق."),
    "online_name": ("Nom", "Name", "السمية"),
    "online_last": ("Dernière activité", "Last activity", "آخر نشاط"),
    "online_just_now": ("à l'instant", "just now", "دابا"),
    "online_min_ago": ("il y a {n} min", "{n} min ago", "من {n} دقيقة"),
    "online_nobody": ("Personne pour l'instant.", "No one right now.", "ما كاين حتى واحد دابا."),

    # ---- Prévention ----
    "prev_title": ("Prévention", "Preventive plan", "الصيانة الوقائية"),
    "prev_week": ("Semaine", "Week", "الأسبوع"),
    "prev_week_current": ("semaine en cours", "current week", "الأسبوع الحالي"),
    "prev_week_mark": (" - semaine en cours", " - current week", " - الأسبوع الحالي"),
    "prev_week_aria": ("Semaine", "Week", "الأسبوع"),
    "prev_machines": ("{n} machine(s) prévue(s) · par responsable",
                      "{n} machine(s) planned · by person in charge",
                      "{n} آلة مبرمجة · حسب المسؤول"),
    "prev_none": ("Aucune machine prévue cette semaine.",
                  "No machine planned this week.", "ما كاين حتى آلة مبرمجة هاد الأسبوع."),
    "prev_count": ("{n} machine(s)", "{n} machine(s)", "{n} آلة"),
    "prev_no_read": ("Le fichier du planning n'a pas pu être lu.",
                     "The planning file could not be read.",
                     "ما قدرتش نقرا ملف البرنامج."),
    "prev_old_data": ("Les données affichées viennent de la dernière lecture réussie.",
                      "The data shown comes from the last successful read.",
                      "البيانات اللي كيبان هي ديال آخر قراءة ناجحة."),
    "prev_check_file": ("Vérifiez le fichier dans le dossier Drive, puis réessayez.",
                        "Check the file in the Drive folder, then try again.",
                        "تحقق من الملف فـ مجلد Drive، ومن بعد عاود."),
    "prev_note": ("Planning préventif {year} · feuille Sheet1 du fichier Drive",
                  "Preventive plan {year} · Sheet1 of the Drive file",
                  "البرنامج الوقائي {year} · ورقة Sheet1 فـ ملف Drive"),
    "prev_read_at": (" · lu le {when}", " · read on {when}", " · تقرا فـ {when}"),
    "prev_auto": (" · mise à jour automatique (1 h)", " · updates automatically (1 h)",
                  " · كيتحدث بوحدو (ساعة)"),
    "prev_col_no": ("N°", "No.", "رقم"),
    "prev_col_type": ("Type", "Type", "النوع"),
    "prev_col_serial": ("N° série", "Serial No.", "الرقم التسلسلي"),
    "prev_col_freq": ("Fréq.", "Freq.", "التواتر"),

    # ---- Down time ----
    "dt_title": ("Down time", "Down time", "التوقفات"),
    "dt_no_data": ("Aucun arrêt à afficher pour le moment.",
                   "No downtime to show right now.", "ما كاين حتى توقف كيبان دابا."),
    "dt_no_read": ("Le fichier des arrêts n'a pas pu être lu.",
                   "The downtime file could not be read.", "ما قدرتش نقرا ملف التوقفات."),
    "dt_period": ("Période couverte", "Period covered", "المدة"),
    "dt_days": ("{n} jour(s) de données", "{n} day(s) of data", "{n} يوم من البيانات"),
    "dt_stops": ("Arrêts", "Stops", "التوقفات"),
    "dt_machines_down": ("Machines arrêtées", "Machines stopped", "آلات واقفة"),
    "dt_down_time": ("Temps d'arrêt", "Downtime", "مدة التوقف"),
    "dt_rate": ("Taux d'arrêt", "Downtime rate", "نسبة التوقف"),
    "dt_target": ("cible {n}", "target {n}", "الهدف {n}"),
    "dt_basis": ("Taux = temps d'arrêt ÷ ({machines} machines × {days} jour(s) × "
                 "{minutes} min) · même base que la feuille result du fichier",
                 "Rate = downtime ÷ ({machines} machines × {days} day(s) × "
                 "{minutes} min) · same basis as the file's result sheet",
                 "النسبة = مدة التوقف ÷ ({machines} آلة × {days} يوم × "
                 "{minutes} دقيقة) · نفس أساس ورقة result"),
    "dt_top_machines": ("Machines les plus arrêtées", "Most stopped machines",
                        "أكثر الآلات توقفا"),
    "dt_total_time": ("temps d'arrêt total", "total downtime", "مجموع مدة التوقف"),
    "dt_causes": ("Causes d'arrêt", "Causes of stops", "أسباب التوقف"),
    "dt_heat": ("Machines × causes", "Machines × causes", "آلات × أسباب"),
    "dt_minutes": ("minutes d'arrêt", "minutes of downtime", "دقايق التوقف"),
    "dt_by_hour": ("Par heure", "By hour", "حسب الساعة"),
    "dt_peak": ("minutes d'arrêt · pic à {hour} h ({peak} min)",
                "minutes of downtime · peak at {hour}:00 ({peak} min)",
                "دقايق التوقف · الذروة فـ {hour} ({peak} دقيقة)"),
    "dt_by_shift": ("Par équipe", "By shift", "حسب الفريق"),
    "dt_share": ("part du temps d'arrêt", "share of the downtime", "حصة من مدة التوقف"),
    "dt_monthly": ("Tendance mensuelle", "Monthly trend", "الاتجاه الشهري"),
    "dt_target_dashed": ("cible {n} en pointillés", "target {n} in dashes",
                         "الهدف {n} بالنقط"),
    "dt_plan": ("Plan d'action", "Action plan", "خطة العمل"),
    "dt_plan_note": ("5 par tableau · ✓ pour enregistrer",
                     "5 per table · ✓ to save", "5 فـ كل جدول · ✓ للتسجيل"),
    "dt_note": ("Down time · feuilles data et Sheet2 du fichier Drive",
                "Down time · data and Sheet2 sheets of the Drive file",
                "التوقفات · ورقات data و Sheet2 فـ ملف Drive"),
    "dt_plan_file": (" · plan d'action dans {file}", " · action plan in {file}",
                     " · خطة العمل فـ {file}"),
    "dt_stops_n": ("{n} arrêt(s)", "{n} stop(s)", "{n} توقف"),
    "dt_saved": ("Ligne enregistrée.", "Line saved.", "تسجل السطر."),
    "dt_not_saved": ("Non enregistré :", "Not saved:", "ما تسجلش:"),
    "dt_saved_drive": ("Enregistré dans Drive ({file})", "Saved in Drive ({file})",
                       "تسجل فـ Drive ({file})"),
    "dt_saved_file": ("Enregistré sur le serveur ({file}) · écriture dans Drive "
                      "indisponible",
                      "Saved on the server ({file}) · writing to Drive is unavailable",
                      "تسجل فـ السيرفر ({file}) · الكتابة فـ Drive ما متوفرةش"),
    "dt_saved_none": ("Rien d'enregistré pour l'instant", "Nothing saved yet",
                      "ما تسجل حتى شي حاجة دابا"),
    "dt_edit_hint": (" · modifiez une ligne puis ✓ pour l'enregistrer",
                     " · edit a line then ✓ to save it",
                     " · بدل سطر ومن بعد ✓ باش تسجلو"),
    "dt_app_share": (" · applicateur renseigné sur {app} des {events} arrêts",
                     " · applicator filled in on {app} of {events} stops",
                     " · الأبليكاتور معمور فـ {app} من {events} توقف"),
    "dt_prio_legend": (" · liseré turquoise = cause prioritaire",
                       " · turquoise edge = priority cause",
                       " · الخط الفيروزي = سبب أولوي"),
    "dt_plan_machines": ("Machines", "Machines", "الآلات"),
    "dt_plan_machines_note": ("les {n} plus arrêtées", "the {n} most stopped",
                              "{n} الأكثر توقفا"),
    "dt_plan_apps": ("Applicateurs", "Applicators", "الأبليكاتورات"),
    "dt_plan_apps_note": ("les {n} plus arrêtés", "the {n} most stopped",
                          "{n} الأكثر توقفا"),
    "dt_print": ("Imprimer / PDF", "Print / PDF", "طبع / PDF"),
    "dt_no_lines": ("Aucune ligne.", "No line.", "ما كاين حتى سطر."),
    "dt_col_problem": ("Problème", "Problem", "المشكل"),
    "dt_col_action": ("Action", "Action", "العملية"),
    "dt_col_resp": ("Responsable", "Owner", "المسؤول"),
    "dt_col_due": ("Échéance", "Due", "الأجل"),
    "dt_col_prog": ("Avancement", "Progress", "التقدم"),
    "dt_col_eff": ("Efficacité", "Effectiveness", "الفعالية"),
    "dt_save_line": ("Enregistrer cette ligne", "Save this line", "سجل هاد السطر"),
    "dt_scroll_hint": ("Glissez le tableau vers la droite pour voir toutes les colonnes.",
                       "Slide the table to the right to see every column.",
                       "دوز الجدول على اليمين باش تشوف كل الأعمدة."),
    "dt_prio": ("Priorité", "Priority", "أولوية"),
    "dt_prio_one": ("{code} — cette seule cause fait {share} du temps d'arrêt.",
                    "{code} — this single cause accounts for {share} of the downtime.",
                    "{code} — هاد السبب وحدو كيدير {share} من مدة التوقف."),
    "dt_prio_many": ("{names} — ces {n} causes font {share} du temps d'arrêt.",
                     "{names} — these {n} causes account for {share} of the downtime.",
                     "{names} — هاد {n} أسباب كيديرو {share} من مدة التوقف."),
    "support_btn": ("Un problème ?", "A problem?", "مشكل؟"),
    "support_hours": ("Support de {a} à {b}", "Support from {a} to {b}", "الدعم من {a} حتى {b}"),
    "staff_search_sep": (" sur ", " of ", " من "),
    "staff_where_drive": ("fichier <code>{name}</code> dans le dossier du catalogue.",
                          "file <code>{name}</code> in the catalogue folder.",
                          "الملف <code>{name}</code> في مجلد الكاتالوج."),
    "staff_where_file": ("fichier <code>{path}</code> sur le serveur.",
                         "file <code>{path}</code> on the server.",
                         "الملف <code>{path}</code> في السيرفر."),
    "prev_option_mark": (" - semaine en cours", " - current week", " - الأسبوع الحالي"),
    "card_hist": ("Historique", "History", "السجل"),
    "card_hist_sub": ("Vos recherches et les fichiers ouverts",
                      "Your searches and the files you opened",
                      "البحث ديالك والملفات اللي حلّيت"),
    "hist_title": ("Historique", "History", "السجل"),
    "hist_empty": ("Rien pour l'instant : vos recherches et les fichiers ouverts "
                   "apparaîtront ici.",
                   "Nothing yet: your searches and the files you open will show up here.",
                   "ما كاين والو دابا: البحث ديالك والملفات اللي كتحل غادي يبانو هنا."),
    "hist_query": ("Recherche", "Search", "بحث"),
    "hist_count": ("{n} élément(s)", "{n} item(s)", "{n} عنصر"),
    "hist_err": ("Impossible de charger l'historique. Réessayez.",
                 "Could not load the history. Try again.",
                 "تعذر تحميل السجل. أعد المحاولة."),
    "section_prep": ("Préparation", "Preparation", "التحضير"),
    "section_coupe": ("La coupe", "Cutting", "القص"),
    "section_formation": ("Formation", "Training", "التكوين"),
}


def t(key: str, **vars: Any) -> str:
    """ترجمة مفتاح للغة الطلب. أي مفتاح ناقص كيرجع كيفما هو (وبان فـ السجل)."""
    row = UI_STR.get(key)
    if not row:
        log.warning("ترجمة ناقصة: %s", key)
        return key
    text = row[WEB_LANGS.index(cur_lang())]
    if vars:
        try:
            text = text.format(**vars)
        except (KeyError, IndexError, ValueError):
            pass
    return text


def t_html(key: str, **vars: Any) -> str:
    return html.escape(t(key, **vars))


def ui_i18n_js() -> str:
    """{key: نص} باللغة الحالية، والفرنسية كتعمر اللي ناقص. كيتصيفط للصفحة."""
    idx = WEB_LANGS.index(cur_lang())
    rows = {}
    for key, row in UI_STR.items():
        rows[key] = row[idx] or row[0]
    return json.dumps(rows, ensure_ascii=False, sort_keys=True).replace("<", "\\u003c")


# سكريبت صغير فـ <head>: كيحسم الوضع (نهار/ليل) قبل ما يتلون أي شي (بلا فلاش).
THEME_BOOT_JS = (
    "(function(){try{"
    "var m=document.cookie.match(/(?:^|;\\s*)theme=([^;]+)/);"
    "var p=m?decodeURIComponent(m[1]):'auto';"
    "if(p!=='light'&&p!=='dark'){p='auto';}"
    "var dark;"
    "if(p==='dark'){dark=true;}else if(p==='light'){dark=false;}"
    "else{var mm=window.matchMedia?window.matchMedia('(prefers-color-scheme: dark)'):null;"
    "if(mm&&mm.matches){dark=true;}"
    "else{var h=new Date().getHours();dark=(h>=19||h<7);}}"
    "var d=document.documentElement;"
    "d.setAttribute('data-theme',dark?'dark':'light');"
    "d.setAttribute('data-theme-pref',p);"
    "var mt=document.querySelector('meta[name=theme-color]');"
    "if(mt){mt.setAttribute('content',dark?'#0b1220':'#0b1220');}"
    "}catch(e){}})();"
)


def ui_bar_html() -> str:
    """مبدل اللغة (FR/EN/AR) + زر الوضع الليلي. كيتستعمل فـ كل الصفحات."""
    lang = cur_lang()
    parts = ['<div class="uibar">',
             '<div class="langseg" role="group" aria-label="' + t_html("lang_label") + '">']
    for code in WEB_LANGS:
        on = " on" if code == lang else ""
        label = {"fr": "FR", "en": "EN", "ar": "AR"}[code]
        parts.append('<button type="button" class="langbtn' + on + '" data-lang="' + code
                     + '" aria-pressed="' + ("true" if code == lang else "false")
                     + '">' + label + '</button>')
    parts.append('</div>')
    parts.append('<button type="button" class="themebtn" id="themeBtn" '
                 'aria-label="' + t_html("theme_label") + '">'
                 '<span id="themeIcon" aria-hidden="true"></span></button>')
    parts.append('</div>')
    return "".join(parts)


UI_BAR_CSS = (
    ".uibar{display:flex;align-items:center;gap:8px;margin:10px 0 0}"
    ".langseg{display:inline-flex;direction:ltr;border:1px solid #2b4260;"
    "border-radius:10px;overflow:hidden}"
    ".langbtn{appearance:none;border:0;background:#132133;color:#cbd5e1;font:inherit;"
    "font-size:12px;font-weight:800;letter-spacing:.03em;padding:7px 10px;cursor:pointer;"
    "min-width:38px}"
    ".langbtn+.langbtn{border-left:1px solid #2b4260}"
    ".langbtn.on{background:#0e7490;color:#fff}"
    ".themebtn{appearance:none;border:1px solid #2b4260;border-radius:10px;background:#132133;"
    "color:#e2e8f0;font:inherit;font-size:14px;line-height:1;padding:0;width:38px;height:34px;"
    "cursor:pointer;display:grid;place-items:center}"
    ".themebtn svg{display:block}"
    ".themebtn:active{background:#1b2c42}"
)

def ui_bar_js() -> str:
    """سكريبت المبدل: كيبدل اللغة (ريلود) والوضع (بلا ريلود)."""
    def _esc(text: str) -> str:
        return text.replace("\\", "\\\\").replace("'", "\\'")

    return (UI_BAR_JS
            .replace("__THEME_LIGHT__", _esc(t("theme_light")))
            .replace("__THEME_DARK__", _esc(t("theme_dark")))
            .replace("__THEME_AUTO__", _esc(t("theme_auto"))))


UI_BAR_JS = r"""
(function(){
  var d = document.documentElement;
  var ICONS = {
    auto: '<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="1.9"><circle cx="12" cy="12" r="8.2"/><path d="M12 3.8a8.2 8.2 0 0 0 0 16.4z" fill="currentColor" stroke="none"/></svg>',
    light: '<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"><circle cx="12" cy="12" r="4.2"/><path d="M12 2.6v2.2M12 19.2v2.2M2.6 12h2.2M19.2 12h2.2M5.3 5.3l1.6 1.6M17.1 17.1l1.6 1.6M18.7 5.3l-1.6 1.6M6.9 17.1l-1.6 1.6"/></svg>',
    dark: '<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M20 14.5A8.5 8.5 0 0 1 9.5 4a8.5 8.5 0 1 0 10.5 10.5z"/></svg>'
  };
  function setCookie(k, v){ document.cookie = k + '=' + v + ';path=/;max-age=31536000;SameSite=Lax'; }
  function setLang(code){ setCookie('lang', code); location.reload(); }
  function paintTheme(){
    var p = d.getAttribute('data-theme-pref') || 'auto';
    var icon = document.getElementById('themeIcon');
    if (icon){ icon.innerHTML = ICONS[p] || ICONS.auto; }
    var b = document.getElementById('themeBtn');
    if (b){
      b.setAttribute('data-pref', p);
      b.title = (p === 'light' ? '__THEME_LIGHT__' : (p === 'dark' ? '__THEME_DARK__' : '__THEME_AUTO__'));
    }
  }
  function apply(pref){
    d.setAttribute('data-theme-pref', pref);
    var dark;
    if (pref === 'dark'){ dark = true; }
    else if (pref === 'light'){ dark = false; }
    else {
      var mm = window.matchMedia ? window.matchMedia('(prefers-color-scheme: dark)') : null;
      if (mm && mm.matches){ dark = true; }
      else { var h = new Date().getHours(); dark = (h >= 19 || h < 7); }
    }
    d.setAttribute('data-theme', dark ? 'dark' : 'light');
    paintTheme();
  }
  var bar = document.querySelector('.uibar');
  if (bar){
    bar.addEventListener('click', function(ev){
      var lb = ev.target.closest ? ev.target.closest('[data-lang]') : null;
      if (lb){ setLang(lb.getAttribute('data-lang')); return; }
      var tb = ev.target.closest ? ev.target.closest('#themeBtn') : null;
      if (tb){
        var p = d.getAttribute('data-theme-pref') || 'auto';
        var next = (p === 'auto') ? 'light' : ((p === 'light') ? 'dark' : 'auto');
        setCookie('theme', next);
        apply(next);
        return;
      }
    });
  }
  paintTheme();
})();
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

# أكسسوارات السيل: Komax و Schleuniger (من فيشييه الإكسل)، مع صور الأكسسوار
SEAL_JSON = r'''{"labels":{"komax":["pin","Expanding sleeve Above","Expanding sleeve Below","Stripper Above","Menghina inferiora","Placute de impingere","Plunger"],"schleuniger":["N Serie","PIN","TUBE","JAWS"]},"komax":[["17000149","46795","47115","47116","47134","47135","47166","47690"],["17000351","47175","47676","47677","47732","47733","47750","47616"],["17000418","46797","47117","47118","47136","47137","47165","47612"],["17003401","47174","47674","47674","47730","47731","47749","47695"],["17003636","47174","47674","47675","47730","47731","47749","47713"],["17003875","43813","47641","74642","47783","47784","47166","47613"],["65250424","46795","47115","47116","47134","47135","47166","47689"],["71609786","59666","47685","47686","47739","47740","47165","47611"],["71650041","46799","47117","47118","47136","47137","47165","47611"],["71650059","46804","47115","47116","47134","47135","47166","47612"],["71650063","46804","47115","47116","47134","47135","47166","47613"],["71650118","46839","47805","47806","47803","47804","47746","47613"],["71650342","46795","47115","47116","47134","47135","47166","47613"],["71650343","46799","47117","47118","47136","47137","47165","47613"],["71650347","46799","47117","47118","47138","47139","47165","47691"],["71650349","46804","47115","47116","47134/usée","47135/usée","47166","47689"],["71650356","46800","47119","47120","47138","47139","304487","47691"],["71650395","46799","47117","47118","47136","47137","47165","47693"],["71650435","47175","47129","47130","47155","47156","47166","47616"],["71650473","46799","47117","47118","47151","47152","47165","47689"],["71650474","46804","47115","47116","47134","47135","47166","47692"],["71650515","46804","47115","47116","47134","47135","47166","47613"],["71650572","46813","47121","47122","47147","47148","47166","47613"],["71650617","46795","47115","47116","47134","47135","47166","47612"],["71650621","46843","47121","47122","47792","47793","47166","65023"],["71650622","46804","47115","47116","47134","47135","47166","47613"],["71650651","46813","47121","47122","47790","47791","47166","47689"],["71650659","46796","47117","47118","47136","47137","47165","47615"],["71650842","50824","47129","47130","47155","47156","47166","47690"],["71650911","46796","47117","47118","47136","47137","47166","47615"],["71651033","54387","47129/usée","47130/usée","47155","47156","47166","47690"],["71651033","54387","47129","47130","47155","47156","47166","47612"],["71651075","46843","47121","47122","47147","47148","47166","47613"],["71651079","46813","304472","304473","304718","304719","47166","47718"],["71651227","46813","47121","47122","47147","47148","47166","47616"],["71651345","46843","47121","47122","47147","47148","47166","47695"],["71651352","46843","47121","47122","47147","47148","47166","47695"],["71651355","46802","47119","47120","47138","47139","47164","47668"],["71651376","46795","47115","47116","47134","47135","47166","47616"],["71651385","46795","47115","47116","47134","47135","47166","46616"],["71651395","46796","47117","47118","47136","47137","47165","47615"],["71651459","46802","47119","47120","48715","48716","47164","47611"],["71651461","46797","47117","47118","47136","47137","47165","47611"],["71651541","46795","47115","47116","47134","47135","47166","47616"],["71651543","46795","47115","47116","47134","47135","47166","47616"],["71651570","46804","47115","47116","47134","47135","47166","47613"],["71651572","46797","47117","47118","47136","47138","47165","47613"],["71650351/1892","46799","47117","47118","47136","47137","47165","47693"]],"schleuniger":[["17003401","K93013376","P22163250","T22","JL20544680"],["71350057","K93012445","PSS1409","PL1495","JLS471388"],["17000418","K93013705","P34284660","T34","JL32725470"],["71650659","K93013315","P34244560","T32","JL32765870"],["17000431","20290108","P20143250","T20","10JL18504070"],["71651312","K93012832","PS483329","TT15P","JLS487065"],["71651198","K93012269","PS462893","TT18","JLS478081"],["71650240","K93012356","PSS1609","PL1695","JLS471388"],["71650349","K93012807","P22143860","T22","JL20685670"],["71650349","K93012756","P22143860","T22","JL20685670"],["71650395","K93012542","P28203860","T28","JL26725670"],["71651572","K93020002571","P34244460","T34","JL32725470"],["71650342","K93012754","P24183660","T24","JL22625475"],["71650344","K93012449","P28223860","T28","JL26625475"],["71650351","K93012438","P30264060","T30","JL28705670"],["71651345","20290107","P20143250","T20","10JL18504070"],["71651078","K95020008518","PS465694","TT18P","JLS471288"],["71651345","964972-1","P26183650","TT26","10JL2658467"],["71650822","K93012276","P20123250","T20","JL18645270"],["71651578","20290106","P20163250","T20","10JL18624670"],["71650349","K930112755","P22143860","T22","JL20685670"],["71650349","K93012519","P22143860","T22","JL20685670"],["17000351","K93013185","P22163250","T22","JL20544680"],["71651275","20296732","PS462893","TT18","100JLS470835"],["71651275","20296732","PS465555","TT17P","JLS469904"],["17003401","K93012810","P18143040","T18","JL16524270"],["71651312","K93012453","PS483329","TT15P","JLS487065"],["71651570","K43011117","P24163660","T24","J22704670"],["71651543","K43011112","P26143650","T26","J24624870"],["37000351","K43010898","P22143150","T22","J20524270"],["71651541","K43011111","P24143650","TT24","J23584670"],["17003636","k93020006753","p20143250","T20","JL18584670"],["71651891","K93020006761","P24163450","TT24","JL22524270"],["71651891","K93020002798","P24163450","TT24","JL22524270"],["71650374","K93012543","P20143250","T20","JL18504070"],["17003636","K93020002818","P24123650","TT24","JL22684870"],["71651892","K93012805","P22163250","T22","JL20544680"],["17000351","K93012811","P22163250","T22","JL20544680"],["71651572","K93012812","P34244460","T34","JL32725470"],["71651543","K93012511","P26163660","T26","JL24584670"],["71651352","K95020008514","P20143240","T20","JL18504070"],["71650842","S58408557","P20143250","T20","JL8805274"],["71650659","K93012518","P34244460","T34","JL32765870"],["65250517","20296731","PS498284","TT14P","100JLS458633"],["17000418","K93013706","P3428660","T34","JL32725470"],["71651376","K93012808","P20163240","T20","JL18504070"],["17003636","K93020002819","P24123650","TT24","JL22684870"],["65250517","20296730","PS498284","TT14P","100JLS458633"],["71651312","K93012831","PS483329","TT15P","JLS487065"],["71650349","K93012806","P22143860","T22","JL20685670"]]}'''
_SEAL_BODY = SEAL_JSON.encode("utf-8")
_SEAL_IMGS = json.loads(r'''{"0": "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", "1": "iVBORw0KGgoAAAANSUhEUgAAAKcAAABGCAMAAAHp10RvAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAL9UExURf///+zs7M3Nzbe3t7u7u9XV1fX19fj4+Nra2pycnJubm7CwsNLS0u3t7fz8/P7+/vf39+Dg4L29vZSUlHFxcWdnZ3Z2dsHBweHh4fr6+vv7+/n5+djY2KqqqoGBgV1dXT4+PjMzMzs7O1lZWXt7e6ampv39/ejo6Kurq2ZmZikpKRsbGxgYGCcnJzY2Np+fn9zc3NDQ0ISEhDo6OhUVFRcXFyAgICgoKCMjIw0NDW5ubunp6XNzczk5OS0tLUVFRVJSUkNDQyQkJBwcHFRUVKGhod3d3dPT03d3d0xMTFNTU21tbTc3NyYmJjQ0NIiIiMjIyI+Pj4eHh2pqanp6eoCAgF5eXj8/P1ZWVlpaWrGxse/v75KSkpqamqioqI2NjW9vb3x8fFhYWD09PVdXV2NjY+vr68bGxqmpqYyMjHBwcEJCQszMzKWlpaOjo319fV9fX0FBQWhoaGxsbFtbW/Hx8ZmZmY6OjnJycmBgYHl5eVFRUWFhYYmJiaCgoPLy8r+/v4qKin5+fnV1dYWFhaSkpPb29oaGhmJiYktLS/Dw8IODg2lpaWRkZGVlZaKiolxcXL6+vk5OTsDAwJCQkJOTk01NTcPDw5aWlnR0dEBAQEpKSpeXl4KCgkRERElJSfPz85iYmEhISMLCwkdHR5WVlUZGRnh4eFVVVZGRkU9PT8TExMXFxX9/f/T09LW1tWtra7Ozs1BQUJ2dnTw8PO7u7svLy7q6uiEhISwsLMrKyq+vrxERESIiIurq6ufn5+bm5uXl5ePj4+Li4uTk5N/f3zIyMgUFBdTU1N7e3tnZ2dfX19bW1sfHx7y8vLa2tqysrK2trbS0tJ6eniUlJRAQEAMDA6enp66urouLixkZGQ4ODjg4ODU1NS8vLzExMTAwMC4uLtvb2xoaGh4eHg8PDx8fHysrKyoqKhMTEwAAAB0dHQgICAcHBwYGBhQUFLKysri4uLm5uc7OztHR0c/Pz8nJyRISEgkJCQsLCwoKCgwMDAICAhYWFgAAAPKx4EcAAAD/dFJOU///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////AGb8ilkAAAAJcEhZcwAAFxEAABcRAcom8z8AAAeqSURBVFhHzVlBlusoDPSCa7Dwkovw2HER1joOay7Azlwop5gqgZP4x5mk+zNvXN2xZYxlIYSQ5OU9Yh7EAcEN4gA57Svf9k1WcrNWFFFiqGzNdfFLVZKosgSc+HRdZNl2eL27LGacj4h2EAc4GcQB4bz1lMNJqzU2FitjHCEMwao1oEq/oJjabhZTfd22xiG07SC83db7qD8ghvOhnEBcOR3JCWL4uivGmQb5CSIlDvIt6uput9uWocDbrTW7ihir4MkY40wIpWsnwzisrwlmQvWtPnmfiEGEKAE2pF3ZsXrrcQMP3CfjCUeN192qPiO3b2cgBXf25jOkUE4XzwnMT7p+LQDUfLqmT8AZGeQn/Kzr93r9WtYUZB3ke1RDa4s53nQt0/rglYhI5xSx9ndrMbnBXl0xzt22zZUgaqgD4JNTLH0clksqCcwPpliXeLQwMIRmqs5kZVfYdIVZW3QVgUXDrAdArZj0ztXYxWMB1gQOsVZRl/iM7O+ySoLP8cmCWzV190/fwLhw7l5/jxpazlv5gRBfIFm4Lve1S/wOWDWulNlM4bnB9Fs3+x2MBBdynsw0BqzaPHn42Decmz98cD3fr3+NRKbFzTV/6BSGOpbw73HcsxK9U94+7rHnePCqpqxtawNbi7K2vWFred1wmYF15T8J/hrpteHWih7WuGjhZvbwrS6mSDVRYcXBM9LLCvZoOFi/xPIxirAOPq56ye7hM+xu6z5G3DWIBeAK9Z30m/kjU8mY2FpTfnJEg6k36jlrUn4VdkA/uwhUMNBH/4yukdZKCNHaLkgHmVa47t4Epnre2UsWA3UYkxJ+Gur0495KPHE7RZrtoqEDcTLXQ2OLgxFNdvtmXUvb5nqoGF1YS89EJgGZANxzHOHrHFShnNFN5Ymxu8k8oc/i1jCXp8QSVjdVn8xSMO/TecY8mWcEzzJdTjddzv+KZ9nTwEkAT8z8fJ4usmoxDxy7izJTzqpjd3E6z5zn6zOXkdNPgkiwbj5PxlB/zbOOIAAhkpRcJG9bZDqqP2I/7+kpf4gCkaQisMJBEDQcpagRARyiNGzCrDsVcaBJMrZD5KZhHCMZQA8a1ukBTwGtOROdaKg1gFTOFaTBxAonLxavR14MptsaYysQCaOAsH+itxlZg0coiPT5nqzW4LznYGIQxJJGvEdvjk0QV/ks99DyDbyLCLiqCY90CDzxDB+rRpAKm7ognb6HqOvHAKKONWL28hi068aWVm2wFTEYIpuKwFfblvq54uW1S/Xx8Xo/eDJCBlHJE8ce3S41O5YCNCQcpw690AaTEWAjwURP8iEqt0k8b5KGXghutdUwBYMqM+J6nfe3QFDvYFC2R8WKqu6yJoybrJUnSRPZp66jAjFwG8XOB9ptjZAYffU5RZczmSH4kJMUBa8l0JBGmJxoOwyR9ajBM/93VndATl8Zjit8QmJCLSGiTgbXX+XLqrwXzu/huWg/huz/N5JFZo/gOVjNba6KFGBL9FlbC1wR1wRTRJeLCw7JcImXnXysT4F3YFGnBOemhhJTkbDtBeizZIRRF5aT1RwH55hXBHuO3vCa6HI6l/Ol5dQykSvOFTgmVy4sJwIulRMKLRfWZ4KcoWDuEY+XC+szIbgLjnEggvxLz3uXM0CdkHM0Xw41IVqGnLBR4urzjki/FIh68XXEeUeuPPt70ESonNiPhJuSu7Kf735JbTTK/Or1JIx1hD0TPhRyXlWfi+oTugzw88gAR+v1gPizr3eV8+L2GaKN8Es5Xzj+ZNkniIGjz6398vvfLKiWmGbzjwccFdUz6cAykpjXdmuBTb2X3r3jpeE9kMjfiU73xB7Uh/IQUJGj8yM0dx2G74zjsE/ixOpYhk8qzDhXNurOtAPdHldwsXyekQB/vTOxU7zF2grpXlcjRxKstTlh3cZYlVhlfpHbW8e6XNtGiW3HtvKraxBre2SX234D4KkhLEXirIUdlYTqP4CSP4GyDupwp7DqZ7VYgGULsPz3Imc1yH4DP+rq4FhkZM2w8GsSZt1a45MVQQfXK4qqkcLiQ0WGX6Lpc8mpoy4eUCsZdMfzNTRGIwOVpCDv5sRag9QRr8nx6K554W3o3rGbJg6jasY1xLngIxBVxRkWxunR52Muf/9F1GN7hpw7MMFwgy9cqzaT6NcARoYcTouCrIDxBjUwhHvCQ84/7/wEHvrkV+8BGuLJ9+Au53iPipToObX6BdmgzyFeX527rHqCnH2KOIc8cDz9yEO/upMHPBqWFEsOhrMJrRiYKdbVcVvhxV1OPMpLz5LhkAZNnHClAVrBsdQZM1YTq89wX/jXyvTj2IkO0tqt9+q3EDjwCPfMFYRl2FcXTX+8YQckgZwaBWNk3ZZJdFCfRq9HU/XcStminaqsLLTi148d/aoT8Av9guc/KT2pD2mIyzAMw/miik/wNO9Yepxmbe6oUGG3z34NQMPq5pSWtcGLDjequlAoSa9A58Ar+szeh85pdN0fgEd7Dcf+vB7LC80wvz4eto4D9UlfNv6GHmmo2gErAI4P5KkS2Lg3d/qZyTuc3uIrICfWF/wnxsUvJnSW+rEHZocNno04D1sCeJe2xlNey6sHOeJfRAIo+RMeF3dqWf4Bi+hik90Fg9cAAAAASUVORK5CYII=", "2": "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", "3": "iVBORw0KGgoAAAANSUhEUgAAAJ4AAABDCAMAAAEt/HwuAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAMAUExURf///+/39729vd7e3lpaWqWcpQgQEObFUubFGa3FjObFhISEjHNrY+bv5ggACAAAABAQWjpajIRaEBBajFpaEBBCWmNajCkZKa1zreZrrbVr77Vra7UQ77UQa7VrKbUQrbUQKa1zjOZrjLVrzrVrSrUQzrUQSrVrCLUQjLUQCKWclDExMRkQEDrv3jrvWjqt3jqtWoSlWjqtnDqtGTrvnDrvGToZrTop3oQpGRCt3hCtWhCtnBCtGRAZrRBjGRDv3hDvWhDvnBDvGRAp3lopGWPv3mPvWmOU72PvnGPvGWMZrWOlWmOlGWMp3oTO3oTOWoSUzoTOnITOGYQZjDrO3jrOWjrOnDrOGToI3oQIGRDO3hDOWhDOnBDOGRAI3loIGWOEWmOEGWMI3s7FvXt7Y4yUjEpKSq3F5s7F3jEQWuZr7+Zra+YQ7+YQa+ZrKeYQreYQKXtKWuZrzuZrSuYQzuYQSuZrCOYQjOYQCDFjWjpa7zparYQpWuacrYRaMbWc77Wca7VC77VCa7WcKbVCrbVCKWOlnBBarVpaMRBjWhBa71opWmNarWNa74RajDpazoQIWuacjLWczrWcSrVCzrVCSrWcCLVCjLVCCGOEnBBazloIWmNazqXvUqXvGaXFUqXFGVJKUjo6Qq21tYTv3oTvWoSU74TvnITvGYSlGYQZrYQp3oSEGYQI3uac7+aca+ZC7+ZCa+acKeZCreZCKTEQEMXv5u/FtRAQMebF5uaczuacSuZCzuZCSuacCOZCjOZCCKXv5tbvtebvQubvCK3Wva3ve9bvhIRa74RarYRazsXvUsXvGcXFUsXFGRkhGTqM7zqMazqMrTqMKTopjBCM7xCMaxCMrRCMKRApjBBCKWPO72POa2OlzmPOrWPOKWMpjDqMzjqMSjqMjDqMCDoIjBCMzhCMShCMjBCMCBAIjBBCCGPOzmPOSmOEzmPOjGPOCGMIjDFaKTFaCPfvtebvY+bvKa33va3vnPfvhISlpTE6YzE6EP/W5v//5gAAAAK/EooAAAEAdFJOU////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////wBT9wclAAAACXBIWXMAABcRAAAXEQHKJvM/AAALX0lEQVRYR8VZS5brKBIVP00Aa/a0B6FF9TmyaG+htlGzGj5pD+/YC+gx815K1rFP3wjQx05ndmZ2ZfW1zSdAQQBBRCBXVeWTNalPTd+kviHEqhJCo4Ux5izRT8tBDcMwG3mtBBMpXWCED23uuaGjxFcHriywwYN/vCf2h77u+xRKdcM2BpWuuVjIrq/6vukByA/0oMXqqvIzilMu99LI301nTtIy8QEerCzLuoOvQnWsHvp7sKNR7uAxfp2a+6kTtL9bogxXcj9ZeVRqliQjPtxTWiEgDQMEYinEhDVTlb9tvESleGeIgu6iwspz/RQIUwgxUjYhMzt+2/4sxA1q9JUM6CTsEdXXs1kgRoiDfj9RHkXVZOoT+KO3SknTBnVRvXi74wLo3iPu5FwXAAu7VSqjE/aENBgq1CdSh9SckS7oiYvVDpOy9xuavKAtLZhPSLDa2Pm8rKXp9rDnUqElQhdfLVK9CXwDP+ztdW7i0Eucm8s8G6Pmf8rZzJnf0ncYOFM6b94UkcQQJx0bDLRyrCT4PQcLIsMxaA+xcr/luW1+uZ+ekYj2gn553CfA2dYWOw0e0ovhnXHJVniDMaAWb8vXQ2U8jI2GVNa/w++qlTo5PXaXk5W0fs8RmhpHHjt8xpa3PebyLkzJ30RZq7nky9JxvlQIeS1FPlPY4efAFuRTzPJv6+/laFOKqZ60nSvpYtRaRwbK0VkQiBZjE4g+TVRnQoF2Woe+bJufAo9ybJEp92qxNs1W/aN120GmhV+MtI/Ctaci9H7qhGXGv+riGDZwV35K/puOEVk0Vx/pSFk+f4xHhgUivTxtY37zIl8l5OyCnnC80zmktk2pDalOdOLbUJ/PqT2ncwt31jek43ig+IsrMcpTKvMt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", "4": "iVBORw0KGgoAAAANSUhEUgAAAJcAAABBCAMAAAGcIfbvAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAMAUExURf///xkQEN7e1vfv93NrY5yUlKW1rb29vUpKUkpSMdbO1lpjY97e5oSEjAAAAAgQEDE6QjExIVJaEKW95ntaEFpajBBajCkZKYSEhHt7a73m5lqlnOYQ7+YQa+YQreYQKa0Q760Qa60Qra0QKZzm5lqEnOYQzuYQSuYQjOYQCK0Qzq0QSq0QjK0QCJy9hNa9GZy9Gebv7yljUu+UnHspGe9rnFIpGVrv3lrvWlqU7xCt3hCtWlrvnFrvGRCtnBCtGVqUMVoZrRAZrRDv3hDvWhDvnBDvGVop3hAp3hA6UnvO3nvOWnuUzjGM3jGMWnvOnHvOGTGMnDGMGXuUEHsZjDEZjAhjUs6UnHsIGc5rnFIIGRDO3hDOWhDOnBDOGVoI3hAI3sXFziEhGaWcpSkQWqVrrQgQWqVrjNa9rda9Spy9Sta9ewgACOaU7+aUa+ZC7+ZCa3ulY3spWuZCreZCKeaUKXtaMSljGa1C761Ca61Cra1CKa2U762Ua62UKeZr7+Zra1IpWuZrKa1r761ra61rKVqlY1parRBarVpa7xBa7xA6GXtajDFajOaUzuaUSuZCzuZCSnsIWuZCjOZCCOaUCAhjGa1Czq1CSq1CjK1CCK2Uzq2USq2UCOZrzuZrSlIIWuZrCK1rzq1rSq1rCFqEY1pazhBazpzmtZzvhNbvGZzvGXvv3nvvWjHv3jHvWnuU7zGt3jGtWnvvnHvvGTGtnDGtGXuUMTHvnDHvGXsZrTEZrXsp3jEp3jHO3jHOWjHOnDHOGXsI3jEI3r29hPe9Gb29GVJaUntKWhAQMdbvrdbvSpzvStbve3ta7zFa73tarTFarffF5ntazjFazve9rfe9Sr29Sve9e73mtYSlnL3vhPfvGb3vGVrO71rOa1qlzhCM7xCMa1rOrVrOKRCMrRCMKVqlEFopjBApjFrOzlrOSlqEzhCMzhCMSlrOjFrOCBCMjBCMCFqEEFoIjBAIjN697/fvrffvSr3vSvfve8W97/fv3vf/3vf//wAAABZ58zQAAAEAdFJOU////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////wBT9wclAAAACXBIWXMAABcRAAAXEQHKJvM/AAALlUlEQVRYR8VZS5ajOhJF4iMMhhKDPpi3C016P4hJDbyj3s47h/ISutbCy9P3hoQNTlyVWdX9+mILfYIgFAqFQiKpgWy4NMTAJG+SB97wdyF7hyvyqcnzyyWWBW2ZpJ1TRZLGCqCtNVKVh1LAtU7KLmednhXggevAltt3puvjLevSHnTjVSVe8WpbpL5tRWbKmuMnMhdF4hwepbiCIt7vKKapHvLmuS8t/hTygX8s41Lu69Kktl2SVEmatxSEiA0a2rkEme+s8ezUDtbf+l71Xqke3Rxj2yHeEun6z/Gv8KaNivdoSzXPc2u9neu2sfuOPUAFQl7DvEq+n6Uy4K94J9okS7yR7iwqKWL/9Kj1OI4Vb9qMemwTGb6UUoEM5KnPQ90WkUwQyWaXwNa25gb7eCajec4ZxnsYGrFSDDpRs1AzZ/J8O9x3G3gAvf0R1ieeZd7omb3DX2qE28sxSNyUN9NUfO8hLq6JdQfUlZ3VXJY33851WTdiUIu07KB1MuNWthwGnQS7ew+Q0ZSlC/k56d/PWoGuEos2dsGBo3pNNrvSJXny9YohePnSKjmlxve2Kx2s6Bq4nTUA+yBoKWYqpAspW7/q5Is8Wnctp/8tTifCCJkoC8Z2Q842Zv9yjJReycANsqELiY1/ajmOpQMZpqxkSUZuHpbmk2k3FV2xkiWJcfIyNynVel3dMG/9DdPXywxuJe3phuCQfgNm5w8PcGxab2vXNvbtkimL2c1T0UxXHI7wAaCnO7OAjz55iKmOj6e4u8/woqFodaV5XFs4/fBHcmUWddfulWc7hubkmWdRSzqUWVeW4vumHhOu8JGZ+5iIuoUBzZ0GM/zGsofvYb74Aj6F/3g/KY1uK0xGZU3QkGmCGx1LBWY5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", "5": "iVBORw0KGgoAAAANSUhEUgAAADcAAABUCAMAAAFmYm8WAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAI6UExURf////r6+nd3d6OjowAAAO3t7R8fH+np6evr6wcHB+rq6gQEBPX19Tc3NxQUFEdHR1tbW19fX1VVVT8/PxISEoKCgjQ0NLe3t+zs7Pf39/b29tvb2y8vL+Xl5Y2NjTg4OMTExPDw8LS0tNfX14SEhDAwMKysrP39/f7+/uLi4qmpqTExMYWFhSkpKZubm9zc3Pz8/OHh4aampt7e3oeHhyIiIoqKitHR0d/f36Kioi4uLouLix4eHn5+fsnJyfT09N3d3Z2dnSsrK+Tk5I+PjxsbG3l5ecjIyNra2piYmOfn55OTkxkZGdnZ2ZSUlCcnJ5aWlhgYGHh4eM7Ozvv7+9jY2JCQkCYmJnp6etTU1CUlJejo6Obm5pWVlRwcHIaGhigoKICAgODg4I6OjhcXF3R0dIyMjBMTE2pqasPDw9PT02VlZb29vfLy8omJiSQkJGZmZvHx8W9vb8LCwtbW1n19fcrKytXV1SoqKpmZmZqamoiIiJGRkSwsLAsLC66urqWlpUFBQQ8PDxUVFfn5+SMjI8bGxkpKSpKSkiAgIKSkpMfHxy0tLUVFRZ6ensDAwGlpaePj4/j4+AICAg4ODrOzs0BAQMzMzE5OTiEhIdLS0n9/fwUFBdDQ0IGBgVxcXB0dHXx8fFpaWvPz81hYWMXFxVZWVlRUVMvLy1NTU83Nzc/Pz4ODg5eXl1JSUlFRUWRkZHFxcby8vL6+vrW1tURERBAQEBoaGgoKCktLSxERERYWFnt7ewAAANC8VqUAAAC+dFJOU////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////wCTsNOGAAAACXBIWXMAABcRAAAXEQHKJvM/AAADPklEQVRIS6VXS5KsIBAkDLlALzyEe/ccqbeGB/EeRvTG003WB4W2EOzJNzNYFkl9BZ478CYMzns8+1lGN7tAg+sci653gR8wsvzSeRhZfju3M1gi9LxuDwZL9og/t3r8lWU35/sULoieMebi3GOyuEWAeGr9Cq4/xQkTQzL5RZMz8ZzsPIspVHFAXwu86z+cBAaJs04DSOz0GSBx0WeklESkNMKYPOozQOK5MjmVimsukvYwxMFlK1/Fc3KDNg0QPymcW6WUAppRBDlWhCflJkZybKQMfd+dBTwxKjMJIMKjR5SpbzKwEsy3teyizCTyE3HZpFgHoJNlkxRGQLejbvay4JGbYF6UcBDagZnXJODFS3NrZoiVpSRE5lJk3i6beXvM8odSuyIHYmGHSqAlgg3LkRTohgLmm77ErlSGG/r9ZQFxoE1QlSv8wLpJNtUcQXVohAvCBN3MTfIF9FtJh5xEnWlPdIYvuubSYxv+hnfrjS7ybmK4jd0qo9obDJ3/UB3sfGJF1Bb2jLxAhQ3J9AXnxYQBuqs96Ha8Nf2ktsUObvuCrse3j7xYsWNHCcSzcgZPV1MHB/AVkc7MddRZ2yZ0ZM+uEfHMPlOelU+A7f3AU3t5zjS50DEv6mLO6SKi9sx+Qc6IV9piKC8lUF5KgBu6xhUwqvvQBexR9xxgedoQnwK+IDk/gM+mH4ASdBiGzazFFT6M9GnSTk/JHsZGngsjNgI+YIk3LVY/ZaCF8RtmteeJt3dro8Ewqz3lWd+uhXVhHuzRkT9VedEd5UV7S6s99VPzifj0fQ2HPeG9zStWBvH0jE/sNRSeZviQxTfNj+MT3ljlqT9rVr96n2Eij+JmzOfU1p8+XjBwQDyJD0cK44Nn4VXrTv7QmQhIrdVei59i7iMt0ppPADdtwsQ9InlpiA8exbQQUb/bFnu4ZXwkRLiqvHpfSwVX/txhhePbqzzNm8f/9oQn30PzPpHzpiYeTQk5b6nzZMLB036p5+XLnuxL9TqAZPEa4uMZ//dTeNW7vZhzgS6Dp5+l/rys1si74Ki77vPz1oisP5/iVx6y7zeO9BHk1u27bpFryaL/ROYxeYEH+lnm+llSgnN/cUFAMeHHXvsAAAAASUVORK5CYII=", "6": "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"}''')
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
_FILE_PARENT: Dict[str, str] = {}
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
<html lang="__LANG__" dir="__DIR__" data-theme="light">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<script>__THEME_BOOT__</script>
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
/* v58: زر التصويرة فـ خانة البحث */
#camBtn{position:absolute;right:6px;top:6px;width:34px;height:34px;border:0;border-radius:9px;
  background:transparent;color:#9fb3c8;display:grid;place-items:center;cursor:pointer;padding:0}
#camBtn svg{position:static;left:auto;top:auto;transform:none;width:20px;height:20px;color:currentColor}
#camBtn:active{background:#ffffff1a}
#camBtn[hidden]{display:none}
#searchWrap.cam #q{padding:0 76px 0 40px}
#searchWrap.cam #clear{right:44px}
#searchWrap.rtl #camBtn{right:auto;left:6px}
#searchWrap.rtl.cam #q{padding:0 40px 0 76px}
#searchWrap.rtl.cam #clear{right:auto;left:44px}
.phbox{display:flex;direction:ltr;gap:10px;align-items:flex-start;background:var(--card);
  border:1px solid var(--line);border-radius:14px;padding:11px 12px;margin-bottom:12px;position:relative}
.phthumb{width:64px;height:64px;flex:0 0 64px;object-fit:contain;border-radius:10px;background:#fff;
  border:1px solid var(--line)}
.phno{display:grid;place-items:center;font-size:24px;background:#eef2f6}
.phcol{flex:1 1 auto;min-width:0;padding-right:22px}
.phtext{font-size:13px;line-height:1.5;color:var(--muted);word-break:break-word;text-align:start}
.phchips{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px}
.phref{font-size:11.5px;font-weight:800;border-radius:999px;padding:3px 9px;white-space:nowrap}
.phref.ok{background:#22c55e22;color:#15803d}
.phref.no{background:#f59e0b22;color:#b45309}
.phref.ty{background:#0ea5e922;color:#0369a1}
.phst b{font-size:13.5px;display:block}
.phst .fr,.pherr .fr{font-size:12px;color:var(--muted);display:block;margin-top:2px}
.pherr b{font-size:13.5px;color:#b45309;display:block;line-height:1.5}
.pherr .chipbtn{margin-top:9px}
.phx{position:absolute;top:4px;right:4px;width:28px;height:28px;border:0;border-radius:8px;
  background:transparent;color:#94a3b8;font-size:18px;line-height:1;cursor:pointer;padding:0}
.phpick{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:13px 14px;margin-bottom:12px}
.phpick>b{font-size:14px;display:block;line-height:1.5}
.phpick .fr{font-size:12px;color:var(--muted);display:block;margin-top:3px}
.phgo{display:flex;direction:ltr;gap:7px;margin-top:10px}
.phgo input{flex:1 1 auto;min-width:0;height:38px;border-radius:10px;border:1px solid var(--line);
  background:var(--bg);color:var(--ink);padding:0 11px;font-size:15px;font-family:inherit;
  text-align:start}
.phmachines{display:flex;flex-wrap:wrap;gap:7px;margin-top:10px;max-height:216px;overflow:auto}
.phm{display:inline-flex;align-items:center;gap:6px}
.phm .n{font-size:10.5px;font-weight:800;color:#0369a1;background:#0ea5e922;border-radius:999px;padding:1px 6px}
/* dark (v61) */
html[data-theme="dark"] .phno{background:#1b2637}
html[data-theme="dark"] .phref.ok{background:#052e16;color:#86efac}
html[data-theme="dark"] .phref.no{background:#3a2a06;color:#fcd34d}
html[data-theme="dark"] .phref.ty{background:#0f2438;color:#93c5fd}
html[data-theme="dark"] .pherr b{color:#fbbf24}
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
.accrow{display:flex;gap:10px;align-items:center;background:var(--card);border:1px solid var(--line);border-radius:12px;padding:9px 11px;margin-bottom:8px}
.accimg{width:46px;height:46px;object-fit:contain;border-radius:9px;background:#fff;flex:0 0 auto}
.accrow .pn{font-weight:800;font-size:15px}
.accrow .ds{font-size:12px;color:var(--muted);margin-top:2px}
.sealhead{display:flex;align-items:center;gap:8px;margin:14px 0 10px;font-weight:800}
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
.docwrap{display:flex;gap:6px;align-items:stretch}
.docwrap .doc{flex:1 1 auto;min-width:0}
.docwrap.ishidden{opacity:.62}
.hbtn{flex:0 0 auto;align-self:stretch;margin:0 0 8px;padding:0 10px;border-radius:10px;border:1px solid var(--line);background:var(--bg);color:var(--muted);font:inherit;font-size:11.5px;font-weight:700;cursor:pointer}
.hbtn:active{background:var(--accent-soft)}
.hbtn[disabled]{opacity:.5}
.hchip{flex:0 0 auto;font-size:10.5px;font-weight:800;border-radius:999px;padding:2px 8px;background:#f59e0b22;color:#b45309;white-space:nowrap}
/* dark (v61) */
html[data-theme="dark"] .hchip{background:#f59e0b26;color:#fbbf24}

.fcard small{margin-top:4px}
.crumb{font-size:11.5px; color:var(--muted); margin:0 2px 12px; word-break:break-word}
.fileshead{margin:18px 2px 8px}
@media (min-width:620px){ .grid{grid-template-columns:repeat(3,1fr)} }
/* dark (v61) */
html[data-theme="dark"]{--bg:#0d1420; --card:#141d2b; --ink:#e8eef6; --muted:#93a4b7; --line:#243246; --accent-soft:#0f2b38}
html[data-theme="dark"] .doc:active{background:#1b2637}
html[data-theme="dark"] .ext{background:#1e2a3b; color:#c2ceda}
html[data-theme="dark"] .folder{background:#132230}
/* ---- بحث في الكتالوجات ---- */
#q::-webkit-search-cancel-button{-webkit-appearance:none;display:none}
#searchWrap.rtl svg{left:auto;right:13px}
#searchWrap.rtl #q{padding:0 40px 0 40px}
#searchWrap.rtl #clear{right:auto;left:6px}
.srowhead b,.ssnip,.spath{unicode-bidi:plaintext;text-align:start}
.srch{direction:rtl}
.srchhint{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:14px 15px;margin-bottom:12px;font-size:13.5px;color:var(--muted);line-height:1.6}
.srchhint b{color:var(--ink);font-size:14.5px}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px}
.chipbtn{border:1px solid var(--line);background:var(--bg);color:var(--ink);border-radius:999px;padding:7px 13px;font-size:12.5px;font-family:inherit;cursor:pointer}
.chipbtn:active{background:var(--accent-soft)}
.aiwrap{margin-bottom:12px}
.aibtn{display:flex;align-items:center;gap:9px;width:100%;border:1px solid #7c3aed33;background:#7c3aed14;color:#6d28d9;border-radius:13px;padding:12px 14px;font-size:14px;font-weight:700;font-family:inherit;cursor:pointer}
.aibtn[disabled]{opacity:.6}
.aibtn .sp{margin-inline-start:auto;font-size:12px;font-weight:600;color:#7c3aed}
.aibox{background:var(--card);border:1px solid #7c3aed33;border-radius:14px;padding:14px 15px;margin-bottom:12px}
.aibox h3{margin:0 0 8px;font-size:13px;color:#6d28d9;display:flex;align-items:center;gap:7px}
.aibox .ans{font-size:14.5px;line-height:1.7;white-space:pre-wrap;word-break:break-word}
.aibox .srcs{margin-top:12px;padding-top:10px;border-top:1px solid var(--line);font-size:12.5px;color:var(--muted)}
.aibox .srcs a{display:block;color:var(--accent);text-decoration:none;padding:4px 0;word-break:break-word}
.sres{display:flex;flex-direction:column;gap:9px}
.srow{display:block;background:var(--card);border:1px solid var(--line);border-radius:13px;padding:12px 13px;text-decoration:none;color:var(--ink)}
.srow:active{background:#eef4f8}
.srowhead{display:flex;align-items:center;gap:6px;flex-wrap:wrap}
.srowhead b{flex:1 1 auto;font-size:14px;font-weight:700;line-height:1.35;word-break:break-word}
.pgchip{flex:0 0 auto;font-size:11.5px;font-weight:800;border-radius:999px;padding:3px 9px;background:#0e749022;color:#0e7490;white-space:nowrap}
.spath{font-size:11.5px;color:var(--muted);margin-top:4px;word-break:break-word}
.ssnip{font-size:13px;line-height:1.6;margin-top:7px;color:#334155;word-break:break-word}
.ssnip mark{background:#fde68a;color:#111827;border-radius:3px;padding:0 2px}
/* v56: نتيجة البحث كتحل صفحة النص (/p/) والريفيرونس مضوّي */
.srowmain{display:block;text-decoration:none;color:var(--ink)}
.srowtitle{flex:1 1 auto;font-size:14px;font-weight:700;line-height:1.35;word-break:break-word;color:var(--ink);text-decoration:none}
.occchip{flex:0 0 auto;font-size:10.5px;font-weight:800;border-radius:999px;padding:2px 7px;background:#7c3aed22;color:#6d28d9;white-space:nowrap}
.pdfchip{flex:0 0 auto;font-size:10.5px;font-weight:800;border-radius:999px;padding:3px 9px;background:#0f172a;color:#fff;text-decoration:none;white-space:nowrap}
.cpchip{flex:0 0 auto;font-size:10.5px;font-weight:800;border-radius:999px;padding:2px 7px;background:#0f766e1a;color:#0f766e;white-space:nowrap}
.refok{background:#f0fdf4;border:1px solid #86efac;border-radius:13px;padding:11px 13px;margin-bottom:10px;font-size:13px;font-weight:700;line-height:1.6;color:#166534}
.refok span{display:block}
.refok .fr{font-weight:600;font-size:12px;color:#15803d;margin-top:2px}
.nearhead{margin:18px 0 8px;padding-top:12px;border-top:1px dashed var(--line);font-size:12.5px;font-weight:800;color:var(--muted);line-height:1.55}
.nearhead span{display:block;font-weight:700;font-size:12px;margin-top:2px}
.refbox{background:#fffbeb;border:1px solid #fde68a;border-radius:13px;padding:13px 14px;margin-bottom:10px;font-size:13.5px;line-height:1.65;color:#92400e}
.refbox b{display:block;font-size:14.5px;margin-bottom:4px}
/* dark (v61) */
html[data-theme="dark"] .occchip{background:#7c3aed33;color:#c4b5fd}
html[data-theme="dark"] .pdfchip{background:#e8eef6;color:#0f172a}
html[data-theme="dark"] .refbox{background:#3a2a06;border-color:#5a4109;color:#fcd34d}
html[data-theme="dark"] .cpchip{background:#0f766e33;color:#5eead4}
html[data-theme="dark"] .refok{background:#052e16;border-color:#166534;color:#86efac}
/* dark (v61) */
html[data-theme="dark"] .ssnip{color:#c7d3e1}
html[data-theme="dark"] .ssnip mark{background:#a16207;color:#fff7ed}
html[data-theme="dark"] .aibtn{background:#7c3aed22;color:#c4b5fd}
html[data-theme="dark"] .aibox h3{color:#c4b5fd}
.who{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:10px 0 0}
.who .wname{font-size:13px;font-weight:700;color:#e2e8f0}
.who .wbadge{font-size:10.5px;font-weight:800;border-radius:999px;padding:2px 8px;background:#7c3aed33;color:#c4b5fd}
.who a{font-size:12px;font-weight:700;color:#cbe6f5;text-decoration:none;background:#ffffff14;border-radius:8px;padding:5px 9px}
.spin{display:inline-block;width:14px;height:14px;border:2px solid #c7d2fe;border-top-color:#6d28d9;border-radius:50%;margin-right:8px;vertical-align:-2px;animation:spin .9s linear infinite}
@keyframes spin{to{transform:rotate(360deg)}}
.ainote{font-size:12.5px;line-height:1.55;color:#475569;margin:8px 0 0}
.supwrap{padding:0 16px}
.supportbtn{display:inline-flex;align-items:center;gap:7px;margin:6px 0 2px;padding:9px 13px;border-radius:999px;background:#25d36622;color:#0f766e;font-size:13px;font-weight:700;text-decoration:none;border:1px solid #25d36655}
.supporthours{margin:8px 0 2px;font-size:12px;color:#64748b}
/* dark (v61) */
html[data-theme="dark"] .supportbtn{background:#25d36626;color:#86efac;border-color:#25d36655}
html[data-theme="dark"] .supporthours{color:#94a3b8}
.warn{margin:0 0 14px;padding:11px 13px;border-radius:10px;background:#fffbeb;color:#92400e;font-size:13px;line-height:1.55;border:1px solid #fde68a}
.ok2{margin:0 0 14px;padding:9px 12px;border-radius:10px;background:#f0fdf4;color:#166534;font-size:12.5px}
.ok{margin:0 0 12px;padding:10px 12px;border-radius:10px;background:#f0fdf4;color:#166534;font-size:13.5px;font-weight:600}
.inline{display:flex;gap:6px;margin-top:8px;align-items:center}
.codeinput{height:36px;font-size:14px;max-width:130px;border-radius:9px}
button.mini{width:auto;height:36px;margin:0;padding:0 12px;font-size:13px;border-radius:9px}
button.danger{background:#fee2e2;color:#b91c1c}
.check{display:flex;align-items:center;gap:8px;font-weight:600;margin:14px 0 0}
.check input{width:auto;height:auto}
/* dark (v61) */
html[data-theme="dark"] .ainote{color:#94a3b8}
/* ---- v61: مبدل اللغة (FR/EN/AR) + الوضع الليلي + زر الرجوع واضح ---- */
html[data-theme="dark"]{
  --bg:#0d1420; --card:#141d2b; --ink:#e8eef6; --muted:#93a4b7; --line:#243246;
  --brand:#08101b; --accent:#38bdf8; --accent-soft:#0f2b38;
}
html[data-theme="dark"] .phthumb{background:#0f1a28}
html[data-theme="dark"] .foot{color:#7c8b9c}
html[data-theme="dark"] .phno{background:#1b2637}
.backbtn{
  display:inline-flex; align-items:center; gap:7px; flex:0 0 auto; height:42px; width:auto;
  padding:0 14px 0 11px; border-radius:11px; border:1px solid #2f4a68;
  background:#182a3f; color:#fff; font:inherit; font-size:13.5px; font-weight:700;
  line-height:1; cursor:pointer;
}
.backbtn.on{display:inline-flex}
.backbtn svg{width:19px;height:19px;flex:0 0 19px;display:block}
.backbtn .backlbl{white-space:nowrap}
.backbtn:not([disabled]):active{background:#213a56}
.backbtn[disabled]{opacity:.5;cursor:default}
@media (max-width:380px){ .backbtn .backlbl{display:none} .backbtn{padding:0 10px} }
/* عربية: الاتجاه معكوس */
html[dir="rtl"] .backbtn svg{transform:scaleX(-1)}
html[dir="rtl"] .backbtn{padding:0 11px 0 14px}
html[dir="rtl"] .fchev{transform:scaleX(-1)}
html[dir="rtl"] .cat,html[dir="rtl"] .fcard,html[dir="rtl"] .stockcard,
html[dir="rtl"] .machine{text-align:right}
html[dir="rtl"] .search svg{left:auto;right:13px}
html[dir="rtl"] #clear{right:auto;left:6px}
html[dir="rtl"] #camBtn{right:auto;left:6px}
html[dir="rtl"] #searchWrap.cam #q{padding:0 40px 0 76px}
html[dir="rtl"] #searchWrap.cam #clear{right:auto;left:44px}
html[dir="rtl"] .phcol{padding-right:0;padding-left:22px}
html[dir="rtl"] .phx{right:auto;left:4px}
html[dir="rtl"] .pgchip,html[dir="rtl"] .cpchip,html[dir="rtl"] .occchip{direction:ltr}
html[dir="rtl"] .term{direction:ltr}
/* v62: سجل المستعمل */
.histlist{display:flex;flex-direction:column;gap:8px;margin-bottom:16px}
.histrow{display:flex;align-items:center;gap:11px;width:100%;text-align:left;
  background:var(--card);border:1px solid var(--line);border-radius:12px;
  padding:11px 12px;color:var(--ink);font:inherit;text-decoration:none;cursor:pointer}
.histrow:active{background:var(--accent-soft)}
.histico{flex:0 0 34px;width:34px;height:34px;border-radius:9px;display:grid;place-items:center;
  background:#0ea5e922;color:#0ea5e9}
.histico svg{width:18px;height:18px;display:block}
.histico.f{background:#38bdf822;color:#0284c7}
.histtxt{flex:1 1 auto;min-width:0;display:block}
.histtxt b{display:block;font-size:14px;line-height:1.35;word-break:break-word}
.histtxt small{display:block;margin-top:3px;font-size:11.5px;color:var(--muted);
  word-break:break-word}
html[dir="rtl"] .histrow{text-align:right}
html[data-theme="dark"] .histico{background:#0ea5e933;color:#7dd3fc}
html[data-theme="dark"] .histico.f{background:#38bdf826;color:#7dd3fc}
__UI_BAR_CSS__</style>
</head>
<body>
<header>
  <div class="brand">
    <button id="back" class="backbtn" type="button" aria-label="__BACK__" title="__BACK__" disabled><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 12H5"/><path d="m11 6-6 6 6 6"/></svg><span class="backlbl" id="backLbl">__BACK__</span></button>
    <span class="logo" aria-hidden="true">
      <svg viewBox="0 0 24 24" fill="none" stroke="#38bdf8" stroke-width="2" stroke-linecap="round"><path d="M4 6h16M4 12h11M4 18h7"/></svg>
    </span>
    <div>
      <h1>__NAME__</h1>
      <p id="sub">__LOADING__</p>
    </div>
  </div>
__WHO__
__UIBAR__
  <div class="search" id="searchWrap">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
    <input id="q" type="search" inputmode="search" autocomplete="off" autocorrect="off" spellcheck="false" placeholder="__SEARCH_PH__" aria-label="__SEARCH_ARIA__">
    <button id="camBtn" type="button" hidden aria-label="__CAM_ARIA__" title="__CAM_ARIA__">
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 8.5h3l1.4-2h7.2L17 8.5h3a1 1 0 0 1 1 1v8a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1v-8a1 1 0 0 1 1-1Z"/><circle cx="12" cy="13" r="3.2"/></svg>
    </button>
    <input id="camFile" type="file" accept="image/*" capture="environment" hidden aria-hidden="true" tabindex="-1">
    <button id="clear" type="button" aria-label="__CLEAR_ARIA__">×</button>
  </div>
</header>
<main>
  <h2 class="sec" id="title">__SECTIONS__</h2>
  <div class="crumb" id="crumb"></div>
  <section class="grid" id="folders" aria-label="__FOLDERS_ARIA__"></section>
  <h2 class="sec fileshead" id="filesTitle" hidden>__FILES__</h2>
  <section id="files" aria-live="polite"></section>
</main>
<div class="supwrap" id="supportWrap">__SUPPORT__</div>
<div class="foot">__FOOT__</div>
<noscript><div class="empty">__NOSCRIPT__</div></noscript>
<script>
(function(){
  "use strict";
  var stack = [], cache = Object.create(null), openFiles = Object.create(null);
  var mode = "browse", stockRows = null, stockLimit = 40, appsRows = null, appsMap = null, stockIndex = null, sealData = null;
  var qEl = document.getElementById("q"),
      clearEl = document.getElementById("clear"),
      backEl = document.getElementById("back"),
      subEl = document.getElementById("sub"),
      titleEl = document.getElementById("title"),
      crumbEl = document.getElementById("crumb"),
      foldersEl = document.getElementById("folders"),
      filesEl = document.getElementById("files"),
      filesTitle = document.getElementById("filesTitle"),
      searchWrap = document.getElementById("searchWrap"),
      camEl = document.getElementById("camBtn"),
      camFileEl = document.getElementById("camFile");

  var LANG = "__LANG__";
  var I18N = __I18N__;
  function T(key, vars){
    var s = (I18N && I18N[key] != null) ? I18N[key] : key;
    if (vars){
      for (var k in vars){
        if (Object.prototype.hasOwnProperty.call(vars, k)){
          s = s.split("{" + k + "}").join(String(vars[k]));
        }
      }
    }
    return s;
  }
  function TP(key, n){ return T(key + (Number(n) > 1 ? "_many" : "_one"), {n: n}); }
  var SECMAP = __SECMAP__;
  function SL(name){
    var s = String(name == null ? "" : name).replace(/\s+/g, " ").trim();
    if (!s){ return s; }
    var hit = SECMAP && SECMAP[s.toLowerCase()];
    return hit ? hit : s;
  }
  function setBack(on){
    if (!backEl) return;
    backEl.classList.toggle("on", !!on);
    backEl.disabled = !on;
  }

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
    if (mode === "seal"){ renderSeal(); return; }
    if (mode === "search"){ paintSearch(); return; }
    if (mode === "history"){ renderHistory(); return; }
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
    var cards = (can("stock") ? stockCardHtml() : "") + (can("apps") ? appCardHtml() : "")
      + (can("seal") ? sealCardHtml() : "") + (SEARCH_READY && can("search") ? searchCardHtml() : "")
      + (can("prevention") ? preventionCardHtml() : "")
      + (can("downtime") ? downtimeCardHtml() : "")
      + historyCardHtml();
    var fh = big && !q ? cards : "";
    for (i = 0; i < folders.length; i++){
      var col = palette(folders[i].name);
      fh += '<button class="cat fcard' + (big ? " big" : "") + '" type="button" data-id="' + esc(folders[i].id) + '" data-name="' + esc(folders[i].name) + '">'
        + '<span class="fico' + (big ? " big" : "") + '" style="background:' + col + '22;color:' + col + '">'
        + '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>'
        + '</span><b>' + esc(SL(folders[i].name)) + '</b><span class="fchev">›</span></button>';
    }
    foldersEl.innerHTML = fh;
    foldersEl.hidden = !folders.length;

    var docHtml = "";
    for (i = 0; i < files.length; i++){
      var fc = typeColor(files[i].ext);
      var row = '<a class="doc col" style="background:var(--card);border:1px solid var(--line);border-left:3px solid ' + fc + ';border-radius:12px;margin-bottom:8px" href="' + esc(files[i].url) + '" target="_blank" rel="noopener noreferrer">'
        + '<span class="ext' + extClass(files[i].ext) + '" style="background:' + fc + '1f;color:' + fc + '">' + esc(extLabel(files[i].ext)) + '</span>'
        + '<span class="dtitle">' + esc(files[i].title) + '</span>'
        + (files[i].hidden ? '<span class="hchip">' + T("hidden_chip") + '</span>' : '')
        + '<span class="go">↗</span></a>';
      if (IS_ADMIN){
        row = '<div class="docwrap' + (files[i].hidden ? ' ishidden' : '') + '">' + row
          + '<button class="hbtn" type="button" data-hide="' + esc(files[i].id) + '" data-name="'
          + esc(files[i].title) + '" data-act="' + (files[i].hidden ? 'show' : 'hide') + '">'
          + (files[i].hidden ? T("show") : T("hide")) + '</button></div>';
      }
      docHtml += row;
    }
    filesEl.innerHTML = docHtml;
    filesTitle.hidden = !files.length;
    if (!folders.length && !files.length){
      var emptyTxt = q ? T("empty_result") : T("empty_folder");
      if (!q && !stack.length && ALLOWED && !cards){
        emptyTxt = T("no_section");
      }
      filesEl.innerHTML = '<div class="empty">' + emptyTxt + '</div>';
      filesTitle.hidden = true;
    }

    var node2 = stack.length ? stack[stack.length - 1] : null;
    titleEl.textContent = node2 ? SL(node2.name) : T("sections");
    titleEl.hidden = false;
    crumbEl.textContent = stack.map(function(s){ return SL(s.name); }).join("  \u203a  ");
    crumbEl.hidden = !stack.length;
    setBack(stack.length > 0 || mode !== "browse");
    var nf = (node.folders || []).length, nd = (node.files || []).length;
    subEl.textContent = TP("folders", nf) + " \u00b7 " + TP("files", nd);
    if (q) subEl.textContent = TP("folders", folders.length) + " \u00b7 " + TP("files", files.length);
  }

  function sealCardHtml(){
    return '<button class="stockcard" type="button" id="openSeal">'
      + '<span class="fico"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="7"/><circle cx="12" cy="12" r="2.5"/></svg></span>'
      + '<span style="flex:1 1 auto"><b>' + T("card_seal") + '</b>'
      + '<small>' + T("card_seal_sub") + '</small></span>'
      + '<span class="fchev">\u203a</span></button>';
  }

  function appCardHtml(){
    return '<button class="stockcard" type="button" id="openApps">'
      + '<span class="fico"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M14 4l6 6-9 9H5v-6z"/><path d="M13 5l6 6"/></svg></span>'
      + '<span style="flex:1 1 auto"><b>' + T("card_apps") + '</b>'
      + '<small>' + T("card_apps_sub") + '</small></span>'
      + '<span class="fchev">\u203a</span></button>';
  }

  function stockCardHtml(){
    return '<button class="stockcard" type="button" id="openStock">'
      + '<span class="fico"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M3 8l9-4 9 4v8l-9 4-9-4z"/><path d="M3 8l9 4 9-4M12 12v8"/></svg></span>'
      + '<span style="flex:1 1 auto"><b>' + T("card_stock") + '</b>'
      + '<small>' + T("card_stock_sub") + '</small></span>'
      + '<span class="fchev">\u203a</span></button>';
  }

  function preventionCardHtml(){
    return '<button class="stockcard" type="button" id="openPrevention">'
      + '<span class="fico"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M8 3v4M16 3v4M3 10h18M8 15h8"/></svg></span>'
      + '<span style="flex:1 1 auto"><b>' + T("card_prev") + '</b>'
      + '<small>' + T("card_prev_sub") + '</small></span>'
      + '<span class="fchev">\u203a</span></button>';
  }

  function downtimeCardHtml(){
    return '<button class="stockcard" type="button" id="openDowntime">'
      + '<span class="fico"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M4 20V11M10 20V5M16 20v-6M22 20V9"/></svg></span>'
      + '<span style="flex:1 1 auto"><b>' + T("card_dt") + '</b>'
      + '<small>' + T("card_dt_sub") + '</small></span>'
      + '<span class="fchev">\u203a</span></button>';
  }

  function historyCardHtml(){
    return '<button class="stockcard" type="button" id="openHistory">'
      + '<span class="fico"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" '
      + 'stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">'
      + '<circle cx="12" cy="12" r="8.4"/><path d="M12 7.4V12l3.2 2"/></svg></span>'
      + '<span style="flex:1 1 auto"><b>' + T("card_hist") + '</b>'
      + '<small>' + T("card_hist_sub") + '</small></span>'
      + '<span class="fchev">\u203a</span></button>';
  }

  var hist = {rows: null, err: false};

  function openHistory(){
    mode = "history";
    setBack(true);
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = T("search_ph");
    qEl.removeAttribute("dir"); qEl.style.textAlign = "";
    searchWrap.classList.remove("rtl");
    foldersEl.hidden = true; foldersEl.innerHTML = "";
    filesTitle.hidden = true;
    crumbEl.hidden = true;
    titleEl.textContent = T("hist_title");
    titleEl.hidden = false;
    subEl.textContent = "";
    try { history.pushState({s: 1}, "", "#historique"); } catch (e) {}
    hist = {rows: null, err: false};
    filesEl.innerHTML = '<div class="load">' + T("loading") + '</div>';
    fetch("/api/history", {cache: "no-store"})
      .then(function(r){ if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(j){ hist.rows = (j && j.items) || []; renderHistory(); })
      .catch(function(){ hist.rows = null; hist.err = true; renderHistory(); });
  }

  function closeHistory(){
    mode = "browse";
    hist = {rows: null, err: false};
    qEl.value = ""; clearEl.classList.remove("on");
    filesTitle.hidden = true;
    foldersEl.hidden = false;
    render();
  }

  function histRowHtml(r){
    if (r.k === "q"){
      return '<button class="histrow" type="button" data-hq="' + esc(r.q) + '">'
        + '<span class="histico q" aria-hidden="true">'
        + '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" '
        + 'stroke-linecap="round"><circle cx="11" cy="11" r="6.6"/><path d="m19 19-3.4-3.4"/></svg>'
        + '</span><span class="histtxt"><b dir="auto">' + esc(r.q) + '</b>'
        + '<small>' + T("hist_query") + '</small></span>'
        + '<span class="go">\u2197</span></button>';
    }
    var sub = esc(r.p || "");
    if (r.n){ sub += (sub ? " \u00b7 " : "") + T("page_chip", {n: r.n}); }
    return '<a class="histrow" href="' + esc(r.url) + '" target="_blank" rel="noopener noreferrer">'
      + '<span class="histico f" aria-hidden="true">'
      + '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" '
      + 'stroke-linecap="round" stroke-linejoin="round"><path d="M6 3h8l4 4v14H6z"/>'
      + '<path d="M14 3v4h4"/></svg></span>'
      + '<span class="histtxt"><b dir="auto">' + esc(r.t || r.id) + '</b>'
      + '<small dir="auto">' + sub + '</small></span>'
      + '<span class="go">\u2197</span></a>';
  }

  function renderHistory(){
    titleEl.textContent = T("hist_title");
    titleEl.hidden = false;
    crumbEl.hidden = true;
    if (hist.err){
      subEl.textContent = "";
      filesEl.innerHTML = '<div class="empty">' + T("hist_err") + '</div>';
      return;
    }
    var rows = hist.rows || [];
    if (!rows.length){
      subEl.textContent = "";
      filesEl.innerHTML = '<div class="empty">' + T("hist_empty") + '</div>';
      return;
    }
    var h = '<div class="histlist">', i;
    for (i = 0; i < rows.length; i++){ h += histRowHtml(rows[i]); }
    h += '</div>';
    filesEl.innerHTML = h;
    subEl.textContent = T("hist_count", {n: rows.length});
  }

  function compact(s){
    return String(s == null ? "" : s).toLowerCase().replace(/[^a-z0-9\u0600-\u06ff]+/g, "");
  }

  function openStock(){
    mode = "stock";
    stockLimit = 40;
    setBack(true);
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = T("stock_ph");
    foldersEl.hidden = true; foldersEl.innerHTML = "";
    filesTitle.hidden = true;
    try { history.pushState({s: 1}, "", "#stock"); } catch (e) {}
    setTimeout(function(){ try { qEl.focus(); } catch (e) {} }, 80);
    if (stockRows){ renderStock(); return; }
    filesEl.innerHTML = '<div class="load">' + T("loading") + '</div>';
    subEl.textContent = T("stock_label");
    fetch("/api/stock", {cache: "no-store"})
      .then(function(r){ if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(json){ stockRows = json.rows || []; renderStock(); })
      .catch(function(){
        stockRows = null;
        filesEl.innerHTML = '<div class="empty">' + T("stock_load_err") + '<br><button class="cat" style="margin-top:12px" onclick="location.reload()">' + T("retry") + '</button></div>';
    subEl.textContent = T("offline");
      });
  }

  function closeStock(){
    mode = "browse";
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = T("search_ph");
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
    filesEl.innerHTML = '<div class="load">' + T("loading") + '</div>';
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
        filesEl.innerHTML = '<div class="empty">' + T("apps_load_err") + '</div>';
      });
  }

  function openSeal(){
    mode = "seal";
    setBack(true);
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = T("apps_ph");
    foldersEl.hidden = true; foldersEl.innerHTML = "";
    filesTitle.hidden = true;
    try { history.pushState({s: 1}, "", "#seal"); } catch (e) {}
    setTimeout(function(){ try { qEl.focus(); } catch (e) {} }, 80);
    if (sealData){ renderSeal(); return; }
    filesEl.innerHTML = '<div class="load">' + T("loading") + '</div>';
    fetch("/api/seal", {cache: "no-store"})
      .then(function(r){ if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(json){ sealData = json; renderSeal(); })
      .catch(function(){
        filesEl.innerHTML = '<div class="empty">' + T("seal_load_err") + '</div>';
      });
  }

  function closeSeal(){
    mode = "browse";
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = T("search_ph");
    filesTitle.hidden = true;
    foldersEl.hidden = false;
    render();
  }

  window.__pickSeal = function(id){ qEl.value = id; renderSeal(); };
  window.__searchSeal = function(){ renderSeal(); };

  function sealRowsFor(kind, q){
    var rows = (sealData && sealData[kind]) || [], out = [];
    for (var i = 0; i < rows.length; i++){
      if (String(rows[i][0]).toLowerCase() === q) out.push(rows[i]);
    }
    return out;
  }

  function sealBlock(kind, q){
    var rows = sealRowsFor(kind, q);
    if (!rows.length) return "";
    var labels = (sealData.labels && sealData.labels[kind]) || [];
    var title = kind === "komax" ? "Komax" : "Schleuniger";
    var html = '<div class="sealhead"><span class="chip loc">' + title + '</span><b>' + esc(rows[0][0]) + '</b></div>';
    for (var v = 0; v < rows.length; v++){
      if (rows.length > 1) html += '<div class="ds" style="margin:0 0 8px">' + T("seal_copy", {n: v + 1}) + '</div>';
      for (var i = 0; i < labels.length; i++){
        var num = rows[v][i + 1] || "";
        if (!num) continue;
        var img = (kind === "komax" && i < 7) ? '<img class="accimg" src="/img/seal/' + i + '" alt="">' : '';
        html += '<div class="accrow">' + img + '<div style="flex:1 1 auto"><div class="pn">' + esc(num) + '</div><div class="ds">' + esc(labels[i]) + '</div></div></div>';
      }
    }
    return html;
  }

  function renderSeal(){
    titleEl.textContent = T("card_seal");
    titleEl.hidden = false;
    crumbEl.hidden = true;
    if (!sealData){ filesEl.innerHTML = '<div class="load">' + T("loading") + '</div>'; return; }
    var raw = (qEl.value || "").trim();
    var q = raw.toLowerCase();
    if (!q){
      filesEl.innerHTML = '<div class="empty">' + T("seal_hint") + '</div>'
        + '<button class="cat" type="button" style="margin:14px auto 0;display:block" onclick="window.__searchSeal()">' + T("search_btn") + '</button>';
      var kn = (sealData.komax || []).length, sn = (sealData.schleuniger || []).length;
    subEl.textContent = T("seal_count", {komax: kn, schleuniger: sn});
      return;
    }
    var html = sealBlock("komax", q) + sealBlock("schleuniger", q);
    if (html){
      filesEl.innerHTML = html;
      subEl.textContent = "";
      return;
    }
    var sug = [], seen = {}, kinds = ["komax", "schleuniger"], k, i, rows;
    for (k = 0; k < kinds.length; k++){
      rows = (sealData[kinds[k]] || []);
      for (i = 0; i < rows.length; i++){
        var idl = String(rows[i][0]).toLowerCase();
        if (idl.indexOf(q) !== -1 && !seen[idl]){
          seen[idl] = 1; sug.push([rows[i][0], kinds[k]]);
          if (sug.length >= 15) break;
        }
      }
    }
    if (sug.length){
      var sh = '<div class="empty">' + T("near_pick") + '</div>';
      for (i = 0; i < sug.length; i++){
        sh += '<button class="cat" type="button" style="margin:8px auto 0;display:block" onclick="window.__pickSeal(\'' + esc(sug[i][0]) + '\')">' + esc(sug[i][0]) + ' \u00b7 ' + (sug[i][1] === "komax" ? "Komax" : "Schleuniger") + '</button>';
      }
      filesEl.innerHTML = sh;
      subEl.textContent = T("apps_near", {n: sug.length});
      return;
    }
    filesEl.innerHTML = '<div class="empty">' + T("seal_notfound", {q: esc(raw)}) + '</div>';
    subEl.textContent = "";
  }

  function openApps(){
    mode = "apps";
    setBack(true);
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = T("apps_ph");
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
    qEl.placeholder = T("search_ph");
    filesTitle.hidden = true;
    foldersEl.hidden = false;
    render();
  }

  window.__pickApp = function(id){ qEl.value = id; renderApps(); };
  window.__searchApps = function(){ renderApps(); };

  function renderApps(){
    if (!appsMap){
      filesEl.innerHTML = '<div class="load">' + T("loading") + '</div>';
      return;
    }
    titleEl.textContent = T("card_apps");
    titleEl.hidden = false;
    crumbEl.hidden = true;
    var raw = (qEl.value || "").trim();
    var q = raw.toLowerCase();
    if (!q){
      filesEl.innerHTML = '<div class="empty">' + T("apps_hint") + '</div>'
        + '<button class="cat" type="button" style="margin:14px auto 0;display:block" onclick="window.__searchApps()">' + T("search_btn") + '</button>';
    subEl.textContent = appsRows ? T("apps_count", {n: appsRows.length}) : "";
      return;
    }
    var row = appsMap[q];
    if (!row){
      var sug = [], k;
      for (k in appsMap){ if (k.indexOf(q) !== -1){ sug.push(appsMap[k]); if (sug.length >= 15) break; } }
      if (sug.length){
        var sh = '<div class="empty">' + T("near_pick") + '</div>';
        for (var s = 0; s < sug.length; s++){
          sh += '<button class="cat" type="button" style="margin:8px auto 0;display:block" onclick="window.__pickApp(\'' + esc(sug[s][0]) + '\')">' + esc(sug[s][0]) + ' \u00b7 ' + esc(sug[s][1]) + '</button>';
        }
        filesEl.innerHTML = sh;
      subEl.textContent = T("apps_near", {n: sug.length});
        return;
      }
      filesEl.innerHTML = '<div class="empty">' + T("apps_notfound", {q: esc(raw)}) + '</div>';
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
          : (num > 0 ? '<span class="chip ok">' + T("chip_left", {n: num}) + '</span>' : '<span class="chip out">' + T("chip_none") + '</span>');
      } else if (st){
        chips += '<span class="chip ok">' + T("chip_available") + '</span>';
      } else {
        chips += '<span class="chip out">' + T("chip_out") + '</span>';
      }
      if (loc) chips += '<span class="chip loc">' + esc(loc) + '</span>';
      if (found && found.approx) chips += '<span class="chip loc">' + T("chip_approx", {ref: esc(st[0])}) + '</span>';
      html += '<div class="stockrow"><div class="pn">' + esc(ref) + '</div>'
        + '<div class="ds">' + esc(label) + '</div>'
        + '<div class="meta">' + chips + '</div></div>';
    }
    if (!count) html += '<div class="empty">' + T("apps_noparts") + '</div>';
    filesEl.innerHTML = html;
    subEl.textContent = T("parts_count", {n: count});
  }

  window.__moreStock = function(){ stockLimit += 80; renderStock(); };

  function renderStock(){
    if (!stockRows){
      filesEl.innerHTML = '<div class="load">' + T("loading") + '</div>';
      return;
    }
    var raw = (qEl.value || "").trim();
    var qc = compact(raw), qn = norm(raw);
    if (!raw){
      filesEl.innerHTML = '<div class="empty">' + T("stock_hint") + '</div>';
      titleEl.textContent = T("card_stock");
      titleEl.hidden = false;
      crumbEl.hidden = true;
      subEl.textContent = T("stock_total", {n: stockRows.length});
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
        qchip = '<span class="chip ok">' + T("chip_available") + '</span>';
      } else {
        var qnum = parseInt(qtyRaw.replace(/[^0-9-]/g, ""), 10);
        if (isNaN(qnum)){
          qchip = '<span class="chip loc">' + esc(qtyRaw) + '</span>';
        } else if (qnum > 0){
          qchip = '<span class="chip ok">' + T("chip_left", {n: qnum}) + '</span>';
        } else {
          qchip = '<span class="chip out">' + T("chip_none") + '</span>';
        }
      }
      html += '<div class="stockrow"><div class="pn">' + esc(r[0]) + '</div>'
        + (r[1] ? '<div class="ds">' + esc(r[1]) + '</div>' : '')
        + '<div class="meta">' + qchip
        + '<span class="chip loc">' + esc(r[2] || "\u2014") + '</span></div></div>';
    }
    if (hits.length > shown.length){
      html += '<button class="cat" type="button" style="margin:14px auto 0;display:block" onclick="window.__moreStock()">'
        + T("stock_more", {n: hits.length - shown.length}) + '</button>';
    }
    if (!raw && !shown.length){
      filesEl.innerHTML = '<div class="empty">' + T("stock_empty") + '</div>';
      return;
    }
    if (raw && !shown.length){
      filesEl.innerHTML = '<div class="empty">' + T("stock_notfound", {q: esc(raw)}) + '</div>';
    } else {
      filesEl.innerHTML = html;
    }
    titleEl.textContent = T("card_stock");
    titleEl.hidden = false;
    crumbEl.hidden = true;
    if (raw){
      subEl.textContent = T("stock_hits", {n: hits.length}) + (hits.length > shown.length ? T("stock_showing", {m: shown.length}) : "");
    } else {
      subEl.textContent = T("stock_all", {n: stockRows.length});
    }
  }

  var ALLOWED = __ALLOWED__;
  var IS_ADMIN = __ISADMIN__;
  function can(key){ return !ALLOWED || ALLOWED.indexOf(key) !== -1; }
  var SEARCH_READY = __SEARCHREADY__;
  var ASK_TIMEOUT_MS = 65000, ASK_RETRY_MS = 1500;
  var srch = {q: "", data: null, seq: 0, ai: null, aiBusy: false, aiErr: "", auto: false};

  function searchCardHtml(){
    return '<button class="stockcard" type="button" id="openSearch">'
      + '<span class="fico" style="background:#0ea5e922;color:#0ea5e9">'
      + '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">'
      + '<circle cx="11" cy="11" r="7"/><path d="m20 20-3.6-3.6"/><path d="M9 11h4M11 9v4"/></svg></span>'
      + '<span style="flex:1 1 auto"><b>' + T("card_search") + '</b>'
      + '<small>' + T("card_search_sub") + '</small></span>'
      + '<span class="fchev">\u203a</span></button>';
  }

  function openSearch(){
    mode = "search";
    setBack(true);
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = T("search_mode_ph");
    if (LANG === "ar"){ qEl.setAttribute("dir", "rtl"); qEl.style.textAlign = "right"; }

    if (LANG === "ar"){ searchWrap.classList.add("rtl"); }
    photoClear();
    foldersEl.hidden = true; foldersEl.innerHTML = "";
    filesTitle.hidden = true;
    srch = {q: "", data: null, seq: srch.seq + 1, ai: null, aiBusy: false, aiErr: ""};
    try { history.pushState({s: 1}, "", "#recherche"); } catch (e) {}
    setTimeout(function(){ try { qEl.focus(); } catch (e) {} }, 80);
    renderSearch();
  }

  function closeSearch(){
    mode = "browse";
    qEl.value = ""; clearEl.classList.remove("on");
    qEl.placeholder = T("search_ph");
    qEl.removeAttribute("dir");
    qEl.style.textAlign = "";
    searchWrap.classList.remove("rtl");
    photoClear();
    srch = {q: "", data: null, seq: srch.seq + 1, ai: null, aiBusy: false, aiErr: ""};
    filesTitle.hidden = true;
    foldersEl.hidden = false;
    render();
  }

  window.__srchPick = function(text){
    qEl.value = text;
    clearEl.classList.add("on");
    renderSearch();
    try { qEl.focus(); } catch (e) {}
  };

  /* ---- v58: البحث بالتصويرة (📷) ---- */
  var PHOTO_MAX = 8 * 1024 * 1024, PHOTO_TIMEOUT_MS = 75000;
  var ph = {busy: false, data: null, err: "", file: null, url: "", machine: "", name: ""};

  function syncCam(){
    var on = !!(can("search") && SEARCH_READY);
    if (camEl) camEl.hidden = !on;
    if (searchWrap) searchWrap.classList.toggle("cam", on);
  }

  function photoClear(){
    if (ph.url){ try { URL.revokeObjectURL(ph.url); } catch (e) {} }
    ph = {busy: false, data: null, err: "", file: null, url: "", machine: "", name: ""};
  }

  function photoMsg(code){
    var M = {
      no_key: "ph_no_key", timeout: "ph_timeout", gemini_failed: "ph_gemini_failed",
      bad_image: "ph_bad_image", bad_type: "ph_bad_image", too_big: "ph_too_big",
      empty: "ph_empty", forbidden: "ph_forbidden", index_missing: "index_missing",
      no_refs: "ph_no_refs", machine_unknown: "ph_machine_unknown",
      no_parts: "ph_no_parts", network: "ph_network"
    };
    return T(M[code] || "ph_failed");
  }

  function photoBoxHtml(){
    var h = '<div class="phbox">';
    h += ph.url ? '<img class="phthumb" src="' + esc(ph.url) + '" alt="photo">'
                : '<div class="phthumb phno">\ud83d\udcf7</div>';
    h += '<div class="phcol">';
    if (ph.busy){
      h += '<div class="phst"><span class="spin"></span><b>' + T("ph_reading") + '</b></div>';
    } else if (ph.err){
      var e = photoMsg(ph.err);
      h += '<div class="pherr"><b>' + esc(e) + '</b>'
         + '<button class="chipbtn" type="button" onclick="__photoRetry()">' + T("ph_retry") + '</button></div>';
    } else if (ph.data){
      var d = ph.data, i, chips = "";
      if (d.text) h += '<div class="phtext" dir="auto">' + esc(d.text) + '</div>';
      for (i = 0; i < (d.found || []).length; i++){
        chips += '<span class="phref ok">\u2713 ' + esc(d.found[i]) + '</span>';
      }
      for (i = 0; i < (d.missing || []).length; i++){
        chips += '<span class="phref no">' + esc(d.missing[i]) + '</span>';
      }
      if (d.type_label && d.type_label[0]){
        chips += '<span class="phref ty">' + esc(d.type_label[0]) + ' \u00b7 ' + esc(d.type_label[1]) + '</span>';
      }
      if (chips) h += '<div class="phchips">' + chips + '</div>';
    }
    h += '</div><button class="phx" type="button" onclick="__photoClose()" aria-label="' + T("ph_close") + '">×</button></div>';
    return h;
  }

  function photoPickHtml(d){
    var lab = (d.type_label && d.type_label[0]) || d.type || "";
    var h = '<div class="phpick"><b>' + T("ph_pick_type", {type: esc(lab)}) + '</b>'
      + '<div class="phgo"><input id="pmach" type="text" inputmode="search" autocomplete="off" '
      + 'placeholder="' + T("ph_machine_ph") + '" aria-label="' + T("ph_machine_ph") + '">'
      + '<button class="chipbtn" type="button" onclick="__photoMachineGo()">' + T("ph_show") + '</button></div>';
    if (d.machines && d.machines.length){
      h += '<div class="phmachines">';
      for (var i = 0; i < d.machines.length; i++){
        h += '<button class="chipbtn phm" type="button" data-pm="' + esc(d.machines[i].name) + '">'
          + esc(d.machines[i].name) + '<span class="n">' + esc(d.machines[i].files) + '</span></button>';
      }
      h += '</div>';
    }
    return h + '</div>';
  }

  function paintPhoto(){
    var d = ph.data;
    var html = '<div class="srch">' + photoBoxHtml();
    if (d && !ph.busy && !ph.err){
      var lab = (d.type_label && d.type_label[0]) || d.type || "";
      if (d.mode === "ref" && d.results && d.results.length){
        html += '<div class="refok"><span>✓ ' + T("ref_ok", {n: d.count}) + '</span></div>';
        html += sresHtml(d.results, (d.found && d.found[0]) || "");
      } else if (d.mode === "type" && d.results && d.results.length){
        html += '<div class="refok"><span>✓ ' + T("ph_type_label", {type: esc(lab), count: d.count})
          + ' · ' + esc(d.machine) + '</span></div>';
        html += sresHtml(d.results, (d.type_label && d.type_label[1]) || "");
      } else if (d.mode === "pick"){
        html += photoPickHtml(d);
      }
      if (d.mode === "ref" && d.missing && d.missing.length){
        html += '<div class="nearhead" dir="auto">' + T("near_results") + ' · '
          + esc(d.missing.join(' · ')) + '</div>';
      }
    }
    html += '</div>';
    filesEl.innerHTML = html;
    subEl.textContent = ph.busy ? "\u2026" : (d && d.count ? d.count + " \u0646\u062a\u064a\u062c\u0629" : "");
  }

  function photoUpload(file){
    if (!file) return;
    if (!/^image\//i.test(file.type || "")){ photoClear(); ph.err = "bad_type"; paintSearch(); return; }
    if (file.size > PHOTO_MAX){ photoClear(); ph.err = "too_big"; paintSearch(); return; }
    var url = "";
    try { url = URL.createObjectURL(file); } catch (e) { url = ""; }
    photoClear();
    ph.busy = true; ph.file = file; ph.url = url; ph.name = file.name || "";
    paintSearch();
    photoPost();
  }

  function photoPost(){
    if (!ph.file) return;
    var qs = ph.machine ? ("?machine=" + encodeURIComponent(ph.machine)) : "";
    ph.busy = true; ph.err = ""; ph.data = null;
    paintSearch();
    var opts = {method: "POST", body: ph.file, cache: "no-store",
                headers: {"Content-Type": ph.file.type || "image/jpeg"}};
    var ctl = null, timer = null, stopped = false;
    try {
      ctl = new AbortController();
      opts.signal = ctl.signal;
      timer = setTimeout(function(){ stopped = true; try { ctl.abort(); } catch (e) {} }, PHOTO_TIMEOUT_MS);
    } catch (e) { ctl = null; timer = null; }
    function done(){ if (timer){ clearTimeout(timer); timer = null; } }
    fetch("/api/photo" + qs, opts)
      .then(function(r){
        done();
        return r.json().then(function(j){ return {s: r.status, j: j}; },
                             function(){ return {s: r.status, j: null}; });
      })
      .then(function(res){
        var j = res.j || {};
        if (res.s === 401 || res.s === 403){ ph.busy = false; ph.err = "forbidden"; paintSearch(); return; }
        if (res.s === 413 || j.error === "too_big"){ ph.busy = false; ph.err = "too_big"; paintSearch(); return; }
        ph.busy = false;
        if (!j.ok){ ph.err = j.error || "network"; paintSearch(); return; }
        ph.err = ""; ph.data = j; paintSearch();
      })
      .catch(function(){
        done();
        ph.busy = false; ph.err = stopped ? "timeout" : "network"; paintSearch();
      });
  }

  window.__photoPick = function(){ try { camFileEl.click(); } catch (e) {} };
  window.__photoClose = function(){ photoClear(); paintSearch(); };
  window.__photoRetry = function(){
    var again = ph.err === "no_refs" || ph.err === "bad_image" || ph.err === "bad_type" || ph.err === "too_big";
    if (!again && ph.file){ photoPost(); return; }
    window.__photoPick();
  };
  window.__photoMachine = function(name){
    name = String(name == null ? "" : name).trim();
    if (!name || !ph.file) return;
    ph.machine = name;
    photoPost();
  };
  window.__photoMachineGo = function(){
    var el = document.getElementById("pmach");
    window.__photoMachine(el ? el.value : "");
  };

  try {
    // الديسكتوب: بلا capture (اختيار ملف عادي)، والموبايل: كاميرا خلفية
    if (camFileEl && window.matchMedia && !window.matchMedia("(pointer:coarse)").matches){
      camFileEl.removeAttribute("capture");
    }
  } catch (e) {}
  if (camEl){ camEl.addEventListener("click", function(){ window.__photoPick(); }); }
  if (camFileEl){
    camFileEl.addEventListener("change", function(){
      var f = camFileEl.files && camFileEl.files[0];
      try { camFileEl.value = ""; } catch (e) {}
      if (!f) return;
      if (mode !== "search") openSearch();
      photoUpload(f);
    });
  }
  syncCam();

  function stillOn(q){ return (qEl.value || "").trim() === q; }

  window.__askAI = function(){
    var q = (qEl.value || "").trim();
    if (!q || srch.aiBusy) return;
    srch.aiBusy = true; srch.aiErr = ""; srch.ai = null;
    paintSearch();
    var attempt = 0;
    function go(){
      attempt++;
      var opts = {cache: "no-store"}, ctl = null, timer = null;
      try {
        ctl = new AbortController();
        opts.signal = ctl.signal;
        timer = setTimeout(function(){ try { ctl.abort(); } catch (e) {} }, ASK_TIMEOUT_MS);
      } catch (e) { ctl = null; timer = null; }
      function stopTimer(){ if (timer) { clearTimeout(timer); timer = null; } }
      fetch("/api/ask?q=" + encodeURIComponent(q), opts)
        .then(function(r){ stopTimer(); if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
        .then(function(j){
          if (!stillOn(q)) return;
          srch.aiBusy = false;
          if (j && j.ok){ srch.ai = j; } else { srch.aiErr = (j && j.error) || "failed"; }
          paintSearch();
        })
        .catch(function(){
          stopTimer();
          if (!stillOn(q)) return;
          if (attempt < 2){ setTimeout(function(){ if (stillOn(q)) go(); }, ASK_RETRY_MS); return; }
          srch.aiBusy = false; srch.aiErr = "network"; paintSearch();
        });
    }
    go();
  };

  var SPARK = '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" style="flex:0 0 auto"><path d="M12 3.5l1.9 4.6 4.6 1.9-4.6 1.9L12 16.5l-1.9-4.6L5.5 10l4.6-1.9z"/><path d="M18.2 15.2l.8 1.9 1.9.8-1.9.8-.8 1.9-.8-1.9-1.9-.8 1.9-.8z"/></svg>';

  var STOPW = {de:1, la:1, le:1, les:1, des:1, du:1, et:1, un:1, une:1, en:1, au:1, aux:1, sur:1, pour:1,
               the:1, of:1, and:1, in:1, to:1, a:1, an:1, is:1, for:1, with:1, on:1, at:1, be:1};

  function wordChar(ch){ return !!ch && /[0-9a-z\u0600-\u06ff]/.test(ch); }

  function highlight(text, query){
    var raw = String(text == null ? "" : text);
    var terms = norm(query).split(/\s+/).filter(function(t){ return t.length >= 2 && !STOPW[t]; });
    if (!terms.length) return esc(raw);
    var nt = norm(raw);
    if (nt.length !== raw.length) return esc(raw);
    var spans = [], i, p, pos, len;
    for (i = 0; i < terms.length && spans.length < 30; i++){
      pos = 0; len = terms[i].length;
      while (true){
        p = nt.indexOf(terms[i], pos);
        if (p < 0) break;
        if (!wordChar(nt.charAt(p - 1)) && !wordChar(nt.charAt(p + len))){
          spans.push([p, p + len]);
          if (spans.length >= 30) break;
        }
        pos = p + len;
      }
    }
    if (!spans.length) return esc(raw);
    spans.sort(function(a, b){ return a[0] - b[0]; });
    var out = "", cursor = 0;
    for (i = 0; i < spans.length; i++){
      if (spans[i][0] < cursor) continue;
      out += esc(raw.slice(cursor, spans[i][0])) + "<mark>" + esc(raw.slice(spans[i][0], spans[i][1])) + "</mark>";
      cursor = spans[i][1];
    }
    out += esc(raw.slice(cursor));
    return out;
  }

  function searchHintHtml(){
    return '<div class="srchhint"><b>' + T("card_search") + '</b><br>'
      + T("search_hint")
      + '<div class="chips">'
      + '<button class="chipbtn" type="button" onclick="window.__srchPick(\'hauteur de sertissage\')">hauteur de sertissage</button>'
      + '<button class="chipbtn" type="button" onclick="window.__srchPick(\'courroie\')">courroie</button>'
      + '<button class="chipbtn" type="button" onclick="window.__srchPick(\'Zeta 633\')">Zeta 633</button>'
      + '<button class="chipbtn" type="button" onclick="window.__srchPick(\'PNOZ X2.1\')">PNOZ X2.1</button>'
      + '</div></div>';
      + '</div></div>';
  }

  function aiPanelHtml(){
    var q = (qEl.value || "").trim();
    if (!q || !srch.data || !srch.data.ai) return "";
    if (srch.aiBusy){
      return '<div class="aibox"><h3>' + SPARK + ' IA</h3>'
        + '<div class="ans"><span class="spin"></span><span>' + T("ai_busy") + '</span></div>'
        + '<div class="ainote">' + T("ai_note") + '</div></div>';
    }
    if (srch.ai){
      var srcs = "", i, s;
      for (i = 0; i < srch.ai.sources.length; i++){
        s = srch.ai.sources[i];
        srcs += '<a dir="auto" href="' + esc(s.url) + '" target="_blank" rel="noopener noreferrer">[' + (i + 1) + '] ' + esc(s.title) + ' · page ' + esc(s.page) + '</a>';
      }
      return '<div class="aibox"><h3>' + SPARK + ' ' + T("ai_answer") + '</h3>'
        + (srch.auto ? '<div class="ainote">' + T("ai_auto_note") + '</div>' : '')
        + '<div class="ans" dir="auto">' + highlight(srch.ai.answer, raw) + '</div>'
        + (srcs ? '<div class="srcs">' + T("ai_sources") + srcs + '</div>' : '')
        + '</div>';
    }
    if (srch.aiErr){
      var msg = T(srch.aiErr === "no_hits" ? "ai_no_extract" : "ai_unreachable");


      return '<div class="aibox"><h3>' + SPARK + ' IA</h3><div class="ans">' + msg + '</div></div>';
    }
    return '<div class="aiwrap"><button class="aibtn" type="button" onclick="window.__askAI()">'
      + '<span style="display:flex;align-items:center;gap:8px">' + SPARK + T("ai_ask") + "</span>"
      + '<span class="sp">' + T("ai_ask_sub") + '</span></button></div>';
  }

  function srowHtml(r, raw){
    return '<div class="srow">'
      + '<div class="srowhead">'
      + '<a class="srowtitle" dir="auto" href="' + esc(r.url) + '" target="_blank" rel="noopener noreferrer">' + esc(r.title) + '</a>'
      + (r.hidden ? '<span class="hchip">' + T("hidden_chip") + '</span>' : '')
      + (r.copies > 1 ? '<span class="cpchip">' + T("copies_chip", {n: esc(r.copies)}) + '</span>' : '')
      + (r.occ > 1 ? '<span class="occchip">' + esc(r.occ) + '\u00d7</span>' : '')
      + '<span class="pgchip">' + T("page_chip", {n: esc(r.page)}) + '</span>'
      + (r.pdf ? '<a class="pdfchip" href="' + esc(r.pdf) + '" target="_blank" rel="noopener noreferrer">PDF</a>' : '')
      + '</div>'
      + '<a class="srowmain" href="' + esc(r.url) + '" target="_blank" rel="noopener noreferrer">'
      + (r.path ? '<div class="spath" dir="auto">' + esc(r.path) + '</div>' : '')
      + '<div class="ssnip" dir="auto">' + highlight(r.snippet, raw) + '</div>'
      + '</a></div>';
  }

  function sresHtml(list, raw){
    var h = '<div class="sres">', i;
    for (i = 0; i < list.length; i++){ h += srowHtml(list[i], raw); }
    return h + '</div>';
  }

  function paintSearch(){
    var raw = (qEl.value || "").trim();
    titleEl.textContent = T("card_search");
    titleEl.hidden = false;
    crumbEl.hidden = true;
    if (ph.busy || ph.err || ph.data){ paintPhoto(); return; }
    if (!raw){ filesEl.innerHTML = searchHintHtml(); subEl.textContent = ""; return; }
    if (!srch.data || srch.data.q !== raw){
      filesEl.innerHTML = '<div class="load">' + T("search_loading") + '</div>';
      subEl.textContent = "";
      return;
    }
    var d = srch.data, i, r;
    if (!d.ready){
      filesEl.innerHTML = '<div class="empty">' + T("index_missing") + '</div>';
      subEl.textContent = "";
      return;
    }
    var html = '<div class="srch">' + aiPanelHtml();
    if (d.ref_like){
      if (d.ref_match){
        html += '<div class="refok"><span>✓ ' + T("ref_ok", {n: d.results.length}) + '</span></div>';
      } else {
        html += '<div class="refbox"><b>' + T("ref_missing", {q: esc(raw)}) + '</b></div>';
      }
    }
    if (d.results.length){
      html += sresHtml(d.results, raw);
    } else if (!d.ref_like){
      html += '<div class="empty">' + T("nothing_found", {q: esc(raw)}) + '</div>';
    }
    if (d.near && d.near.length){
      html += '<div class="nearhead" dir="auto">' + T("near_results") + '</div>';
      html += sresHtml(d.near, raw);
    }
    html += '</div>';
    filesEl.innerHTML = html;
    subEl.textContent = d.results.length ? T("results_count", {n: d.count}) : "";
  }

  function renderSearch(){
    var raw = (qEl.value || "").trim();
    if (!raw){ srch.data = null; srch.ai = null; srch.aiErr = ""; paintSearch(); return; }
    if (srch.data && srch.data.q === raw){ paintSearch(); return; }
    if (raw.length < 2){ paintSearch(); return; }
    var seq = ++srch.seq;
    srch.ai = null; srch.aiErr = ""; srch.aiBusy = false; srch.auto = false;
    filesEl.innerHTML = '<div class="load">' + T("search_loading") + '</div>';
    fetch("/api/search?q=" + encodeURIComponent(raw) + "&limit=30", {cache: "no-store"})
      .then(function(r){ if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(j){
        if (seq !== srch.seq) return;
        srch.data = j; srch.auto = false;
        paintSearch();
        if (j && j.ready && j.ai && !j.ref_like && (!j.results || !j.results.length)){
          srch.auto = true;
          window.__askAI();
        }
      })
      .catch(function(){
        if (seq !== srch.seq) return;
        filesEl.innerHTML = '<div class="empty">' + T("search_err") + '</div>';
      });
  }

  function __searchBoot(){
    var h = "";
    try { h = String(location.hash || ""); } catch (e) { h = ""; }
    if (h.indexOf("#recherche") !== 0) return;
    var m = h.match(/[?&]q=([^&]*)/);
    openSearch();
    if (m){
      var q = "";
      try { q = decodeURIComponent(m[1].replace(/\+/g, " ")); } catch (e) { q = m[1]; }
      qEl.value = q; clearEl.classList.add("on"); renderSearch();
    }
  }

  function load(id, cb){
    if (cache[id]){ render(); if (cb) cb(); return; }
    foldersEl.innerHTML = "";
    filesEl.innerHTML = '<div class="load">' + T("loading") + '</div>';
    filesTitle.hidden = true;
    fetch("/api/list?id=" + encodeURIComponent(id), {cache: "no-store"})
      .then(function(r){ if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(json){ cache[id] = json; render(); if (cb) cb(); })
      .catch(function(){
        filesEl.innerHTML = '<div class="empty">' + T("folder_load_err") + '<br><button class="cat" style="margin-top:12px" onclick="location.reload()">' + T("retry") + '</button></div>';
    subEl.textContent = T("offline");
      });
  }

  filesEl.addEventListener("keydown", function(ev){
    if (ev.key === "Enter" && ev.target && ev.target.id === "pmach"){
      ev.preventDefault();
      window.__photoMachineGo();
    }
  });
  filesEl.addEventListener("click", function(ev){
    var pm = ev.target.closest("[data-pm]");
    if (pm){ window.__photoMachine(pm.getAttribute("data-pm") || ""); return; }
    var hq = ev.target.closest("[data-hq]");
    if (hq){
      var hqq = hq.getAttribute("data-hq") || "";
      openSearch();
      qEl.value = hqq; clearEl.classList.add("on");
      renderSearch();
      return;
    }
    var hb = ev.target.closest("[data-hide]");
    if (!hb) return;
    ev.preventDefault();
    if (hb.disabled) return;
    hb.disabled = true;
    var body = "id=" + encodeURIComponent(hb.dataset.hide)
      + "&act=" + encodeURIComponent(hb.dataset.act)
      + "&title=" + encodeURIComponent(hb.dataset.name || "")
      + "&json=1";
    fetch("/staff/hide", {method: "POST", body: body, cache: "no-store",
      headers: {"Content-Type": "application/x-www-form-urlencoded"}})
      .then(function(r){ return r.json(); })
      .then(function(j){
        if (!j || !j.ok) throw new Error("refus");
        delete cache[currentId()];
        load(currentId());
      })
      .catch(function(){ hb.disabled = false; hb.textContent = T("err_label"); });
  });

  foldersEl.addEventListener("click", function(ev){
    if (ev.target.closest("#openStock")){ openStock(); return; }
    if (ev.target.closest("#openApps")){ openApps(); return; }
    if (ev.target.closest("#openSeal")){ openSeal(); return; }
    if (ev.target.closest("#openSearch")){ openSearch(); return; }
    if (ev.target.closest("#openPrevention")){ location.href = "/prevention"; return; }
    if (ev.target.closest("#openDowntime")){ location.href = "/downtime"; return; }
    if (ev.target.closest("#openHistory")){ openHistory(); return; }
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
    if (mode === "search"){ closeSearch(); return; }
    if (mode === "history"){ closeHistory(); return; }
    if (!stack.length) return;
    stack.pop();
    qEl.value = ""; clearEl.classList.remove("on");
    window.scrollTo(0, 0);
    load(currentId());
  });

  backEl.addEventListener("click", function(){
    if (mode === "stock"){ closeStock(); try { history.replaceState(null, "", location.pathname); } catch (e) {} return; }
    if (mode === "apps"){ closeApps(); try { history.replaceState(null, "", location.pathname); } catch (e) {} return; }
    if (mode === "seal"){ closeSeal(); try { history.replaceState(null, "", location.pathname); } catch (e) {} return; }
    if (mode === "search"){ closeSearch(); try { history.replaceState(null, "", location.pathname); } catch (e) {} return; }
    if (mode === "history"){ closeHistory(); try { history.replaceState(null, "", location.pathname); } catch (e) {} return; }
    if (!stack.length) return;
    stack.pop();
    qEl.value = ""; clearEl.classList.remove("on");
    try { history.pushState({d: stack.length}, "", stack.length ? "#" + encodeURIComponent(currentId()) : location.pathname); } catch (e) {}
    window.scrollTo(0, 0);
    load(currentId());
  });

  var t = null;
  qEl.addEventListener("input", function(){
    if (ph.busy || ph.err || ph.data){ photoClear(); }
    clearEl.classList.toggle("on", qEl.value.length > 0);
    if (t) clearTimeout(t);
    t = setTimeout(function(){ if (mode === "stock") renderStock(); else if (mode === "apps") renderApps(); else if (mode === "seal") renderSeal(); else if (mode === "search") renderSearch(); else render(); }, 120);
  });
  clearEl.addEventListener("click", function(){
    qEl.value = ""; clearEl.classList.remove("on"); if (mode === "stock") renderStock(); else if (mode === "apps") renderApps(); else if (mode === "seal") renderSeal(); else if (mode === "search") renderSearch(); else render(); qEl.focus();
  });

  var SUPEL = document.getElementById("supportBtn");
  if (SUPEL){
    var supTs = Date.now();
    SUPEL.addEventListener("click", function(ev){
      var base = SUPEL.getAttribute("href") || "";
      if (!base) return;
      var extra = "\nLien : " + location.href;
      function go(url){
        try { SUPEL.setAttribute("href", url + encodeURIComponent(extra)); } catch (e) {}
      }
      if (Date.now() - supTs > 300000){
        ev.preventDefault();
        fetch("/api/support?p=" + encodeURIComponent(location.hash || "/"), {cache: "no-store"})
          .then(function(r){ return r.json(); })
          .then(function(j){
            supTs = Date.now();
            if (j && j.open && j.url){ location.href = j.url + encodeURIComponent(extra); return; }
            var w = document.getElementById("supportWrap");
            if (w && j && j.hours_html){ w.innerHTML = j.hours_html; }
          })
          .catch(function(){ location.href = base + encodeURIComponent(extra); });
        return false;
      }
      go(base);
      return true;
    });
  }

  load("");
  if ((location.hash || "") === "#historique"){ openHistory(); }
  if (SEARCH_READY && can("search")) __searchBoot();
  if ("serviceWorker" in navigator){
    window.addEventListener("load", function(){
      navigator.serviceWorker.register("/sw.js", {updateViaCache: "none"})
        .then(function(reg){ try { reg.update(); } catch (e) {} })
        .catch(function(){});
    });
  }
})();
</script>
<script>__UI_BAR_JS__</script>
</body>
</html>
"""

# ---------------------------------------------------------------------------
# v37: تسجيل الدخول (اسم + كود قصير) + جلسة 30 يوما + من هو متصل الآن
# كل هذا في الويب فقط: بوت تلغرام لا يتغير.
# ---------------------------------------------------------------------------
SESSION_COOKIE = "aounik2_session"
SESSION_DAYS = 30
ONLINE_WINDOW = 600  # ثانية: من نشط في آخر 10 دقائق يظهر «متصل الآن»
LOGIN_MAX_FAILS = 8
LOGIN_WINDOW = 600

PUBLIC_PATHS = {
    "/login",
    "/diag-k7m2x9zq",
    "/logout",
    "/healthz",
    "/health",
    "/manifest.webmanifest",
    "/sw.js",
    "/icon.svg",
    "/icon-192.png",
    "/icon.png",
    "/icon-512.png",
    "/favicon.ico",
    "/.well-known/assetlinks.json",
}

_USERS_LOCK = threading.Lock()
_SESSIONS: Dict[str, Dict[str, Any]] = {}
_FAILS: Dict[str, List[float]] = {}
_CODE_RE = re.compile(r"^\d{3,6}$")

USERS_FILE_NAME = re.sub(r"[^A-Za-z0-9._-]", "", _env("USERS_FILE_NAME") or "_users.json") or "_users.json"
# v39: ملف محلي للائحة المستخدمين، باش تبديلات المدير تعيش بلا Drive.
USERS_PATH_ENV = (_env("USERS_PATH") or "").strip()
USERS_VOLUME_DIR = "/data"  # وحدة تخزين Railway (Volume) كتربط هنا
_USERS_PATH_CACHE: Dict[str, str] = {}
_USERS_FILE_LOCK = threading.Lock()


def users_path() -> str:
    """مسار الملف المحلي: USERS_PATH، وإلا /data (وحدة تخزين)، وإلا مجلد التطبيق."""
    cached = _USERS_PATH_CACHE.get("path")
    if cached:
        return cached
    if USERS_PATH_ENV:
        path = USERS_PATH_ENV
    elif os.path.isdir(USERS_VOLUME_DIR) and os.access(USERS_VOLUME_DIR, os.W_OK):
        path = os.path.join(USERS_VOLUME_DIR, USERS_FILE_NAME)
    else:
        path = str(BASE_DIR / USERS_FILE_NAME)
    _USERS_PATH_CACHE["path"] = path
    return path
_USERS: Dict[str, Any] = {"list": [], "source": "none", "saved": False, "error": "", "id": "",
                          "hidden": []}
# v44: لائحة عالمية واحدة للملفات المخفية (ماشي لكل شخص).
_HIDDEN_RE = re.compile(r"^[A-Za-z0-9_-]{10,80}$")
_USERS_BOOTED = {"done": False}
_SA_WRITE_SCOPE = "https://www.googleapis.com/auth/drive"


def _seed_from_env() -> Tuple[List[Dict[str, Any]], str]:
    """قائمة أولية من USERS_JSON، وإلا مستخدم واحد من ADMIN_CODE."""
    raw = _env("USERS_JSON")
    users: List[Dict[str, Any]] = []
    if raw:
        data: Any = None
        try:
            data = json.loads(raw)
        except (ValueError, TypeError):
            log.warning("USERS_JSON ليس JSON صحيحا - تجاهلته.")
        if isinstance(data, dict):
            data = data.get("users") or data.get("staff") or []
        if isinstance(data, list):
            for row in data:
                if not isinstance(row, dict):
                    continue
                name = str(row.get("name") or row.get("nom") or "").strip()
                code = str(row.get("code") or "").strip()
                if not name or not code:
                    log.warning("USERS_JSON: سطر بلا name أو بلا code - تخطيته.")
                    continue
                users.append({"name": name[:40], "code": code[:12], "admin": bool(row.get("admin")),
                              "sections": _norm_sections(row.get("sections"))})
        if users:
            return _clean_users(users), "USERS_JSON"
        log.warning("USERS_JSON فارغ أو غير صالح. كل مستخدم يحتاج name و code.")
    admin_code = _env("ADMIN_CODE")
    if admin_code:
        admin_name = (_env("ADMIN_NAME") or "Admin")[:40]
        return [{"name": admin_name, "code": admin_code[:12], "admin": True}], "ADMIN_CODE"
    return [], "none"


def _clean_hidden(value: Any) -> List[Dict[str, str]]:
    """v44: لائحة الملفات المخفية [{"id","t","p"}]: بلا تكرار وبمعرّفات صحيحة."""
    if isinstance(value, dict):
        value = value.get("files") or value.get("ids") or []
    if not isinstance(value, list):
        return []
    out: List[Dict[str, str]] = []
    seen = set()
    for item in value:
        if isinstance(item, str):
            item = {"id": item}
        if not isinstance(item, dict):
            continue
        fid = str(item.get("id") or "").strip()
        if not _HIDDEN_RE.match(fid) or fid in seen:
            continue
        seen.add(fid)
        row: Dict[str, str] = {"id": fid}
        title = " ".join(str(item.get("t") or item.get("title") or "").split())[:120]
        if title:
            row["t"] = title
        path = " ".join(str(item.get("p") or item.get("path") or "").split())[:200]
        if path:
            row["p"] = path
        out.append(row)
        if len(out) >= 5000:
            break
    return out


def _clean_users(rows: Any) -> List[Dict[str, Any]]:
    """ينظف ما يُقرأ: بلا سطر مكرر تماما، وبلا كود مكرر.

    v38: اسمان يتطابقان بعد تجاهل النقط والمسافات يبقاو بجوج فـ اللائحة،
    والدخول بذلك الاسم كيفشل بدل ما نختار واحد منهم بالغلط.
    """
    out: List[Dict[str, Any]] = []
    seen_codes = set()
    seen_rows = set()
    seen_names = set()
    if not isinstance(rows, list):
        return out
    for row in rows:
        if not isinstance(row, dict):
            continue
        name = str(row.get("name") or "").strip()[:40]
        code = str(row.get("code") or "").strip()[:12]
        if not name or not code:
            continue
        key = _norm_name(name)
        if (key, code) in seen_rows or code in seen_codes:
            log.warning("قائمة المستخدمين: سطر مكرر - تخطيته.")
            continue
        if key in seen_names:
            log.warning("قائمة المستخدمين: اسم مكرر بعد التطبيع - الدخول به ممنوع حتى يصلحه المدير.")
        seen_names.add(key)
        seen_rows.add((key, code))
        seen_codes.add(code)
        row_out: Dict[str, Any] = {"name": name, "code": code, "admin": bool(row.get("admin"))}
        if "sections" in row:
            row_out["sections"] = _norm_sections(row.get("sections"))
        out.append(row_out)
    return out


def _drive_err(resp: Any) -> str:
    """سبب قصير بلا أسرار: رمز HTTP + رسالة Google."""
    try:
        code = int(getattr(resp, "status_code", 0) or 0)
    except (TypeError, ValueError):
        code = 0
    reason = ""
    try:
        data = resp.json()
        err = (data or {}).get("error") or {}
        reason = str(err.get("message") or "")
    except Exception:  # noqa: BLE001
        reason = ""
    reason = " ".join(reason.split())[:160]
    if code == 403:
        return "HTTP 403 · accès refusé (%s)" % (reason or "le compte de service n'a pas le droit d'écrire")
    if code == 404:
        return "HTTP 404 · introuvable"
    return ("HTTP %d · %s" % (code, reason)).strip(" ·")


def drive_users_find() -> Optional[str]:
    """معرّف ملف المستخدمين داخل مجلد الكتالوج، أو None إن لم يوجد."""
    q = "name = '%s' and '%s' in parents and trashed = false" % (USERS_FILE_NAME, DRIVE_ROOT_ID)
    resp = requests.get(
        "https://www.googleapis.com/drive/v3/files",
        params={
            "q": q,
            "fields": "files(id,name,modifiedTime)",
            "pageSize": "10",
            "supportsAllDrives": "true",
            "includeItemsFromAllDrives": "true",
        },
        headers={"Authorization": "Bearer " + _sa_token(scope=_SA_WRITE_SCOPE)},
        timeout=25,
    )
    resp.raise_for_status()
    files = (resp.json() or {}).get("files") or []
    if not files:
        return None
    return str(files[0].get("id") or "") or None


def _parse_users_doc(data: Any) -> Tuple[List[Dict[str, Any]], List[Dict[str, str]]]:
    """v44: الملف ولا شي JSON: لائحة قديمة، ولا {"users": [...], "hidden": [...]}."""
    hidden: Any = []
    if isinstance(data, dict):
        hidden = data.get("hidden") or data.get("fichiers_masques") or []
        data = data.get("users") or data.get("staff") or []
    return _clean_users(data), _clean_hidden(hidden)


def _users_doc(rows: List[Dict[str, Any]], hidden: List[Dict[str, str]]) -> Dict[str, Any]:
    return {"users": rows, "hidden": hidden}


def drive_users_read() -> Tuple[Optional[List[Dict[str, Any]]], List[Dict[str, str]], str]:
    """(قائمة، مخفيين، "") عند النجاح، أو (None، []، سبب) عند الخطأ."""
    if not _sa_on():
        return None, [], "GOOGLE_SA_JSON غير مضبوط"
    try:
        fid = drive_users_find()
        if not fid:
            return None, [], "absent"
        resp = requests.get(
            "https://www.googleapis.com/drive/v3/files/" + quote(fid, safe=""),
            params={"alt": "media", "supportsAllDrives": "true"},
            headers={"Authorization": "Bearer " + _sa_token(scope=_SA_WRITE_SCOPE)},
            timeout=25,
        )
        if resp.status_code != 200:
            return None, [], _drive_err(resp)
        data = json.loads(resp.content.decode("utf-8"))
        rows, hidden = _parse_users_doc(data)
        return rows, hidden, ""
    except requests.RequestException as exc:
        return None, [], "réseau · %s" % type(exc).__name__
    except Exception as exc:  # noqa: BLE001
        return None, [], "lecture · %s" % type(exc).__name__


def drive_users_write(rows: List[Dict[str, Any]], hidden: Optional[List[Dict[str, str]]] = None) -> str:
    """يكتب القائمة والملفات المخفية في Drive. يرجع "" عند النجاح أو سبب الفشل."""
    if not _sa_on():
        return "GOOGLE_SA_JSON غير مضبوط"
    body = json.dumps(_users_doc(rows, hidden or []), ensure_ascii=False, indent=1).encode("utf-8")
    token = _sa_token(scope=_SA_WRITE_SCOPE)
    try:
        fid = _USERS.get("id") or drive_users_find()
        if fid:
            resp = requests.patch(
                "https://www.googleapis.com/upload/drive/v3/files/" + quote(str(fid), safe=""),
                params={"uploadType": "media", "supportsAllDrives": "true", "fields": "id,modifiedTime"},
                headers={"Authorization": "Bearer " + token, "Content-Type": "application/json; charset=UTF-8"},
                data=body,
                timeout=30,
            )
            if resp.status_code == 200:
                _USERS["id"] = str(fid)
                return ""
            return _drive_err(resp)
        boundary = "aounik2usersboundary"
        meta = json.dumps(
            {"name": USERS_FILE_NAME, "parents": [DRIVE_ROOT_ID], "mimeType": "application/json"},
            ensure_ascii=False,
        ).encode("utf-8")
        payload = (
            b"--" + boundary.encode() + b"\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n"
            + meta
            + b"\r\n--" + boundary.encode() + b"\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n"
            + body
            + b"\r\n--" + boundary.encode() + b"--\r\n"
        )
        resp = requests.post(
            "https://www.googleapis.com/upload/drive/v3/files",
            params={"uploadType": "multipart", "supportsAllDrives": "true", "fields": "id"},
            headers={
                "Authorization": "Bearer " + token,
                "Content-Type": "multipart/related; boundary=" + boundary,
            },
            data=payload,
            timeout=30,
        )
        if resp.status_code not in (200, 201):
            return _drive_err(resp)
        _USERS["id"] = str((resp.json() or {}).get("id") or "")
        return ""
    except requests.RequestException as exc:
        return "réseau · %s" % type(exc).__name__
    except Exception as exc:  # noqa: BLE001
        return "écriture · %s" % type(exc).__name__


def users_file_read() -> Tuple[Optional[List[Dict[str, Any]]], List[Dict[str, str]], str]:
    """(قائمة، مخفيين، "") أو (None، []، سبب). «absent» إذا ما كانش الملف."""
    path = users_path()
    try:
        with open(path, "rb") as fh:
            raw = fh.read()
    except FileNotFoundError:
        return None, [], "absent"
    except OSError as exc:
        return None, [], "lecture · %s" % type(exc).__name__
    try:
        data = json.loads(raw.decode("utf-8"))
    except (ValueError, UnicodeDecodeError):
        return None, [], "json"
    rows, hidden = _parse_users_doc(data)
    if not rows:
        return None, hidden, "vide"
    return rows, hidden, ""


def users_file_write(rows: List[Dict[str, Any]], hidden: Optional[List[Dict[str, str]]] = None) -> str:
    """يكتب القائمة فـ الملف المحلي بكتابة ذرية (ملف مؤقت ثم os.replace). يرجع "" أو السبب."""
    path = users_path()
    body = json.dumps(_users_doc(rows, hidden or []), ensure_ascii=False, indent=1)
    tmp = path + ".tmp"
    with _USERS_FILE_LOCK:
        try:
            folder = os.path.dirname(path)
            if folder and not os.path.isdir(folder):
                os.makedirs(folder, exist_ok=True)
            with open(tmp, "w", encoding="utf-8") as fh:
                fh.write(body)
                fh.flush()
                os.fsync(fh.fileno())
            os.replace(tmp, path)
            return ""
        except OSError as exc:
            try:
                os.unlink(tmp)
            except OSError:
                pass
            return "fichier · %s" % type(exc).__name__


def users_save() -> bool:
    """يكتب القائمة: Drive إذا كان مضبوطا، وإلا (أو إذا فشل) الملف المحلي.

    v39: الفشل فـ بجوج ما كيسقطش التطبيق: نكمل فـ الذاكرة مع تحذير فـ /staff.
    """
    rows = [dict(u) for u in _USERS["list"]]
    hidden = [dict(h) for h in (_USERS.get("hidden") or [])]
    drive_err = drive_users_write(rows, hidden) if _sa_on() else "Drive غير مضبوط"
    if not drive_err:
        with _USERS_LOCK:
            _USERS["saved"] = True
            _USERS["error"] = ""
            _USERS["source"] = "drive"
        return True
    file_err = users_file_write(rows, hidden)
    if not file_err:
        with _USERS_LOCK:
            _USERS["saved"] = True
            _USERS["error"] = ""
            _USERS["source"] = "file"
        log.info("Drive غير متاح (%s): حفظت %d مستخدم فـ الملف المحلي (%s).", drive_err, len(rows), users_path())
        return True
    with _USERS_LOCK:
        _USERS["saved"] = False
        _USERS["error"] = file_err
    log.warning(
        "تعذر حفظ المستخدمين (Drive: %s · الملف: %s). التبديلات فـ الذاكرة فقط.",
        drive_err,
        file_err,
    )
    return False


def users_load() -> None:
    """Drive أولا، وإلا الملف المحلي، وإلا USERS_JSON، وإلا ADMIN_CODE.

    v39: الملف المحلي كيجي قبل USERS_JSON، حتى ما يرجعش البذر القديم فوق
    اللائحة اللي بدل فيها المدير من /staff.
    """
    path = users_path()
    rows, hidden, drive_err = drive_users_read()
    if rows:
        with _USERS_LOCK:
            _USERS.update({"list": rows, "hidden": hidden, "source": "drive", "saved": True, "error": ""})
        log.info("تسجيل الدخول: %d مستخدم من Drive (%s) و%s ملف مخفي.",
                 len(rows), USERS_FILE_NAME, len(hidden))
        return
    if drive_err:
        log.info("Drive للمستخدمين غير متاح (%s).", drive_err)
    local, hidden, file_err = users_file_read()
    if local:
        with _USERS_LOCK:
            _USERS.update({"list": local, "hidden": hidden, "source": "file", "saved": True, "error": ""})
        log.info("تسجيل الدخول: %d مستخدم من الملف المحلي (%s) و%s ملف مخفي.",
                 len(local), path, len(hidden))
        return
    if file_err and file_err != "absent":
        log.warning("تعذر قراءة الملف المحلي %s (%s).", path, file_err)
    seed, source = _seed_from_env()
    with _USERS_LOCK:
        _USERS.update({"list": seed, "hidden": [], "source": source, "saved": False, "error": ""})
    if seed:
        if users_save():
            log.info("تسجيل الدخول: %d مستخدم من %s، وحفظتهم فـ %s (%s).",
                     len(seed), source, _USERS.get("source"), path)
        else:
            log.warning("تسجيل الدخول: %d مستخدم من %s، فـ الذاكرة فقط (لا Drive لا ملف).",
                        len(seed), source)
        return
    _USERS.update({"list": [], "hidden": [], "source": "none", "saved": False})
    log.warning(
        "تسجيل الدخول غير مفعّل: لا Drive، لا ملف محلي (%s)، لا USERS_JSON، لا ADMIN_CODE. "
        "الكتالوج مفتوح للجميع كما كان.",
        path,
    )


def users_boot() -> None:
    with _USERS_LOCK:
        if _USERS_BOOTED["done"]:
            return
        _USERS_BOOTED["done"] = True
    users_load()


def users_list() -> List[Dict[str, Any]]:
    with _USERS_LOCK:
        return [dict(u) for u in _USERS["list"]]


def hidden_list() -> List[Dict[str, str]]:
    """لائحة الملفات المخفية (نسخة)."""
    with _USERS_LOCK:
        return [dict(r) for r in (_USERS.get("hidden") or [])]


def hidden_ids() -> set:
    """مجموعة معرّفات الملفات المخفية."""
    with _USERS_LOCK:
        return {str(r.get("id")) for r in (_USERS.get("hidden") or []) if r.get("id")}


def sess_is_admin(sess: Optional[Dict[str, Any]]) -> bool:
    """واش هاد الجلسة ديال المدير؟ (المدير كيشوف الملفات المخفية).

    v49: كان سميتها is_admin بحال دالة تلغرام، وكانت كتغلب عليها فـ الاستيراد
    (الاسم كيتعاود)، وهذا كان كيكسر /help وأوامر المدير فـ تلغرام. دابا سمية بوحدها.
    """
    return bool(sess and sess.get("admin"))


def hidden_set(fid: str, hide: bool, title: str = "", path: str = "") -> str:
    """v44: كيخبي ملف ولا كيرجعو. كيتسجل مع لائحة المستخدمين (نفس الملف)."""
    fid = str(fid or "").strip()
    if not _HIDDEN_RE.match(fid):
        return "ebadfile"
    with _USERS_LOCK:
        rows = [dict(r) for r in (_USERS.get("hidden") or []) if r.get("id") != fid]
        if hide:
            row: Dict[str, str] = {"id": fid}
            t = " ".join(str(title or "").split())[:120]
            if t:
                row["t"] = t
            p = " ".join(str(path or "").split())[:200]
            if p:
                row["p"] = p
            rows.insert(0, row)
        _USERS["hidden"] = rows[:5000]
        total = len(_USERS["hidden"])
    users_save()
    log.info("staff: %s ملف (%d مخفي دابا).", "خبيت" if hide else "بينت", total)
    return ""


def users_source() -> str:
    return str(_USERS.get("source") or "none")


def users_saved() -> bool:
    return bool(_USERS.get("saved"))


def users_error() -> str:
    return str(_USERS.get("error") or "")


def auth_enabled() -> bool:
    """بلا مستخدمين: لا نحبس أحدا (حتى لا يُقفل صاحب المتجر على نفسه)."""
    return bool(_USERS["list"])


# v38: النقط والشرطات والفواصل والمسافات ما كتحسبش فـ الاسم.
_NAME_SKIP_RE = re.compile(r"[\s.\-\_'’‘`´,]+")


def _norm_name(text: str) -> str:
    """مفتاح الاسم: بلا مسافات ولا نقط ولا شرطات (v38).

    Y.AOUNI = Y. AOUNI = y aouni = y-aouni → نفس المفتاح.
    """
    flat = unicodedata.normalize("NFKC", str(text or "")).casefold()
    return _NAME_SKIP_RE.sub("", flat)


def _code_eq(stored: str, given: str) -> bool:
    """مقارنة كود بزمن ثابت. أي حرف غير ASCII فـ المُدخل = لا يطابق."""
    try:
        return hmac.compare_digest(str(stored), str(given))
    except TypeError:
        return False


def _check_new(name: str, code: str, ignore: str = "") -> str:
    if not name or len(name) > 40:
        return "ename"
    if not _CODE_RE.match(code):
        return "ecode"
    key = _norm_name(name)
    for user in _USERS["list"]:
        same = _norm_name(user["name"]) == _norm_name(ignore) and ignore
        if _norm_name(user["name"]) == key and not same:
            return "edupname"
        if str(user["code"]) == code and not same:
            return "edupcode"
    return ""


def users_add(name: str, code: str, admin: bool, sections: Optional[List[str]] = None) -> str:
    name = " ".join(str(name or "").split())[:40]
    code = "".join(str(code or "").split())[:12]
    with _USERS_LOCK:
        err = _check_new(name, code)
        if err:
            return err
        _USERS["list"].append({"name": name, "code": code, "admin": bool(admin),
                               "sections": _norm_sections(sections)})
    users_save()
    log.info("staff: أضفت مستخدما%s", " (admin)" if admin else "")
    return ""


def users_set_code(name: str, code: str) -> str:
    code = "".join(str(code or "").split())[:12]
    if not _CODE_RE.match(code):
        return "ecode"
    with _USERS_LOCK:
        target = None
        for user in _USERS["list"]:
            if _norm_name(user["name"]) == _norm_name(name):
                target = user
                break
        if target is None:
            return "enouser"
        for user in _USERS["list"]:
            if user is not target and str(user["code"]) == code:
                return "edupcode"
        target["code"] = code
    users_save()
    log.info("staff: بدلت كود واحد من العمال")
    return ""


def users_set_sections(name: str, sections: Optional[List[str]]) -> str:
    """v42: أقسام واحد بعينه. None = كل الأقسام، لائحة خاوية = حتى قسم."""
    keys = _norm_sections(sections)
    with _USERS_LOCK:
        target = None
        for user in _USERS["list"]:
            if _norm_name(user["name"]) == _norm_name(name):
                target = user
                break
        if target is None:
            return "enouser"
        if keys is None:
            target.pop("sections", None)
        else:
            target["sections"] = keys
    users_save()
    log.info("staff: بدلت أقسام واحد من العمال (%s).", "الكل" if keys is None else str(len(keys)))
    return ""


def users_change_own_code(name: str, current: str, new: str) -> str:
    """v38: المستخدم كيبدل الكود ديالو هو. الاسم كيجي من الجلسة، ماشي من الفورم.

    كيتحقق من الكود الحالي أولا، ومن بعد كيكتب عبر users_save() بحال صفحة /staff.
    """
    current = "".join(str(current or "").split())
    new = "".join(str(new or "").split())[:12]
    if not _CODE_RE.match(new):
        return "ecode"
    key = _norm_name(name)
    with _USERS_LOCK:
        matches = [u for u in _USERS["list"] if _norm_name(u["name"]) == key]
        if len(matches) != 1:
            return "enouser"
        target = matches[0]
        if not current or not _code_eq(str(target["code"]), current):
            return "ebadcode"
        for user in _USERS["list"]:
            if user is not target and str(user["code"]) == new:
                return "edupcode"
        target["code"] = new
    users_save()
    log.info("الكود ديالي: مستخدم بدل الكود ديالو")
    return ""


def users_remove(name: str) -> str:
    with _USERS_LOCK:
        target = None
        for user in _USERS["list"]:
            if _norm_name(user["name"]) == _norm_name(name):
                target = user
                break
        if target is None:
            return "enouser"
        admins = [u for u in _USERS["list"] if u.get("admin")]
        if target.get("admin") and len(admins) <= 1:
            return "elastadmin"
        _USERS["list"] = [u for u in _USERS["list"] if u is not target]
    users_save()
    log.info("staff: حذفت مستخدما")
    return ""


def find_user(name: str, code: str) -> Optional[Dict[str, Any]]:
    """يبحث عن المستخدم بالاسم والكود. المقارنة بزمن ثابت حتى لا تُسرّب الأكواد.

    v38: الاسم كيتقارن بلا نقط ولا مسافات. وإذا كان فـ اللائحة أكثر من اسم
    عندهم نفس المفتاح، الدخول كيفشل (fail closed) بدل ما نختار واحد منهم.
    """
    want_name = _norm_name(name)
    want_code = "".join(str(code or "").split())
    if not want_name or not want_code:
        return None
    matches = [u for u in users_list() if _norm_name(u["name"]) == want_name]
    if len(matches) != 1:
        if len(matches) > 1:
            log.warning("login refusé: nom ambigu après normalisation")
        return None
    if _code_eq(str(matches[0]["code"]), want_code):
        return matches[0]
    return None


def find_by_name(name: str) -> Optional[Dict[str, Any]]:
    """المستخدم من الاسم (الجلسة). اسم مكرر: المطابقة الحرفية، وإلا لا أحد."""
    key = _norm_name(name)
    matches = [u for u in users_list() if _norm_name(u["name"]) == key]
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        exact = " ".join(str(name or "").split())
        same = [u for u in matches if " ".join(str(u["name"]).split()) == exact]
        if len(same) == 1:
            return same[0]
    return None


def _session_secret() -> bytes:
    """مفتاح توقيع الجلسة: SESSION_SECRET، وإلا مشتق من المتغيرات الموجودة."""
    raw = _env("SESSION_SECRET")
    if raw:
        return hashlib.sha256(raw.encode("utf-8")).digest()
    seed = "|".join([_env("BOT_TOKEN"), _env("GOOGLE_SA_JSON")[:300], "aounik2-session-v37"])
    if _env("BOT_TOKEN") or _env("GOOGLE_SA_JSON"):
        log.info("SESSION_SECRET غير مضبوط: أستعمل مفتاحا مشتقا من متغيرات الخدمة (الجلسات تبقى بعد إعادة التشغيل).")
        return hashlib.sha256(seed.encode("utf-8")).digest()
    log.warning("SESSION_SECRET غير مضبوط: مفتاح عشوائي، والجلسات تُلغى عند كل إعادة تشغيل.")
    return os.urandom(32)


_SECRET = _session_secret()


def _b64e(raw: bytes) -> str:
    return base64.urlsafe_b64encode(raw).decode("ascii").rstrip("=")


def _b64d(text: str) -> bytes:
    return base64.urlsafe_b64decode(text + "=" * (-len(text) % 4))


def make_session(user: Dict[str, Any]) -> str:
    """كوكي موقّع: الاسم + صفة المدير + معرّف الجلسة."""
    sid = _b64e(os.urandom(12))
    payload = {"n": user["name"], "a": bool(user["admin"]), "s": sid, "t": int(time.time())}
    body = _b64e(json.dumps(payload, ensure_ascii=False).encode("utf-8"))
    sig = hmac.new(_SECRET, body.encode("ascii"), hashlib.sha256).hexdigest()[:40]
    now = time.time()
    with _USERS_LOCK:
        _SESSIONS[sid] = {"name": user["name"], "admin": bool(user["admin"]), "first": now, "last": now}
    return body + "." + sig


def _verify_session(token: str) -> Optional[Dict[str, Any]]:
    try:
        body, sig = str(token).split(".", 1)
    except (ValueError, AttributeError):
        return None
    want = hmac.new(_SECRET, body.encode("ascii", "ignore"), hashlib.sha256).hexdigest()[:40]
    if not hmac.compare_digest(sig, want):
        return None
    try:
        payload = json.loads(_b64d(body).decode("utf-8"))
    except Exception:  # noqa: BLE001 - أي كوكي تالف = غير مسجل
        return None
    if not isinstance(payload, dict) or not payload.get("n") or not payload.get("s"):
        return None
    try:
        age = time.time() - float(payload.get("t") or 0)
    except (TypeError, ValueError):
        return None
    if age < 0 or age > SESSION_DAYS * 86400:
        return None
    return payload


def _cookie_header(handler: Any, value: str, max_age: int) -> str:
    secure = (handler.headers.get("X-Forwarded-Proto") or "").strip().lower() == "https"
    parts = [
        "%s=%s" % (SESSION_COOKIE, value),
        "Path=/",
        "HttpOnly",
        "SameSite=Lax",
        "Max-Age=%d" % max_age,
    ]
    if secure:
        parts.append("Secure")
    return "; ".join(parts)


def session_cookie(handler: Any, token: str) -> str:
    return _cookie_header(handler, token, SESSION_DAYS * 86400)


def clear_cookie(handler: Any) -> str:
    return _cookie_header(handler, "", 0)


def _cookies(handler: Any) -> Dict[str, str]:
    out: Dict[str, str] = {}
    raw = handler.headers.get("Cookie") or ""
    for part in raw.split(";"):
        if "=" in part:
            key, val = part.split("=", 1)
            out[key.strip()] = val.strip()
    return out


def session_of(handler: Any) -> Optional[Dict[str, Any]]:
    """الجلسة الحالية من الكوكي، مع تسجيلها في قائمة «من هو متصل»."""
    payload = _verify_session(_cookies(handler).get(SESSION_COOKIE, ""))
    if not payload:
        return None
    name = str(payload["n"])
    user = find_by_name(name)
    if user is None:
        if auth_enabled():
            return None
        admin = bool(payload.get("a"))
    else:
        admin = bool(user.get("admin"))
    sess = {"name": name, "admin": admin, "sid": str(payload["s"]),
            "sections": (_norm_sections(user.get("sections")) if user else None)}
    now = time.time()
    with _USERS_LOCK:
        entry = _SESSIONS.get(sess["sid"])
        if entry is None:
            _SESSIONS[sess["sid"]] = {"name": sess["name"], "admin": sess["admin"], "first": now, "last": now}
        else:
            entry["last"] = now
            entry["name"] = sess["name"]
            entry["admin"] = sess["admin"]
    return sess


def drop_session(sess: Optional[Dict[str, Any]]) -> None:
    if not sess:
        return
    with _USERS_LOCK:
        _SESSIONS.pop(sess.get("sid") or "", None)


def sess_allowed(sess: Optional[Dict[str, Any]]) -> Optional[List[str]]:
    """None = كل الأقسام. لائحة = المسموح فقط. المدير دائما الكل."""
    if not sess or sess.get("admin"):
        return None
    return _norm_sections(sess.get("sections"))


def can_use(sess: Optional[Dict[str, Any]], key: str) -> bool:
    """واش هاد الشخص عندو الحق فـ هاد القسم؟"""
    allowed = sess_allowed(sess)
    if allowed is None:
        return True
    want = _sec_key(key)
    return any(_sec_key(k) == want for k in allowed)


def _section_ok(section: Optional[str], allowed: Optional[List[str]]) -> bool:
    if allowed is None:
        return True
    if not section:
        return False
    want = _sec_key(section)
    return any(_sec_key(k) == want for k in allowed)


def _listing_allowed(folder_id: str, allowed: Optional[List[str]]) -> bool:
    """واش الشخص يقدر يفتح هاد المجلد؟ (تحت الجذر: قسمه هو اللي كيحكم)."""
    if allowed is None:
        return True
    if folder_id == DRIVE_ROOT_ID:
        return True
    section = folder_section(folder_id)
    if section is None:
        log.warning("صلاحيات: قسم المجلد %s ما معروفش - سمحت (fail open).", folder_id)
        return True
    return _section_ok(section, allowed)


def filter_listing(payload: Dict[str, Any], folder_id: str, allowed: Optional[List[str]],
                   hidden: Optional[set] = None, admin: bool = False) -> Dict[str, Any]:
    """كيبين غير المجلدات المسموحة، وكيخبي الملفات المخفية (v44).

    المدير كيشوف الملفات المخفية بعلامة hidden=True، وغيره ما كيشوفهاش أصلا.
    """
    out = dict(payload)
    files = payload.get("files") or []
    if hidden:
        if admin:
            out["files"] = [dict(f, hidden=True) if str(f.get("id") or "") in hidden else f for f in files]
        else:
            out["files"] = [f for f in files if str(f.get("id") or "") not in hidden]
    if allowed is None:
        return out
    if folder_id != DRIVE_ROOT_ID:
        return out
    keep = {_sec_key(k) for k in allowed}
    out["folders"] = [f for f in (out.get("folders") or []) if _sec_key(f.get("name")) in keep]
    out["files"] = []
    return out


def filter_catalog(payload: Dict[str, Any], allowed: Optional[List[str]]) -> Dict[str, Any]:
    """نفس الشي لـ /api/catalog: غير الآلات والأقسام المسموحة."""
    if allowed is None:
        return payload
    keep = {_sec_key(k) for k in allowed}
    machines = [m for m in (payload.get("machines") or []) if _sec_key(m.get("section")) in keep]
    out = dict(payload)
    out["machines"] = machines
    out["sections"] = [s for s in (payload.get("sections") or []) if _sec_key(s.get("name")) in keep]
    out["totalMachines"] = len(machines)
    out["totalDocs"] = sum(len(m.get("docs") or []) for m in machines)
    return out


def online_now() -> List[Dict[str, Any]]:
    """من كان نشطا في آخر 10 دقائق، الأحدث أولا."""
    now = time.time()
    out: List[Dict[str, Any]] = []
    with _USERS_LOCK:
        for sid, entry in list(_SESSIONS.items()):
            idle = now - float(entry.get("last") or 0)
            if idle > ONLINE_WINDOW:
                continue
            out.append(
                {
                    "name": entry.get("name") or "?",
                    "admin": bool(entry.get("admin")),
                    "idle": int(idle),
                    "since": int(now - float(entry.get("first") or now)),
                }
            )
    out.sort(key=lambda row: row["idle"])
    return out


def login_throttled(ip: str) -> bool:
    now = time.time()
    with _USERS_LOCK:
        tries = [t for t in _FAILS.get(ip, []) if now - t < LOGIN_WINDOW]
        _FAILS[ip] = tries
    return len(tries) >= LOGIN_MAX_FAILS


def note_login_failure(ip: str) -> None:
    with _USERS_LOCK:
        _FAILS.setdefault(ip, []).append(time.time())


def clear_login_failures(ip: str) -> None:
    with _USERS_LOCK:
        _FAILS.pop(ip, None)


_AUTH_CSS = """
:root{--bg:#f4f6f8;--card:#fff;--fg:#0f172a;--muted:#64748b;--brand:#0b1220;--accent:#38bdf8}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;line-height:1.5}
header{background:var(--brand);color:#fff;padding:calc(14px + env(safe-area-inset-top)) 16px 14px}
header h1{margin:0;font-size:19px;font-weight:700;letter-spacing:.2px}
header p{margin:3px 0 0;font-size:12.5px;color:#9fb3c8}
main{max-width:520px;margin:0 auto;padding:18px 16px 40px}
.card{background:var(--card);border-radius:14px;padding:18px;box-shadow:0 1px 2px rgba(15,23,42,.08),0 8px 24px rgba(15,23,42,.06)}
label{display:block;font-size:13px;font-weight:700;margin:14px 0 6px;color:#334155}
input{width:100%;height:48px;border-radius:12px;border:1px solid #cbd5e1;padding:0 14px;font-size:16px;background:#fff;color:var(--fg)}
input:focus{outline:2px solid #38bdf8;outline-offset:1px;border-color:#38bdf8}
button{width:100%;height:48px;margin-top:18px;border:0;border-radius:12px;background:var(--brand);color:#fff;font-size:16px;font-weight:700}
button:active{transform:translateY(1px)}
.err{margin:0 0 4px;padding:10px 12px;border-radius:10px;background:#fef2f2;color:#b91c1c;font-size:13.5px;font-weight:600}
.note{margin:16px 0 0;font-size:12.5px;color:var(--muted);text-align:center}
table{width:100%;border-collapse:collapse;font-size:14px}
th,td{text-align:left;padding:9px 6px;border-bottom:1px solid #e2e8f0}
th{font-size:11.5px;text-transform:uppercase;letter-spacing:.4px;color:var(--muted)}
code{font-family:ui-monospace,SFMono-Regular,Menlo,monospace;font-size:14px;background:#f1f5f9;border-radius:6px;padding:2px 7px}
.badge{display:inline-block;font-size:10.5px;font-weight:800;border-radius:999px;padding:2px 8px;background:#7c3aed22;color:#6d28d9;margin-left:6px}
.badge.off{background:#e2e8f022;color:var(--muted)}
.dot{display:inline-block;width:8px;height:8px;border-radius:50%;background:#22c55e;margin-right:7px}
.dot.idle{background:#94a3b8}
.links{display:flex;gap:10px;flex-wrap:wrap;margin-top:16px;font-size:13.5px;font-weight:700}
.links a{color:#0e7490;text-decoration:none;background:#0e749011;border-radius:9px;padding:8px 12px}
h2{font-size:16px;margin:0 0 12px}
.small{font-size:12.5px;color:var(--muted)}
.warn{margin:0 0 14px;padding:11px 13px;border-radius:10px;background:#fffbeb;color:#92400e;font-size:13px;line-height:1.55;border:1px solid #fde68a}
.ok2{margin:0 0 14px;padding:9px 12px;border-radius:10px;background:#f0fdf4;color:#166534;font-size:12.5px}
.ok{margin:0 0 12px;padding:10px 12px;border-radius:10px;background:#f0fdf4;color:#166534;font-size:13.5px;font-weight:600}
.person{border-top:1px solid #e2e8f0;padding:12px 0;display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.person .pname{flex:1 1 100%;font-weight:700;font-size:14.5px;display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.person form{display:flex;gap:6px;align-items:center;margin:0}
.person input{height:38px;width:128px;font-size:14px;border-radius:9px}
button.mini{width:auto;height:38px;margin:0;padding:0 13px;font-size:13px;border-radius:9px;background:#0b1220}
button.danger{background:#fee2e2;color:#b91c1c}
.check{display:flex;align-items:center;gap:8px;font-weight:600;margin:14px 0 0}
.check input{width:auto;height:auto}
.supwrap{padding:14px 16px 0;text-align:center}
.supportbtn{display:inline-flex;align-items:center;gap:7px;padding:9px 13px;border-radius:999px;background:#dcfce7;color:#0f766e;font-size:13px;font-weight:700;text-decoration:none;border:1px solid #86efac}
.supporthours{font-size:12px;color:var(--muted);text-align:center}
.seclbl{font-size:12px;font-weight:700;color:var(--muted);margin:0 0 5px}
.secgrid{display:flex;flex-wrap:wrap;gap:8px 14px;margin:0 0 8px}
.seck{display:flex;align-items:center;gap:7px;font-size:12.5px;font-weight:600;color:#334155;margin:0}
.secgrid .seck input,.seck input{width:auto;height:auto;margin:0;flex:0 0 auto;min-width:0}
.secgrid{max-width:100%}
.person form.secform{display:block;flex:1 1 100%;margin-top:10px;padding-top:10px;border-top:1px dashed #e2e8f0}
.seck.all{margin:0 0 8px}
.teamsearch{margin:0 0 2px}
.teamsearch input{height:44px;font-size:15px}

/* v61: الوضع الليلي + الاتجاه */
html[data-theme="dark"]{--bg:#0d1420;--card:#141d2b;--fg:#e8eef6;--muted:#93a4b7;--line:#243246;--brand:#08101b;--accent:#38bdf8}
html[data-theme="dark"] label,html[data-theme="dark"] .seck{color:#cbd5e1}
html[data-theme="dark"] input{background:#0f1a28;border-color:#2b3d55;color:#e8eef6}
html[data-theme="dark"] code{background:#1b2637;color:#e2e8f0}
html[data-theme="dark"] th,html[data-theme="dark"] td,html[data-theme="dark"] .person{border-color:#243246}
html[data-theme="dark"] .links a{background:#0e749022;color:#7dd3fc}
html[data-theme="dark"] .err{background:#3f1414;color:#fca5a5}
html[data-theme="dark"] .ok,html[data-theme="dark"] .ok2{background:#052e16;color:#86efac}
html[data-theme="dark"] .warn{background:#3a2a06;color:#fcd34d;border-color:#5a4109}
html[data-theme="dark"] button.danger{background:#3f1414;color:#fca5a5}
html[data-theme="dark"] .card{box-shadow:none;border:1px solid #1f2c3d}
html[dir="rtl"] th,html[dir="rtl"] td{text-align:right}
html[dir="rtl"] .badge{margin-left:0;margin-right:6px}
html[dir="rtl"] .dot{margin-right:0;margin-left:7px}
.teamcount{font-size:12px;color:var(--muted);margin:7px 2px 0}
.person[hidden]{display:none!important}
.hrow{display:flex;align-items:center;gap:10px;border-top:1px solid #e2e8f0;padding:9px 0;font-size:13.5px}
.hrow form{margin:0;flex:0 0 auto}
.hrow .small{margin-top:2px}
.pvtech{font-size:14.5px;font-weight:800;margin:20px 0 8px;padding-top:12px;border-top:1px solid #e2e8f0;display:flex;align-items:baseline;gap:8px}
.pvcount{font-size:11.5px;font-weight:700;color:#64748b}
.pvweek{display:flex;gap:8px;align-items:center;margin:0 0 16px}
.pvweek select{flex:1 1 auto;min-width:0;height:44px;border-radius:11px;border:1px solid #cbd5e1;padding:0 8px;font-size:14px;background:#fff;color:#0f172a}
.pvweek a{flex:0 0 auto;padding:10px 13px;border-radius:11px;background:#f1f5f9;border:1px solid #e2e8f0;color:#0f172a;font-weight:800;text-decoration:none;font-size:14px;line-height:1}
.pvweek a.off{opacity:.3;pointer-events:none}
.pvweek button.mini{flex:0 0 auto;margin:0}
.pvscroll{overflow-x:auto;-webkit-overflow-scrolling:touch}
.pvtable{font-size:11.5px;table-layout:fixed;min-width:100%}
.pvtable th,.pvtable td{padding:7px 5px;vertical-align:top;word-break:normal;overflow-wrap:break-word}
.pvtable th{font-size:10.5px;text-transform:none;letter-spacing:0;white-space:nowrap;padding-top:0}
.pvtable td b{font-size:12.5px}
.pvtable td:first-child,.pvtable td:first-child b{font-size:11px}
.pvnow{display:inline-block;font-size:10.5px;font-weight:800;color:#0369a1;background:#e0f2fe;border-radius:999px;padding:2px 8px;margin-left:6px;vertical-align:middle}
/* v53: Down time - تحليل التوقفات */
.dtprio{margin:0 0 14px;padding:12px 14px;border-radius:12px;background:#0e7490;color:#fff;font-size:13px;line-height:1.55}
.dtprio b{display:block;font-size:10.5px;letter-spacing:.09em;text-transform:uppercase;opacity:.8;margin-bottom:3px}
.dtstats{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin:0 0 6px}
.dtstat{background:#f1f5f9;border-radius:11px;padding:9px 11px;display:flex;flex-direction:column;gap:1px;min-width:0}
.dtstat.wide{grid-column:1 / -1}
.dtstat b{font-size:16px;line-height:1.25;font-variant-numeric:tabular-nums;overflow-wrap:anywhere}
.dtstat span{font-size:10px;font-weight:700;letter-spacing:.05em;text-transform:uppercase;color:#64748b}
.dtstat.ok b{color:#15803d}
.dtstat.bad b{color:#b91c1c}
.dtbasis{margin:0 0 4px;font-size:10.5px;color:#94a3b8}
.dtsec{font-size:13px;font-weight:800;margin:22px 0 10px;padding-top:12px;border-top:1px solid #e2e8f0;display:flex;justify-content:space-between;align-items:baseline;gap:10px}
.dtsec em{font-style:normal;font-size:10.5px;font-weight:600;color:#64748b;text-align:right}
.dtbar{margin:0 0 9px}
.dtbar .t{display:flex;justify-content:space-between;gap:10px;font-size:11.5px;margin-bottom:3px}
.dtbar .t b{font-weight:700;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.dtbar .t span{flex:0 0 auto;color:#475569;font-variant-numeric:tabular-nums}
.dtbar .r{height:9px;border-radius:999px;background:#e2e8f0;overflow:hidden}
.dtbar .r i{display:block;height:100%;border-radius:999px;background:linear-gradient(90deg,#0ea5e9,#0e7490)}
.dtheatwrap{overflow:hidden}
.dtheat{display:grid;gap:2px;font-size:10px;font-variant-numeric:tabular-nums}
.dtheat .h{font-size:9px;font-weight:800;color:#64748b;text-align:center;padding:0 0 3px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.dtheat .m{font-size:9.5px;font-weight:800;color:#334155;display:flex;align-items:center;overflow:hidden}
.dtheat .c{border-radius:4px;text-align:center;padding:5px 0;font-weight:700}
.dtheat .c.zero{background:#f1f5f9;color:#cbd5e1}
.dtlegend{margin:9px 0 0;font-size:10px;color:#64748b;line-height:1.65}
.dtlegend b{color:#334155}
.dthours{display:grid;grid-template-columns:repeat(24,minmax(0,1fr));gap:2px;align-items:end;height:60px;margin:2px 0 0}
.dthours .hcol{display:flex;align-items:flex-end;height:100%}
.dthours .hcol i{display:block;width:100%;background:#0ea5e9;border-radius:2px 2px 0 0}
.dthours .hcol i.zero{background:#e2e8f0}
.dthoursx{display:grid;grid-template-columns:repeat(24,minmax(0,1fr));gap:2px;margin:3px 0 0}
.dthoursx span{text-align:center;font-size:8px;color:#94a3b8;font-variant-numeric:tabular-nums;overflow:hidden}
.dtmonths{display:flex;align-items:stretch;gap:6px;height:74px;margin:20px 0 0}
.dtaxis{position:relative;flex:0 0 24px;height:100%;font-size:8px;color:#94a3b8;font-variant-numeric:tabular-nums}
.dtaxis span{position:absolute;right:1px}
.dtaxis .top{top:-6px}
.dtaxis .bot{bottom:-5px}
.dtbars{position:relative;flex:1 1 auto;display:flex;align-items:flex-end;gap:6px;height:100%;border-bottom:1px solid #cbd5e1}
.dtbars .mcol{flex:1 1 0;min-width:0;display:flex;align-items:flex-end;height:100%}
.dtbars .mb{position:relative;width:100%;background:#0e7490;border-radius:4px 4px 0 0}
.dtbars .mb.over{background:#dc2626}
.dtbars .mv{position:absolute;bottom:100%;left:0;right:0;text-align:center;font-size:9px;font-weight:800;color:#334155;padding-bottom:2px;font-variant-numeric:tabular-nums}
.dtline{position:absolute;left:0;right:0;height:0;border-top:1px dashed #0f172a;z-index:2}
.dtmlabels{display:flex;gap:6px;margin-top:6px;padding-left:30px}
.dtmlabels span{flex:1 1 0;min-width:0;text-align:center;font-size:9px;color:#64748b;overflow:hidden}
.dtmlabels em{display:block;font-style:normal;font-size:8.5px;font-weight:700;margin-top:1px;font-variant-numeric:tabular-nums}
.dtmlabels em.up{color:#b91c1c}
.dtmlabels em.down{color:#15803d}
/* v54.1: Plan d'action - جدول (5 سطور) للماكينات والأبليكاتورات، تحرير سطر بسطر */
.dtpl{margin:0}
.dtph{display:flex;align-items:baseline;gap:8px;margin:16px 0 7px;font-size:12px;font-weight:800;letter-spacing:.06em;text-transform:uppercase;color:#0e7490}
.dtpl .dtph:first-child{margin-top:0}
.dtph i{font-style:normal;font-size:9.5px;font-weight:700;letter-spacing:.02em;text-transform:none;color:#94a3b8}
.dtptblwrap{overflow-x:auto;overflow-y:hidden;-webkit-overflow-scrolling:touch;border:1px solid #e2e8f0;border-radius:12px;background:#fff}
.dtptbl{width:100%;min-width:820px;border-collapse:collapse;font-size:11.5px;color:#334155}
.dtptbl th,.dtptbl td{padding:7px 8px;border-bottom:1px solid #eef2f7;text-align:left;vertical-align:middle}
.dtptbl thead th{background:#f1f5f9;font-size:8.5px;font-weight:800;letter-spacing:.06em;text-transform:uppercase;color:#64748b;white-space:nowrap}
.dtptbl tbody tr:last-child td{border-bottom:0}
.dtptbl td.k,.dtptbl th.k{position:sticky;left:0;z-index:1;background:#fff;min-width:98px;border-right:1px solid #e2e8f0;box-shadow:6px 0 6px -6px rgba(15,23,42,.3)}
.dtptbl thead th.k{background:#f1f5f9;z-index:2}
.dtptbl tr.hi td.k{box-shadow:inset 3px 0 0 #0e7490,6px 0 6px -6px rgba(15,23,42,.3)}
.dtptbl td.k b{display:block;font-size:13px;color:#0f172a;letter-spacing:.02em}
.dtptbl td.k i{display:block;margin-top:1px;font-style:normal;font-size:9.5px;color:#64748b;font-variant-numeric:tabular-nums}
.dtptbl td.pr{min-width:158px;max-width:200px;line-height:1.4}
.dtptbl td.ac{min-width:190px;max-width:240px;line-height:1.4}
.dtptbl td.pr em{display:inline-block;font-style:normal;font-weight:800;font-size:9px;background:#e0f2fe;color:#0369a1;border-radius:5px;padding:1px 5px;margin-right:4px}
.dtptbl input,.dtptbl select{display:block;width:100%;min-width:0;height:32px;border:1px solid #cbd5e1;border-radius:8px;padding:0 7px;font-size:12px;background:#fff;color:#0f172a}
.dtptbl td.rs input{min-width:112px}
.dtptbl td.du input{min-width:72px}
.dtptbl td.av select{min-width:86px}
.dtptbl td.ef input{min-width:112px}
.dtptbl select.p25{background:#fef9c3;border-color:#fde68a}
.dtptbl select.p50{background:#fef3c7;border-color:#fcd34d}
.dtptbl select.p75{background:#dcfce7;border-color:#86efac}
.dtptbl select.p100{background:#bbf7d0;border-color:#4ade80}
.dtptbl td.sv{width:46px;text-align:center}
.dtpsave{display:inline-block;width:36px;height:32px;border:0;border-radius:8px;background:#0e7490;color:#fff;font-weight:800;font-size:15px;line-height:1;cursor:pointer}
.dtpsave:active{background:#0b5f75}
.dtpscroll{display:none;margin:6px 0 0;font-size:9.5px;color:#94a3b8}
.dtpflash{margin:0 0 10px;padding:9px 12px;border-radius:10px;font-size:12px;font-weight:700}
.dtpflash.ok{background:#dcfce7;color:#15803d}
.dtpflash.bad{background:#fee2e2;color:#b91c1c}
.dtpnote{margin:10px 0 0;font-size:10px;color:#64748b;line-height:1.6}
.dtplink{display:inline-block;margin:10px 0 0;padding:9px 13px;border-radius:10px;background:#0f172a;color:#fff;font-weight:800;font-size:11.5px;text-decoration:none}
@media (max-width:640px){
 .dtpscroll{display:block}
 .dtptbl{min-width:900px}
 .dtptbl input,.dtptbl select{height:38px;font-size:16px}
 .dtpsave{height:38px;font-size:16px}
}
"""


def _auth_page(title: str, heading: str, sub: str, body: str, support: str = "") -> bytes:
    name = html.escape(str(_WEB_META.get("name") or "Catalogue"))
    page = (
        "<!DOCTYPE html><html lang=\"" + cur_lang() + "\" dir=\"" + lang_dir()
        + "\" data-theme=\"light\"><head><meta charset=\"utf-8\">"
        "<script>" + THEME_BOOT_JS + "</script>"
        "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">"
        "<meta name=\"theme-color\" content=\"#0b1220\"><meta name=\"robots\" content=\"noindex\">"
        "<title>" + html.escape(title) + " · " + name + "</title>"
        "<style>" + _AUTH_CSS + UI_BAR_CSS + "</style></head><body>"
        "<header><h1>" + name + "</h1><p>" + html.escape(heading) + "</p>"
        + ui_bar_html() + "</header>"
        "<main><div class=\"card\">" + sub + body + "</div>"
        + ("<div class=\"supwrap\">" + support + "</div>" if support else "")
        + "<p class=\"note\">" + name + " · " + t_html("staff_only") + "</p></main>"
        + "<script>" + ui_bar_js() + "</script></body></html>"
    )
    return page.encode("utf-8")


def login_page(err: str = "", pre_name: str = "", nxt: str = "/") -> bytes:
    if not auth_enabled():
        body = (
            "<h2>" + t_html("login_not_setup") + "</h2>"
            "<p class=\"small\">" + t_html("login_not_setup_body") + "</p>"
        )
        return _auth_page(t("login_title"), t("login_title"), "", body)
    messages = {
        "1": t("login_err1"),
        "2": t("login_err2"),
        "3": t("login_err3"),
    }
    alert = ""
    if err and err in messages:
        alert = "<p class=\"err\">" + html.escape(messages[err]) + "</p>"
    safe_next = nxt if nxt.startswith("/") and not nxt.startswith("//") else "/"
    body = (
        alert
        + "<form method=\"post\" action=\"/login\" autocomplete=\"on\">"
        "<input type=\"hidden\" name=\"next\" value=\"" + html.escape(safe_next) + "\">"
        "<label for=\"name\">" + t_html("login_name") + "</label>"
        "<input id=\"name\" name=\"name\" type=\"text\" autocomplete=\"username\" "
        "autocapitalize=\"words\" spellcheck=\"false\" required value=\""
        + html.escape(pre_name) + "\">"
        "<label for=\"code\">" + t_html("login_code") + "</label>"
        "<input id=\"code\" name=\"code\" type=\"password\" inputmode=\"numeric\" "
        "autocomplete=\"current-password\" pattern=\"[0-9]*\" maxlength=\"12\" required>"
        "<button type=\"submit\">" + t_html("login_enter") + "</button></form>"
        "<p class=\"note\">" + t_html("login_note") + "</p>"
    )
    return _auth_page(t("login_title"), t("login_title"), "", body)


def forbidden_page(why: str = "") -> bytes:
    body = (
        "<h2>" + t_html("denied_title") + "</h2><p class=\"small\">"
        + html.escape(why or t("denied_admin"))
        + "</p><div class=\"links\"><a href=\"/\">" + t_html("back_catalogue") + "</a>"
        "<a href=\"/logout\">" + t_html("switch_account") + "</a></div>"
    )
    return _auth_page(t("denied_title"), t("denied_title"), "", body)


def staff_page(sess: Dict[str, Any], msg: str = "") -> bytes:
    messages = {
        "added": ("ok", "staff_added"),
        "code": ("ok", "staff_code_changed"),
        "removed": ("ok", "staff_removed"),
        "ename": ("err", "staff_ename"),
        "ecode": ("err", "staff_ecode"),
        "edupname": ("err", "staff_edupname"),
        "edupcode": ("err", "staff_edupcode"),
        "enouser": ("err", "staff_enouser"),
        "elastadmin": ("err", "staff_elastadmin"),
        "sections": ("ok", "staff_sections_ok"),
        "hidden": ("ok", "staff_hidden"),
        "shown": ("ok", "staff_shown"),
        "ebadfile": ("err", "staff_ebadfile"),
    }
    flash = ""
    if msg in messages:
        kind, key = messages[msg]
        flash = '<p class="%s">%s</p>' % ("ok" if kind == "ok" else "err", html.escape(t(key)))

    warn = ""
    err = users_error()
    if err:
        warn = (
            '<p class="warn"><b>' + t_html("staff_not_saved") + '</b> ' + html.escape(err)
            + ". " + t_html("staff_mem_only") + "</p>"
        )
    elif users_saved():
        if users_source() == "drive":
            where, target = "Drive", USERS_FILE_NAME
        else:
            where, target = t("staff_local_file"), users_path()
        warn = ('<p class="ok2">' + t_html("staff_saved_in") + " " + html.escape(where)
                + ': <code>' + html.escape(target) + '</code></p>')

    sec_rows = section_catalog()
    people = []
    for user in users_list():
        badge = ("<span class=\"badge\">" + t_html("badge_admin") + "</span>"
                 if user.get("admin") else "")
        uname = html.escape(user["name"])
        people.append(
            '<div class="person" data-q="' + html.escape(user["name"] + " " + str(user["code"])) + '"><div class="pname">' + uname + badge
            + ' <code>' + html.escape(str(user["code"])) + '</code></div>'
            + '<form method="post" action="/staff/code">'
            + '<input type="hidden" name="name" value="' + uname + '">'
            + '<input class="codeinput" name="code" type="text" inputmode="numeric" '
            + 'pattern="[0-9]{3,6}" maxlength="6" placeholder="' + t_html("staff_new_code") + '" required>'
            + '<button class="mini" type="submit">' + t_html("staff_change") + '</button></form>'
            + '<form method="post" action="/staff/remove">'
            + '<input type="hidden" name="name" value="' + uname + '">'
            + '<button class="mini danger" type="submit">' + t_html("staff_remove") + '</button></form>'
            + (
                '<div class="secform"><div class="seclbl">' + t_html("staff_visible_sections") + '</div>'
                '<p class="small" style="margin:0">' + t_html("staff_admin_all") + '</p></div>'
                if user.get("admin") else
                '<form method="post" action="/staff/sections" class="secform">'
                '<input type="hidden" name="name" value="' + uname + '">'
                + sections_boxes(user.get("sections"), sec_rows)
                + '<button class="mini" type="submit">' + t_html("staff_save_sections") + '</button></form>'
            )
            + '</div>'
        )
    n_people = len(users_list())
    if not people:
        people.append('<p class="small">' + t_html("staff_none") + '</p>')

    src_name = users_source()
    src_label = {"drive": "Drive", "file": t("staff_local_file"), "USERS_JSON": "USERS_JSON",
                 "ADMIN_CODE": "ADMIN_CODE", "none": "—"}.get(src_name, src_name)
    where_html = (
        t("staff_where_drive", name=html.escape(USERS_FILE_NAME))
        if src_name == "drive" else
        t("staff_where_file", path=html.escape(users_path()))
    )
    count_txt = html.escape(str(n_people) + t("staff_search_sep") + str(n_people))
    body = (
        flash + warn
        + "<h2>" + t_html("staff_people", n=n_people) + "</h2>"
        + (TEAM_SEARCH_HTML.replace("__PH__", t_html("staff_search_ph"))
           .replace("__ARIA__", t_html("staff_search_aria"))
           .replace("__COUNT__", count_txt)
           if n_people else "")
        + '<div id="teamList">' + "".join(people) + '</div>'
        + ('<p class="small" id="teamEmpty" hidden>' + t_html("staff_search_none") + '</p>'
           if n_people else "")
        + (TEAM_SEARCH_JS.replace("__SEP__", t("staff_search_sep")
                                  .replace("\\", "\\\\").replace('"', '\\"'))
           if n_people else "")
        + hidden_block()
        + "<h2 style=\"margin-top:24px\">" + t_html("staff_add_title") + "</h2>"
        + "<form method=\"post\" action=\"/staff/add\" class=\"secform\">"
        + "<label for=\"nname\">" + t_html("login_name") + "</label>"
        + "<input id=\"nname\" name=\"name\" type=\"text\" autocapitalize=\"words\" "
        + "spellcheck=\"false\" maxlength=\"40\" required>"
        + "<label for=\"ncode\">" + t_html("staff_code_field") + "</label>"
        + "<input id=\"ncode\" name=\"code\" type=\"text\" inputmode=\"numeric\" "
        + "pattern=\"[0-9]{3,6}\" maxlength=\"6\" required>"
        + "<label class=\"check\"><input type=\"checkbox\" name=\"admin\" value=\"1\"> "
        + t_html("staff_is_admin") + "</label>"
        + sections_boxes(None, sec_rows)
        + "<button type=\"submit\">" + t_html("staff_add_btn") + "</button></form>"
        + "<p class=\"note\">" + t_html("staff_source") + " <code>"
        + html.escape(str(src_label)) + "</code> · " + where_html + " "
        + t_html("staff_codes_here") + "</p>"
        + "<div class=\"links\"><a href=\"/\">" + t_html("nav_catalogue") + "</a>"
        + "<a href=\"/online\">" + t_html("nav_online") + "</a>"
        + "<a href=\"/logout\">" + t_html("nav_logout") + "</a></div>"
        + SECTIONS_JS
    )
    return _auth_page(t("staff_title"), t("staff_title"), "", body, support_block(sess))

# v45: خانة البحث فـ راس صفحة Équipe. كتصفي بلا ما تعاود تحمل الصفحة،
# وكتمس غير العرض: قيم الفورمات (name المخفي) ما كتبدلش.
TEAM_SEARCH_HTML = """
<div class="teamsearch">
  <input id="teamq" type="search" inputmode="search" autocomplete="off" autocorrect="off"
         spellcheck="false" placeholder="__PH__" aria-label="__ARIA__">
  <div class="teamcount" id="teamcount">__COUNT__</div>
</div>
"""

TEAM_SEARCH_JS = """
<script>
(function(){
  "use strict";
  var q = document.getElementById("teamq");
  var list = document.getElementById("teamList");
  var count = document.getElementById("teamcount");
  var empty = document.getElementById("teamEmpty");
  if (!q || !list || !count){ return; }
  var rows = list.querySelectorAll(".person");
  var total = rows.length;
  var i;
  function norm(s){
    return String(s == null ? "" : s)
      .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
      .toLowerCase().replace(/[.\-_'\u2019`]/g, "")
      .replace(/\s+/g, " ").trim();
  }
  for (i = 0; i < rows.length; i++){
    rows[i].setAttribute("data-q", norm(rows[i].getAttribute("data-q") || ""));
  }
  function apply(){
    var needle = norm(q.value);
    var shown = 0;
    for (var j = 0; j < rows.length; j++){
      var hit = !needle || rows[j].getAttribute("data-q").indexOf(needle) !== -1;
      rows[j].hidden = !hit;
      if (hit){ shown++; }
    }
    count.textContent = String(shown) + "__SEP__" + String(total);
    if (empty){ empty.hidden = shown !== 0; }
  }
  q.addEventListener("input", apply);
  q.addEventListener("search", apply);
  apply();
})();
</script>
"""


# v43: كيخلي الفورم ديال كل شخص متناسق: «Toutes les sections» و الصناديق الفردية
# ما كيتصيفطوش متناقضين. كل فورم بوحدو، إذن تسجيل واحد ما كيمسش الآخرين.
SECTIONS_JS = """
<script>
(function(){
  "use strict";
  function wire(form){
    var all = form.querySelector('input[name="all"]');
    var boxes = form.querySelectorAll('input[name="s"]');
    var i;
    if (!all){ return; }
    all.addEventListener("change", function(){
      for (i = 0; i < boxes.length; i++){ boxes[i].checked = all.checked; }
    });
    for (i = 0; i < boxes.length; i++){
      boxes[i].addEventListener("change", function(){
        if (!this.checked && all.checked){ all.checked = false; }
      });
    }
    form.addEventListener("submit", function(){
      if (!all.checked){ return; }
      for (var j = 0; j < boxes.length; j++){ boxes[j].disabled = true; }
    });
  }
  var forms = document.querySelectorAll("form.secform");
  for (var k = 0; k < forms.length; k++){ wire(forms[k]); }
})();
</script>
"""


def hidden_block() -> str:
    """v44: لائحة الملفات المخفية فـ /staff، مع زر لإرجاع كل واحد."""
    rows = hidden_list()
    if not rows:
        return ""
    items = []
    for row in rows[:300]:
        fid = html.escape(row["id"])
        label = html.escape(row.get("t") or row["id"])
        path = row.get("p") or ""
        items.append(
            '<div class="hrow"><div style="flex:1 1 auto;min-width:0"><b style="word-break:break-word">'
            + label + '</b>'
            + (('<div class="small" style="word-break:break-word">' + html.escape(path) + '</div>') if path else '')
            + '</div><form method="post" action="/staff/hide">'
            + '<input type="hidden" name="id" value="' + fid + '">'
            + '<input type="hidden" name="act" value="show">'
            + '<button class="mini" type="submit">' + t_html("show") + '</button></form></div>'
        )
    return (
        '<h2 style="margin-top:24px">' + t_html("staff_hidden_title", n=len(rows)) + '</h2>'
        '<p class="small">' + t_html("staff_hidden_note") + '</p>'
        + "".join(items)
    )


def sections_boxes(current: Any, rows: List[Tuple[str, str, str]]) -> str:
    """v42: صناديق الأقسام. current=None يعني «كل الأقسام» (كلشي معلم)."""
    keys = _norm_sections(current)
    chosen = {_sec_key(k) for k in (keys or [])}
    known = {_sec_key(r[0]) for r in rows}
    boxes = []
    for key, fr, ar in rows:
        checked = " checked" if keys is None or _sec_key(key) in chosen else ""
        label = html.escape(section_label(fr))
        boxes.append('<label class="seck"><input type="checkbox" name="s" value="'
                     + html.escape(key) + '"' + checked + '> ' + label + '</label>')
    for key in (keys or []):
        if _sec_key(key) not in known:
            boxes.append('<label class="seck"><input type="checkbox" name="s" value="'
                         + html.escape(key) + '" checked> ' + html.escape(key) + '</label>')
    all_checked = " checked" if keys is None else ""
    return (
        '<div class="seclbl">' + t_html("staff_visible_sections") + '</div><div class="secgrid">'
        + "".join(boxes) + '</div>'
        '<label class="seck all"><input type="checkbox" name="all" value="1"' + all_checked
        + '> ' + t_html("staff_all_sections") + '</label>'
    )


def online_page(sess: Dict[str, Any]) -> bytes:
    people = online_now()
    rows = []
    for person in people:
        idle = person["idle"]
        when = t("online_just_now") if idle < 60 else t("online_min_ago", n=idle // 60)
        badge = ("<span class=\"badge\">" + t_html("badge_admin") + "</span>"
                 if person["admin"] else "")
        rows.append(
            "<tr><td><span class=\"dot\"></span>" + html.escape(person["name"]) + badge + "</td>"
            "<td class=\"small\">" + html.escape(when) + "</td></tr>"
        )
    if not rows:
        rows.append("<tr><td colspan=\"2\" class=\"small\">" + t_html("online_nobody") + "</td></tr>")
    body = (
        "<meta http-equiv=\"refresh\" content=\"30\">"
        "<h2>" + t_html("online_now", n=len(people)) + "</h2>"
        "<p class=\"small\">" + t_html("online_note") + "</p>"
        "<table><thead><tr><th>" + t_html("online_name") + "</th><th>" + t_html("online_last")
        + "</th></tr></thead><tbody>" + "".join(rows) + "</tbody></table>"
        "<div class=\"links\"><a href=\"/\">" + t_html("nav_catalogue") + "</a>"
        "<a href=\"/staff\">" + t_html("nav_staff") + "</a>"
        "<a href=\"/logout\">" + t_html("nav_logout") + "</a></div>"
    )
    return _auth_page(t("online_title"), t("online_title"), "", body, support_block(sess))


def me_page(sess: Dict[str, Any], msg: str = "") -> bytes:
    """v38: صفحة «الكود ديالي»: كل واحد كيبدل الكود ديالو هو."""
    messages = {
        "code": ("ok", "me_ok"),
        "ecode": ("err", "me_ecode"),
        "ebadcode": ("err", "me_ebadcode"),
        "emismatch": ("err", "me_emismatch"),
        "edupcode": ("err", "me_edupcode"),
        "enouser": ("err", "me_enouser"),
    }
    flash = ""
    if msg in messages:
        kind, key = messages[msg]
        flash = '<p class="%s">%s</p>' % ("ok" if kind == "ok" else "err", html.escape(t(key)))
    admin_links = (
        "<a href=\"/staff\">" + t_html("nav_staff") + "</a>"
        "<a href=\"/online\">" + t_html("nav_online") + "</a>"
        if sess.get("admin") else ""
    )
    body = (
        flash
        + "<h2>" + html.escape(str(sess.get("name") or "")) + "</h2>"
        + "<p class=\"small\">" + t_html("me_intro") + "</p>"
        + "<form method=\"post\" action=\"/me/code\" autocomplete=\"off\">"
        + "<label for=\"cur\">" + t_html("me_current") + "</label>"
        + "<input id=\"cur\" name=\"current\" type=\"password\" inputmode=\"numeric\" "
        "autocomplete=\"current-password\" maxlength=\"12\" required>"
        + "<label for=\"new1\">" + t_html("me_new") + "</label>"
        + "<input id=\"new1\" name=\"new1\" type=\"password\" inputmode=\"numeric\" "
        "pattern=\"[0-9]{3,6}\" maxlength=\"6\" required>"
        + "<label for=\"new2\">" + t_html("me_confirm") + "</label>"
        + "<input id=\"new2\" name=\"new2\" type=\"password\" inputmode=\"numeric\" "
        "pattern=\"[0-9]{3,6}\" maxlength=\"6\" required>"
        + "<button type=\"submit\">" + t_html("me_submit") + "</button></form>"
        + "<p class=\"note\">" + t_html("me_after") + "</p>"
        + "<div class=\"links\"><a href=\"/\">" + t_html("nav_catalogue") + "</a>" + admin_links
        + "<a href=\"/logout\">" + t_html("nav_logout") + "</a></div>"
    )
    return _auth_page(t("me_title"), t("me_title"), "", body, support_block(sess))


# ---------------------------------------------------------------------------
# v62: سجل كل واحد: البحث اللي دار والملفات/الصفحات اللي حل.
#   - ملف صغير (_history.json) حدا ملف المستخدمين (نفس مجلد /data).
#   - مفتاح = اسم المستخدم، آخر 100 مدخل لكل واحد، الأحدث أولا.
#   - ملف ناقص ولا خايب = سجل خاوي (ما كيسقطش التطبيق).
#   - القراءة كتصفي: اللي ما بقاش عندو الحق فيه ما كيبانش وما كيتحلش.
# ---------------------------------------------------------------------------
HIST_FILE_NAME = re.sub(r"[^A-Za-z0-9._-]", "", _env("HISTORY_FILE_NAME") or "_history.json") or "_history.json"
HIST_MAX = 100
_HIST_LOCK = threading.RLock()
_HIST_CACHE: Dict[str, Any] = {"data": None, "stamp": None}


def hist_path() -> str:
    """حدا ملف المستخدمين: نفس مجلد /data، وإلا مجلد التطبيق."""
    folder = os.path.dirname(users_path())
    return os.path.join(folder, HIST_FILE_NAME) if folder else str(BASE_DIR / HIST_FILE_NAME)


def _hist_empty() -> Dict[str, Any]:
    return {"v": 1, "users": {}}


def hist_read() -> Dict[str, Any]:
    path = hist_path()
    try:
        stamp = os.stat(path).st_mtime
    except OSError:
        return _hist_empty()
    with _HIST_LOCK:
        if _HIST_CACHE["data"] is not None and _HIST_CACHE["stamp"] == stamp:
            return _HIST_CACHE["data"]
    data = _hist_empty()
    try:
        with open(path, "r", encoding="utf-8") as fh:
            raw = json.load(fh)
        users = raw.get("users") if isinstance(raw, dict) else None
        if isinstance(users, dict):
            for name, rows in users.items():
                if isinstance(rows, list):
                    data["users"][str(name)] = [r for r in rows if isinstance(r, dict)][:HIST_MAX]
    except (OSError, ValueError, TypeError):
        data = _hist_empty()
    with _HIST_LOCK:
        _HIST_CACHE["data"] = data
        _HIST_CACHE["stamp"] = stamp
    return data


def hist_write(data: Dict[str, Any]) -> None:
    """كتابة ذرية (ملف مؤقت ثم os.replace). أي خطأ كيتجاهل: السجل ماشي حرج."""
    path = hist_path()
    tmp = path + ".tmp"
    with _HIST_LOCK:
        try:
            folder = os.path.dirname(path)
            if folder and not os.path.isdir(folder):
                os.makedirs(folder, exist_ok=True)
            with open(tmp, "w", encoding="utf-8") as fh:
                fh.write(json.dumps(data, ensure_ascii=False, separators=(",", ":")))
                fh.flush()
                os.fsync(fh.fileno())
            os.replace(tmp, path)
            _HIST_CACHE["data"] = data
            try:
                _HIST_CACHE["stamp"] = os.stat(path).st_mtime
            except OSError:
                _HIST_CACHE["stamp"] = None
        except OSError:
            try:
                os.unlink(tmp)
            except OSError:
                pass


def hist_add(sess: Optional[Dict[str, Any]], kind: str, text: str = "", fid: str = "",
             title: str = "", where: str = "", page: int = 0,
             section: Optional[str] = None) -> None:
    """تسجيل مدخل. kind = "q" (بحث) ولا "f" (ملف/صفحة)."""
    name = str((sess or {}).get("name") or "").strip()
    if not name or not auth_enabled():
        return
    entry: Dict[str, Any] = {"k": kind, "ts": int(time.time())}
    if kind == "q":
        text = " ".join(str(text or "").split())[:120]
        if len(text) < 2:
            return
        entry["q"] = text
    else:
        fid = str(fid or "").strip()
        if not fid:
            return
        entry["id"] = fid
        entry["t"] = " ".join(str(title or "").split())[:120]
        entry["p"] = " ".join(str(where or "").split())[:160]
        entry["n"] = int(page or 0)
        if section is None:
            try:
                section = file_section(fid) or ""
            except Exception:  # noqa: BLE001 - ما نوقفوش التسجيل على خطأ شبكة
                section = ""
        entry["s"] = str(section or "")
    with _HIST_LOCK:
        data = hist_read()
        rows = [r for r in (data["users"].get(name) or [])
                if not (r.get("k") == kind and r.get("q") == entry.get("q")
                        and r.get("id") == entry.get("id"))]
        rows.insert(0, entry)
        data["users"][name] = rows[:HIST_MAX]
        hist_write(data)


def hist_for(sess: Optional[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """سجل هاد المستعمل فقط، مصفى بالصلاحيات الحالية (الأقسام + الملفات المحجوبة)."""
    name = str((sess or {}).get("name") or "").strip()
    if not name or not auth_enabled():
        return []
    allowed = sess_allowed(sess)
    hidden = hidden_ids()
    search_ok = can_use(sess, SEC_SEARCH)
    out: List[Dict[str, Any]] = []
    for row in hist_read()["users"].get(name) or []:
        kind = str(row.get("k") or "")
        if kind == "q":
            if not search_ok:
                continue
            text = str(row.get("q") or "").strip()
            if not text:
                continue
            out.append({"k": "q", "q": text, "ts": int(row.get("ts") or 0)})
            continue
        if kind != "f":
            continue
        fid = str(row.get("id") or "")
        if not fid or fid in hidden:
            continue
        section = str(row.get("s") or "")
        if not section:
            try:
                section = file_section(fid) or ""
            except Exception:  # noqa: BLE001
                section = ""
        # قسم معروف وغير مسموح = ما كيبانش. قسم ما معروفش = نفس سلوك باقي التطبيق (سماح).
        if section and not _section_ok(section, allowed):
            continue
        if _sa_on() and not _in_catalogue(fid):
            continue
        page = int(row.get("n") or 0)
        title = str(row.get("t") or "")
        url = ("/p/%s/%d" % (fid, page)) if page else ("/f/%s/%s" % (fid, quote(title or "document", safe="")))
        out.append({"k": "f", "id": fid, "t": title, "p": str(row.get("p") or ""),
                    "n": page, "url": url, "ts": int(row.get("ts") or 0)})
    return out[:HIST_MAX]


# ---------------------------------------------------------------------------
# v63: لافتات الأقسام الثابتة بلغة الواجهة. العرض فقط: أسماء مجلدات Drive
# والمفاتيح الداخلية (preparation / la coupe / stock ...) ما كتبدلش، وأسماء
# القطع والآلات ما كتترجمش.
# ---------------------------------------------------------------------------
SECTION_LABEL_KEYS: Dict[str, str] = {
    "préparation": "section_prep",
    "preparation": "section_prep",
    "la coupe": "section_coupe",
    "formation": "section_formation",
    "gestion de stock": "card_stock",
    "stock": "stock_label",
    "applicateur": "card_apps",
    "apps": "card_apps",
    "accessoires seal": "card_seal",
    "seal": "card_seal",
    "prévention": "card_prev",
    "prevention": "card_prev",
    "down time": "card_dt",
    "downtime": "card_dt",
    "recherche ia": "card_search",
    "search": "card_search",
}


def section_label(name: Any) -> str:
    """لافتة قسم بلغة الواجهة الحالية. أي اسم آخر كيرجع كيفما هو."""
    raw = " ".join(str(name or "").split())
    if not raw:
        return raw
    key = SECTION_LABEL_KEYS.get(_sec_key(raw))
    return t(key) if key else raw


def section_map_js() -> str:
    """{اسم مطبع: لافتة} للـ JS (بطاقات المجلدات، الخبز، العنوان)."""
    rows: Dict[str, str] = {}
    for key in set(list(SECTION_LABEL_KEYS.keys())):
        rows[key] = t(SECTION_LABEL_KEYS[key])
    return json.dumps(rows, ensure_ascii=False, sort_keys=True).replace("<", "\\u003c")


def who_chip(sess: Optional[Dict[str, Any]]) -> str:
    """شريط صغير في رأس الصفحة: الاسم، وصفة المدير، وروابط الخروج."""
    if not sess:
        return ""
    badge = ("<span class=\"wbadge\">" + t_html("badge_admin") + "</span>"
             if sess.get("admin") else "")
    links = ("<a href=\"/me\">" + t_html("nav_me") + "</a>"
             "<a href=\"/logout\">" + t_html("nav_logout") + "</a>")
    if sess.get("admin"):
        links = ("<a href=\"/staff\">" + t_html("nav_staff") + "</a>"
                 "<a href=\"/online\">" + t_html("nav_online") + "</a>") + links
    # v53: رابط Down time للي عندو القسم (المدير دائما).
    if can_use(sess, SEC_DT):
        links = "<a href=\"/downtime\">" + t_html("nav_downtime") + "</a>" + links
    # v50: رابط Prévention للي عندو القسم (المدير دائما).
    if can_use(sess, SEC_PREV):
        links = "<a href=\"/prevention\">" + t_html("nav_prevention") + "</a>" + links
    return (
        "<div class=\"who\"><span class=\"wname\">" + html.escape(sess["name"]) + "</span>"
        + badge + links + "</div>"
    )

# ---------------------------------------------------------------------------
# زر «مشكل؟»: رابط واتساب لصاحب المتجر، داخل ساعات الدعم فقط (توقيت المغرب)
# ---------------------------------------------------------------------------
SUPPORT_TZ = "Africa/Casablanca"
SUPPORT_WHATSAPP = re.sub(r"[^0-9]", "", _env("SUPPORT_WHATSAPP") or "+212665797208") or "212665797208"
SUPPORT_HOURS = (_env("SUPPORT_HOURS") or "08:00-18:00").strip()


def _support_span() -> Tuple[int, int]:
    """(بداية، نهاية) الدعم بالدقائق من منتصف الليل. الافتراضي 08:00-18:00."""
    match = re.match(r"^\s*(\d{1,2})[:h](\d{2})\s*[-–]\s*(\d{1,2})[:h](\d{2})\s*$", SUPPORT_HOURS)
    if not match:
        log.warning("SUPPORT_HOURS غير مفهوم (%s) - سأستعمل 08:00-18:00.", SUPPORT_HOURS)
        return 8 * 60, 18 * 60
    h1, m1, h2, m2 = (int(x) for x in match.groups())
    if not (0 <= h1 < 24 and 0 <= h2 < 24 and 0 <= m1 < 60 and 0 <= m2 < 60):
        log.warning("SUPPORT_HOURS خارج النطاق (%s) - سأستعمل 08:00-18:00.", SUPPORT_HOURS)
        return 8 * 60, 18 * 60
    return h1 * 60 + m1, h2 * 60 + m2


SUPPORT_START, SUPPORT_END = _support_span()


def _support_tz() -> Any:
    """توقيت المغرب. إن لم تكن قاعدة البيانات الزمنية موجودة: +01:00 مع تحذير."""
    try:
        from zoneinfo import ZoneInfo

        return ZoneInfo(SUPPORT_TZ)
    except Exception:  # noqa: BLE001
        from datetime import timedelta, timezone

        log.warning(
            "قاعدة المناطق الزمنية غير متوفرة: سأحسب ساعات الدعم بـ UTC+1 ثابتة. "
            "في رمضان يتغير توقيت المغرب، لذلك الأفضل تثبيت tzdata."
        )
        return timezone(timedelta(hours=1))


def support_now() -> Any:
    from datetime import datetime

    return datetime.now(_support_tz())


def support_window() -> Tuple[bool, int, int, str]:
    """(مفتوح؟، البداية، النهاية، الساعة المحلية الآن HH:MM) بتوقيت المغرب."""
    now = support_now()
    cur = now.hour * 60 + now.minute
    if SUPPORT_START <= SUPPORT_END:
        is_open = SUPPORT_START <= cur < SUPPORT_END
    else:  # نافذة تعبر منتصف الليل
        is_open = cur >= SUPPORT_START or cur < SUPPORT_END
    return is_open, SUPPORT_START, SUPPORT_END, now.strftime("%H:%M")


def _hours_fr(start: int, end: int) -> str:
    return "%02d:%02d à %02d:%02d" % (start // 60, start % 60, end // 60, end % 60)


def _hours_ar(start: int, end: int) -> str:
    return "%d:%02d حتى %d:%02d" % (start // 60, start % 60, end // 60, end % 60)


def support_link(sess: Optional[Dict[str, Any]], path: str = "/") -> str:
    """رابط واتساب جاهز. فارغ خارج ساعات الدعم (الحسم هنا، فالخادم)."""
    is_open, _, _, _ = support_window()
    if not is_open:
        return ""
    name = str((sess or {}).get("name") or "").strip()[:40]
    where = str(path or "/")[:200]
    if not where.startswith("/"):
        where = "/"
    text = (
        "سلام، عندي مشكل فـ التطبيق.\n"
        "الاسم / Nom : " + (name or "-") + "\n"
        "الصفحة / Page : " + where + "\n"
        "(كتب هنا شنو وقع · décrivez le problème ici)"
    )
    return "https://wa.me/" + SUPPORT_WHATSAPP + "?text=" + quote(text, safe="")


def support_hours_html() -> str:
    _, start, end, _ = support_window()
    return (
        '<div class="supporthours">'
        + t_html("support_hours", a="%02d:%02d" % (start // 60, start % 60),
                 b="%02d:%02d" % (end // 60, end % 60))
        + "</div>"
    )


def support_block(sess: Optional[Dict[str, Any]], path: str = "/") -> str:
    """الزر إذا كان الدعم مفتوحا، وإلا سطر الساعات. يظهر حتى بلا تسجيل دخول."""
    url = support_link(sess, path)
    if not url:
        return support_hours_html()
    return (
        '<a class="supportbtn" id="supportBtn" href="' + html.escape(url, quote=True) + '" '
        'target="_blank" rel="noopener noreferrer">'
        '<span aria-hidden="true" style="display:flex"><svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 11.5a8.4 8.4 0 0 1-9 8.4 9.9 9.9 0 0 1-3.9-.8L3 21l1.9-4.6A8.4 8.4 0 0 1 12 3.1a8.4 8.4 0 0 1 9 8.4z"/></svg></span> '
        + t_html("support_btn") + '</a>'
    )


# ---------------------------------------------------------------------------
# v49: Prévention - planning préventif (Excel فـ Drive). v50: قسم بحال الباقي (المدير دائما).
# v51: الملف كيتقلب بالاسم فـ المجلد، حيت ملي كيتبدل الملف كيتبدل الـ id.
# v52: المجلد هو المصدر الأول: أي جدول (xlsx/xls) فيه كيتقرا، الأحدث تعديلا أولا. الاسم ما بقاش
#      شرط والـ id بقى غير احتياط، إذن يبدل الملف بأي اسم بلا ما يتبدل والو فـ الكود.
# قراءة xlsx بالمعيار وحدو (zipfile + ElementTree): بلا openpyxl وبلا أي حزمة جديدة.
# الأصفر = Plan préventif، الأخضر = Arrêts (jours fériés). الكاش ساعة، وآخر قراءة ناجحة كتبقى.
# ---------------------------------------------------------------------------
# متغيرات البيئة (كلهم اختياريين):
#   PLAN_FOLDER_ID = المجلد اللي فيه الملف. هو المصدر الأول: أي جدول داخلو كيتستعمل
#                    (الأحدث تعديلا أولا)، وباقي الملفات كتتجاهل.
#   PLAN_FILE_ID   = احتياط: كيتجرب غير ملي المجلد ما كيتقراش ولا ما فيهش جدول.
#   PLAN_FILE_NAME = بقى غير للتوثيق (اسم الملف الحالي). ما كيتستعملش فـ البحث، فالغلط فيه ما كيضرش.
# ---------------------------------------------------------------------------
PLAN_FILE_ID = (_env("PLAN_FILE_ID") or "1SxH_dZQwdgfS3OZNW0n8hMALX-E520Cj").strip()
PLAN_FILE_NAME = (_env("PLAN_FILE_NAME")
                  or "Plan annuel de maintenance préventive des équipements pour la zone Lead Prep 2027.xlsx").strip()
PLAN_FOLDER_ID = (_env("PLAN_FOLDER_ID") or "1yIKr0Uh8Wv2mnB4BOOyPTGKk5PWhsXH3").strip()
PLAN_SHEET_MIMES = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",  # xlsx
    "application/vnd.ms-excel",                                           # xls
)
PLAN_URL = "https://drive.google.com/uc?export=download&id=" + PLAN_FILE_ID  # احتياط/توافق
PLAN_TTL = 3600
PLAN_WEEKS = ["W%02d" % i for i in range(1, 52)]
PLAN_FIRST_COL, PLAN_LAST_COL = 9, 59          # I..BG (51 أسبوع؛ BH مكررة وكنتجاهلو)
PLAN_FIRST_ROW = 7
PLAN_YELLOW = "FFFFFF00"
PLAN_GREEN = "FF92D050"
PLAN_MONTHS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet",
               "août", "septembre", "octobre", "novembre", "décembre"]
# v61: نفس الشهور بالإنجليزية والعربية (الصفحة كتتبع لغة الواجهة، وتلغرام كيبقى فرنسي).
PLAN_MONTHS_EN = ["January", "February", "March", "April", "May", "June", "July",
                  "August", "September", "October", "November", "December"]
PLAN_MONTHS_AR = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو",
                  "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"]


def plan_months() -> List[str]:
    lang = cur_lang()
    if lang == "en":
        return PLAN_MONTHS_EN
    if lang == "ar":
        return PLAN_MONTHS_AR
    return PLAN_MONTHS
_PLAN_LOCK = threading.Lock()
_PLAN_CACHE: Dict[str, Any] = {"at": 0.0, "model": None, "error": ""}


def _xl_tag(elem: Any) -> str:
    return str(elem.tag).rsplit("}", 1)[-1]


def _xl_children(elem: Any, name: str) -> List[Any]:
    return [c for c in list(elem) if _xl_tag(c) == name]


def _xl_text(elem: Any) -> str:
    """نص الخلية من <t> ولا <v> (بلا أي تنسيق)."""
    parts: List[str] = []
    for node in elem.iter():
        if _xl_tag(node) == "t" and node.text:
            parts.append(node.text)
    return "".join(parts)


def _xl_col(ref: str) -> int:
    """'AB12' -> 28"""
    num = 0
    for ch in ref:
        if ch.isalpha():
            num = num * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return num


def _xl_row(ref: str) -> int:
    digits = "".join(ch for ch in ref if ch.isdigit())
    return int(digits) if digits else 0


def _xl_shared_strings(zf: Any) -> List[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    return [_xl_text(si) for si in root if _xl_tag(si) == "si"]


def _xl_fills(zf: Any) -> List[Optional[str]]:
    """لائحة fills (fgColor rgb)، ومنها جدول الأنماط: رقم النمط -> اللون."""
    if "xl/styles.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/styles.xml"))
    fills: List[Optional[str]] = []
    for node in root:
        if _xl_tag(node) != "fills":
            continue
        for fill in node:
            color: Optional[str] = None
            for pat in fill:
                if _xl_tag(pat) != "patternFill":
                    continue
                for sub in pat:
                    if _xl_tag(sub) == "fgColor":
                        color = sub.get("rgb") or None
            fills.append(color.upper() if color else None)
    styles: List[Optional[str]] = []
    for node in root:
        if _xl_tag(node) != "cellXfs":
            continue
        for xf in node:
            idx = xf.get("fillId") or ""
            styles.append(fills[int(idx)] if idx.isdigit() and int(idx) < len(fills) else None)
    return styles


def _xl_number(raw: str) -> Any:
    try:
        val = float(raw)
    except (TypeError, ValueError):
        return str(raw).strip()
    return int(val) if val.is_integer() else val


def _xl_rows(data: bytes) -> Dict[int, Dict[int, Tuple[Any, Optional[str]]]]:
    """كل أسطر Sheet1: رقم السطر -> {رقم العمود: (القيمة، لون التعبئة)}."""
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        sheet = "xl/worksheets/sheet1.xml"
        if sheet not in zf.namelist():
            found = sorted(n for n in zf.namelist()
                           if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
            if not found:
                raise ValueError("sheet1.xml غير موجود فـ الملف")
            sheet = found[0]
        return _xl_rows_at(zf, sheet)


def _plan_clean(value: Any) -> Any:
    """نفس النص كما هو فـ الملف: غير الفراغات فـ الطرفين."""
    if isinstance(value, str):
        return value.strip()
    return value


def _plan_text(value: Any) -> str:
    value = _plan_clean(value)
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _plan_week_label(value: Any) -> str:
    match = re.match(r"^\s*[Ww]\s*0?(\d{1,2})\s*$", _plan_text(value))
    if not match:
        return ""
    num = int(match.group(1))
    return "W%02d" % num if 1 <= num <= 51 else ""


def parse_plan_xlsx(data: bytes) -> Dict[str, Any]:
    """يقرأ Sheet1 ويرجع: yellow/green (أسبوع -> لائحة آلات)، السنة، وعدد الأسطر."""
    rows = _xl_rows(data)
    year = 0
    header = rows.get(3) or {}
    raw_year = _plan_text((header.get(3) or (None, None))[0])
    match = re.search(r"(20\d{2})", raw_year)
    if match:
        year = int(match.group(1))
    weeks: Dict[int, str] = {}
    for col, cell in (rows.get(6) or {}).items():
        if PLAN_FIRST_COL <= col <= PLAN_LAST_COL:
            label = _plan_week_label(cell[0])
            if label:
                weeks[col] = label
    if len(weeks) < 10:  # احتياط: بلا عناوين نستعمل I..BG
        weeks = {PLAN_FIRST_COL + i: PLAN_WEEKS[i] for i in range(len(PLAN_WEEKS))}
    yellow: Dict[str, List[Dict[str, Any]]] = {}
    green: Dict[str, List[Dict[str, Any]]] = {}
    machines = 0
    for row_num in sorted(rows):
        if row_num < PLAN_FIRST_ROW:
            continue
        cells = rows[row_num]
        no = _plan_clean((cells.get(1) or (None, None))[0])
        if no is None or _plan_text(no) == "":
            continue
        if _plan_text(no).casefold().startswith("no interne"):
            continue  # سطر العناوين المكرر (67) وأي سطر عنوان
        machines += 1
        record = {
            "no": _plan_text(no),
            "type": _plan_text((cells.get(2) or (None, None))[0]),
            "serial": _plan_text((cells.get(5) or (None, None))[0]),
            "resp": _plan_text((cells.get(6) or (None, None))[0]),
            "freq": _plan_text((cells.get(8) or (None, None))[0]),
            "row": row_num,
        }
        for col, week in weeks.items():
            fill = (cells.get(col) or (None, None))[1]
            if fill == PLAN_YELLOW:
                yellow.setdefault(week, []).append(dict(record))
            elif fill == PLAN_GREEN:
                green.setdefault(week, []).append(dict(record))
    return {"yellow": yellow, "green": green, "year": year, "rows": machines,
            "built": int(time.time())}


def plan_file_url(file_id: str) -> str:
    """رابط التحميل المباشر ديال ملف Drive بالـ id."""
    return "https://drive.google.com/uc?export=download&id=" + str(file_id or "").strip()


def plan_is_sheet(item: Dict[str, str]) -> bool:
    """واش هاد الملف فـ المجلد جدول (xlsx/xls): بالـ mime ولا بامتداد الاسم."""
    mime = str(item.get("mime") or "").strip().lower()
    if mime in PLAN_SHEET_MIMES:
        return True
    name = str(item.get("name") or "").strip().lower()
    return name.endswith(".xlsx") or name.endswith(".xls")


def plan_folder_sheets() -> List[Dict[str, str]]:
    """جداول مجلد الخطة، الأحدث تعديلا أولا.

    المجلد هو المصدر الأول (v52): الاسم ما كيتستعملش فـ التصفية، إذن يبدل الملف بأي اسم
    كيلقاه. الصفحة العمومية ديال Drive ما كتعطيش تاريخ التعديل، فتمّا كنبداو بآخر ملف فـ اللائحة
    وكنجربو كل واحد حتى واحد كيتقرا. أي خطأ فـ السرد = استثناء (باش الـ id ياخد بلاصتو).
    """
    items = _drive_list_raw(PLAN_FOLDER_ID)
    sheets = [it for it in items if it.get("id") and plan_is_sheet(it)]
    if not sheets:
        log.warning("Prévention: ما كاين حتى جدول فـ المجلد %s (%d ملف)", PLAN_FOLDER_ID, len(items))
        return []
    if any(str(it.get("modified") or "") for it in sheets):
        sheets.sort(key=lambda it: str(it.get("modified") or ""), reverse=True)
    else:  # بلا تاريخ: آخر ملف فـ اللائحة أولا (اللي كيتزاد كيبان فـ الآخر)
        sheets.reverse()
    for it in sheets:
        log.info("Prévention: جدول فـ المجلد - %s (%s) %s", it.get("name"), it.get("id"),
                 it.get("modified") or "بلا تاريخ")
    return sheets


def plan_fetch(url: str) -> Dict[str, Any]:
    """تحميل + قراءة الخطة من رابط واحد. أي مشكل = استثناء."""
    raw, error = download_bytes(url)
    if not raw:
        raise RuntimeError(error or "تعذر التحميل من Drive")
    model = parse_plan_xlsx(raw)
    if not model["yellow"] and not model["green"]:
        raise RuntimeError("الملف بلا أسطر ملونة")
    return model


def plan_model(force: bool = False) -> Dict[str, Any]:
    """الخطة من Drive مع كاش ساعة. أي فشل = آخر قراءة ناجحة كتبقى.

    الترتيب (v52): مجلد الخطة أولا (أي جدول فيه، الأحدث أولا)، والـ id المعروف احتياط.
    الاسم ما كيتستعملش، حيت كل مرة كيعاود يرفع الملف كيتبدل الـ id وكيقدر يبدل الاسم.
    """
    now = time.time()
    with _PLAN_LOCK:
        cached = _PLAN_CACHE.get("model")
        at = float(_PLAN_CACHE.get("at") or 0)
    if cached and not force and now - at < PLAN_TTL:
        return cached
    urls: List[str] = []  # بالترتيب: المجلد أولا، من بعد الـ id
    errors: List[str] = []
    try:
        for item in plan_folder_sheets():
            url = plan_file_url(item["id"])
            if url not in urls:
                urls.append(url)
    except Exception as exc:  # noqa: BLE001 - مندوزو للاحتياط
        errors.append("dossier: %s: %s" % (type(exc).__name__, str(exc)[:120]))
        log.warning("Prévention: تعذرت قراءة مجلد الخطة %s (%s) - سأستعمل الـ id", PLAN_FOLDER_ID, exc)
    if PLAN_FILE_ID:
        fallback_url = plan_file_url(PLAN_FILE_ID)
        if fallback_url not in urls:
            urls.append(fallback_url)
    model: Optional[Dict[str, Any]] = None
    for url in urls:  # كنجربو كل واحد حتى واحد كيتقرا
        try:
            model = plan_fetch(url)
            log.info("Prévention: استعملت الملف %s", url.rsplit("=", 1)[-1])
            break
        except Exception as exc:  # noqa: BLE001 - الصفحة ما كتسقطش
            errors.append("%s: %s" % (type(exc).__name__, str(exc)[:120]))
    if model is None:
        message = " | ".join(errors) or "ما تلقيتش ملف الخطة فـ Drive"
        log.warning("Prévention: تعذر قراءة planning (%s) - آخر قراءة ناجحة كتبقى.", message)
        with _PLAN_LOCK:
            _PLAN_CACHE["error"] = message
            fallback = _PLAN_CACHE.get("model")
        if fallback:
            return fallback
        return {"yellow": {}, "green": {}, "year": 0, "rows": 0, "built": 0, "error": message}
    with _PLAN_LOCK:
        _PLAN_CACHE["model"] = model
        _PLAN_CACHE["at"] = time.time()
        _PLAN_CACHE["error"] = ""
    log.info("Prévention: planning مقروء (%d سطر، %d أسبوع)", model["rows"], len(model["yellow"]))
    return model


def plan_year(model: Dict[str, Any]) -> int:
    year = int(model.get("year") or 0)
    if 2000 <= year <= 2100:
        return year
    return support_now().year


def plan_current_week() -> str:
    """رقم الأسبوع ISO ديال اليوم بتوقيت المغرب، داخل W01..W51 وإلا ''."""
    try:
        week = int(support_now().isocalendar()[1])
    except Exception:  # noqa: BLE001
        return ""
    return "W%02d" % week if 1 <= week <= 51 else ""


def plan_week_days(week: str, year: int) -> Tuple[Any, Any]:
    """(الاثنين، السبت) ديال الأسبوع ISO. الأحد ما كيتحسبش (كيما طلب)."""
    from datetime import date, timedelta

    try:
        num = int(str(week)[1:])
    except (TypeError, ValueError):
        num = 1
    num = min(max(num, 1), 53)
    jan4 = date(year, 1, 4)
    monday = jan4 - timedelta(days=jan4.isoweekday() - 1) + timedelta(weeks=num - 1)
    return monday, monday + timedelta(days=5)


def plan_week_range(week: str, year: int) -> str:
    """«4 - 9 janvier 2027» (من الاثنين إلى السبت)."""
    try:
        start, end = plan_week_days(week, year)
    except Exception:  # noqa: BLE001
        return ""
    months = plan_months()
    if start.month == end.month:
        return "%d - %d %s %d" % (start.day, end.day, months[start.month - 1], start.year)
    return "%d %s - %d %s %d" % (start.day, months[start.month - 1],
                                 end.day, months[end.month - 1], end.year)




def _plan_machine_cells(machine: Dict[str, Any]) -> str:
    return (
        "<tr><td><b>" + html.escape(str(machine.get("no") or "")) + "</b></td>"
        "<td>" + html.escape(str(machine.get("type") or "")) + "</td>"
        "<td>" + html.escape(str(machine.get("serial") or "")) + "</td>"
        "<td>" + html.escape(str(machine.get("freq") or "")) + "</td></tr>"
    )

def _plan_table(machines: List[Dict[str, Any]]) -> str:
    return (
        '<div class="pvscroll"><table class="pvtable">'
        '<colgroup><col style="width:20%"><col style="width:32%"><col style="width:26%">'
        '<col style="width:22%"></colgroup>'
        "<thead><tr><th>" + t_html("prev_col_no") + "</th><th>" + t_html("prev_col_type")
        + "</th><th>" + t_html("prev_col_serial") + "</th><th>" + t_html("prev_col_freq")
        + "</th>"
        "</tr></thead><tbody>"
        + "".join(_plan_machine_cells(m) for m in machines)
        + "</tbody></table></div>"
    )


def _plan_groups(model: Dict[str, Any], week: str) -> List[Tuple[str, List[Dict[str, Any]]]]:
    """[(اسم المسؤول، آلاته)] فـ الأسبوع: الأصفر أولا ثم الأخضر.

    اللون كيحدد التقني (الأصفر = واحد، الأخضر = الآخر)، والاسم من العمود F كما هو.
    """
    out: List[Tuple[str, List[Dict[str, Any]]]] = []
    for key in ("yellow", "green"):
        machines = list((model.get(key) or {}).get(week) or [])
        if not machines:
            continue
        order: List[str] = []
        buckets: Dict[str, List[Dict[str, Any]]] = {}
        for machine in machines:
            name = str(machine.get("resp") or "").strip() or "-"
            if name not in buckets:
                buckets[name] = []
                order.append(name)
            buckets[name].append(machine)
        for name in order:
            out.append((name, buckets[name]))
    return out

def _plan_groups(model: Dict[str, Any], week: str) -> List[Tuple[str, List[Dict[str, Any]]]]:
    """[(اسم المسؤول، آلاته)] فـ الأسبوع: الأصفر أولا ثم الأخضر.

    اللون كيحدد التقني (الأصفر = واحد، الأخضر = الآخر)، والاسم من العمود F كما هو.
    """
    out: List[Tuple[str, List[Dict[str, Any]]]] = []
    for key in ("yellow", "green"):
        machines = list((model.get(key) or {}).get(week) or [])
        if not machines:
            continue
        order: List[str] = []
        buckets: Dict[str, List[Dict[str, Any]]] = {}
        for machine in machines:
            name = str(machine.get("resp") or "").strip() or "-"
            if name not in buckets:
                buckets[name] = []
                order.append(name)
            buckets[name].append(machine)
        for name in order:
            out.append((name, buckets[name]))
    return out

def prevention_page(sess: Dict[str, Any], week: str = "") -> bytes:
    """صفحة Prévention (المدير + اللي عندو القسم): الأسبوع الحالي أولا، تواريخ الاثنين-السبت،

    وآلات كل تقني (كلشي، ماشي غير آلات صاحب الجلسة).
    """
    model = plan_model()
    year = plan_year(model)
    current = plan_current_week()
    week = str(week or "").strip().upper()
    if week not in PLAN_WEEKS:
        week = current or PLAN_WEEKS[0]
    idx = PLAN_WEEKS.index(week)
    groups = _plan_groups(model, week)
    total = sum(len(items) for _, items in groups)
    prev_week = PLAN_WEEKS[idx - 1] if idx > 0 else ""
    next_week = PLAN_WEEKS[idx + 1] if idx < len(PLAN_WEEKS) - 1 else ""

    options = []
    for item in PLAN_WEEKS:
        mark = t("prev_option_mark") if item == current else ""
        selected = " selected" if item == week else ""
        options.append('<option value="' + item + '"' + selected + ">" + item + " - "
                       + plan_week_range(item, year) + mark + "</option>")
    prev_link = ('<a href="/prevention?w=' + prev_week + '">‹</a>'
                 if prev_week else '<a class="off">‹</a>')
    next_link = ('<a href="/prevention?w=' + next_week + '">›</a>'
                 if next_week else '<a class="off">›</a>')
    now_chip = ('<span class="pvnow">' + t_html("prev_week_current") + "</span>"
                if week == current else "")
    span = plan_week_range(week, year)
    try:
        num = str(int(week[1:]))
    except ValueError:
        num = week

    blocks = []
    for name, machines in groups:
        blocks.append(
            '<h3 class="pvtech">' + html.escape(name)
            + '<span class="pvcount">' + t_html("prev_count", n=len(machines)) + "</span></h3>"
            + _plan_table(machines)
        )
    if not blocks:
        blocks.append('<p class="small">' + t_html("prev_none") + '</p>')

    when = ""
    if model.get("built"):
        when = time.strftime("%d/%m/%Y %H:%M", time.localtime(float(model["built"])))
    warn = ""
    if model.get("error"):
        has_data = bool(model.get("built")) or bool(model.get("yellow")) or bool(model.get("green"))
        warn = ('<p class="warn"><b>' + t_html("prev_no_read") + '</b><br>'
                + (t_html("prev_old_data") if has_data else t_html("prev_check_file")) + "</p>")

    body = (
        warn
        + '<form class="pvweek" method="get" action="/prevention">'
        + prev_link
        + '<select name="w" aria-label="' + t_html("prev_week_aria")
        + '" onchange="this.form.submit()">'
        + "".join(options) + "</select>"
        + next_link
        + '<button class="mini" type="submit">OK</button></form>'
        + "<h2>" + t_html("prev_week") + " " + html.escape(num) + " · " + html.escape(span)
        + now_chip + "</h2>"
        + '<p class="small">' + t_html("prev_machines", n=total) + "</p>"
        + "".join(blocks)
        + '<p class="note">' + t_html("prev_note", year=year)
        + (t_html("prev_read_at", when=when) if when else "") + t_html("prev_auto") + "</p>"
        + '<div class="links"><a href="/">' + t_html("nav_catalogue") + "</a>"
        + ("<a href=\"/staff\">" + t_html("nav_staff") + "</a><a href=\"/online\">"
           + t_html("nav_online") + "</a>"
           if sess.get("admin") else "")
        + "<a href=\"/logout\">" + t_html("nav_logout") + "</a></div>"
    )
    return _auth_page(t("prev_title"), t("prev_title"), "", body, support_block(sess))

def plan_telegram_text(model: Dict[str, Any], week: str) -> str:
    """جواب تلغرام: الأسبوع + التواريخ، ثم آلات كل مسؤول (الأصفر أولا ثم الأخضر)."""
    year = plan_year(model)
    current = plan_current_week()
    try:
        num = str(int(str(week)[1:]))
    except ValueError:
        num = str(week)
    head = ("🗓️ <b>Prévention · Semaine " + esc(num) + "</b>\n<i>"
            + esc(plan_week_range(week, year)) + "</i>")
    if week == current:
        head += " <i>(semaine en cours)</i>"
    lines = [head]
    groups = _plan_groups(model, week)
    if not groups:
        lines += ["", "<i>Aucune machine prévue cette semaine.</i>"]
    for name, machines in groups:
        lines += ["", "<b>" + esc(name) + "</b> (" + str(len(machines)) + ")"]
        for pos, machine in enumerate(machines, 1):
            detail = " · ".join(x for x in (
                ("N° " + esc(machine.get("serial"))) if machine.get("serial") else "",
                esc(machine.get("freq")),
            ) if x)
            lines.append("%d. <b>%s</b> — %s%s" % (
                pos, esc(machine.get("no")), esc(machine.get("type")),
                ("\n    " + detail) if detail else ""))
    if model.get("error"):
        lines += ["", "<i>⚠️ Dernière lecture du fichier impossible : les données sont "
                      "celles de la dernière lecture réussie.</i>"]
    text = "\n".join(lines)
    return text if len(text) <= 3900 else text[:3890] + "\n…"

def plan_telegram_kb(week: str) -> InlineKeyboardMarkup:
    idx = PLAN_WEEKS.index(week) if week in PLAN_WEEKS else 0
    nav: List[InlineKeyboardButton] = []
    if idx > 0:
        nav.append(InlineKeyboardButton("‹ " + PLAN_WEEKS[idx - 1],
                                        callback_data="pv:" + PLAN_WEEKS[idx - 1]))
    if idx < len(PLAN_WEEKS) - 1:
        nav.append(InlineKeyboardButton(PLAN_WEEKS[idx + 1] + " ›",
                                        callback_data="pv:" + PLAN_WEEKS[idx + 1]))
    return menu_kb([nav] if nav else [])

def _tg_admin(update: Update, config: Dict[str, Any]) -> bool:
    chat = update.effective_chat
    return bool(chat and chat.id == config.get("admin_chat_id"))


async def plan_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """زر/أمر Prévention فـ تلغرام: المدير وحدو."""
    config = get_config(context)
    if not _tg_admin(update, config):
        await deny(update)
        return
    week = plan_current_week() or PLAN_WEEKS[0]
    model = await asyncio.to_thread(plan_model)
    await update.effective_message.reply_text(
        plan_telegram_text(model, week),
        parse_mode=ParseMode.HTML,
        reply_markup=plan_telegram_kb(week),
        disable_web_page_preview=True,
    )

async def plan_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """تنقل بين الأسابيع (pv:Wxx). المدير وحدو."""
    query = update.callback_query
    config = get_config(context)
    if not _tg_admin(update, config):
        await query.answer("هذا الأمر خاص بالبائع فقط.", show_alert=True)
        return
    await query.answer()
    parts = (query.data or "").split(":")
    week = parts[1].upper() if len(parts) > 1 else ""
    if week not in PLAN_WEEKS:
        week = plan_current_week() or PLAN_WEEKS[0]
    model = await asyncio.to_thread(plan_model)
    try:
        await query.edit_message_text(
            plan_telegram_text(model, week),
            parse_mode=ParseMode.HTML,
            reply_markup=plan_telegram_kb(week),
            disable_web_page_preview=True,
        )
    except BadRequest as exc:
        log.info("Prévention: تعذر تعديل الرسالة (%s)", exc)

# ---------------------------------------------------------------------------
# v53: Down time - تحليل التوقفات.
# v54: Plan d'action (Machines + Applicateurs) تحت الرسومات، بحال ورقة Sheet9:
#      المشكل والعملية كيتعمرون من ورقة data (أكبر عطل + العملية اللي تدارت عليه أكثر)،
#      والمسؤول/الأجل/التقدم/الفعالية كيتعمرو من التطبيق وكيتسجلو فـ _plan_action.json
#      فـ مجلد التوقفات (Drive)، سطر بسطر، تحت قفل. + ورقة طباعة/PDF بالفرنسية.
# نفس طريقة Prévention: جدول فـ مجلد Drive (الأحدث أولا)، والـ id احتياط. كيتقرا
# منو ورقة "data" (الأحداث) وورقة "Sheet2" (المعدلات الشهرية)، بكاش ساعة، وآخر
# قراءة ناجحة كتبقى. الصفحة كلها HTML/CSS: بلا صور، بلا JS، وبلا أي طلب خارجي.
# قراءة xlsx/xlsm بالمعيار وحدو (zipfile + ElementTree) - نفس القارئ ديال Prévention.
# ---------------------------------------------------------------------------
# متغيرات البيئة (اختياريين):
#   DOWNTIME_FOLDER_ID = المجلد اللي فيه ملف التوقفات. أي جدول داخلو كيتستعمل
#                        (الأحدث تعديلا أولا)، والاسم ما كيتستعملش فـ التصفية.
#   DOWNTIME_FILE_ID   = احتياط: كيتجرب غير ملي المجلد ما كيتقراش ولا ما فيهش جدول.
# ---------------------------------------------------------------------------
DT_FOLDER_ID = (_env("DOWNTIME_FOLDER_ID") or "1WlM3YrN_8KW3J5H4bGpGt3WZn6HZnGXl").strip()
DT_FILE_ID = (_env("DOWNTIME_FILE_ID") or "197a0hDWDpMSfKd6zA2yJBJoU52k5XnhI").strip()
DT_SHEET_MIMES = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",  # xlsx
    "application/vnd.ms-excel.sheet.macroenabled.12",                     # xlsm
    "application/vnd.ms-excel",                                           # xls
)
DT_TTL = 3600
DT_TARGET = 0.05
DT_TOP_MACHINES, DT_TOP_CAUSES = 12, 10
DT_HEAT_MACHINES, DT_HEAT_CAUSES = 8, 6
DT_PRIORITY_SHARE = 0.50
# قاعدة المعدل: نفس اللي كتحسب بيها ورقة result (44 آلة × 440 دقيقة) باش الرقم يطابق الملف.
DT_SHIFT_MIN = 440.0
DT_SHIFTS = (("23h - 07h", 23, 7), ("07h - 15h", 7, 15), ("15h - 23h", 15, 23))
DT_MONTHS = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août",
             "sept.", "oct.", "nov.", "déc."]
_DT_LOCK = threading.Lock()
_DT_CACHE: Dict[str, Any] = {"at": 0.0, "model": None, "error": ""}


def _xl_workbook_sheets(zf: Any) -> Dict[str, str]:
    """اسم كل ورقة (مفتاح موحد) -> مسار XML ديالها داخل الملف."""
    try:
        workbook = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    except (KeyError, ET.ParseError):
        return {}
    targets: Dict[str, str] = {}
    for rel in rels:
        rid = rel.get("Id") or ""
        target = (rel.get("Target") or "").replace("\\", "/")
        if not rid or not target:
            continue
        target = target.lstrip("/")
        targets[rid] = target if target.startswith("xl/") else "xl/" + target
    names = zf.namelist()
    out: Dict[str, str] = {}
    for node in workbook.iter():
        if _xl_tag(node) != "sheet":
            continue
        rid = ""
        for key, value in node.attrib.items():
            if key.rsplit("}", 1)[-1] == "id":
                rid = value
        path = targets.get(rid) or ""
        name = _sec_key(node.get("name"))
        if name and path in names:
            out[name] = path
    return out


def _xl_rows_at(zf: Any, path: str) -> Dict[int, Dict[int, Tuple[Any, Optional[str]]]]:
    """نفس _xl_rows ولكن على ورقة معينة داخل zip مفتوح (سطر -> {عمود: (قيمة، لون)})."""
    shared = _xl_shared_strings(zf)
    styles = _xl_fills(zf)
    root = ET.fromstring(zf.read(path))
    rows: Dict[int, Dict[int, Tuple[Any, Optional[str]]]] = {}
    for node in root.iter():
        if _xl_tag(node) != "row":
            continue
        row_num = int(node.get("r") or 0)
        cells: Dict[int, Tuple[Any, Optional[str]]] = {}
        for cell in _xl_children(node, "c"):
            ref = cell.get("r") or ""
            if not ref:
                continue
            kind = cell.get("t") or ""
            value: Any = None
            if kind == "s":
                for sub in cell:
                    if _xl_tag(sub) == "v" and sub.text is not None:
                        pos = int(sub.text)
                        value = shared[pos] if 0 <= pos < len(shared) else None
            elif kind == "inlineStr":
                value = _xl_text(cell)
            else:
                for sub in cell:
                    if _xl_tag(sub) == "v" and sub.text is not None:
                        value = sub.text if kind == "str" else _xl_number(sub.text)
            style = cell.get("s") or ""
            fill = styles[int(style)] if style.isdigit() and int(style) < len(styles) else None
            cells[_xl_col(ref)] = (value, fill)
        if row_num:
            rows[row_num] = cells
    return rows


def _dt_serial(value: Any) -> Any:
    """تاريخ Excel: رقم (1900) ولا نص. أي شي آخر = None."""
    from datetime import datetime, timedelta

    text = str(value).strip() if value is not None else ""
    if not text:
        return None
    for pattern in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M:%S",
                    "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, pattern)
        except ValueError:
            continue
    try:
        num = float(text)
    except ValueError:
        return None
    if not (1 < num < 2958466):
        return None
    return datetime(1899, 12, 30) + timedelta(days=num)


def _dt_seconds(value: Any) -> Optional[float]:
    """مدة التوقف بالثواني: Excel كيخزن الوقت ككسر من النهار، وأحيانا الثواني مباشرة."""
    text = str(value).strip() if value is not None else ""
    if not text:
        return None
    match = re.match(r"^(\d{1,4}):(\d{1,2}):(\d{1,2})$", text)
    if match:
        hours, minutes, seconds = (int(x) for x in match.groups())
        return float(hours * 3600 + minutes * 60 + seconds)
    try:
        num = float(text)
    except ValueError:
        return None
    if num < 0:
        return None
    return num * 86400.0 if num < 1.0 else num


def _dt_label(raw: Any) -> Tuple[str, str, str]:
    """«P0033  - Wire drive cable - Entraînement de câble» -> (الكود، أول جزء، الباقي)."""
    text = " ".join(str(raw or "").replace("\xa0", " ").split())
    if not text:
        return "", "", ""
    match = re.match(r"^([A-Za-z]{1,4}\d{1,6})\s*[-–]\s*(.*)$", text)
    if match:
        code, rest = match.group(1).upper(), match.group(2).strip()
    else:
        code, rest = text.split(" ")[0][:12].upper(), text
    first = re.split(r"\s+[-–]\s+", rest)[0].strip() if rest else ""
    return code, first or rest, rest


def _dt_header_ok(rows: Dict[int, Dict[int, Tuple[Any, Optional[str]]]]) -> bool:
    for cell in (rows.get(1) or {}).values():
        if _sec_key(_plan_text(cell[0])) == "dt_mac_stop_dt":
            return True
    return False


def _dt_columns(rows: Dict[int, Dict[int, Tuple[Any, Optional[str]]]]) -> Dict[str, int]:
    """أرقام الأعمدة من سطر العناوين (بالاسم)، وإلا الأرقام المعروفة ديال الملف."""
    header = rows.get(1) or {}
    cols = {"machine": 3, "code": 5, "stop": 9, "cause": 12, "action": 17, "action_dt": 20,
            "app": 6}
    names = {"machineid": "machine", "dt_mac_code": "code", "dt_mac_stop_dt": "stop",
             "dt_ra_code": "cause", "dt_action_code": "action", "dt_action_dt": "action_dt",
             "dt_mac_details": "app"}
    last = 0
    for col, cell in header.items():
        last = max(last, col)
        key = _sec_key(_plan_text(cell[0]))
        field = names.get(key)
        if field:
            cols[field] = col
        if key in ("duration", "duree", "dt_duration", "duree_arret", "dt_duration_min"):
            cols["dur"] = col
    if "dur" not in cols:
        cols["dur"] = last + 1  # العمود اللي مورا آخر عنوان (U فـ هاد الملف)
    return cols


def _dt_app_code(raw: Any) -> str:
    """كود الأبليكاتور من DT_Mac_Details: «A82404912.2839» (نفس الشكل ديال ورقة result)."""
    text = " ".join(str(raw if raw is not None else "").replace("\xa0", " ").split()).upper()
    if not text or text in ("-", "NONE", "NAN", "0"):
        return ""
    if not re.match(r"^[A-Z]{0,2}\d", text):
        return ""
    return text.replace(" ", "")


def _dt_track(entry: Dict[str, Any], item: Dict[str, Any], mins: float) -> None:
    """تجميع الأسباب والأعمال داخل ماكينة/أبليكاتور (باش نعمرو Plan d'action)."""
    causes = entry.setdefault("causes", {})
    cause = causes.setdefault(item["code"], {"code": item["code"], "short": item["short"],
                                             "full": item["full"], "min": 0.0, "stops": 0})
    cause["min"] += mins
    cause["stops"] += 1
    action = item.get("act") or ""
    if action:
        key = str(item["code"]) + "\x1f" + action
        acts = entry.setdefault("acts", {})
        acts[key] = acts.get(key, 0) + 1
        allacts = entry.setdefault("acts_all", {})
        allacts[action] = allacts.get(action, 0) + 1


def _dt_plan_row(entry: Dict[str, Any], key: str) -> Dict[str, Any]:
    """سطر Plan d'action: العطل اللي كيدير أكبر وقت، والعملية اللي تدارت عليه أكثر."""
    causes = entry.get("causes") or {}
    top: Optional[Dict[str, Any]] = None
    for cause in causes.values():
        if top is None or (float(cause["min"]), str(cause["code"])) > (float(top["min"]), str(top["code"])):
            top = cause
    best, best_hits = "", 0
    if top is not None:
        prefix = str(top["code"]) + "\x1f"
        for pair, hits in (entry.get("acts") or {}).items():
            if not str(pair).startswith(prefix):
                continue
            label = str(pair)[len(prefix):]
            if hits > best_hits or (hits == best_hits and label < best):
                best, best_hits = label, hits
    if not best:
        for label, hits in (entry.get("acts_all") or {}).items():
            if hits > best_hits or (hits == best_hits and str(label) < best):
                best, best_hits = str(label), hits
    machines = entry.get("machines") or {}
    top_machine = max(machines, key=lambda mid: (machines[mid], mid)) if machines else ""
    return {
        "id": key,
        "min": float(entry.get("min") or 0.0), "stops": int(entry.get("stops") or 0),
        "cause_code": str((top or {}).get("code") or ""),
        "cause_short": str((top or {}).get("short") or ""),
        "cause_full": str((top or {}).get("full") or ""),
        "cause_min": float((top or {}).get("min") or 0.0),
        "cause_stops": int((top or {}).get("stops") or 0),
        "action": best, "action_hits": best_hits,
        "machines": len(machines), "top_machine": top_machine,
    }


def parse_downtime_xlsx(data: bytes) -> Dict[str, Any]:
    """يقرأ ورقة data (الأحداث) وورقة Sheet2 (المعدلات الشهرية) من نفس الملف."""
    from datetime import datetime  # noqa: F401 - للتوضيح فقط

    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        sheets = _xl_workbook_sheets(zf)
        rows: Dict[int, Dict[int, Tuple[Any, Optional[str]]]] = {}
        if "data" in sheets:
            rows = _xl_rows_at(zf, sheets["data"])
        if not _dt_header_ok(rows):
            for name, path in sheets.items():
                if name == "data":
                    continue
                candidate = _xl_rows_at(zf, path)
                if _dt_header_ok(candidate):
                    rows = candidate
                    break
        if not _dt_header_ok(rows):
            raise ValueError("ما لقيتش ورقة فيها عمود DT_Mac_Stop_Dt")
        monthly_rows = _xl_rows_at(zf, sheets["sheet2"]) if "sheet2" in sheets else {}
        result_rows = _xl_rows_at(zf, sheets["result"]) if "result" in sheets else {}
    cols = _dt_columns(rows)

    events: List[Dict[str, Any]] = []
    for num in sorted(rows):
        if num < 2:
            continue
        cells = rows[num]
        stop = _dt_serial((cells.get(cols["stop"]) or (None, None))[0])
        if stop is None:
            continue  # آلاف الأسطر اللي فيها غير المعادلات
        machine = _plan_text((cells.get(cols["machine"]) or (None, None))[0]).strip().upper() or "?"
        raw_code = _plan_text((cells.get(cols["code"]) or (None, None))[0])
        raw_cause = _plan_text((cells.get(cols["cause"]) or (None, None))[0]) or raw_code
        code, short, full = _dt_label(raw_cause)
        secs = _dt_seconds((cells.get(cols["dur"]) or (None, None))[0])
        if secs is None:  # احتياط: تاريخ الإجراء ناقص تاريخ التوقف
            action = _dt_serial((cells.get(cols["action_dt"]) or (None, None))[0])
            if action is not None and action > stop:
                secs = (action - stop).total_seconds()
        app = _dt_app_code((cells.get(cols["app"]) or (None, None))[0])
        # العملية: التسمية الكاملة ديال DT_Action_Code (فيها الفرنسية) - DT_Action_Description
        # فـ هاد الملف غير اختصارات («reg»، «RAS»)، إذن ما كتصلحش تكون هي العملية.
        _act_code, _act_short, action_txt = _dt_label((cells.get(cols["action"]) or (None, None))[0])
        events.append({"stop": stop, "machine": machine, "code": code or "-",
                       "short": short, "full": full, "secs": float(secs or 0.0),
                       "app": app, "act": action_txt})
    if not events:
        raise ValueError("ما كاين حتى سطر فيه تاريخ التوقف")

    events.sort(key=lambda item: item["stop"])
    start, end = events[0]["stop"], events[-1]["stop"]
    days = max(1, (end.date() - start.date()).days + 1)
    machine_ids = sorted({item["machine"] for item in events})
    total_secs = sum(item["secs"] for item in events)
    total_min = total_secs / 60.0

    per_machine: Dict[str, Dict[str, Any]] = {}
    per_app: Dict[str, Dict[str, Any]] = {}
    per_cause: Dict[str, Dict[str, Any]] = {}
    pairs: Dict[str, Dict[str, float]] = {}
    hours = [0.0] * 24
    shifts = {label: 0.0 for label, _, _ in DT_SHIFTS}
    for item in events:
        mins = item["secs"] / 60.0
        machine = per_machine.setdefault(item["machine"], {"id": item["machine"], "min": 0.0, "stops": 0,
                                                           "causes": {}, "acts": {}, "acts_all": {}})
        machine["min"] += mins
        machine["stops"] += 1
        cause = per_cause.setdefault(item["code"], {"code": item["code"], "short": item["short"],
                                                    "full": item["full"], "min": 0.0, "stops": 0})
        cause["min"] += mins
        cause["stops"] += 1
        _dt_track(machine, item, mins)
        if item["app"]:
            applicator = per_app.setdefault(item["app"], {"id": item["app"], "min": 0.0, "stops": 0,
                                                          "causes": {}, "acts": {}, "acts_all": {},
                                                          "machines": {}})
            applicator["min"] += mins
            applicator["stops"] += 1
            applicator["machines"][item["machine"]] = applicator["machines"].get(item["machine"], 0.0) + mins
            _dt_track(applicator, item, mins)
        bucket = pairs.setdefault(item["machine"], {})
        bucket[item["code"]] = bucket.get(item["code"], 0.0) + mins
        hours[item["stop"].hour] += mins
        hour = item["stop"].hour
        for label, first, last in DT_SHIFTS:
            inside = (hour >= first or hour < last) if first > last else (first <= hour < last)
            if inside:
                shifts[label] += mins
                break

    machines_top = sorted(per_machine.values(), key=lambda row: (-row["min"], row["id"]))
    causes_top = sorted(per_cause.values(), key=lambda row: (-row["min"], row["code"]))
    plan_machines = [_dt_plan_row(row, row["id"]) for row in machines_top]
    plan_apps = [_dt_plan_row(row, row["id"])
                 for row in sorted(per_app.values(), key=lambda row: (-row["min"], row["id"]))]
    priority: List[Dict[str, Any]] = []
    running = 0.0
    for cause in causes_top:
        priority.append(cause)
        running += cause["min"]
        if total_min and running / total_min >= DT_PRIORITY_SHARE:
            break
    monthly: List[Dict[str, Any]] = []
    month_head = monthly_rows.get(1) or {}
    month_rate = monthly_rows.get(2) or {}
    for col in sorted(month_head):
        if col < 2:
            continue
        when = _dt_serial((month_head.get(col) or (None, None))[0])
        raw = (month_rate.get(col) or (None, None))[0]
        if when is None or raw is None:
            continue
        try:
            value = float(str(raw))
        except (TypeError, ValueError):
            continue
        if not (0 <= value <= 1):
            continue
        monthly.append({"label": DT_MONTHS[when.month - 1], "when": when, "rate": value})
    target = DT_TARGET
    for col in sorted(monthly_rows.get(3) or {}):
        raw = (monthly_rows[3].get(col) or (None, None))[0]
        try:
            value = float(str(raw))
        except (TypeError, ValueError):
            continue
        if 0 < value <= 1:
            target = value
            break
    machines_base = len(machine_ids)  # احتياط: عدد الآلات اللي وقع فيها التوقف
    for num in sorted(result_rows):
        cells = result_rows[num]
        label = _sec_key(_plan_text((cells.get(1) or (None, None))[0]))
        raw = (cells.get(2) or (None, None))[0]
        if "machine" not in label or raw is None:
            continue
        try:
            value = int(float(str(raw)))
        except (TypeError, ValueError):
            continue
        if 0 < value <= 5000:  # «number of machines» ديال ورقة result
            machines_base = value
            break
    rate = (total_min / (machines_base * days * DT_SHIFT_MIN)) if machines_base else 0.0
    return {
        "start": start, "end": end, "days": days, "events": len(events),
        "machine_count": len(machine_ids), "machines_base": machines_base,
        "total_min": total_min, "rate": rate,
        "target": target, "machines_top": machines_top, "causes_top": causes_top,
        "pairs": pairs, "hours": hours,
        "shifts": [{"label": label, "min": shifts[label]} for label, _, _ in DT_SHIFTS],
        "monthly": monthly,
        "priorities": {"codes": [c["code"] for c in priority],
                       "share": (running / total_min) if total_min else 0.0},
        "plan": {"machines": plan_machines, "apps": plan_apps,
                 "app_events": sum(1 for item in events if item["app"])},
        "built": int(time.time()), "error": "",
    }


def dt_is_sheet(item: Dict[str, str]) -> bool:
    """واش هاد الملف فـ المجلد جدول (xlsx/xlsm/xls): بالـ mime ولا بامتداد الاسم."""
    mime = str(item.get("mime") or "").strip().lower()
    if mime in DT_SHEET_MIMES:
        return True
    name = str(item.get("name") or "").strip().lower()
    return name.endswith(".xlsx") or name.endswith(".xlsm") or name.endswith(".xls")


def dt_folder_sheets() -> List[Dict[str, str]]:
    """جداول مجلد التوقفات، الأحدث تعديلا أولا (ونفس احتياط Prévention بلا تاريخ)."""
    items = _drive_list_raw(DT_FOLDER_ID)
    sheets = [it for it in items if it.get("id") and dt_is_sheet(it)]
    if not sheets:
        log.warning("Down time: ما كاين حتى جدول فـ المجلد %s (%d ملف)", DT_FOLDER_ID, len(items))
        return []
    if any(str(it.get("modified") or "") for it in sheets):
        sheets.sort(key=lambda it: str(it.get("modified") or ""), reverse=True)
    else:
        sheets.reverse()
    for it in sheets:
        log.info("Down time: جدول فـ المجلد - %s (%s) %s", it.get("name"), it.get("id"),
                 it.get("modified") or "بلا تاريخ")
    return sheets


def dt_fetch(url: str) -> Dict[str, Any]:
    """تحميل + قراءة ملف التوقفات من رابط واحد. أي مشكل = استثناء."""
    raw, error = download_bytes(url)
    if not raw:
        raise RuntimeError(error or "تعذر التحميل من Drive")
    return parse_downtime_xlsx(raw)


def dt_model(force: bool = False) -> Dict[str, Any]:
    """التوقفات من Drive مع كاش ساعة. أي فشل = آخر قراءة ناجحة كتبقى."""
    now = time.time()
    with _DT_LOCK:
        cached = _DT_CACHE.get("model")
        at = float(_DT_CACHE.get("at") or 0)
    if cached and not force and now - at < DT_TTL:
        return cached
    urls: List[str] = []
    errors: List[str] = []
    try:
        for item in dt_folder_sheets():
            url = plan_file_url(item["id"])
            if url not in urls:
                urls.append(url)
    except Exception as exc:  # noqa: BLE001 - مندوزو للاحتياط
        errors.append("dossier: %s: %s" % (type(exc).__name__, str(exc)[:120]))
        log.warning("Down time: تعذرت قراءة المجلد %s (%s) - سأستعمل الـ id", DT_FOLDER_ID, exc)
    if DT_FILE_ID:
        fallback_url = plan_file_url(DT_FILE_ID)
        if fallback_url not in urls:
            urls.append(fallback_url)
    model: Optional[Dict[str, Any]] = None
    for url in urls:
        try:
            model = dt_fetch(url)
            log.info("Down time: استعملت الملف %s", url.rsplit("=", 1)[-1])
            break
        except Exception as exc:  # noqa: BLE001 - الصفحة ما كتسقطش
            errors.append("%s: %s" % (type(exc).__name__, str(exc)[:120]))
    if model is None:
        message = " | ".join(errors) or "ما تلقيتش ملف التوقفات فـ Drive"
        log.warning("Down time: تعذر قراءة الملف (%s) - آخر قراءة ناجحة كتبقى.", message)
        with _DT_LOCK:
            _DT_CACHE["error"] = message
            fallback = _DT_CACHE.get("model")
        if fallback:
            # نفس السلوك ديال Prévention (آخر قراءة ناجحة كتبقى)، ولكن مع التحذير باش يبان
            # أنه التحديث فشل والبيانات اللي كيبان هي ديال القراءة السابقة.
            shown = dict(fallback)
            shown["error"] = message
            return shown
        return {"events": 0, "machine_count": 0, "total_min": 0.0, "rate": 0.0,
                "target": DT_TARGET, "machines_top": [], "causes_top": [], "pairs": {},
                "hours": [0.0] * 24, "shifts": [], "monthly": [], "days": 0,
                "priorities": {"codes": [], "share": 0.0},
                "plan": {"machines": [], "apps": [], "app_events": 0},
                "built": 0, "error": message}
    with _DT_LOCK:
        _DT_CACHE["model"] = model
        _DT_CACHE["at"] = time.time()
        _DT_CACHE["error"] = ""
    log.info("Down time: مقروء (%d حدث، %d آلة، %.0f دقيقة)",
             model["events"], model["machine_count"], model["total_min"])
    return model


def _dt_fr(value: float, digits: int = 1) -> str:
    """رقم بفاصلة عشرية فرنسية: 1,9"""
    return (("%." + str(digits) + "f") % value).replace(".", ",")


def _dt_css(value: float, digits: int = 1) -> str:
    """رقم CSS: بالنقطة دايما (الفاصلة كتفسد القيمة)."""
    return ("%." + str(digits) + "f") % value


def _dt_hm(minutes: float) -> str:
    """«16 h 10» ولا «9 min»."""
    total = int(round(minutes))
    if total < 60:
        return "%d min" % total
    return "%d h %02d" % (total // 60, total % 60)


def _dt_pct(rate: float, digits: int = 1) -> str:
    return _dt_fr(rate * 100.0, digits) + " %"


def _dt_plural(count: int, word: str) -> str:
    return "%d %s%s" % (count, word, "s" if count > 1 else "")


def _dt_sec(title: str, note: str = "") -> str:
    return ('<h3 class="dtsec">' + html.escape(title)
            + ("<em>" + html.escape(note) + "</em>" if note else "") + "</h3>")


def _dt_bars(rows: List[Dict[str, Any]], top: float) -> str:
    """أعمدة أفقية: العرض = النسبة من أكبر قيمة (CSS خالص)."""
    out = []
    for row in rows:
        width = (float(row["min"]) / top * 100.0) if top else 0.0
        out.append(
            '<div class="dtbar"><div class="t"><b>' + html.escape(str(row["label"]))
            + "</b><span>" + html.escape(str(row["value"])) + "</span></div>"
            '<div class="r"><i style="width:' + _dt_css(max(width, 1.5)) + '%"></i></div></div>'
        )
    return "".join(out)


def _dt_priorities_html(model: Dict[str, Any]) -> str:
    """جملة وحدة: أصغر مجموعة أسباب كتوصل 50% من الوقت."""
    prio = model.get("priorities") or {}
    codes = [str(code) for code in (prio.get("codes") or []) if code]
    if not codes or not model.get("total_min"):
        return ""
    share = _dt_pct(float(prio.get("share") or 0.0), 1)
    if len(codes) == 1:
        text = ("<b>" + t_html("dt_prio") + "</b> "
                + t_html("dt_prio_one", code=codes[0], share=share))
    else:
        names = ", ".join(html.escape(code) for code in codes[:-1]) + " & " + html.escape(codes[-1])
        text = ("<b>" + t_html("dt_prio") + "</b> "
                + t("dt_prio_many", names=names, n=len(codes), share=share))
    return '<p class="dtprio">' + text + "</p>"


def _dt_hours_html(model: Dict[str, Any]) -> str:
    hours = list(model.get("hours") or [])
    if len(hours) < 24:
        hours = hours + [0.0] * (24 - len(hours))
    peak = max(hours) or 1.0
    cells = []
    for value in hours:
        height = (value / peak * 58.0) if value > 0 else 2.0
        cells.append('<div class="hcol"><i class="' + ("zero" if value <= 0 else "")
                     + '" style="height:' + _dt_css(max(height, 2.0)) + 'px"></i></div>')
    labels = "".join("<span>" + (str(hour) if hour % 3 == 0 else "") + "</span>"
                     for hour in range(24))
    return ('<div class="dthours">' + "".join(cells) + "</div>"
            '<div class="dthoursx">' + labels + "</div>")


def _dt_shifts_html(model: Dict[str, Any]) -> str:
    shifts = list(model.get("shifts") or [])
    if not shifts:
        return ""
    total = sum(float(s["min"]) for s in shifts) or 1.0
    top = max([float(s["min"]) for s in shifts] + [1.0])
    rows = [{"label": s["label"], "min": float(s["min"]),
             "value": _dt_hm(float(s["min"])) + " · " + _dt_pct(float(s["min"]) / total, 0)}
            for s in shifts]
    return _dt_bars(rows, top)


def _dt_heat_html(model: Dict[str, Any]) -> str:
    """خريطة حرارة: 8 آلات × 6 أسباب، شبكة CSS خالصة، رقم فـ كل خانة."""
    machines = [str(m["id"]) for m in (model.get("machines_top") or [])[:DT_HEAT_MACHINES]]
    causes = list((model.get("causes_top") or [])[:DT_HEAT_CAUSES])
    pairs = model.get("pairs") or {}
    if not machines or not causes:
        return ""
    top = 0.0
    for mid in machines:
        row = pairs.get(mid) or {}
        for cause in causes:
            top = max(top, float(row.get(cause["code"], 0.0)))
    if top <= 0:
        return ""
    head = ['<div class="h"></div>'] + ['<div class="h">' + html.escape(c["code"]) + "</div>"
                                        for c in causes]
    body = []
    for mid in machines:
        body.append('<div class="m">' + html.escape(mid) + "</div>")
        row = pairs.get(mid) or {}
        for cause in causes:
            value = float(row.get(cause["code"], 0.0))
            if value <= 0:
                body.append('<div class="c zero">·</div>')
                continue
            ratio = value / top
            alpha = 0.12 + 0.78 * ratio
            colour = "#ffffff" if ratio >= 0.62 else "#0f172a"
            body.append('<div class="c" style="background:rgba(14,116,144,'
                        + _dt_css(alpha, 2) + ');color:' + colour + '">'
                        + str(int(round(value))) + "</div>")
    legend = "".join("<div><b>" + html.escape(c["code"]) + "</b> · " + html.escape(c["full"]) + "</div>"
                     for c in causes)
    return ('<div class="dtheatwrap"><div class="dtheat" style="grid-template-columns:46px repeat('
            + str(len(causes)) + ',minmax(0,1fr))">'
            + "".join(head) + "".join(body) + "</div></div>"
            '<div class="dtlegend">' + legend + "</div>")


def _dt_monthly_html(model: Dict[str, Any]) -> str:
    """أعمدة شهرية على محور من 0 (باش النسب تتقرا بصح) + خط الهدف + الفرق تحت كل شهر."""
    months = list(model.get("monthly") or [])
    if not months:
        return ""
    target = float(model.get("target") or DT_TARGET)
    peak = max([float(m["rate"]) for m in months] + [target])
    # محور من الصفر دايما: 0..8% إلا كان كلشي تحت 8%، وإلا 0..(الأكبر + 1) بالتقريب لنصف نقطة.
    top = 0.08 if peak <= 0.08 else (math.floor(peak * 200) + 1) / 200.0
    height = 74.0
    cols = []
    for item in months:
        rate = float(item["rate"])
        bar = max(2.0, rate / top * height)
        cols.append('<div class="mcol"><div class="mb' + (" over" if rate > target else "")
                    + '" style="height:' + _dt_css(bar) + 'px"><span class="mv">'
                    + _dt_pct(rate, 1) + "</span></div></div>")
    line = '<div class="dtline" style="bottom:' + _dt_css(target / top * height) + 'px"></div>'
    labels = []
    for item in months:
        delta = (float(item["rate"]) - target) * 100.0
        kind = "up" if delta > 0.05 else ("down" if delta < -0.05 else "")
        sign = "+" if delta > 0.05 else ("-" if delta < -0.05 else "")
        labels.append("<span>" + html.escape(item["label"]) + "<em class=\"" + kind + "\">"
                      + sign + _dt_fr(abs(delta), 1) + " pt</em></span>")
    return ('<div class="dtmonths"><div class="dtaxis"><span class="top">'
            + _dt_pct(top, 0) + '</span><span class="bot">0</span></div>'
            '<div class="dtbars">' + "".join(cols) + line + "</div></div>"
            '<div class="dtmlabels">' + "".join(labels) + "</div>")


# ---------------------------------------------------------------------------
# v54: Plan d'action (machines + applicateurs) - بحال ورقة Sheet9 فـ الإكسيل.
# المشكل والعملية كيتعمرون من ورقة data، والمسؤول/الأجل/التقدم/الفعالية كيتعمرو
# من التطبيق وكيتسجلو فـ _plan_action.json فـ نفس مجلد التوقفات (Drive)، بنفس
# طريقة _users.json. كل سطر كيتسجل بوحدو، تحت قفل، على أحدث نسخة من الملف -
# إذن جوج تعديلات فـ نفس الوقت ما كيمسحش بعضهم.
# ---------------------------------------------------------------------------
DT_PLAN_FILE = re.sub(r"[^A-Za-z0-9._-]", "", _env("PLAN_ACTION_FILE_NAME") or "_plan_action.json") or "_plan_action.json"
DT_PLAN_PATH_ENV = (_env("PLAN_ACTION_PATH") or "").strip()
DT_PLAN_FIELDS = (("resp", 40), ("due", 16), ("prog", 5), ("eff", 28))
DT_PLAN_PROG = ("", "0.25", "0.5", "0.75", "1")
DT_PLAN_PROG_CLASS = {"": "p0", "0.25": "p25", "0.5": "p50", "0.75": "p75", "1": "p100"}
DT_PLAN_TOP = 5  # غير 5 سطور فـ كل جدول: اللي عندهم أكبر مجموع دقايق توقف
_DT_PLAN_LOCK = threading.RLock()
_DT_PLAN: Dict[str, Any] = {"doc": None, "id": "", "source": "", "at": 0.0}
_DT_PLAN_PATH_CACHE: Dict[str, str] = {}


def plan_action_path() -> str:
    """مسار الملف المحلي للخطة: PLAN_ACTION_PATH، وإلا /data (وحدة تخزين)، وإلا مجلد التطبيق."""
    cached = _DT_PLAN_PATH_CACHE.get("path")
    if cached:
        return cached
    if DT_PLAN_PATH_ENV:
        path = DT_PLAN_PATH_ENV
    elif os.path.isdir(USERS_VOLUME_DIR) and os.access(USERS_VOLUME_DIR, os.W_OK):
        path = os.path.join(USERS_VOLUME_DIR, DT_PLAN_FILE)
    else:
        path = str(BASE_DIR / DT_PLAN_FILE)
    _DT_PLAN_PATH_CACHE["path"] = path
    return path


def _dt_plan_doc(doc: Any) -> Dict[str, Any]:
    """تنظيم الخطة: {v, machines:{id:{resp,due,prog,eff}}, apps:{...}}. أي خسارة = خاوية."""
    out: Dict[str, Any] = {"v": 1, "machines": {}, "apps": {}}
    if not isinstance(doc, dict):
        return out
    for kind in ("machines", "apps"):
        block = doc.get(kind)
        if not isinstance(block, dict):
            continue
        for key, row in list(block.items())[:4000]:
            name = " ".join(str(key if key is not None else "").split())[:40].upper()
            if not name or not isinstance(row, dict):
                continue
            clean: Dict[str, str] = {}
            for field, cap in DT_PLAN_FIELDS:
                clean[field] = " ".join(str(row.get(field) or "").split())[:cap]
            if clean["prog"] not in DT_PLAN_PROG:
                clean["prog"] = ""
            if any(clean.values()):
                out[kind][name] = clean
    return out


def plan_drive_find() -> Optional[str]:
    """معرّف ملف الخطة داخل مجلد التوقفات، أو None إن لم يوجد."""
    if not _sa_on():
        return None
    q = "name = '%s' and '%s' in parents and trashed = false" % (DT_PLAN_FILE, DT_FOLDER_ID)
    resp = requests.get(
        "https://www.googleapis.com/drive/v3/files",
        params={"q": q, "fields": "files(id,name,modifiedTime)", "pageSize": "10",
                "supportsAllDrives": "true", "includeItemsFromAllDrives": "true"},
        headers={"Authorization": "Bearer " + _sa_token(scope=_SA_WRITE_SCOPE)},
        timeout=25,
    )
    resp.raise_for_status()
    files = (resp.json() or {}).get("files") or []
    if not files:
        return None
    return str(files[0].get("id") or "") or None


def plan_drive_read() -> Tuple[Optional[Dict[str, Any]], str]:
    """(الخطة، "") أو (None، سبب). «absent» إذا ما كانش الملف."""
    if not _sa_on():
        return None, "GOOGLE_SA_JSON غير مضبوط"
    try:
        fid = _DT_PLAN.get("id") or plan_drive_find()
        if not fid:
            return None, "absent"
        resp = requests.get(
            "https://www.googleapis.com/drive/v3/files/" + quote(str(fid), safe=""),
            params={"alt": "media", "supportsAllDrives": "true"},
            headers={"Authorization": "Bearer " + _sa_token(scope=_SA_WRITE_SCOPE)},
            timeout=25,
        )
        if resp.status_code == 404:
            _DT_PLAN["id"] = ""
            return None, "absent"
        if resp.status_code != 200:
            return None, _drive_err(resp)
        _DT_PLAN["id"] = str(fid)
        return _dt_plan_doc(json.loads(resp.content.decode("utf-8"))), ""
    except requests.RequestException as exc:
        return None, "réseau · %s" % type(exc).__name__
    except Exception as exc:  # noqa: BLE001
        return None, "lecture · %s" % type(exc).__name__


def plan_drive_write(doc: Dict[str, Any]) -> str:
    """يكتب الخطة فـ Drive. يرجع "" عند النجاح أو سبب الفشل."""
    if not _sa_on():
        return "GOOGLE_SA_JSON غير مضبوط"
    body = json.dumps(doc, ensure_ascii=False, indent=1).encode("utf-8")
    token = _sa_token(scope=_SA_WRITE_SCOPE)
    try:
        fid = _DT_PLAN.get("id") or plan_drive_find()
        if fid:
            resp = requests.patch(
                "https://www.googleapis.com/upload/drive/v3/files/" + quote(str(fid), safe=""),
                params={"uploadType": "media", "supportsAllDrives": "true", "fields": "id,modifiedTime"},
                headers={"Authorization": "Bearer " + token, "Content-Type": "application/json; charset=UTF-8"},
                data=body,
                timeout=30,
            )
            if resp.status_code == 200:
                _DT_PLAN["id"] = str(fid)
                return ""
            if resp.status_code != 404:
                return _drive_err(resp)
            _DT_PLAN["id"] = ""  # الملف تمسح: كنعاودو نصنعوه
        boundary = "aounik2planboundary"
        meta = json.dumps({"name": DT_PLAN_FILE, "parents": [DT_FOLDER_ID],
                           "mimeType": "application/json"}, ensure_ascii=False).encode("utf-8")
        payload = (
            b"--" + boundary.encode() + b"\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n"
            + meta
            + b"\r\n--" + boundary.encode() + b"\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n"
            + body
            + b"\r\n--" + boundary.encode() + b"--\r\n"
        )
        resp = requests.post(
            "https://www.googleapis.com/upload/drive/v3/files",
            params={"uploadType": "multipart", "supportsAllDrives": "true", "fields": "id"},
            headers={"Authorization": "Bearer " + token,
                     "Content-Type": "multipart/related; boundary=" + boundary},
            data=payload,
            timeout=30,
        )
        if resp.status_code not in (200, 201):
            return _drive_err(resp)
        _DT_PLAN["id"] = str((resp.json() or {}).get("id") or "")
        return ""
    except requests.RequestException as exc:
        return "réseau · %s" % type(exc).__name__
    except Exception as exc:  # noqa: BLE001
        return "écriture · %s" % type(exc).__name__


def plan_file_read() -> Tuple[Optional[Dict[str, Any]], str]:
    try:
        with open(plan_action_path(), "rb") as fh:
            return _dt_plan_doc(json.loads(fh.read().decode("utf-8"))), ""
    except FileNotFoundError:
        return None, "absent"
    except (OSError, ValueError) as exc:
        return None, "fichier · %s" % type(exc).__name__


def plan_file_write(doc: Dict[str, Any]) -> str:
    """كتابة ذرية (tmp + replace) باش الملف ما يتخسرش إلا طاحت العملية."""
    path = plan_action_path()
    try:
        tmp = path + ".tmp"
        with open(tmp, "wb") as fh:
            fh.write(json.dumps(doc, ensure_ascii=False, indent=1).encode("utf-8"))
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp, path)
        return ""
    except OSError as exc:
        return "fichier · %s" % type(exc).__name__


def plan_action_read() -> Tuple[Dict[str, Any], str, str]:
    """(الخطة، المصدر: drive/file/memo/"", سبب تقني). كتقرا من Drive عند كل قراءة."""
    doc, drive_err = plan_drive_read()
    if doc is not None:
        with _DT_PLAN_LOCK:
            _DT_PLAN.update({"doc": doc, "source": "drive", "at": time.time()})
        return doc, "drive", ""
    local, file_err = plan_file_read()
    if local is not None:
        with _DT_PLAN_LOCK:
            _DT_PLAN.update({"doc": local, "source": "file", "at": time.time()})
        return local, "file", ""
    with _DT_PLAN_LOCK:
        cached = _DT_PLAN.get("doc")
        cached_source = str(_DT_PLAN.get("source") or "")
    if cached is not None:
        return cached, cached_source, ""
    return _dt_plan_doc(None), "", "drive: %s · fichier: %s" % (drive_err, file_err)


def plan_action_save(kind: str, key: str, form: Dict[str, str]) -> str:
    """تسجيل سطر واحد: كنقراو أحدث نسخة، كنبدلو غير هاد السطر، ومن بعد كنكتبو."""
    kind = "apps" if str(kind).strip().lower() == "a" else (
        "machines" if str(kind).strip().lower() == "m" else "")
    name = " ".join(str(key or "").split())[:40].upper()
    if not kind or not name:
        return "ligne inconnue"
    row: Dict[str, str] = {}
    for field, cap in DT_PLAN_FIELDS:
        row[field] = " ".join(str(form.get(field) or "").split())[:cap]
    if row["prog"] not in DT_PLAN_PROG:
        row["prog"] = ""
    with _DT_PLAN_LOCK:
        current, _source, _err = plan_action_read()
        doc = _dt_plan_doc(current)
        if any(row.values()):
            doc[kind][name] = row
        else:
            doc[kind].pop(name, None)
        error = plan_drive_write(doc)
        stored = "drive"
        if error:
            local_err = plan_file_write(doc)
            if local_err:
                log.warning("Plan d'action: ما تسجلش لا فـ Drive (%s) لا فـ الملف (%s)", error, local_err)
                return "fichier non accessible"
            stored = "file"
        _DT_PLAN.update({"doc": doc, "source": stored, "at": time.time()})
    log.info("Plan d'action: %s %s enregistré (%s)", kind, name, stored)
    return ""


def _dt_plan_table(rows: List[Dict[str, Any]], kind: str, doc: Dict[str, Any],
                   prio: set, first: str) -> str:
    """جدول حقيقي (5 سطور) بنفس أعمدة Sheet9. كل سطر عندو فورم بوحدو (form= على الحقول)
    باش السطر يتسجل وحدو بلا ما يمس سطور آخرين."""
    if not rows:
        return '<p class="small">' + t_html("dt_no_lines") + '</p>'
    stored_all = (doc.get("apps") if kind == "a" else doc.get("machines")) or {}
    forms: List[str] = []
    body: List[str] = []
    for pos, row in enumerate(rows, 1):
        key = str(row.get("id") or "")
        stored = stored_all.get(key) or {}
        form_id = "pf" + kind + str(pos)
        prog = str(stored.get("prog") or "")
        if prog not in DT_PLAN_PROG:
            prog = ""
        options = []
        for value, label in (("", "—"), ("0.25", "25 %"), ("0.5", "50 %"),
                             ("0.75", "75 %"), ("1", "100 %")):
            options.append('<option value="' + value + '"'
                           + (' selected' if value == prog else "") + ">" + label + "</option>")
        forms.append(
            '<form id="' + form_id + '" method="post" action="/downtime/plan">'
            + '<input type="hidden" name="t" value="' + kind + '">'
            + '<input type="hidden" name="k" value="' + html.escape(key) + '"></form>'
        )
        cls = ' class="hi"' if str(row.get("cause_code") or "") in prio else ""
        body.append(
            "<tr" + cls + ">"
            + '<td class="k"><b>' + html.escape(key) + "</b><i>"
            + _dt_hm(float(row.get("min") or 0.0)) + " · "
            + t_html("dt_stops_n", n=int(row.get("stops") or 0)) + "</i></td>"
            + '<td class="pr"><em>' + html.escape(str(row.get("cause_code") or "-")) + "</em>"
            + html.escape(str(row.get("cause_full") or "")) + "</td>"
            + '<td class="ac">' + html.escape(str(row.get("action") or "—")) + "</td>"
            + '<td class="rs"><input form="' + form_id + '" type="text" name="resp" maxlength="40" value="'
            + html.escape(str(stored.get("resp") or "")) + '" placeholder="—" aria-label="'
            + t_html("dt_col_resp") + '"></td>'
            + '<td class="du"><input form="' + form_id + '" type="text" name="due" maxlength="16" value="'
            + html.escape(str(stored.get("due") or "")) + '" placeholder="W41" aria-label="'
            + t_html("dt_col_due") + '"></td>'
            + '<td class="av"><select form="' + form_id + '" name="prog" class="'
            + DT_PLAN_PROG_CLASS.get(prog, "p0") + '" aria-label="'
            + t_html("dt_col_prog") + '">'
            + "".join(options) + "</select></td>"
            + '<td class="ef"><input form="' + form_id + '" type="text" name="eff" maxlength="28" value="'
            + html.escape(str(stored.get("eff") or "")) + '" placeholder="—" aria-label="'
            + t_html("dt_col_eff") + '"></td>'
            + '<td class="sv"><button form="' + form_id + '" class="dtpsave" type="submit"'
            + ' title="' + t_html("dt_save_line") + '" aria-label="' + t_html("dt_save_line")
            + ' ' + html.escape(key) + '">\u2713</button></td>'
            + "</tr>"
        )
    head = ('<thead><tr><th class="k">' + html.escape(first) + "</th>"
            '<th class="pr">' + t_html("dt_col_problem") + "</th>"
            '<th class="ac">' + t_html("dt_col_action") + "</th>"
            '<th class="rs">' + t_html("dt_col_resp") + "</th>"
            '<th class="du">' + t_html("dt_col_due") + "</th>"
            '<th class="av">' + t_html("dt_col_prog") + "</th>"
            '<th class="ef">' + t_html("dt_col_eff") + "</th>"
            '<th class="sv"></th></tr></thead>')
    return ("".join(forms)
            + '<div class="dtptblwrap"><table class="dtptbl">' + head
            + "<tbody>" + "".join(body) + "</tbody></table></div>"
            + '<p class="dtpscroll">' + t_html("dt_scroll_hint") + "</p>")


def _dt_plan_html(model: Dict[str, Any], msg: str = "", tab: str = "") -> str:
    """بلوك Plan d'action: جوج جداول تحت بعضهم (Machines / Applicateurs)، 5 سطور فـ كل
    جدول - اللي عندهم أكبر مجموع دقايق توقف - والحفظ سطر بسطر."""
    plan = model.get("plan") or {}
    machines = list(plan.get("machines") or [])[:DT_PLAN_TOP]
    apps = list(plan.get("apps") or [])[:DT_PLAN_TOP]
    if not machines and not apps:
        return ""
    doc, source, _err = plan_action_read()
    prio = {str(code) for code in ((model.get("priorities") or {}).get("codes") or [])}
    events = int(model.get("events") or 0)
    app_events = int(plan.get("app_events") or 0)
    flash = ""
    if msg == "ok":
        flash = '<p class="dtpflash ok">' + t_html("dt_saved") + '</p>'
    elif msg:
        flash = ('<p class="dtpflash bad">' + t_html("dt_not_saved") + " "
                 + html.escape(str(msg)[:140]) + "</p>")
    if source == "drive":
        where = t("dt_saved_drive", file=DT_PLAN_FILE)
    elif source == "file":
        where = t("dt_saved_file", file=DT_PLAN_FILE)
    else:
        where = t("dt_saved_none")
    note = where + t("dt_edit_hint")
    if events:
        note += t("dt_app_share", app=app_events, events=events)
    if any(str(row.get("cause_code") or "") in prio for row in machines + apps):
        note += t("dt_prio_legend")
    blocks = []
    if machines:
        blocks.append('<h3 class="dtph">' + t_html("dt_plan_machines") + "<i>"
                      + t_html("dt_plan_machines_note", n=len(machines)) + "</i></h3>"
                      + _dt_plan_table(machines, "m", doc, prio, t("dt_plan_machines")))
    if apps:
        blocks.append('<h3 class="dtph">' + t_html("dt_plan_apps") + "<i>"
                      + t_html("dt_plan_apps_note", n=len(apps)) + "</i></h3>"
                      + _dt_plan_table(apps, "a", doc, prio, t("dt_plan_apps")))
    return (
        flash
        + '<div class="dtpl">'
        + "".join(blocks)
        + '<p class="dtpnote">' + note + "</p>"
        + '<a class="dtplink" href="/downtime/plan" target="_blank" rel="noopener">'
        + t_html("dt_print") + "</a>"
        + "</div>"
    )


def plan_sheet_page(sess: Dict[str, Any]) -> bytes:
    """v54: نسخة للطباعة/PDF بالفرنسية - نفس أعمدة Sheet9 فـ ملف الإكسيل."""
    model = dt_model()
    plan = model.get("plan") or {}
    doc, _source, _err = plan_action_read()
    total_min = float(model.get("total_min") or 0.0)
    events = int(model.get("events") or 0)
    rate = float(model.get("rate") or 0.0)
    start, end = model.get("start"), model.get("end")
    period = ""
    if start is not None and end is not None:
        period = start.strftime("%d/%m/%Y")
        if int(model.get("days") or 1) > 1:
            period += " → " + end.strftime("%d/%m/%Y")
    name = html.escape(str(_WEB_META.get("name") or "Catalogue"))
    printed = time.strftime("%d/%m/%Y %H:%M")

    def block(rows: List[Dict[str, Any]], kind: str, title: str, first: str) -> str:
        stored_all = (doc.get("apps") if kind == "a" else doc.get("machines")) or {}
        body = []
        for row in rows:
            key = str(row.get("id") or "")
            stored = stored_all.get(key) or {}
            prog = str(stored.get("prog") or "")
            try:
                done = float(prog) if prog else 0.0
            except ValueError:
                done = 0.0
            boxes = "".join('<td class="c"><i class="ck' + (" on" if done >= step else "") + '"></i></td>'
                            for step in (0.25, 0.5, 0.75, 1.0))
            body.append(
                '<tr><td class="k"><b>' + html.escape(key) + "</b><i>" + _dt_hm(float(row.get("min") or 0.0))
                + " · " + str(int(row.get("stops") or 0)) + " arr.</i></td>"
                + "<td><b>" + html.escape(str(row.get("cause_code") or "-")) + "</b> "
                + html.escape(str(row.get("cause_full") or "")) + "</td>"
                + "<td>" + html.escape(str(row.get("action") or "—")) + "</td>"
                + "<td>" + html.escape(str(stored.get("resp") or "")) + "</td>"
                + '<td class="c">' + html.escape(str(stored.get("due") or "")) + "</td>"
                + boxes
                + "<td>" + html.escape(str(stored.get("eff") or "")) + "</td></tr>"
            )
        if not body:
            return ""
        return ('<h2>' + html.escape(title) + " <span>" + str(len(rows)) + "</span></h2>"
                '<table><colgroup><col class="w1"><col class="w2"><col class="w3"><col class="w4">'
                '<col class="w5"><col class="w6"><col class="w6"><col class="w6"><col class="w6">'
                '<col class="w7"></colgroup>'
                "<thead><tr><th class=\"k\">" + html.escape(first) + "</th><th>Problème</th>"
                "<th>Action</th><th>Responsable</th><th class=\"c\">Échéance</th>"
                "<th class=\"c\">0,25</th><th class=\"c\">0,5</th><th class=\"c\">0,75</th>"
                '<th class="c">1</th><th>Efficacité</th></tr></thead><tbody>'
                + "".join(body) + "</tbody></table>")

    sheets = (block(list(plan.get("machines") or []), "m", "Machines", "Machine")
              + block(list(plan.get("apps") or []), "a", "Applicateurs", "Applicateur"))
    if not sheets:
        sheets = '<p class="empty">Aucune donnée.</p>'
    css = (
        "*{box-sizing:border-box}"
        'body{margin:0;padding:14px 16px 30px;font:12px/1.45 -apple-system,"Segoe UI",Roboto,Arial,sans-serif;'
        "color:#0f172a;background:#fff}"
        "header h1{font-size:16px;margin:0 0 3px}header p{margin:0;color:#475569;font-size:11px}"
        "header p.meta{color:#94a3b8;font-size:10px;margin-top:2px}"
        "h2{font-size:12.5px;margin:16px 0 6px;text-transform:uppercase;letter-spacing:.06em;color:#0e7490}"
        "h2 span{background:#e2e8f0;color:#334155;border-radius:999px;padding:1px 7px;font-size:10px;margin-left:4px}"
        "table{width:100%;border-collapse:collapse;font-size:10px}"
        "th,td{border:1px solid #94a3b8;padding:4px 5px;vertical-align:top;text-align:left}"
        "th{background:#e2e8f0;font-size:9px;text-transform:uppercase;letter-spacing:.03em}"
        "td.c,th.c{text-align:center;white-space:nowrap}"
        "td.k b{display:block}td.k i{display:block;font-style:normal;color:#475569;font-size:9px}"
        "td i.ck{display:inline-block;width:10px;height:10px;border:1px solid #334155;border-radius:2px}"
        "td i.ck.on{background:#0f172a}"
        ".w1{width:8%}.w2{width:20%}.w3{width:27%}.w4{width:10%}.w5{width:6%}"
        ".w6{width:4.5%}.w7{width:11%}"
        ".bar{display:flex;justify-content:space-between;align-items:center;gap:10px;margin:0 0 10px}"
        ".bar a{font-size:11px;color:#0e7490;text-decoration:none;font-weight:700}"
        ".bar button{border:0;border-radius:8px;background:#0e7490;color:#fff;font-weight:800;"
        "font-size:12px;padding:8px 12px}"
        "tr{break-inside:avoid}"
        "@media print{body{padding:0}.bar{display:none}@page{size:A4 landscape;margin:9mm}"
        "th{-webkit-print-color-adjust:exact;print-color-adjust:exact}}"
    )
    page = (
        '<!DOCTYPE html><html lang="fr"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width, initial-scale=1">'
        '<meta name="robots" content="noindex"><title>Plan d\'action · ' + name + "</title>"
        "<style>" + css + "</style></head><body>"
        '<div class="bar"><a href="/downtime">← Down time</a>'
        '<button onclick="window.print()">Imprimer / PDF</button></div>'
        "<header><h1>Plan d'action — arrêts machines</h1>"
        "<p>" + name + " · " + html.escape(period) + " · " + str(events) + " arrêts · "
        + _dt_hm(total_min) + " · taux " + _dt_pct(rate, 2) + "</p>"
        '<p class="meta">Édité le ' + html.escape(printed) + "</p></header>"
        + sheets + "</body></html>"
    )
    return page.encode("utf-8")


def downtime_page(sess: Dict[str, Any], msg: str = "", tab: str = "") -> bytes:
    """صفحة Down time (المدير + اللي عندو القسم): نفس رأس Prévention وكلشي HTML/CSS."""
    model = dt_model()
    total_min = float(model.get("total_min") or 0.0)
    rate = float(model.get("rate") or 0.0)
    target = float(model.get("target") or DT_TARGET)
    days = int(model.get("days") or 0)
    events = int(model.get("events") or 0)
    machines = int(model.get("machine_count") or 0)
    start = model.get("start")
    end = model.get("end")

    when = ""
    if model.get("built"):
        when = time.strftime("%d/%m/%Y %H:%M", time.localtime(float(model["built"])))
    warn = ""
    if model.get("error"):
        warn = ('<p class="warn"><b>' + t_html("dt_no_read") + '</b><br>'
                + (t_html("prev_old_data") if model.get("built") else t_html("prev_check_file"))
                + "</p>")

    links = ('<div class="links"><a href="/">' + t_html("nav_catalogue") + "</a>"
             + ('<a href="/staff">' + t_html("nav_staff") + '</a><a href="/online">'
                + t_html("nav_online") + "</a>"
                if sess.get("admin") else "")
             + ('<a href="/prevention">' + t_html("nav_prevention") + "</a>"
                if can_use(sess, SEC_PREV) else "")
             + '<a href="/logout">' + t_html("nav_logout") + "</a></div>")

    if not events or start is None or end is None:
        body = (warn
                + '<p class="small">' + t_html("dt_no_data") + '</p>'
                + '<p class="note">' + t_html("dt_note")
                + (t_html("prev_read_at", when=when) if when else "")
                + t_html("prev_auto") + "</p>"
                + links)
        return _auth_page(t("dt_title"), t("dt_title"), "", body, support_block(sess))

    period = start.strftime("%d/%m/%Y")
    if days > 1:
        period = start.strftime("%d/%m/%Y") + " \u2192 " + end.strftime("%d/%m/%Y")
    machine_rows = [{"label": m["id"], "min": float(m["min"]),
                     "value": "%d min \u00b7 %s" % (int(round(float(m["min"]))),
                                                     t("dt_stops_n", n=int(m["stops"])))}
                    for m in (model.get("machines_top") or [])[:DT_TOP_MACHINES]]
    cause_rows = [{"label": (c["code"] + (" \u00b7 " + c["short"] if c.get("short") else "")),
                   "min": float(c["min"]),
                   "value": "%d min \u00b7 %s" % (int(round(float(c["min"]))),
                                                   t("dt_stops_n", n=int(c["stops"])))}
                  for c in (model.get("causes_top") or [])[:DT_TOP_CAUSES]]
    top_machine = max([row["min"] for row in machine_rows] + [1.0])
    top_cause = max([row["min"] for row in cause_rows] + [1.0])
    peak_hour = max(range(24), key=lambda hour: float((model.get("hours") or [0.0] * 24)[hour]))
    peak_min = float((model.get("hours") or [0.0] * 24)[peak_hour])
    under = rate <= target
    base = int(model.get("machines_base") or machines)

    body = (
        warn
        + _dt_priorities_html(model)
        + '<div class="dtstats">'
        + '<div class="dtstat wide"><span>' + t_html("dt_period") + '</span><b>'
        + html.escape(period) + "</b><span>"
        + t_html("dt_days", n=days) + "</span></div>"
        + '<div class="dtstat"><span>' + t_html("dt_stops") + '</span><b>' + str(events)
        + "</b></div>"
        + '<div class="dtstat"><span>' + t_html("dt_machines_down") + '</span><b>' + str(machines)
        + "</b></div>"
        + '<div class="dtstat"><span>' + t_html("dt_down_time") + '</span><b>'
        + _dt_hm(total_min) + "</b></div>"
        + '<div class="dtstat ' + ("ok" if under else "bad") + '"><span>'
        + t_html("dt_rate") + "</span><b>" + _dt_pct(rate, 2) + "</b><span>"
        + t_html("dt_target", n=_dt_pct(target, 0)) + "</span></div>"
        + "</div>"
        + '<p class="dtbasis">' + t_html("dt_basis", machines=base, days=days,
                                         minutes=int(DT_SHIFT_MIN)) + "</p>"
        + _dt_sec(t("dt_top_machines"), t("dt_total_time"))
        + _dt_bars(machine_rows, top_machine)
        + _dt_sec(t("dt_causes"), t("dt_total_time"))
        + _dt_bars(cause_rows, top_cause)
        + _dt_sec(t("dt_heat"), t("dt_minutes"))
        + _dt_heat_html(model)
        + _dt_sec(t("dt_by_hour"), t("dt_peak", hour=peak_hour, peak=int(round(peak_min))))
        + _dt_hours_html(model)
        + _dt_sec(t("dt_by_shift"), t("dt_share"))
        + _dt_shifts_html(model)
        + _dt_sec(t("dt_monthly"), t("dt_target_dashed", n=_dt_pct(target, 0)))
        + _dt_monthly_html(model)
        + '<div id="plan"></div>'
        + _dt_sec(t("dt_plan"), t("dt_plan_note"))
        + _dt_plan_html(model, msg, tab)
        + '<p class="note">' + t_html("dt_note") + t("dt_plan_file", file=html.escape(DT_PLAN_FILE))
        + (t_html("prev_read_at", when=when) if when else "") + t_html("prev_auto") + "</p>"
        + links
    )
    return _auth_page(t("dt_title"), t("dt_title"), "", body, support_block(sess))


def page_html(user: Optional[Dict[str, Any]] = None, path: str = "/") -> bytes:
    """الصفحة الواحدة (CSS و JS داخليان، بدون أي CDN أو خط خارجي)."""
    name = html.escape(str(_WEB_META.get("name") or "Catalogue"))
    foot = (
        "Catalogue interne · mis à jour automatiquement. "
        "Pour l'installer : Chrome ⋮ → « Ajouter à l'écran d'accueil »."
    )
    allowed = sess_allowed(user)
    allowed_js = "null" if allowed is None else json.dumps(allowed, ensure_ascii=False).replace("<", "\\u003c")
    return (
        CATALOG_HTML.replace("__NAME__", name)
        .replace("__LANG__", cur_lang())
        .replace("__DIR__", lang_dir())
        .replace("__THEME_BOOT__", THEME_BOOT_JS)
        .replace("__I18N__", ui_i18n_js())
        .replace("__UIBAR__", ui_bar_html())
        .replace("__UI_BAR_JS__", ui_bar_js())
        .replace("__BACK__", t_html("back"))
        .replace("__LOADING__", t_html("loading"))
        .replace("__SEARCH_PH__", t_html("search_ph"))
        .replace("__SEARCH_ARIA__", t_html("search_aria"))
        .replace("__CAM_ARIA__", t_html("cam_aria"))
        .replace("__CLEAR_ARIA__", t_html("clear_aria"))
        .replace("__SECTIONS__", t_html("sections"))
        .replace("__FILES__", t_html("files"))
        .replace("__FOLDERS_ARIA__", t_html("folders_aria"))
        .replace("__NOSCRIPT__", t_html("noscript"))
        .replace("__UI_BAR_CSS__", UI_BAR_CSS)
        .replace("__SECMAP__", section_map_js())
        .replace("__FOOT__", t_html("foot"))
        .replace("__WHO__", who_chip(user))
        .replace("__SUPPORT__", support_block(user, path))
        .replace("__ALLOWED__", allowed_js)
        .replace("__ISADMIN__", "true" if (user and user.get("admin")) else "false")
        .replace("__SEARCHREADY__", "true" if search_available() else "false")
        .encode("utf-8")
    )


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
        "lang": cur_lang(),
        "dir": lang_dir(),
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
# v42: مجلد → اسم قسمه (مجلد المستوى الأول). كيتعمر من قراءة الجذر، وكيورث للتحت.
_FOLDER_SECTION: Dict[str, str] = {}
# v42: معرّف ملف → قسمه، من مسارات فهرس البحث (للروابط /f/).
_INDEX_FILE_SECTION: Dict[str, str] = {}
_DRIVE_LOCK = threading.Lock()

# ---------------------------------------------------------------------------
# Google Drive بحساب خدمة (service account): Drive يبقى خاص، والتطبيق وحدو كيدخل
# ---------------------------------------------------------------------------
_SA_LOCK = threading.Lock()
_SA_CACHE: Dict[str, Any] = {"token": "", "exp": 0.0, "info": None}
_SA_PEM_CACHE: Dict[str, Any] = {"n": None, "e": None, "d": None}
_SA_DIGEST_INFO = bytes.fromhex("3031300d060960864801650304020105000420")
_SA_SCOPE = "https://www.googleapis.com/auth/drive.readonly"


def _sa_info() -> Optional[Dict[str, Any]]:
    """قراءة مفتاح حساب الخدمة من GOOGLE_SA_JSON (JSON خام أو base64)."""
    with _SA_LOCK:
        if _SA_CACHE["info"] is not None:
            return _SA_CACHE["info"] or None
    raw = (_env("GOOGLE_SA_JSON") or "").strip()
    info: Optional[Dict[str, Any]] = None
    if raw:
        try:
            if not raw.startswith("{"):
                raw = base64.b64decode(raw).decode("utf-8")
            data = json.loads(raw)
            if data.get("client_email") and data.get("private_key"):
                info = data
            else:
                log.warning("Drive SA: المفتاح ناقص (client_email / private_key)")
        except Exception as exc:  # noqa: BLE001
            log.warning("Drive SA: تعذر قراءة GOOGLE_SA_JSON: %s", exc)
    with _SA_LOCK:
        _SA_CACHE["info"] = info or {}
    return info


def _sa_on() -> bool:
    return _sa_info() is not None


def _der_read(buf: bytes, pos: int):
    tag = buf[pos]; pos += 1
    ln = buf[pos]; pos += 1
    if ln & 0x80:
        n = ln & 0x7F
        ln = int.from_bytes(buf[pos:pos + n], "big"); pos += n
    return tag, buf[pos:pos + ln], pos + ln


def _sa_key() -> Tuple[int, int, int]:
    """(n, e, d) من مفتاح PKCS#8 PEM."""
    if _SA_PEM_CACHE["n"]:
        return _SA_PEM_CACHE["n"], _SA_PEM_CACHE["e"], _SA_PEM_CACHE["d"]
    info = _sa_info() or {}
    pem = str(info.get("private_key") or "")
    body = "".join(line for line in pem.splitlines() if line and not line.startswith("-----"))
    der = base64.b64decode(body)
    _, seq, _ = _der_read(der, 0)
    pos = 0
    _, _ver, pos = _der_read(seq, pos)
    _, _alg, pos = _der_read(seq, pos)
    _, octets, pos = _der_read(seq, pos)
    _, rsaseq, _ = _der_read(octets, 0)
    p = 0
    _, _v, p = _der_read(rsaseq, p)
    _, n, p = _der_read(rsaseq, p)
    _, e, p = _der_read(rsaseq, p)
    _, d, p = _der_read(rsaseq, p)
    n_i, e_i, d_i = int.from_bytes(n, "big"), int.from_bytes(e, "big"), int.from_bytes(d, "big")
    _SA_PEM_CACHE.update({"n": n_i, "e": e_i, "d": d_i})
    return n_i, e_i, d_i


def _b64u(raw: bytes) -> str:
    return base64.urlsafe_b64encode(raw).rstrip(b"=").decode("ascii")


def _rs256(message: bytes) -> bytes:
    n, _e, d = _sa_key()
    digest_info = _SA_DIGEST_INFO + hashlib.sha256(message).digest()
    size = (n.bit_length() + 7) // 8
    em = b"\x00\x01" + b"\xff" * (size - len(digest_info) - 3) + b"\x00" + digest_info
    return pow(int.from_bytes(em, "big"), d, n).to_bytes(size, "big")


def _sa_token(force: bool = False, scope: str = "") -> str:
    """توكن OAuth2 من حساب الخدمة (JWT grant)، مع كاش ساعة. scope فارغ = القراءة فقط."""
    scope = scope or _SA_SCOPE
    tkey = "token" if scope == _SA_SCOPE else "token:" + scope
    ekey = "exp" if scope == _SA_SCOPE else "exp:" + scope
    now = time.time()
    with _SA_LOCK:
        if not force and _SA_CACHE.get(tkey) and now < float(_SA_CACHE.get(ekey) or 0) - 120:
            return str(_SA_CACHE[tkey])
    info = _sa_info() or {}
    token_uri = str(info.get("token_uri") or "https://oauth2.googleapis.com/token")
    header = {"alg": "RS256", "typ": "JWT"}
    claims = {
        "iss": str(info.get("client_email") or ""),
        "scope": scope,
        "aud": token_uri,
        "iat": int(now),
        "exp": int(now) + 3600,
    }
    signing_input = (
        _b64u(json.dumps(header, separators=(",", ":")).encode("utf-8"))
        + "."
        + _b64u(json.dumps(claims, separators=(",", ":")).encode("utf-8"))
    )
    assertion = signing_input + "." + _b64u(_rs256(signing_input.encode("utf-8")))
    resp = requests.post(
        token_uri,
        data={"grant_type": "urn:ietf:params:oauth:grant-type:jwt-bearer", "assertion": assertion},
        timeout=25,
    )
    resp.raise_for_status()
    payload = resp.json()
    token = str(payload.get("access_token") or "")
    if not token:
        raise RuntimeError("Drive SA: لا يوجد access_token")
    with _SA_LOCK:
        _SA_CACHE[tkey] = token
        _SA_CACHE[ekey] = now + float(payload.get("expires_in") or 3600)
    return token


def _sa_list(folder_id: str) -> List[Dict[str, str]]:
    """أبناء مجلد عبر Drive API (بدل قراءة الصفحة العمومية)."""
    out: List[Dict[str, str]] = []
    page = ""
    for _ in range(20):
        params = {
            "q": "'%s' in parents and trashed = false" % folder_id,
            "fields": "nextPageToken,files(id,name,mimeType,size,modifiedTime)",
            "pageSize": "1000",
            "supportsAllDrives": "true",
            "includeItemsFromAllDrives": "true",
        }
        if page:
            params["pageToken"] = page
        resp = requests.get(
            "https://www.googleapis.com/drive/v3/files",
            params=params,
            headers={"Authorization": "Bearer " + _sa_token()},
            timeout=25,
        )
        if resp.status_code == 401:
            params["pageToken"] = page
            resp = requests.get(
                "https://www.googleapis.com/drive/v3/files",
                params=params,
                headers={"Authorization": "Bearer " + _sa_token(force=True)},
                timeout=25,
            )
        resp.raise_for_status()
        data = resp.json()
        for item in data.get("files") or []:
            out.append(
                {
                    "id": str(item.get("id") or ""),
                    "name": str(item.get("name") or ""),
                    "mime": str(item.get("mimeType") or ""),
                    "modified": str(item.get("modifiedTime") or ""),
                }
            )
        page = str(data.get("nextPageToken") or "")
        if not page:
            break
    return out


_DIAG_TOKEN = "k7m2x9zq"


def diag_report() -> str:
    """تقرير تشخيصي مؤقت: هل حساب الخدمة مضبوط، وشنو كيرجع من Drive. بلا أسرار."""
    out: Dict[str, Any] = {"root": DRIVE_ROOT_ID, "sa_on": _sa_on()}
    try:
        info = _sa_info() or {}
    except Exception:  # noqa: BLE001
        info = {}
    out["sa_email"] = str(info.get("client_email") or "")
    out["sa_project"] = str(info.get("project_id") or "")
    out["sa_key_len"] = len(str(_env("GOOGLE_SA_JSON") or ""))
    try:
        tok = _sa_token()
        out["token_ok"] = bool(tok)
        out["token_len"] = len(str(tok or ""))
    except Exception as exc:  # noqa: BLE001
        out["token_ok"] = False
        out["token_error"] = "%s: %s" % (type(exc).__name__, str(exc)[:300])
    try:
        items = _sa_list(DRIVE_ROOT_ID)
        out["sa_list_count"] = len(items)
        out["sa_list_sample"] = [str(i.get("name") or "") for i in items[:5]]
    except Exception as exc:  # noqa: BLE001
        out["sa_list_count"] = -1
        out["sa_list_error"] = "%s: %s" % (type(exc).__name__, str(exc)[:300])
        resp = getattr(exc, "response", None)
        if resp is not None:
            try:
                out["sa_list_http"] = _drive_err(resp)
            except Exception:  # noqa: BLE001
                pass
    out["env_present"] = [k for k in ("GOOGLE_SA_JSON", "BOT_TOKEN", "GEMINI_API_KEY", "USERS_JSON", "ADMIN_CODE") if (_env(k) or "").strip()]
    # اختبار كامل: نفس المسار اللي كيتبعو التطبيق والبوت
    try:
        text, kb = drive_keyboard(DRIVE_ROOT_ID)
        out["catalogue_text"] = " ".join(str(text).split())[:200]
        out["catalogue_buttons"] = len(getattr(kb, "inline_keyboard", []) or [])
    except Exception as exc:  # noqa: BLE001
        out["catalogue_error"] = "%s: %s" % (type(exc).__name__, str(exc)[:300])
    try:
        fids = [f for f in list(_DRIVE_FILES.keys())[:1]]
        if fids:
            fid = fids[0]
            data, err = _sa_fetch(fid, str(_DRIVE_FILES.get(fid) or ""), 2 * 1024 * 1024)
            out["download_test"] = {"id": fid, "bytes": len(data) if data else 0, "note": str(err)[:120]}
        else:
            out["download_test"] = {"id": "", "bytes": 0, "note": "لا ملفات في الفهرس"}
    except Exception as exc:  # noqa: BLE001
        out["download_test_error"] = "%s: %s" % (type(exc).__name__, str(exc)[:300])
    return json.dumps(out, ensure_ascii=False, indent=2)


_CATALOGUE_OK: Dict[str, bool] = {}


def _sa_parents(fid: str) -> Optional[List[str]]:
    """آباء الملف عبر Drive API. None يعني خطأ (ما نعرفوش)، [] يعني ما كاينش آباء."""
    for attempt in (0, 1):
        try:
            resp = requests.get(
                "https://www.googleapis.com/drive/v3/files/" + fid,
                params={"fields": "id,parents", "supportsAllDrives": "true"},
                headers={"Authorization": "Bearer " + _sa_token(force=bool(attempt))},
                timeout=20,
            )
        except Exception:  # noqa: BLE001
            return None
        if resp.status_code == 401 and not attempt:
            continue
        if resp.status_code != 200:
            return None
        try:
            return [str(p) for p in (resp.json().get("parents") or [])]
        except Exception:  # noqa: BLE001
            return None
    return None


def _sa_meta(fid: str) -> Optional[Dict[str, Any]]:
    """اسم وأباء ملف/مجلد عبر Drive API. None = ما قدرناش."""
    for attempt in (0, 1):
        try:
            resp = requests.get(
                "https://www.googleapis.com/drive/v3/files/" + fid,
                params={"fields": "id,name,parents", "supportsAllDrives": "true"},
                headers={"Authorization": "Bearer " + _sa_token(force=bool(attempt))},
                timeout=20,
            )
        except Exception:  # noqa: BLE001
            return None
        if resp.status_code == 401 and not attempt:
            continue
        if resp.status_code != 200:
            return None
        try:
            data = resp.json()
        except Exception:  # noqa: BLE001
            return None
        return data if isinstance(data, dict) else None
    return None


def folder_section(fid: str) -> Optional[str]:
    """اسم القسم (مجلد المستوى الأول) اللي فيه هاد المجلد. None = ما عرفناش.

    الجذر → "". الكاش كيتعمر من كل قراءة مجلد، وإلا كنسيرو فوق بالـ Drive API.
    """
    if not fid:
        return None
    if fid == DRIVE_ROOT_ID:
        return ""
    with _DRIVE_LOCK:
        cached = _FOLDER_SECTION.get(fid)
    if cached is not None:
        return cached
    if not _sa_on():
        return None
    cur = fid
    seen = set()
    for _ in range(12):
        meta = _sa_meta(cur)
        if not meta:
            return None
        parents = [str(p) for p in (meta.get("parents") or [])]
        if not parents:
            return None
        if DRIVE_ROOT_ID in parents:
            name = " ".join(str(meta.get("name") or "").split())
            if not name:
                return None
            with _DRIVE_LOCK:
                _FOLDER_SECTION[fid] = name
            return name
        nxt = parents[0]
        if nxt in seen:
            return None
        seen.add(nxt)
        cur = nxt
    return None


def file_section(fid: str) -> Optional[str]:
    """قسم ملف: من مجلده الأب، وإلا من فهرس البحث، وإلا من Drive. None = ما عرفناش."""
    with _DRIVE_LOCK:
        parent = _FILE_PARENT.get(fid)
        indexed = _INDEX_FILE_SECTION.get(fid)
    if parent:
        if parent == DRIVE_ROOT_ID:
            return ""
        section = folder_section(parent)
        if section is not None:
            return section
    if indexed is not None:
        return indexed
    if _sa_on():
        meta = _sa_meta(fid)
        parents = [str(p) for p in ((meta or {}).get("parents") or [])]
        if parents:
            if parents[0] == DRIVE_ROOT_ID:
                return ""
            return folder_section(parents[0])
    return None


def _in_catalogue(fid: str) -> bool:
    """واش الملف داخل مجلد الكتالوج؟ إلا ما قدرناش نتأكدو، كنسمحو (الصلاحية ديال الـ SA هي الحد)."""
    if fid == DRIVE_ROOT_ID:
        return True
    with _DRIVE_LOCK:
        cached = _CATALOGUE_OK.get(fid)
    if cached is not None:
        return cached
    cur = fid
    seen = set()
    verdict: Optional[bool] = None
    for _ in range(12):
        with _DRIVE_LOCK:
            known_parent = _FILE_PARENT.get(cur)
        parents = [known_parent] if known_parent else _sa_parents(cur)
        if parents is None:
            verdict = None
            break
        if not parents:
            verdict = False
            break
        if DRIVE_ROOT_ID in parents:
            verdict = True
            break
        cur = parents[0]
        if cur in seen:
            verdict = None
            break
        seen.add(cur)
    if verdict is None:
        return True
    with _DRIVE_LOCK:
        _CATALOGUE_OK[fid] = verdict
    return verdict


def _sa_download(fid: str, ext: str):
    """استجابة تدفّق لملف Drive عبر API: تحويل لمستندات Google أو تنزيل مباشر."""
    token = _sa_token()
    export_map = {
        "doc": "application/pdf",
        "xls": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "ppt": "application/pdf",
    }
    if ext in export_map:
        url = "https://www.googleapis.com/drive/v3/files/%s/export" % fid
        params = {"mimeType": export_map[ext]}
    else:
        url = "https://www.googleapis.com/drive/v3/files/%s" % fid
        params = {"alt": "media", "supportsAllDrives": "true"}
    resp = requests.get(
        url,
        params=params,
        headers={"Authorization": "Bearer " + token},
        stream=True,
        timeout=(15, 180),
    )
    if resp.status_code == 401:
        resp.close()
        resp = requests.get(
            url,
            params=params,
            headers={"Authorization": "Bearer " + _sa_token(force=True)},
            stream=True,
            timeout=(15, 180),
        )
    resp.raise_for_status()
    return resp


_GOOGLE_DOC_URLS = {
    "application/vnd.google-apps.document": ("https://docs.google.com/document/d/%s/edit", "doc"),
    "application/vnd.google-apps.spreadsheet": ("https://docs.google.com/spreadsheets/d/%s/edit", "xls"),
    "application/vnd.google-apps.presentation": ("https://docs.google.com/presentation/d/%s/edit", "ppt"),
}


def _drive_list_raw(folder_id: str) -> List[Dict[str, str]]:
    """أبناء مجلد واحد: عبر Drive API إذا كان حساب الخدمة مضبوطا، وإلا من الصفحة العمومية."""
    if _sa_on():
        try:
            return _sa_list(folder_id)
        except Exception as exc:  # noqa: BLE001 - نرجع للطريقة العمومية حتى يتصلح الإعداد
            log.warning("Drive SA: تعذرت القراءة (%s) - سأستعمل الصفحة العمومية", exc)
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


_MIME_EXT = {
    "application/pdf": "pdf",
    "application/msword": "doc",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "docx",
    "application/vnd.ms-excel": "xls",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "xlsx",
    "application/vnd.ms-powerpoint": "ppt",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": "pptx",
    "application/zip": "zip",
    "application/x-rar-compressed": "rar",
    "text/plain": "txt",
    "text/csv": "csv",
    "image/jpeg": "jpg",
    "image/png": "png",
    "image/gif": "gif",
    "image/webp": "webp",
    "video/mp4": "mp4",
    "image/svg+xml": "svg",
}
_EXT_CT = {
    "pdf": "application/pdf",
    "doc": "application/msword",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "xls": "application/vnd.ms-excel",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "ppt": "application/vnd.ms-powerpoint",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    "zip": "application/zip",
    "txt": "text/plain; charset=utf-8",
    "csv": "text/csv; charset=utf-8",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "png": "image/png",
    "gif": "image/gif",
    "webp": "image/webp",
    "mp4": "video/mp4",
    "svg": "image/svg+xml",
}
_CT_EXT = {v.split(";")[0]: k for k, v in _EXT_CT.items()}
_INLINE_EXT = {"pdf", "jpg", "jpeg", "png", "gif", "webp", "txt", "svg"}


_SVG_HREF_RE = re.compile(rb'(xlink:href|href)="([^"#][^"]*)"')


def _svg_target_url(href, parent):
    h = href.replace("\\", "/").strip()
    if not h or h.startswith(("http://", "https://", "/", "data:", "mailto:", "javascript:", "#")):
        return None
    parts = [p for p in h.split("/") if p and p != "."]
    if not parts:
        return None
    folder = parent
    try:
        for part in parts[:-1]:
            kids = drive_children(folder)
            hit = [f for f in (kids.get("folders") or []) if (f.get("name") or "").lower() == part.lower()]
            if not hit:
                return None
            folder = hit[0]["id"]
        kids = drive_children(folder)
        name = parts[-1].lower()
        for f in kids.get("files") or []:
            if (f.get("title") or "").lower() == name:
                return f.get("url") or None
    except Exception:  # noqa: BLE001
        return None
    return None


def _rewrite_svg_links(raw, fid):
    """Rewrite relative links inside an SVG so tapping a part works on the phone."""
    parent = _FILE_PARENT.get(fid)
    if not parent:
        return raw
    cache = {}
    def sub(m):
        attr = m.group(1)
        href = m.group(2).decode("utf-8", "ignore").strip()
        if href not in cache:
            cache[href] = _svg_target_url(href, parent)
        new = cache[href]
        if not new:
            return m.group(0)
        return attr + b'="' + new.encode("utf-8") + b'"'
    return _SVG_HREF_RE.sub(sub, raw)


def _svg_fit(raw):
    """Make the drawing fill the phone screen (100%) instead of its fixed mm size."""
    i = raw.find(b"<svg")
    if i < 0:
        return raw
    j = raw.find(b">", i)
    if j < 0:
        return raw
    head = raw[i:j]
    head2 = re.sub(rb'\swidth="[^"]*"', b' width="100%"', head, count=1)
    head2 = re.sub(rb'\sheight="[^"]*"', b' height="100%"', head2, count=1)
    return raw[:i] + head2 + raw[j:]


_SVG_WRAP = """<!doctype html>
<html lang="fr"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no, viewport-fit=cover">
<title>__TITLE__</title>
<style>
html,body{margin:0;padding:0;height:100%;background:#fff;overflow:hidden;
  -webkit-user-select:none;user-select:none;touch-action:none}
#stage{position:fixed;left:0;top:0;right:0;bottom:0;overflow:hidden;background:#fff;
  display:flex;align-items:center;justify-content:center;touch-action:none}
#box{flex:0 0 auto;background:#fff;transform-origin:50% 50%;will-change:transform}
#box svg{display:block;width:100%;height:100%}
#bar{position:fixed;right:10px;bottom:14px;display:flex;gap:8px;z-index:9}
#bar button{width:52px;height:52px;border-radius:26px;border:0;font-size:24px;font-weight:700;
  background:#1f6feb;color:#fff;box-shadow:0 2px 8px rgba(0,0,0,.35)}
#bar button.r{background:#46586d}
</style></head><body>
<div id="stage"><div id="box">__SVG__</div></div>
<div id="bar">
  <button class="r" onclick="setk(1)">1</button>
  <button onclick="setk(k/1.5)">&minus;</button>
  <button onclick="setk(k*1.5)">+</button>
</div>
<script>
var k=1,tx=0,ty=0,rot=0,ax=0,ay=0;
var box=document.getElementById('box'),stage=document.getElementById('stage');
function layout(){
  var w=window.innerWidth,h=window.innerHeight;
  if(h>w){rot=1;box.style.width=h+'px';box.style.height=w+'px';}
  else   {rot=0;box.style.width=w+'px';box.style.height=h+'px';}
  apply();
}
function clamp(){
  var w=window.innerWidth,h=window.innerHeight;
  var mx=w*(k-1)/2,my=h*(k-1)/2;
  if(tx>mx)tx=mx; if(tx<-mx)tx=-mx;
  if(ty>my)ty=my; if(ty<-my)ty=-my;
}
function apply(){
  clamp();
  box.style.transform='translate('+tx+'px,'+ty+'px)'+(rot?' rotate(90deg)':'')+' scale('+k+')';
}
function setk(n){
  var k2=Math.min(8,Math.max(1,n));
  if(k2===k)return;
  var f=k2/k;
  tx=ax-f*(ax-tx); ty=ay-f*(ay-ty);
  k=k2;
  if(k===1){tx=0;ty=0;ax=0;ay=0;}
  apply();
}
var sx=0,sy=0,ox=0,oy=0,drag=false,moved=false;
stage.addEventListener('touchstart',function(e){
  if(e.touches.length===1){drag=true;moved=false;sx=e.touches[0].clientX;sy=e.touches[0].clientY;ox=tx;oy=ty;}
},{passive:true});
stage.addEventListener('touchmove',function(e){
  if(!drag||e.touches.length!==1)return;
  var dx=e.touches[0].clientX-sx, dy=e.touches[0].clientY-sy;
  if(!moved){
    if(Math.abs(dx)+Math.abs(dy)<12)return;
    moved=true; ax=0; ay=0;
  }
  tx=ox+dx; ty=oy+dy; apply();
},{passive:true});
stage.addEventListener('touchend',function(){drag=false;},{passive:true});
window.addEventListener('resize',layout);
window.addEventListener('orientationchange',function(){setTimeout(layout,250);});
layout();
</script>

<script>
(function(){
  var last = null;
  window.ShowHotSpot = function(evt, id){
    try{
      if(evt && typeof evt.clientX === 'number' && (evt.clientX || evt.clientY)){
        ax = evt.clientX - window.innerWidth / 2;
        ay = evt.clientY - window.innerHeight / 2;
      }
      var doc = (evt && evt.target && evt.target.ownerDocument) || document;
      if(last !== null && String(last) !== String(id)){
        var prev = doc.getElementById('hotspot.' + last);
        if(prev) prev.setAttribute('opacity','0');
      }
      var el = doc.getElementById('hotspot.' + id);
      if(el) el.setAttribute('opacity','.5');
      last = id;
    }catch(e){}
  };
  window.HideHotSpot = function(){};
  window.ShowToolTip = function(){};
})();
</script>
</body></html>"""


def _svg_wrapper(title, svg_bytes):
    """HTML page around the drawing: fills the screen, rotates in portrait, has zoom buttons."""
    import html as _html
    txt = svg_bytes.decode("utf-8", "ignore")
    if txt.lstrip().startswith("<?xml"):
        k = txt.find("?>")
        if k > 0:
            txt = txt[k + 2:]
    return _SVG_WRAP.replace("__TITLE__", _html.escape(title or "SVG")).replace("__SVG__", txt).encode("utf-8")


def _drive_file_ref(item: Dict[str, str]) -> Tuple[str, str]:
    mime = item.get("mime") or ""
    fid = item.get("id") or ""
    if _sa_on():
        ext = {"application/vnd.google-apps.document": "pdf",
               "application/vnd.google-apps.spreadsheet": "xlsx",
               "application/vnd.google-apps.presentation": "pdf"}.get(mime, "")
        name = " ".join(str(item.get("name") or "").split())
        if ext:
            return "/f/%s/%s.%s" % (fid, quote(name or "document", safe=""), ext), ext
        ext = _MIME_EXT.get(mime, "")
        if not ext:
            ext = name.rsplit(".", 1)[-1].lower()[:5] if "." in name else ""
        fname = name or "document"
        if ext and not fname.lower().endswith("." + ext):
            fname = fname + "." + ext
        return "/f/%s/%s" % (fid, quote(fname, safe="")), ext or "file"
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
    section = "" if folder_id == DRIVE_ROOT_ID else folder_section(folder_id)
    with _DRIVE_LOCK:
        _DRIVE_CACHE[folder_id] = {"ts": now, "data": data}
        for fl in files:
            if fl.get("id"):
                _DRIVE_FILES[str(fl["id"])] = str(fl.get("ext") or "")
                _FILE_PARENT[str(fl["id"])] = folder_id
        _DRIVE_KNOWN.add(folder_id)
        for sub in folders:
            _DRIVE_KNOWN.add(sub["id"])
            if folder_id == DRIVE_ROOT_ID:
                name = " ".join(str(sub.get("name") or "").split())
                if name:
                    _FOLDER_SECTION[str(sub["id"])] = name
            elif section:
                _FOLDER_SECTION[str(sub["id"])] = section
    return data




# ====================================================================
# محرك البحث في نص الكتالوجات (مضمّن: لا حزم إضافية ولا خدمات خارجية)
# ====================================================================
_TOK_RE = re.compile(r"[0-9a-z\u0600-\u06ff]+")
# v56: النسخة المضغوطة: غير الحروف والأرقام اللاتينية، بلا نقط ولا شرطات ولا مسافات
_COMPACT_RE = re.compile(r"[^0-9a-z]+")
_LAT = str.maketrans({
    "à":"a","â":"a","ä":"a","á":"a","ã":"a","å":"a","ā":"a","ă":"a","ą":"a",
    "é":"e","è":"e","ê":"e","ë":"e","ē":"e","ę":"e","ě":"e",
    "í":"i","ì":"i","î":"i","ï":"i","ī":"i","į":"i",
    "ó":"o","ò":"o","ô":"o","ö":"o","õ":"o","ō":"o","ő":"o","ø":"o",
    "ú":"u","ù":"u","û":"u","ü":"u","ū":"u","ů":"u","ű":"u","ų":"u",
    "ç":"c","ć":"c","č":"c","ñ":"n","ń":"n","ň":"n","ÿ":"y","ý":"y",
    "œ":"oe","æ":"ae","ß":"ss","ş":"s","š":"s","ğ":"g","ž":"z","ł":"l","đ":"d",
})
_AR_MAP = str.maketrans({"أ":"ا","إ":"ا","آ":"ا","ٱ":"ا","ى":"ي","ة":"ه","ؤ":"و","ئ":"ي","ک":"ك","ی":"ي"})
_AR_DROP = re.compile(r"[\u0610-\u061a\u064b-\u0652\u0670\u06d6-\u06ed\u0640]")


_AR_FORMS = re.compile(r"[\uFB50-\uFDFF\uFE70-\uFEFF]")


def fix_arabic_forms(text: str) -> str:
    """يحوّل أشكال العرض العربية (ﺳﻴﺮ) إلى حروف عادية (سير) مع الحفاظ على بقية النص."""
    if not text or not _AR_FORMS.search(text):
        return text
    return _AR_FORMS.sub(lambda m: unicodedata.normalize("NFKC", m.group(0)), text)


def srch_norm(text: str) -> str:
    """تطبيع للبحث: حروف صغيرة، بلا حركات ولا همزات ولا فروق بين أشكال الحروف العربية."""
    s = (text or "").lower()
    if not s:
        return ""
    s = unicodedata.normalize("NFKC", s)          # يجمع أشكال العرض العربية ﺳﻴﺮ -> سير
    s = s.translate(_LAT)
    if any("\u0600" <= ch <= "\u06ff" for ch in s):
        s = _AR_DROP.sub("", s).translate(_AR_MAP)
    return s


def srch_tokens(text: str) -> List[str]:
    return _TOK_RE.findall(srch_norm(text))


def _ref_key(query: str) -> str:
    """واش الاستعلام كيشبه لريفيرونس؟ يعيد النسخة المضغوطة، ولا "" إلا ماشي ريفيرونس.

    ريفيرونس = فيه رقم طويل (4+) وكيولي 5 حروف/أرقام ملصقين: A81003625.21507،
    05.44190.290، TU0425B-100، 870340046. الكلمات العادية (courroie، Zeta 633) ما كتدخلش هنا.
    """
    raw = " ".join(str(query or "").split())
    if not raw or len(raw) > 60:
        return ""
    norm = srch_norm(raw)
    if not re.search(r"\d{4,}", norm):
        return ""
    comp = _COMPACT_RE.sub("", norm)
    if len(comp) < 5 or len(comp) > 40:
        return ""
    if not (re.search(r"\d{5,}", comp) or re.search(r"[a-z]\d|\d[a-z]", comp)
            or re.search(r"[.\-_/]", norm)):
        return ""
    return comp


def _edit1(a: str, b: str) -> bool:
    """مسافة تحرير واحدة على الأكثر (إبدال/حذف/إضافة حرف)."""
    if a == b:
        return True
    la, lb = len(a), len(b)
    if abs(la - lb) > 1:
        return False
    if la == lb:
        diff = 0
        for x, y in zip(a, b):
            if x != y:
                diff += 1
                if diff > 1:
                    return False
        return True
    if la > lb:
        a, b, la, lb = b, a, lb, la
    i = 0
    while i < la and a[i] == b[i]:
        i += 1
    return a[i:] == b[i + 1:]


class CatalogSearch:
    """فهرس صفحات: نص الصفحة + مقلوب (كلمة -> أرقام الصفحات)."""

    def __init__(self, files: List[Dict[str, Any]], pages: List[List[Any]]):
        self.files = files
        self.pages = pages
        self.inv: Dict[str, array] = {}
        self.ready = False

    # ---- بناء ----
    @classmethod
    def load(cls, path: str) -> "CatalogSearch":
        with gzip.open(path, "rb") as fh:
            data = json.loads(fh.read().decode("utf-8"))
        if int(data.get("v") or 0) != 1:
            raise ValueError("unsupported index version")
        idx = cls(data["files"], data["pages"])
        idx.build()
        return idx

    def build(self) -> None:
        inv: Dict[str, array] = {}
        # v56: نسخة مضغوطة لكل صفحة (0-9a-z فقط، بلا نقط ولا شرطات ولا مسافات)
        # باش الريفيرونس كيتطابق كامل حتى إلا كان الـ PDF فرّقو.
        compact: List[str] = []
        for pi, (_fi, _pn, text) in enumerate(self.pages):
            nt = srch_norm(text)
            for tok in set(_TOK_RE.findall(nt)):
                arr = inv.get(tok)
                if arr is None:
                    inv[tok] = array("i", (pi,))
                else:
                    arr.append(pi)
            compact.append(_COMPACT_RE.sub("", nt))
        self.inv = inv
        self.compact = compact
        self._ref_cache: Dict[str, Dict[int, int]] = {}
        self.by2 = {}
        for tok in inv:
            key = tok[:2]
            bucket = self.by2.get(key)
            if bucket is None:
                self.by2[key] = [tok]
            else:
                bucket.append(tok)
        self.ready = True

    # ---- بحث ----
    def _idf(self, term: str) -> float:
        df = len(self.inv.get(term, ()))
        n = max(len(self.pages), 1)
        return math.log(1.0 + (n - df + 0.5) / (df + 0.5))

    def _variants(self, term: str) -> List[Tuple[str, float]]:
        """الكلمة نفسها + بدائل قريبة (تصحيح أخطاء، جذع عربي، بادئة)."""
        out: Dict[str, float] = {term: 1.0}
        if len(term) >= 4:
            for w in self.by2.get(term[:2], ()):
                if w == term or len(w) > len(term) + 1 or len(w) < len(term) - 1:
                    continue
                if _edit1(term, w):
                    out.setdefault(w, 0.62)
                    if len(out) >= 8:
                        break
        if len(term) >= 3:
            extra = 0
            for w in self.by2.get(term[:2], ()):
                if w != term and w.startswith(term) and len(w) <= len(term) + 6:
                    out.setdefault(w, 0.7)
                    extra += 1
                    if extra >= 24:
                        break
        if term.startswith("ال") and len(term) >= 5:
            out.setdefault(term[2:], 0.9)
        return list(out.items())

    def search(self, query: str, limit: int = 20, snippet_width: int = 190) -> List[Dict[str, Any]]:
        terms = [t for t in srch_tokens(query) if len(t) >= 2 or t.isdigit()]
        if not terms:
            return []
        terms = terms[:8]
        scores: Counter = Counter()
        hits: Dict[int, set] = defaultdict(set)
        # v56: مطابقة الريفيرونس الكامل (النسخة المضغوطة) قبل البحث العادي
        ref_pages = self._ref_pages(query)
        if ref_pages:
            for pi, cnt in ref_pages.items():
                hits[pi].update(range(len(terms)))
        for ti, term in enumerate(terms):
            for w, wt in self._variants(term):
                pl = self.inv.get(w)
                if not pl:
                    continue
                weight = self._idf(w) * wt
                if any(ch.isdigit() for ch in term):
                    weight *= 1.6          # مراجع القطع والأكواد
                for pi in pl:
                    scores[pi] += weight
                    hits[pi].add(ti)
        for pi, cnt in ref_pages.items():
            scores[pi] += 500.0 + 30.0 * min(cnt, 8)
        if not scores:
            return []
        strong = [t for t in terms if self._idf(t) > 1.2] or terms
        need = len(strong) if len(strong) <= 2 else max(2, len(strong) - 1)
        cand = [(sc, pi) for pi, sc in scores.items() if len(hits[pi]) >= need]
        if not cand:
            cand = [(sc, pi) for pi, sc in scores.items() if len(hits[pi]) >= max(1, need - 1)]
        phrase = " ".join(terms)
        scored: List[Tuple[float, int]] = []
        for sc, pi in sorted(cand, reverse=True)[:800]:
            fi = self.pages[pi][0]
            title = srch_norm(self.files[fi]["t"])
            page = srch_norm(self.pages[pi][2])
            bonus = 2.5 * len(hits[pi])
            if pi in ref_pages:
                bonus += 500.0 + 30.0 * min(ref_pages[pi], 8)   # الريفيرونس فوق كلشي
            exact = sum(1 for t in strong if t in page)
            bonus += 3.0 * exact
            if any(t in title for t in terms):
                bonus += 2.0
            if len(terms) > 1 and phrase in page:
                bonus += 8.0
            scored.append((sc + bonus, pi))
        scored.sort(reverse=True)
        out: List[Dict[str, Any]] = []
        per_file: Counter = Counter()
        per_dir: Counter = Counter()
        seen_title: set = set()
        for sc, pi in scored:
            fi, pn, _txt = self.pages[pi]
            tkey = srch_norm(self.files[fi]["t"])[:28]
            dkey = self.files[fi].get("p") or ""
            # v56: صفحات الريفيرونس كدخلو كاملة (كل صفحة فيها الريفيرونس)
            if pi not in ref_pages:
                if tkey in seen_title or per_file[fi] >= 2 or per_dir[dkey] >= 2:
                    continue
            seen_title.add(tkey)
            per_file[fi] += 1
            per_dir[dkey] += 1
            item = {"file": self.files[fi], "page": pn, "score": round(sc, 3),
                    "snippet": self.snippet(pi, terms, snippet_width)}
            if pi in ref_pages:
                item["ref"] = True
            out.append(item)
            if len(out) >= limit:
                break
        return out

    def _ref_pages(self, query: str) -> Dict[int, int]:
        """صفحات فيها الريفيرونس كامل (مضغوط) -> عدد التكرارات. {} إلا ما كانش ريفيرونس."""
        key = _ref_key(query)
        if not key:
            return {}
        cache = getattr(self, "_ref_cache", None)
        if cache is None:
            cache = self._ref_cache = {}
        if key in cache:
            return cache[key]
        found: Dict[int, int] = {}
        compact = getattr(self, "compact", None)
        if compact is None:
            return {}
        for pi, page in enumerate(compact):
            if key in page:
                found[pi] = page.count(key)
        if len(cache) >= 40:
            cache.clear()
        cache[key] = found
        return found

    def snippet(self, pi: int, terms: List[str], width: int = 190) -> str:
        raw = " ".join(str(self.pages[pi][2]).split())
        if not raw:
            return ""
        nt = srch_norm(raw)
        best = -1
        for t in sorted(terms, key=len, reverse=True):     # أطول كلمة أولاً: موضع أدق
            pos = nt.find(t)
            if pos >= 0:
                best = pos
                break
        if best < 0:
            for t in terms:
                pos = nt.find(t[:max(3, len(t) - 1)])
                if pos >= 0:
                    best = pos
                    break
        if best < 0:
            return raw[:width] + ("…" if len(raw) > width else "")
        start = max(0, best - width // 3)
        end = min(len(raw), start + width)
        if start > 0:
            space = raw.rfind(" ", max(0, start - 24), start)
            if space >= 0:
                start = space + 1
        if end < len(raw):
            space = raw.rfind(" ", max(start, end - 24), end)
            if space > start:
                end = space
        return ("…" if start else "") + raw[start:end] + ("…" if end < len(raw) else "")

# ===================== البحث في نص الكتالوجات =====================
# الفهرس ملف واحد بجانب هذا الملف: search_index.json.gz (يبنيه المشرف، لا يبنى هنا).
# إن لم يوجد الملف: التطبيق يعمل كما هو، وبطاقة البحث لا تظهر.
SEARCH_INDEX_PATH = Path(_env("SEARCH_INDEX_FILE") or (BASE_DIR / "search_index.json.gz"))
SEARCH_MAX_SNIPPET = 900        # أقصى طول مقطع يُرسل إلى Gemini لكل نتيجة
SEARCH_MAX_CONTEXT = 12         # عدد النتائج التي تُرسل إلى Gemini
ASK_HITS = 12                   # كم نتيجة نطلب من الفهرس لسؤال الذكاء الاصطناعي
ASK_SNIPPET_WIDTH = 650         # عرض المقطع (حرف) لكل نتيجة: فقرة لا سطر
PROMPT_MAX_CHARS = 26000        # سقف حجم الموجّه كاملا
GEMINI_MODEL = _env("GEMINI_MODEL") or "gemini-2.5-flash"
GEMINI_TIMEOUT = 40

_SRCH_LOCK = threading.Lock()
_SRCH_STATE: Dict[str, Any] = {"index": None, "error": "", "built": ""}


def search_available() -> bool:
    """هل ملف الفهرس موجود؟ (تُستعمل لإظهار بطاقة البحث أو إخفائها)"""
    try:
        return SEARCH_INDEX_PATH.is_file()
    except OSError:
        return False


def search_index() -> Optional["CatalogSearch"]:
    """تحميل الفهرس مرة واحدة (أول بحث). يعيد None إذا تعذر."""
    if _SRCH_STATE["index"] is not None:
        return _SRCH_STATE["index"]  # type: ignore[return-value]
    with _SRCH_LOCK:
        if _SRCH_STATE["index"] is not None:
            return _SRCH_STATE["index"]  # type: ignore[return-value]
        if not search_available():
            _SRCH_STATE["error"] = "missing"
            return None
        try:
            started = time.time()
            index = CatalogSearch.load(str(SEARCH_INDEX_PATH))
            _SRCH_STATE["index"] = index
            _SRCH_STATE["error"] = ""
            with _DRIVE_LOCK:
                for entry in index.files:
                    fid = str(entry.get("id") or "")
                    if fid:
                        _INDEX_FILE_SECTION[fid] = _path_section(entry.get("p"))
            log.info(
                "فهرس البحث جاهز: %s ملف، %s صفحة، %.1s ثانية.",
                len(index.files),
                len(index.pages),
                round(time.time() - started, 1),
            )
            return index
        except Exception as exc:  # noqa: BLE001 - البحث لا يُسقط الموقع
            _SRCH_STATE["error"] = "load_failed"
            log.warning("تعذر تحميل فهرس البحث (%s): %s", SEARCH_INDEX_PATH, exc)
            return None


def search_warmup() -> None:
    """تحميل مسبق في خيط خفي حتى يكون أول بحث سريعا."""
    if not search_available():
        return

    def run() -> None:
        try:
            search_index()
        except Exception:  # noqa: BLE001
            pass

    threading.Thread(target=run, name="search-warmup", daemon=True).start()


def _file_url(fid: str, title: str, page: int) -> str:
    return "/f/%s/%s#page=%d" % (fid, quote(str(title or "file"), safe=""), max(1, int(page or 1)))


def glossary_expand(query: str) -> Tuple[str, List[Tuple[str, str]]]:
    """يوسّع الاستعلام بكلمات من قاموس الورشة (عربية/دارجة -> فرنسية/إنجليزية)."""
    q = str(query or "")
    if not q:
        return q, []
    low = q.casefold()
    extra: List[str] = []
    used: List[Tuple[str, str]] = []
    for word, term in WORKSHOP_GLOSSARY.items():
        if word in low and term.casefold() not in low and term not in extra:
            extra.append(term)
            used.append((word, term))
    if not extra:
        return q, []
    return (q + " " + " ".join(extra)), used


def _path_section(path: Any) -> str:
    """/Préparation/Catalog Press/x → Préparation"""
    parts = [p for p in str(path or "").split("/") if p.strip()]
    return parts[0] if parts else ""


def _hit_allowed(hit: Dict[str, Any], allowed: Optional[List[str]],
                 hidden: Optional[set] = None) -> bool:
    """واش نتيجة البحث داخلة فـ قسم مسموح وماشي ملف مخفي؟"""
    f = hit.get("file") or {}
    if hidden and str(f.get("id") or "") in hidden:
        return False
    if allowed is None:
        return True
    return _section_ok(_path_section(f.get("p")), allowed)


def _search_allowed(index: Any, query: str, limit: int, allowed: Optional[List[str]],
                    snippet_width: int = 190, hidden: Optional[set] = None) -> List[Dict[str, Any]]:
    """بحث عادي، ومن بعد كنحيّد الأقسام الممنوعة والملفات المخفية قبل الواجهة أو Gemini."""
    ask = limit
    if allowed is not None or hidden:
        ask = min(40, max(limit, limit * 4))
    hits = index.search(query, ask, snippet_width=snippet_width)
    if allowed is not None or hidden:
        hits = [h for h in hits if _hit_allowed(h, allowed, hidden)][:limit]
    return hits


# ---------------------------------------------------------------------------
# v56: «فين الريفيرونس بالضبط» - نص الصفحة، مواضع الريفيرونس، والمقاطع
# ---------------------------------------------------------------------------
_TERM_TOK = re.compile(r"[0-9a-z\u0600-\u06ff]+")
_TERM_SEP = r"[\s\-.\u00b7\u2022_/\\,;:|'\u2019]{0,6}"
_WORD_CH = "0-9a-z\u0600-\u06ff"


def _norm_char(c: str) -> str:
    """تطبيع حرف واحد بنفس قواعد srch_norm (بلا NFKC على السلسلة كاملة)."""
    c = unicodedata.normalize("NFKC", str(c).lower())
    if not c:
        return ""
    if "\u0600" <= c[0] <= "\u06ff":
        if _AR_DROP.match(c):
            return ""
        return c.translate(_AR_MAP)
    return c.translate(_LAT)


def _norm_map(text: str) -> Tuple[str, List[int]]:
    """(نص مطبَّع، خريطة: لكل حرف مطبَّع موضع الحرف الأصلي)."""
    out: List[str] = []
    pos: List[int] = []
    for i, ch in enumerate(str(text or "")):
        for c in unicodedata.normalize("NFKC", ch.lower()):
            for d in _norm_char(c):
                out.append(d)
                pos.append(i)
    return "".join(out), pos


def _compact_map(text: str) -> Tuple[str, List[int]]:
    """(نسخة مضغوطة 0-9a-z، خريطة للمواضع الأصلية)."""
    norm, pos = _norm_map(text)
    out: List[str] = []
    idx: List[int] = []
    for i, c in enumerate(norm):
        if "0" <= c <= "9" or "a" <= c <= "z":
            out.append(c)
            idx.append(pos[i])
    return "".join(out), idx


def _term_regex(term: str) -> Optional[re.Pattern]:
    """نمط الريفيرونس: يقبل النقط والشرطات والمسافات بين مقاطعه."""
    toks = _TERM_TOK.findall(srch_norm(term))
    if not toks:
        return None
    body = _TERM_SEP.join(re.escape(t) for t in toks)
    return re.compile(r"(?<![" + _WORD_CH + r"])" + body + r"(?![" + _WORD_CH + r"])")


def _find_spans(text: str, term: str, cap: int = 80) -> List[Tuple[int, int]]:
    """مواضع الـ term فـ النص (إحداثيات النص الأصلي). لائحة خاوية = ما كاينش."""
    if not text or not str(term or "").strip():
        return []
    norm, pos = _norm_map(text)
    if not norm:
        return []
    spans: List[Tuple[int, int]] = []
    rx = _term_regex(term)
    if rx is not None:
        for m in rx.finditer(norm):
            if m.end() > m.start():
                spans.append((pos[m.start()], pos[m.end() - 1] + 1))
                if len(spans) >= cap:
                    break
    if not spans:
        # الريفيرونس ممكن يكون متقطّع فـ الـ PDF (A8100 3625.21507): مطابقة مضغوطة
        key = _ref_key(term)
        if key:
            comp, cpos = _compact_map(text)
            start = 0
            while key:
                p = comp.find(key, start)
                if p < 0:
                    break
                spans.append((cpos[p], cpos[p + len(key) - 1] + 1))
                start = p + len(key)
                if len(spans) >= cap:
                    break
    if not spans:
        # آخر حل: كل كلمة من الـ term بوحدها (3 حروف وأكثر)
        for tok in [t for t in _TERM_TOK.findall(srch_norm(term)) if len(t) >= 3][:6]:
            rx1 = re.compile(r"(?<![" + _WORD_CH + r"])" + re.escape(tok) + r"(?![" + _WORD_CH + r"])")
            for m in rx1.finditer(norm):
                spans.append((pos[m.start()], pos[m.end() - 1] + 1))
                if len(spans) >= cap:
                    break
            if len(spans) >= cap:
                break
    if not spans:
        return []
    spans.sort()
    out: List[Tuple[int, int]] = []
    for s, e in spans:
        if out and s < out[-1][1]:
            if e > out[-1][1]:
                out[-1] = (out[-1][0], e)
            continue
        out.append((s, e))
    return out


_PAGE_MAP_LOCK = threading.Lock()
_PAGE_MAP: Dict[str, Any] = {"key": None, "map": {}}


def _page_map(index: Any) -> Dict[Tuple[str, int], int]:
    """(ملف، صفحة) -> موضع الصفحة فـ الفهرس. يتبنى مرة واحدة لكل فهرس."""
    key = id(index)
    with _PAGE_MAP_LOCK:
        if _PAGE_MAP.get("key") == key:
            return _PAGE_MAP["map"]
        table: Dict[Tuple[str, int], int] = {}
        for pi, row in enumerate(getattr(index, "pages", ()) or ()):
            try:
                fi, pn = int(row[0]), int(row[1])
            except (TypeError, ValueError, IndexError):
                continue
            if fi < 0 or fi >= len(index.files):
                continue
            fid = str(index.files[fi].get("id") or "")
            if fid:
                table.setdefault((fid, pn), pi)
        _PAGE_MAP["key"] = key
        _PAGE_MAP["map"] = table
        return table


def page_hit(fid: str, page: Any) -> Optional[Dict[str, Any]]:
    """صفحة من الفهرس: نصها وملفها. None إلا ما كانتش."""
    index = search_index()
    if index is None:
        return None
    try:
        pnum = int(page)
    except (TypeError, ValueError):
        return None
    pi = _page_map(index).get((str(fid or ""), pnum))
    if pi is None:
        return None
    fi, pn, text = index.pages[pi]
    return {"pi": pi, "file": index.files[fi], "page": int(pn), "text": str(text or "")}


def _page_url(fid: str, page: Any, term: str = "") -> str:
    """رابط صفحة النص داخل التطبيق (/p/...) والريفيرونس مضوّي إلا تعطى."""
    try:
        pnum = max(1, int(page or 1))
    except (TypeError, ValueError):
        pnum = 1
    url = "/p/%s/%d" % (str(fid or ""), pnum)
    t = " ".join(str(term or "").split())[:120]
    if t:
        url += "?q=" + quote(t, safe="")
    return url


def _title_key(title: Any) -> str:
    """مفتاح تجميع النسخ: نفس اسم الكاتالوج بلا (FR) وبلا الامتداد."""
    t = srch_norm(str(title or ""))
    t = re.sub(r"\.(pdf|docx?|xlsx?|pptx?|ods|odt|rar|zip)$", " ", t)
    t = re.sub(r"\((fr|en|de|ar)\)|\[(fr|en|de|ar)\]", " ", t)
    t = re.sub(r"[^0-9a-z\u0600-\u06ff]+", " ", t)
    return " ".join(t.split())[:90]


def _dedupe_copies(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """نفس الكاتالوج مرفوع عدة مرات (نفس الاسم ونفس الصفحة) -> نتيجة وحدة + عدد النسخ."""
    out: List[Dict[str, Any]] = []
    seen: Dict[Tuple[str, Any], Dict[str, Any]] = {}
    for it in items:
        key = (_title_key(it.get("title")), it.get("page"))
        first = seen.get(key)
        if first is None:
            it["copies"] = 1
            seen[key] = it
            out.append(it)
        else:
            first["copies"] = int(first.get("copies") or 1) + 1
    return out


def page_snippet(text: str, term: str, width: int = 150) -> Tuple[str, int]:
    """مقطع من السطور اللي فيها الريفيرونس (سطر قبل/بعد) + عدد التكرارات."""
    spans = _find_spans(text, term)
    if not spans:
        return "", 0
    lines = str(text or "").split("\n")
    starts: List[int] = []
    cur = 0
    for ln in lines:
        starts.append(cur)
        cur += len(ln) + 1
    first = spans[0][0]
    idx = 0
    for i, st in enumerate(starts):
        if st <= first:
            idx = i
        else:
            break

    def clean(s: str) -> str:
        s = " ".join(str(s).split())
        return s if len(s) <= width else s[: width - 1].rstrip() + "\u2026"

    chunk: List[str] = []
    for j in (idx - 1, idx, idx + 1):
        if 0 <= j < len(lines):
            piece = clean(lines[j])
            if piece:
                chunk.append(piece)
    snip = " \u2026 ".join(chunk) if chunk else ""
    return snip[:420], len(spans)


_REF_RE = re.compile(r"[0-9A-Za-z][0-9A-Za-z._/\-]{3,30}")


def _ref_candidates(*texts: str) -> List[str]:
    """مرشحات الإبراز: الريفيرونسات أولا، ثم الكلمات الطويلة."""
    refs: List[str] = []
    words: List[str] = []
    for t in texts:
        for raw in _REF_RE.findall(str(t or "")):
            tok = raw.strip(".-_/")
            if len(tok) < 4 or not any(ch.isdigit() for ch in tok):
                continue
            if tok not in refs:
                refs.append(tok)
        for w in _TERM_TOK.findall(srch_norm(t)):
            if len(w) >= 5 and w not in words and w not in refs:
                words.append(w)
    return refs + words[:6]


def _best_term(page_text: str, candidates: List[str]) -> str:
    """أول مرشح كاين بصح فـ نص الصفحة (باش الإبراز يكون صحيح)."""
    for cand in candidates or ():
        if _find_spans(page_text, cand, cap=1):
            return cand
    return ""


_MISS_PATH = BASE_DIR / "missing_refs.jsonl"
_MISS_LOCK = threading.Lock()
_MISS_STATE: Dict[str, Any] = {"last": []}


def ref_miss_note(query: str) -> None:
    """تسجيل ريفيرونس ما لقيناهش (للمشرف وحدو: اللوغ + ملف - ما كيبانش للمستخدمين)."""
    q = " ".join(str(query or "").split())[:80]
    if not q:
        return
    stamp = time.strftime("%Y-%m-%d %H:%M", time.localtime())
    with _MISS_LOCK:
        last = _MISS_STATE["last"]
        if last and last[-1].get("q") == q and last[-1].get("t") == stamp:
            return
        last.append({"t": stamp, "q": q})
        del last[:-60]
        log.info("ريفيرونس ما لقيتوش فـ الكتالوج: %s", q)
        try:
            with _MISS_PATH.open("a", encoding="utf-8") as fh:
                fh.write(json.dumps({"t": stamp, "q": q}, ensure_ascii=False) + "\n")
            if _MISS_PATH.stat().st_size > 512 * 1024:
                lines = _MISS_PATH.read_text(encoding="utf-8").splitlines()[-400:]
                _MISS_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")
        except OSError:
            pass


def ref_miss_list(limit: int = 20) -> List[Dict[str, str]]:
    """آخر الريفيرونسات اللي ما تلقاوش (لصفحة التشخيص ديال المدير)."""
    with _MISS_LOCK:
        return list(_MISS_STATE["last"][-limit:])


def search_payload(query: str, limit: int = 20, allowed: Optional[List[str]] = None,
                   hidden: Optional[set] = None, admin: bool = False) -> Dict[str, Any]:
    """نتائج البحث كنص JSON جاهز للواجهة."""
    q = " ".join(str(query or "").split())[:200]
    payload: Dict[str, Any] = {"ready": search_available(), "ai": ai_enabled(), "q": q,
                               "count": 0, "results": []}
    if not q:
        return payload
    index = search_index()
    if index is None:
        payload["ready"] = False
        payload["error"] = _SRCH_STATE.get("error") or "unavailable"
        return payload
    want = max(1, min(int(limit or 20), 40))
    drop = None if admin else hidden
    try:
        hits = _search_allowed(index, q, want, allowed, hidden=drop)
    except Exception as exc:  # noqa: BLE001
        log.warning("خطأ في البحث «%s»: %s", q, exc)
        payload["error"] = "search_failed"
        return payload
    if not hits:
        q2, used = glossary_expand(q)
        if used:
            try:
                more = _search_allowed(index, q2, want, allowed, hidden=drop)
            except Exception:  # noqa: BLE001
                more = []
            if more:
                hits = more
                payload["expanded"] = [[w, t] for w, t in used]
                payload["expanded_q"] = q2
    items: List[Dict[str, Any]] = []
    for hit in hits:
        f = hit["file"]
        fid = str(f.get("id") or "")
        info = page_hit(fid, hit["page"])
        snip, occ = page_snippet((info or {}).get("text") or "", q)
        item = {
            "id": f["id"],
            "title": f["t"],
            "path": f.get("p") or "",
            "page": hit["page"],
            "url": _page_url(fid, hit["page"], q),
            "pdf": _file_url(f["id"], f["t"], hit["page"]),
            "snippet": snip or hit["snippet"],
            "occ": occ,
        }
        if hit.get("ref"):
            item["ref_match"] = True
        if admin and hidden and str(f.get("id") or "") in hidden:
            item["hidden"] = True
        items.append(item)
    ref_key = _ref_key(q)
    if ref_key:
        exact = [it for it in items if it.get("ref_match")]
        near = [it for it in items if not it.get("ref_match")]
        payload["ref_like"] = True
        payload["ref"] = ref_key
        payload["ref_match"] = bool(exact)
        # v57: ريفيرونس = غير الصفحات اللي فيهم التطابق الكامل، والنسخ المكررة كتتجمع،
        # وبحد 12. اللي كيبان غير بالتشابه كيتحيّد (كيبقى غير إلا ما كانش حتى تطابق).
        payload["results"] = _dedupe_ref(exact)[:MAX_REF_RESULTS]
        if not exact and near:
            payload["near"] = _dedupe_copies(near)[:6]
        if not exact:
            ref_miss_note(q)
    else:
        payload["results"] = _dedupe_copies(items)
    payload["count"] = len(payload["results"])
    return payload


def ai_enabled() -> bool:
    return bool(_env("GEMINI_API_KEY"))


def _gemini_call(prompt: str, max_tokens: int = 900, temperature: float = 0.2) -> Tuple[Optional[str], str]:
    """نداء واحد إلى Gemini مع تجربة عدة أسماء نماذج. يعيد (النص، سبب الفشل)."""
    key = _env("GEMINI_API_KEY")
    if not key:
        return None, "no_key"
    body = {
        "contents": [{"role": "user", "parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": temperature, "maxOutputTokens": max_tokens},
    }
    models = [GEMINI_MODEL] + [m for m in ("gemini-2.5-flash", "gemini-2.0-flash", "gemini-1.5-flash") if m != GEMINI_MODEL]
    last = ""
    for model in models:
        url = "https://generativelanguage.googleapis.com/v1beta/models/%s:generateContent" % model
        try:
            resp = requests.post(url, params={"key": key}, json=body, timeout=GEMINI_TIMEOUT)
            if resp.status_code in (400, 401, 403):
                detail = ""
                try:
                    detail = str((resp.json().get("error") or {}).get("message") or "")[:120]
                except Exception:  # noqa: BLE001
                    detail = resp.text[:120]
                last = "HTTP %s %s" % (resp.status_code, detail)
                log.warning("Gemini رفض الطلب (%s): %s", model, last)
                return None, last
            if resp.status_code == 404:
                last = "HTTP 404"
                continue
            resp.raise_for_status()
            data = resp.json()
            candidates = data.get("candidates") or []
            if not candidates:
                last = "empty_candidates"
                continue
            pieces = (candidates[0].get("content") or {}).get("parts") or []
            text = "".join(str(p.get("text") or "") for p in pieces).strip()
            if not text:
                last = "empty_text"
                continue
            return text, ""
        except Exception as exc:  # noqa: BLE001 - الشبكة لا تُسقط الموقع
            last = str(exc)[:160]
            log.warning("Gemini (%s) فشل: %s", model, last)
            continue
    return None, last

# ---------------------------------------------------------------------------
# v58: البحث بالتصويرة (زر 📷 فـ خانة البحث)
#   POST /api/photo  body = التصويرة (image/*)، ?machine=<اسم الماكينة> اختياري.
#   التصويرة كتعيش فـ الذاكرة غير: ما كتكتبش فـ القرص، ما كتتسجلش فـ اللوغ،
#   وكتتمحى من الذاكرة من بعد المعالجة.
# ---------------------------------------------------------------------------
PHOTO_MAX_BYTES = 8 * 1024 * 1024      # أقصى حجم للتصويرة (8 ميغا)
PHOTO_TIMEOUT = 45                      # مهلة Gemini vision (ثانية)
PHOTO_MAX_REFS = 5                      # أقصى ريفيرونسات كيتقلب عليهم
PHOTO_TEXT_MAX = 400                    # أقصى طول للنص اللي كيرجع للواجهة
PHOTO_MAX_MACHINES = 80                 # أقصى عدد ماكينات فـ اللائحة

# نوع القطعة: كلمات بالفرنسية/الألمانية/الإنجليزية والعربية/الدارجة -> نوع واحد
PHOTO_TYPE_WORDS: Dict[str, Tuple[str, ...]] = {
    "fuse": ("fuse", "fusible", "sicherung", "schmelzsicherung", "فيوز", "فزيوز"),
    "sensor": ("sensor", "capteur", "detecteur", "geber", "سنسور", "حساس", "كابتر"),
    "cable": ("cable", "kabel", "leitung", "كابل", "كيبل"),
    "bearing": ("bearing", "roulement", "lager", "رولمان", "رولمانة"),
    "belt": ("belt", "courroie", "riemen", "كوروا", "سير", "حزام"),
    "contactor": ("contactor", "contacteur", "كونتاكتور", "كونتاكتير"),
    "relay": ("relay", "relais", "ريليه", "رولي"),
    "motor": ("motor", "moteur", "موتور", "ماطور"),
    "valve": ("valve", "vanne", "ventil", "صمام", "فانة"),
    "switch": ("switch", "interrupteur", "bouton", "taster", "انتروبتور", "بوتون"),
    "connector": ("connector", "connecteur", "stecker", "كونكتور", "بروان"),
    "blade": ("blade", "lame", "couteau", "لام", "نصل", "سكين"),
    "heater": ("heater", "resistance", "chauffage", "heizung", "ريزيستانس", "سخان"),
    "thermostat": ("thermostat", "ترموستات"),
    "filter": ("filter", "filtre", "فلتر", "مصفاة"),
    "lamp": ("lamp", "lampe", "leuchte", "لمبة"),
}

# كلمات البحث فـ نص الكاتالوج لكل نوع (كيفاش كيتسمى النوع فـ الكتالوجات)
PHOTO_TYPE_TERMS: Dict[str, Tuple[str, ...]] = {
    "fuse": ("fuse", "fusible", "sicherung"),
    "sensor": ("sensor", "capteur", "geber"),
    "cable": ("cable", "kabel", "leitung"),
    "bearing": ("roulement", "bearing", "lager"),
    "belt": ("courroie", "belt", "riemen"),
    "contactor": ("contacteur", "contactor"),
    "relay": ("relais", "relay"),
    "motor": ("moteur", "motor"),
    "valve": ("vanne", "valve", "ventil"),
    "switch": ("interrupteur", "bouton", "taster", "switch"),
    "connector": ("connecteur", "connector", "stecker"),
    "blade": ("lame", "blade", "couteau"),
    "heater": ("resistance", "heater", "chauffage"),
    "thermostat": ("thermostat",),
    "filter": ("filtre", "filter"),
    "lamp": ("lampe", "lamp", "leuchte"),
}

PHOTO_TYPE_LABELS: Dict[str, Tuple[str, str]] = {
    "fuse": ("فيوز", "fusible"),
    "sensor": ("سنسور", "capteur"),
    "cable": ("كابل", "câble"),
    "bearing": ("رولمان", "roulement"),
    "belt": ("كوروا", "courroie"),
    "contactor": ("كونتاكتور", "contacteur"),
    "relay": ("ريليه", "relais"),
    "motor": ("موتور", "moteur"),
    "valve": ("صمام", "vanne"),
    "switch": ("زر / انتروبتور", "interrupteur"),
    "connector": ("كونكتور", "connecteur"),
    "blade": ("لام / سكين", "lame"),
    "heater": ("ريزيستانس", "résistance"),
    "thermostat": ("ترموستات", "thermostat"),
    "filter": ("فلتر", "filtre"),
    "lamp": ("لمبة", "lampe"),
}

PHOTO_PROMPT = (
    "أنت تقرا تصويرة قطعة غيار فـ ورشة تصنيع الكابلات (crimping / sertissage).\n"
    "1) قرا كل النص والأرقام اللي كتبان فـ التصويرة: اللاصقة، الرقم المحفور، السيري، اسم المصنع.\n"
    "2) صنّف القطعة فـ نوع واحد.\n"
    "أعد JSON فقط، بلا شرح وبلا ```، بهاد الشكل بالضبط:\n"
    '{"refs":["0070383"],"type":"fuse","text":"كل النص اللي قريتو"}\n'
    "قواعد:\n"
    "- refs: الأرقام والمراجع كيما كتبان فـ التصويرة (2 إلى 6)، كل واحد فيه 4 حروف/أرقام وأكثر، "
    "بلا شرح وبلا كلمات عادية (ماشي «fuse» ولا «Sicherung»). إلا ما كان حتى رقم، خليها [].\n"
    "- type: واحد من: fuse, sensor, cable, bearing, belt, contactor, relay, motor, valve, switch, "
    "connector, blade, heater, thermostat, filter, lamp, other.\n"
    "- text: النص الخام اللي قريتو (سطر ولا جوج)، بلا ترجمة وبلا تعليق.\n"
    "إلا ما قريتي حتى حاجة: {\"refs\":[],\"type\":\"other\",\"text\":\"\"}"
)


def _gemini_vision_call(img: bytes, mime: str, prompt: str, max_tokens: int = 700,
                        temperature: float = 0.1) -> Tuple[Optional[str], str]:
    """نداء Gemini vision (تصويرة + نص) مع نفس أسماء النماذج. (النص، سبب الفشل)."""
    key = _env("GEMINI_API_KEY")
    if not key:
        return None, "no_key"
    body = {
        "contents": [{"role": "user", "parts": [
            {"inlineData": {"mimeType": mime or "image/jpeg",
                            "data": base64.b64encode(img).decode("ascii")}},
            {"text": prompt},
        ]}],
        "generationConfig": {"temperature": temperature, "maxOutputTokens": max_tokens},
    }
    models = [GEMINI_MODEL] + [m for m in ("gemini-2.5-flash", "gemini-2.0-flash", "gemini-1.5-flash")
                               if m != GEMINI_MODEL]
    last = ""
    for model in models:
        url = "https://generativelanguage.googleapis.com/v1beta/models/%s:generateContent" % model
        try:
            resp = requests.post(url, params={"key": key}, json=body, timeout=PHOTO_TIMEOUT)
            if resp.status_code in (400, 401, 403):
                detail = ""
                try:
                    detail = str((resp.json().get("error") or {}).get("message") or "")[:120]
                except Exception:  # noqa: BLE001
                    detail = resp.text[:120]
                last = "HTTP %s %s" % (resp.status_code, detail)
                log.warning("Gemini vision رفض الطلب (%s): %s", model, last)
                return None, last
            if resp.status_code == 404:
                last = "HTTP 404"
                continue
            resp.raise_for_status()
            data = resp.json()
            candidates = data.get("candidates") or []
            if not candidates:
                last = "empty_candidates"
                continue
            pieces = (candidates[0].get("content") or {}).get("parts") or []
            text = "".join(str(p.get("text") or "") for p in pieces).strip()
            if not text:
                last = "empty_text"
                continue
            return text, ""
        except Exception as exc:  # noqa: BLE001 - الشبكة لا تُسقط الموقع
            last = "%s: %s" % (type(exc).__name__, str(exc)[:120])
            log.warning("Gemini vision (%s) فشل: %s", model, last)
            continue
    return None, last


def _photo_sniff(data: bytes) -> str:
    """نوع التصويرة من البايتات (JPEG/PNG/WebP/HEIC). "" = ماشي تصويرة."""
    if not data or len(data) < 12:
        return ""
    if data[:3] == b"\xff\xd8\xff":
        return "image/jpeg"
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return "image/png"
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return "image/webp"
    if data[4:8] == b"ftyp" and data[8:12].lower() in (b"heic", b"heix", b"hevc", b"mif1", b"msf1", b"avif"):
        return "image/heic"
    return ""


_PHOTO_JSON = re.compile(r"\{.*\}", re.S)


_PHOTO_UNIT = re.compile(
    r"^\d{1,4}(v|a|w|ma|va|vac|vdc|hz|khz|mm|cm|m|kw|bar|nm|rpm|pf|uf|nf|kg|g|l|ml|s|ms|°c|c)$",
    re.I,
)


def _photo_clean_ref(value: Any, strict: bool = False) -> str:
    """ريفيرونس مقبول: 4 إلى 40 حرف/رقم، فيه رقم، وماشي قيمة تقنية (250V, 10A, 5x20)."""
    tok = " ".join(str(value or "").split()).strip(" .,;:،'\"«»()[]")
    if not (4 <= len(tok) <= 40):
        return ""
    digits = sum(1 for ch in tok if ch.isdigit())
    if not digits:
        return ""
    if _PHOTO_UNIT.match(tok.replace(" ", "")):
        return ""
    if strict and digits < 4:
        return ""
    if not re.fullmatch(r"[0-9A-Za-z][0-9A-Za-z._/\- ]{3,39}", tok):
        return ""
    return tok


def _word_in(blob: str, word: str) -> bool:
    if not blob or not word:
        return False
    return re.search(r"(?<![0-9a-z\u0600-\u06ff])" + re.escape(word) + r"(?![0-9a-z\u0600-\u06ff])",
                     blob) is not None


def _photo_type(value: Any, text: str = "") -> str:
    """نوع القطعة: من JSON أولا، وإلا من الكلمات فـ النص (فرنسية/ألمانية/عربية)."""
    raw = srch_norm(str(value or ""))
    if raw:
        for key, words in PHOTO_TYPE_WORDS.items():
            if raw in words:
                return key
    blob = srch_norm((str(value or "") + " " + str(text or ""))[:600])
    if not blob:
        return ""
    for key, words in PHOTO_TYPE_WORDS.items():
        for w in words:
            if _word_in(blob, srch_norm(w)):
                return key
    return ""


def photo_read(img: bytes, mime: str) -> Dict[str, Any]:
    """قراية التصويرة: (refs، النوع، النص). التصويرة ما كتخزنش فـ حتى بلاصة."""
    out: Dict[str, Any] = {"ok": False, "refs": [], "type": "", "text": "", "error": ""}
    raw, err = _gemini_vision_call(img, mime, PHOTO_PROMPT)
    if raw is None:
        low = (err or "").lower()
        out["error"] = "no_key" if err == "no_key" else ("timeout" if "timeout" in low else "gemini_failed")
        log.info("البحث بالتصويرة: Gemini ما جاوبش (%s)", err)
        return out
    data: Dict[str, Any] = {}
    found = _PHOTO_JSON.search(raw or "")
    if found:
        try:
            parsed = json.loads(found.group(0))
            if isinstance(parsed, dict):
                data = parsed
        except Exception:  # noqa: BLE001 - رد ماشي JSON: كنستعملو النص الخام
            data = {}
    text = " ".join(str(data.get("text") or "").split())[:PHOTO_TEXT_MAX]
    if not text and not found:
        text = " ".join(str(raw or "").split())[:PHOTO_TEXT_MAX]
    refs: List[str] = []
    for item in (data.get("refs") if data else None) or []:
        ref = _photo_clean_ref(item)
        if ref and ref not in refs:
            refs.append(ref)
    if not refs:
        # من النص الخام: صارم، باش «250V» ولا «10A» ما يدخلوش كريفيرونس
        for tok in _REF_RE.findall(text or str(raw or "")):
            ref = _photo_clean_ref(tok, strict=True)
            if ref and ref not in refs:
                refs.append(ref)
    out["ok"] = True
    out["refs"] = refs[:PHOTO_MAX_REFS]
    out["text"] = text
    out["type"] = _photo_type(data.get("type") if data else "", text or str(raw or ""))
    return out


def _photo_items(hits: List[Dict[str, Any]], term: str) -> List[Dict[str, Any]]:
    """نفس شكل نتائج البحث (نفس الواجهة): كاتالوج، صفحة، مقطع. بلا تكرار."""
    items: List[Dict[str, Any]] = []
    seen: set = set()
    for hit in hits:
        f = hit.get("file") or {}
        fid = str(f.get("id") or "")
        if not fid:
            continue
        page = hit.get("page")
        if (fid, page) in seen:
            continue
        seen.add((fid, page))
        info = page_hit(fid, page)
        snip, occ = page_snippet((info or {}).get("text") or "", term)
        items.append({
            "id": fid,
            "title": f.get("t") or "",
            "path": f.get("p") or "",
            "page": page,
            "url": _page_url(fid, page, term),
            "pdf": _file_url(fid, f.get("t") or "", page),
            "snippet": snip or hit.get("snippet") or "",
            "occ": occ,
        })
    return items


def photo_machines(allowed: Optional[List[str]] = None) -> List[Dict[str, Any]]:
    """لائحة الماكينات من فهرس الكاتالوج: اسم المجلد اللي فيه الملفات + عدد الملفات."""
    index = search_index()
    if index is None:
        return []
    counts: Dict[str, int] = {}
    names: Dict[str, str] = {}
    for entry in index.files:
        if allowed is not None and not _section_ok(_path_section(entry.get("p")), allowed):
            continue
        path = str(entry.get("p") or "").strip("/")
        if not path:
            continue
        name = " ".join(path.split("/")[-1].split())[:60]
        key = srch_norm(name)
        if not key:
            continue
        names.setdefault(key, name)
        counts[key] = counts.get(key, 0) + 1
    out = [{"name": names[k], "files": counts[k]} for k in names]
    out.sort(key=lambda m: m["name"].lower())
    return out[:PHOTO_MAX_MACHINES]


def _photo_match_machine(value: str, machines: List[Dict[str, Any]]) -> str:
    """اسم الماكينة من اللائحة: تطابق تام، وإلا بداية/احتواء."""
    want = srch_norm(" ".join(str(value or "").split()))
    if not want:
        return ""
    for m in machines:
        if srch_norm(m["name"]) == want:
            return m["name"]
    for m in machines:
        key = srch_norm(m["name"])
        if want in key or key in want:
            return m["name"]
    return ""


def _photo_machine_fids(index: Any, machine: str, allowed: Optional[List[str]]) -> List[str]:
    """fids ديال ملفات الماكينة (من مسار الفهرس: ماشي تخمين)."""
    want = srch_norm(machine)
    if not want:
        return []
    out: List[str] = []
    for entry in index.files:
        path = str(entry.get("p") or "")
        if allowed is not None and not _section_ok(_path_section(path), allowed):
            continue
        parts = [p for p in path.split("/") if p.strip()]
        folder = srch_norm(parts[-1]) if parts else ""
        if folder != want and want not in srch_norm(path):
            continue
        fid = str(entry.get("id") or "")
        if fid:
            out.append(fid)
    return out


def photo_type_results(machine: str, type_key: str, allowed: Optional[List[str]],
                       hidden: Optional[set], admin: bool) -> List[Dict[str, Any]]:
    """قطع الماكينة اللي من النوع: بحث فـ نص صفحاتها على اسم النوع (ماشي تخمين)."""
    index = search_index()
    if index is None or not type_key:
        return []
    terms = PHOTO_TYPE_TERMS.get(type_key) or ()
    if not terms:
        return []
    fids = set(_photo_machine_fids(index, machine, allowed))
    if not fids:
        return []
    drop = None if admin else hidden
    try:
        hits = index.search(" ".join(terms), 80)
    except Exception:  # noqa: BLE001
        return []
    hits = [h for h in hits if str((h.get("file") or {}).get("id") or "") in fids]
    hits = [h for h in hits if _hit_allowed(h, allowed, drop)]
    return _photo_items(hits, terms[0])[:MAX_REF_RESULTS]


def photo_payload(img: bytes, mime: str, allowed: Optional[List[str]],
                  hidden: Optional[set], admin: bool, machine: str = "") -> Dict[str, Any]:
    """نتيجة البحث بالتصويرة: مراجع -> نتائج، وإلا نوع -> ماكينة -> قطع."""
    out: Dict[str, Any] = {
        "ok": False, "error": "", "mode": "", "text": "", "type": "", "type_label": [],
        "refs": [], "found": [], "missing": [], "results": [], "count": 0,
        "machines": [], "machine": "",
    }
    if not search_available():
        out["error"] = "index_missing"
        return out
    read = photo_read(img, mime)
    if not read["ok"]:
        out["error"] = read["error"] or "gemini_failed"
        return out
    out["text"] = read["text"]
    out["type"] = read["type"]
    if read["type"] in PHOTO_TYPE_LABELS:
        out["type_label"] = list(PHOTO_TYPE_LABELS[read["type"]])
    out["refs"] = read["refs"]
    items: List[Dict[str, Any]] = []
    seen: set = set()
    for ref in read["refs"]:
        found = search_payload(ref, MAX_REF_RESULTS, allowed, hidden, admin)
        got = found.get("results") or []
        if found.get("ref_match") and got:
            out["found"].append(ref)
            for it in got:
                key = (it.get("id"), it.get("page"))
                if key in seen:
                    continue
                seen.add(key)
                item = dict(it)
                item["ref"] = ref
                items.append(item)
        else:
            out["missing"].append(ref)
    if items:
        out["ok"] = True
        out["mode"] = "ref"
        out["results"] = items[:MAX_REF_RESULTS]
        out["count"] = len(out["results"])
        log.info("البحث بالتصويرة: %d ريفيرونس، %d نتيجة.", len(out["found"]), out["count"])
        return out
    out["ok"] = True
    if not read["type"]:
        out["mode"] = "none"
        out["error"] = "no_refs"
        return out
    machines = photo_machines(allowed)
    out["machines"] = machines
    if machine:
        name = _photo_match_machine(machine, machines)
        if not name:
            out["mode"] = "pick"
            out["error"] = "machine_unknown"
            return out
        out["machine"] = name
        res = photo_type_results(name, read["type"], allowed, hidden, admin)
        out["results"] = res
        out["count"] = len(res)
        out["mode"] = "type"
        if not res:
            out["error"] = "no_parts"
        return out
    out["mode"] = "pick"
    return out



def _has_arabic(text: str) -> bool:
    return any("\u0600" <= ch <= "\u06ff" for ch in (text or ""))


def _gemini_keywords(question: str) -> Tuple[str, str]:
    """ترجمة السؤال إلى كلمات بحث فرنسية/إنجليزية (سؤال بالدارجة لا يطابق نصا فرنسيا)."""
    prompt = (
        "حوّل السؤال التقني التالي (بالعربية أو الدارجة) إلى 2 إلى 5 كلمات بحث بالفرنسية أو الإنجليزية "
        "كما ترد في كتالوجات آلات تصنيع الكابلات (crimping, sertissage, courroie, lame, capteur...).\n"
        "أعد الكلمات فقط، مفصولة بمسافة، بلا شرح ولا ترقيم.\n\nالسؤال: " + question
    )
    text, err = _gemini_call(prompt, 60, 0.0)
    if not text:
        return "", err
    clean = " ".join(str(text).replace("\n", " ").split())
    return clean.strip(" .;:،\"'«»")[:120], ""


def _gemini_prompt(question: str, results: List[Dict[str, Any]], keywords: str = "") -> str:
    parts = [
        "أنت مساعد تقني في ورشة تصنيع الكابلات والأسلاك (crimping / sertissage).",
        "أجب اعتمادا على المقاطع المأخوذة من كتالوجات الآلات أدناه. هذه المقاطع هي مصدرك الوحيد.",
        "أجب عن كل جزء من السؤال تدعمه المقاطع، ولو جزئيا: قدّم الأنواع أو الأرقام أو الخطوات التي تجدها فيها.",
        "إذا كانت المقاطع تغطي جزءا فقط: أجب عن ذلك الجزء أولا، ثم أضف سطرا واحدا يسمي ما لم تجده.",
        "لا تكتب أن الإجابة غير متوفرة إذا كانت المقاطع تدعم أي جزء من السؤال. لا تعتذر. ابدأ بالجواب مباشرة.",
        "أجب بنفس لغة السؤال. اذكر بعد كل معلومة اسم الملف ورقم الصفحة بين قوسين. "
        "كن عمليا، وبخطوات مرقمة إذا كان السؤال عن إجراء.",
        "",
        "المقاطع:",
    ]
    for i, r in enumerate(results, 1):
        parts.append("[%d] الملف: %s | الصفحة: %s" % (i, r["title"], r["page"]))
        parts.append("النص: " + (r["snippet"] or "")[:SEARCH_MAX_SNIPPET])
        parts.append("")
    if keywords:
        parts.append("(كلمات البحث المستعملة: %s)" % keywords)
    parts.append("السؤال: " + question)
    text = "\n".join(parts)
    if len(text) > PROMPT_MAX_CHARS:
        text = text[:PROMPT_MAX_CHARS] + "\n…"
    return text


ASK_REFUSAL = re.compile(
    r"(غير متوفرة|غير متوفر|غير موجودة في المقاطع|غير موجود في المقاطع|"
    r"لا يوجد في المقاطع|لا توجد في المقاطع|لم أجد في المقاطع|"
    r"not (?:available|found) in the (?:provided |given )?(?:excerpts|passages|snippets)|"
    r"pas (?:disponible|trouv\w*|pr\w*sent) dans les extraits|"
    r"je ne trouve pas dans les extraits)",
    re.I,
)


def _merge_hits(primary: List[Dict[str, Any]], secondary: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """يدمج نتيجتين بلا تكرار (نفس الملف ونفس الصفحة)، الأولوية للنتائج الأولى."""
    out: List[Dict[str, Any]] = []
    seen = set()
    for group in (primary, secondary):
        for hit in group:
            fid = str((hit.get("file") or {}).get("id") or "")
            key = (fid, hit.get("page"))
            if key in seen:
                continue
            seen.add(key)
            out.append(hit)
    return out


def _ask_results(hits: List[Dict[str, Any]], limit: int,
                 terms: Optional[List[str]] = None) -> List[Dict[str, Any]]:
    """مصادر الـ IA. v56: كل مصدر كيتحل على /p/ والريفيرونس مضوّي فيه."""
    out: List[Dict[str, Any]] = []
    for h in hits[:limit]:
        fid = str(h["file"]["id"])
        term = ""
        if terms:
            info = page_hit(fid, h["page"])
            if info:
                term = _best_term(info["text"], terms)
        out.append({
            "title": h["file"]["t"],
            "page": h["page"],
            "snippet": h["snippet"],
            "url": _page_url(fid, h["page"], term),
        })
    return out


def ask_payload(question: str, allowed: Optional[List[str]] = None,
                hidden: Optional[set] = None) -> Dict[str, Any]:
    """سؤال للذكاء الاصطناعي مبني على نتائج البحث فقط."""
    q = " ".join(str(question or "").split())[:300]
    out: Dict[str, Any] = {"ok": False, "q": q, "answer": "", "sources": [], "ai": ai_enabled()}
    if not ai_enabled():
        out["error"] = "no_key"
        return out
    if not q:
        out["error"] = "empty"
        return out
    index = search_index()
    if index is None:
        out["error"] = "no_index"
        return out
    try:
        hits = _search_allowed(index, q, ASK_HITS, allowed, ASK_SNIPPET_WIDTH, hidden=hidden)
    except Exception as exc:  # noqa: BLE001
        log.warning("خطأ في بحث الذكاء الاصطناعي «%s»: %s", q, exc)
        out["error"] = "search_failed"
        return out
    if len(hits) < 4:
        q2, used = glossary_expand(q)
        if used:
            try:
                more = _search_allowed(index, q2, ASK_HITS, allowed, ASK_SNIPPET_WIDTH, hidden=hidden)
            except Exception:  # noqa: BLE001
                more = []
            if more:
                hits = _merge_hits(hits, more)
    arabic = _has_arabic(q)
    keywords = ""
    kw_err = ""
    kw_hits: List[Dict[str, Any]] = []
    if arabic or len(hits) < 4:
        keywords, kw_err = _gemini_keywords(q)
        if keywords:
            try:
                kw_hits = _search_allowed(index, keywords, ASK_HITS, allowed, ASK_SNIPPET_WIDTH, hidden=hidden)
            except Exception:  # noqa: BLE001
                kw_hits = []
            if kw_hits:
                hits = _merge_hits(hits, kw_hits) if hits else kw_hits
    if not hits:
        out["error"] = "gemini_failed" if kw_err and kw_err != "no_key" else "no_hits"
        if kw_err:
            out["detail"] = kw_err
        return out
    src_hits = hits
    results = _ask_results(hits, SEARCH_MAX_CONTEXT)
    answer, err = _gemini_call(_gemini_prompt(q, results, keywords), 1200, 0.2)
    if not answer:
        out["error"] = "gemini_failed"
        out["detail"] = err
        return out
    passes = 1
    if ASK_REFUSAL.search(answer) and not kw_hits:
        keywords, kw_err = _gemini_keywords(q)
        if keywords:
            try:
                kw_hits = _search_allowed(index, keywords, ASK_HITS, allowed, ASK_SNIPPET_WIDTH, hidden=hidden)
            except Exception:  # noqa: BLE001
                kw_hits = []
    if ASK_REFUSAL.search(answer) and kw_hits:
        alt = _ask_results(kw_hits, SEARCH_MAX_CONTEXT)
        if alt:
            answer2, _err2 = _gemini_call(_gemini_prompt(q, alt, keywords), 1200, 0.2)
            passes = 2
            if answer2 and not ASK_REFUSAL.search(answer2):
                answer = answer2
                results = alt
                src_hits = kw_hits
                out["second_pass"] = True
    terms = _ref_candidates(answer, q)
    sources = _ask_results(src_hits, SEARCH_MAX_CONTEXT, terms) if terms else results
    out.update({"ok": True, "answer": answer, "sources": sources, "keywords": keywords,
                "hits": len(hits), "passes": passes})
    return out


# ---------------------------------------------------------------------------
# v56: صفحة نص الصفحة - «فين الريفيرونس بالضبط»
# ---------------------------------------------------------------------------
_PAGE_CSS = """
:root{--bg:#f4f6f8;--card:#fff;--fg:#0f172a;--muted:#64748b;--brand:#0b1220;--line:#e2e8f0;--accent:#0e7490}
*{box-sizing:border-box}
html,body{margin:0;padding:0;background:var(--bg);color:var(--fg);
 font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;
 line-height:1.55;-webkit-text-size-adjust:100%}
body{overflow-x:hidden}
header{background:var(--brand);color:#fff;padding:calc(12px + env(safe-area-inset-top)) 14px 12px}
header h1{margin:0;font-size:15px;font-weight:700;line-height:1.35;overflow-wrap:anywhere}
header p{margin:3px 0 0;font-size:11.5px;color:#9fb3c8;overflow-wrap:anywhere}
.bar{position:sticky;top:0;z-index:9;display:flex;align-items:center;gap:7px;flex-wrap:wrap;
 background:#fff;border-bottom:1px solid var(--line);padding:8px 12px}
.bar .sp{flex:1 1 auto}
.btn{display:inline-flex;align-items:center;gap:6px;height:36px;padding:0 12px;border-radius:10px;
 background:var(--brand);color:#fff;font-size:12.5px;font-weight:700;text-decoration:none;border:0}
.btn.ghost{background:#f1f5f9;color:#0f172a;border:1px solid var(--line)}
.nav{width:36px;height:36px;border-radius:10px;border:1px solid var(--line);background:#fff;color:#0f172a;
 font-size:18px;font-weight:800;line-height:1;cursor:pointer;padding:0;font-family:inherit}
.nav:active{background:#eef4f8}
.nav[disabled]{opacity:.35}
.occ{font-size:12px;font-weight:800;color:var(--accent);background:#0e749022;border-radius:999px;
 padding:4px 10px;white-space:nowrap;font-variant-numeric:tabular-nums}
.term{font-size:11.5px;font-weight:800;color:#6d28d9;background:#7c3aed1a;border-radius:999px;
 padding:4px 10px;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
main{padding:10px 12px 60px;max-width:780px;margin:0 auto}
.note{margin:0 0 10px;padding:10px 12px;border-radius:11px;font-size:12.5px;line-height:1.6;overflow-wrap:anywhere}
.note.warn{background:#fffbeb;color:#92400e;border:1px solid #fde68a}
.note.info{background:#eff6ff;color:#1e40af;border:1px solid #bfdbfe}
.note b{font-weight:800}
.ln{font-size:13.5px;line-height:1.65;white-space:pre-wrap;overflow-wrap:anywhere;word-break:break-word;
 padding:1px 0;unicode-bidi:plaintext;text-align:start}
.ln.gap{height:7px}
mark.hit{background:#fde68a;color:#111827;border-radius:3px;padding:0 2px;
 scroll-margin-top:110px;box-shadow:0 0 0 2px #fde68a}
mark.hit.cur{background:#f59e0b;box-shadow:0 0 0 2px #f59e0b}
.pg{margin:18px 0 0;font-size:11px;color:var(--muted);text-align:center}
/* dark (v61) */
html[data-theme="dark"]{--bg:#0d1420;--card:#141d2b;--fg:#e8eef6;--muted:#93a4b7;--line:#243246}
html[data-theme="dark"] .bar{background:#141d2b}
html[data-theme="dark"] .btn.ghost{background:#1b2637;color:#e8eef6}
html[data-theme="dark"] .nav{background:#1b2637;color:#e8eef6;border-color:#243246}
html[data-theme="dark"] .note.warn{background:#3a2a06;color:#fcd34d;border-color:#5a4109}
html[data-theme="dark"] .note.info{background:#0f2438;color:#93c5fd;border-color:#1e3a5f}
html[data-theme="dark"] mark.hit{background:#a16207;color:#fff7ed;box-shadow:0 0 0 2px #a16207}
html[data-theme="dark"] mark.hit.cur{background:#f59e0b;color:#1f2937}
"""

_PAGE_JS = """
(function(){
  var marks = [].slice.call(document.querySelectorAll("mark.hit"));
  var occEl = document.getElementById("occ");
  var prevEl = document.getElementById("prev");
  var nextEl = document.getElementById("next");
  var cur = 0;
  function paint(){
    if(!marks.length) return;
    for(var i=0;i<marks.length;i++){ marks[i].className = (i===cur ? "hit cur" : "hit"); }
    if(occEl) occEl.textContent = (cur+1) + "/" + marks.length;
    if(prevEl) prevEl.disabled = marks.length < 2;
    if(nextEl) nextEl.disabled = marks.length < 2;
  }
  function go(n){
    if(!marks.length) return;
    cur = ((n % marks.length) + marks.length) % marks.length;
    paint();
    try { marks[cur].scrollIntoView({block:"center"}); } catch(e) { marks[cur].scrollIntoView(); }
  }
  window.__hitGo = function(d){ go(cur + d); };
  if(marks.length){ paint(); setTimeout(function(){ go(0); }, 120); }
})();
"""


def _page_lines_html(text: str, spans: List[Tuple[int, int]]) -> Tuple[str, int]:
    """سطر بسطر، والـ spans مضوّي عليهم. يعيد (HTML، عدد الإبرازات)."""
    lines = str(text or "").split("\n")
    starts: List[int] = []
    cur = 0
    for ln in lines:
        starts.append(cur)
        cur += len(ln) + 1
    out: List[str] = []
    hit_no = 0
    for i, ln in enumerate(lines):
        ls = starts[i]
        le = ls + len(ln)
        if not ln.strip():
            out.append('<div class="ln gap"></div>')
            continue
        pieces: List[str] = []
        cursor = ls
        for s, e in spans:
            if e <= ls or s >= le:
                continue
            s2, e2 = max(s, ls), min(e, le)
            if s2 > cursor:
                pieces.append(esc(text[cursor:s2]))
            hit_no += 1
            pieces.append('<mark class="hit" id="h%d">%s</mark>' % (hit_no, esc(text[s2:e2])))
            cursor = e2
        if cursor < le:
            pieces.append(esc(text[cursor:le]))
        out.append('<div class="ln" dir="auto">' + "".join(pieces) + "</div>")
    return "".join(out), hit_no


def page_text_page(fid: str, page: int, term: str, info: Optional[Dict[str, Any]]) -> bytes:
    """صفحة نص الصفحة: الريفيرونس مضوّي، تمرير أوتوماتيك، وتنقّل بين التكرارات."""
    name = html.escape(str(_WEB_META.get("name") or "Catalogue"))
    meta = (info or {}).get("file") or {}
    title = str(meta.get("t") or "")
    path = str(meta.get("p") or "")
    text = str((info or {}).get("text") or "")
    pdf = _file_url(fid, title or "document", page)
    spans = _find_spans(text, term) if term else []
    body_html, hit_no = _page_lines_html(text, spans) if text else ("", 0)

    head = ("<header><h1>" + (esc(title) or t_html("pg_doc")) + "</h1><p>"
            + ((esc(path) + " · ") if path else "") + t_html("pg_page", n=page) + "</p></header>")

    img_url = "/p/%s/%d" % (fid, page)
    if term:
        img_url += "?q=" + quote(term, safe="")
    bar = ['<div class="bar">',
           '<a class="btn" href="' + esc(pdf) + '" target="_blank" rel="noopener noreferrer">PDF ↗</a>',
           '<a class="btn ghost" href="' + esc(img_url) + '" rel="nofollow">'
           + t_html("pg_image") + '</a>',
           '<button class="btn ghost" type="button" '
           'onclick="if(history.length>1){history.back()}else{location.href=\'/\'}">'
           + t_html("back") + '</button>']
    if term and hit_no:
        bar.append('<span class="sp"></span>')
        bar.append('<button class="nav" id="prev" type="button" onclick="__hitGo(-1)" aria-label="'
                   + t_html("pg_prev") + '">‹</button>')
        bar.append('<span class="occ" id="occ">1/' + str(hit_no) + '</span>')
        bar.append('<button class="nav" id="next" type="button" onclick="__hitGo(1)" aria-label="'
                   + t_html("pg_next") + '">›</button>')
    elif term:
        bar.append('<span class="sp"></span>')
    if term:
        bar.append('<span class="term" dir="auto">' + esc(term) + '</span>')
    bar.append('</div>')

    notes = []
    if info is None:
        notes.append('<div class="note warn">' + t_html("pg_not_indexed") + '</div>')
    elif not text.strip():
        notes.append('<div class="note warn">' + t_html("pg_no_text") + '</div>')
    elif term and not hit_no:
        notes.append('<div class="note warn">'
                     + t_html("pg_ref_absent", q=term) + '</div>')
    elif term and hit_no > 1:
        notes.append('<div class="note info">' + t_html("pg_occurrences", n=hit_no) + '</div>')

    page_html_str = (
        "<!DOCTYPE html><html lang=\"" + cur_lang() + "\" dir=\"" + lang_dir()
        + "\" data-theme=\"light\"><head><meta charset=\"utf-8\">"
        "<script>" + THEME_BOOT_JS + "</script>"
        "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">"
        "<meta name=\"theme-color\" content=\"#0b1220\"><meta name=\"robots\" content=\"noindex\">"
        "<title>" + (esc(title) or t_html("pg_doc")) + " · " + t_html("pg_page", n=page)
        + " · " + name + "</title>"
        "<style>" + _PAGE_CSS + UI_BAR_CSS + _VIEWER_BAR_CSS + "</style></head><body>"
        + head + "".join(bar) + ui_bar_html()
        + "<main>" + "".join(notes) + body_html
        + '<p class="pg">' + name + " · " + t_html("pg_page", n=page) + "</p></main>"
        "<script>" + _PAGE_JS + "</script>"
        "<script>" + ui_bar_js() + "</script></body></html>"
    )
    return page_html_str.encode("utf-8")


# ---------------------------------------------------------------------------
# v57: صفحة الكاتالوج بالتصويرة (الدياجرام) ماشي النص
#   /pg/<file_id>/<page>?q=<term>&sel=<n>&dpi=<dpi>&plain=1  ->  PNG
#   /p/<file_id>/<page>?q=<term>                            ->  صفحة العرض بالتصويرة
#   /p/<file_id>/<page>?q=<term>&view=text                  ->  العرض القديم (نص)
# PyMuPDF كيتحمّل بشكل متأخر (lazy): إلا ما كانش مثبت، الموقع كيكمل بالنص.
# ---------------------------------------------------------------------------
_VIEWER_BAR_CSS = (
    ".uibar{margin:8px 10px 4px}"
    "html[dir=\"rtl\"] .bar .term,html[dir=\"rtl\"] .zlab{direction:ltr}"
    "html[dir=\"rtl\"] .btn,html[dir=\"rtl\"] .nav{direction:ltr}"
)

PDF_MEM_BYTES = 40 * 1024 * 1024        # كاش الذاكرة للـ PDF
IMG_MEM_BYTES = 24 * 1024 * 1024        # كاش الذاكرة للتصاور المولّدة
PDF_DISK_BYTES = 192 * 1024 * 1024      # كاش القرص (كيبقى بين التشغيلات)
PDF_DISK_TTL = 12 * 3600                # 12 ساعة
PDF_DPI = 150
PDF_DPI_MIN = 72
PDF_DPI_MAX = 300
MAX_REF_RESULTS = 12                    # أقصى عدد نتائج لريفيرونس
PDF_CACHE_DIR = Path(_env("PDF_CACHE_DIR") or (BASE_DIR / "pdf_cache"))

_FITZ_STATE: Dict[str, Any] = {"tried": False, "mod": None, "err": ""}
_FITZ_LOCK = threading.Lock()

_PDF_CACHE_LOCK = threading.Lock()
_PDF_MEM: "OrderedDict[str, bytes]" = OrderedDict()
_PDF_MEM_SIZE = [0]
_IMG_MEM: "OrderedDict[str, bytes]" = OrderedDict()
_IMG_MEM_SIZE = [0]


def _fitz_mod() -> Any:
    """PyMuPDF إلا كان مثبت، None إلا ما كانش (التطبيق كيكمل بلا تصاور)."""
    with _FITZ_LOCK:
        if _FITZ_STATE["tried"]:
            return _FITZ_STATE["mod"]
        _FITZ_STATE["tried"] = True
        mod: Any = None
        try:
            import fitz as mod  # type: ignore[no-redef]
        except Exception:  # noqa: BLE001 - الاسم الجديد ديال PyMuPDF 1.24.3+
            try:
                import pymupdf as mod  # type: ignore[no-redef]
            except Exception as exc:  # noqa: BLE001
                _FITZ_STATE["err"] = "%s: %s" % (type(exc).__name__, str(exc)[:140])
                log.warning(
                    "PyMuPDF غير مثبت (%s) - صفحة الكاتالوج غادي تبقى نصية.", _FITZ_STATE["err"]
                )
                mod = None
        _FITZ_STATE["mod"] = mod
        if mod is not None:
            log.info("PyMuPDF جاهز: %s", str(getattr(mod, "__doc__", ""))[:60])
        return mod


def _lru_get(store: "OrderedDict[str, bytes]", size: List[int], key: str) -> Optional[bytes]:
    with _PDF_CACHE_LOCK:
        data = store.get(key)
        if data is not None:
            store.move_to_end(key)
        return data


def _lru_put(store: "OrderedDict[str, bytes]", size: List[int], key: str,
             data: bytes, cap: int) -> None:
    with _PDF_CACHE_LOCK:
        old = store.pop(key, None)
        if old is not None:
            size[0] -= len(old)
        store[key] = data
        size[0] += len(data)
        while size[0] > cap and store:
            _k, _v = store.popitem(last=False)
            size[0] -= len(_v)


def _pdf_disk_path(fid: str) -> Path:
    return PDF_CACHE_DIR / (re.sub(r"[^A-Za-z0-9_-]", "", str(fid)) + ".pdf")


def _pdf_disk_read(fid: str) -> Optional[bytes]:
    try:
        path = _pdf_disk_path(fid)
        if not path.is_file():
            return None
        if time.time() - path.stat().st_mtime > PDF_DISK_TTL:
            try:
                path.unlink()
            except OSError:
                pass
            return None
        return path.read_bytes()
    except OSError:
        return None


def _pdf_disk_write(fid: str, data: bytes) -> None:
    """كتابة ذرية + حذف الأقدم إلا فات الحد (الكاش ما كيعمّرش القرص)."""
    try:
        PDF_CACHE_DIR.mkdir(parents=True, exist_ok=True)
        path = _pdf_disk_path(fid)
        tmp = path.with_suffix(".pdf.tmp")
        tmp.write_bytes(data)
        os.replace(tmp, path)
        files = sorted(PDF_CACHE_DIR.glob("*.pdf"), key=lambda q: q.stat().st_mtime)
        total = sum(f.stat().st_size for f in files)
        for f in files:
            if total <= PDF_DISK_BYTES:
                break
            total -= f.stat().st_size
            try:
                f.unlink()
            except OSError:
                pass
    except OSError as exc:
        log.debug("كاش القرص ديال PDF ما كتبش (%s)", exc)


def _pdf_fetch(fid: str) -> Tuple[Optional[bytes], str]:
    """تنزيل الـ PDF من Drive: حساب الخدمة أولا، ومن بعد الرابط العمومي."""
    if _sa_on():
        data, err = _sa_fetch(fid, "pdf", MAX_FILE_BYTES)
        if data is not None:
            return data, ""
        log.warning("Drive SA: تعذر تحميل الـ PDF %s (%s) - سأستعمل التنزيل العمومي", fid, err)
    try:
        resp = requests.get(
            "https://drive.usercontent.google.com/download",
            params={"id": fid, "export": "download", "confirm": "t"},
            headers={"User-Agent": DRIVE_UA},
            stream=True,
            timeout=(15, 180),
        )
        resp.raise_for_status()
        buf = bytearray()
        for chunk in resp.iter_content(256 * 1024):
            if not chunk:
                continue
            buf.extend(chunk)
            if len(buf) > MAX_FILE_BYTES:
                return None, "too_big"
        if not buf:
            return None, "empty"
        return bytes(buf), ""
    except Exception as exc:  # noqa: BLE001 - الشبكة لا تُسقط الموقع
        return None, "%s: %s" % (type(exc).__name__, str(exc)[:100])


def pdf_bytes(fid: str) -> Tuple[Optional[bytes], str]:
    """بايتات الـ PDF: ذاكرة -> قرص -> Drive. (None، السبب) إلا فشل."""
    fid = str(fid or "")
    if not re.fullmatch(r"[A-Za-z0-9_-]{10,80}", fid):
        return None, "bad_id"
    data = _lru_get(_PDF_MEM, _PDF_MEM_SIZE, fid)
    if data is not None:
        return data, ""
    data = _pdf_disk_read(fid)
    if data is not None:
        _lru_put(_PDF_MEM, _PDF_MEM_SIZE, fid, data, PDF_MEM_BYTES)
        return data, ""
    data, err = _pdf_fetch(fid)
    if data is None:
        return None, err or "fetch_failed"
    _lru_put(_PDF_MEM, _PDF_MEM_SIZE, fid, data, PDF_MEM_BYTES)
    _pdf_disk_write(fid, data)
    return data, ""


def _pdf_doc(fid: str) -> Tuple[Any, Any, str]:
    """(fitz، مستند مفتوح، سبب الفشل). المستند كيتفتح لكل طلب: PyMuPDF ماشي thread-safe."""
    fitz = _fitz_mod()
    if fitz is None:
        return None, None, "no_fitz"
    data, err = pdf_bytes(fid)
    if data is None:
        return None, None, err or "no_pdf"
    try:
        doc = fitz.open(stream=data, filetype="pdf")
    except Exception as exc:  # noqa: BLE001
        return None, None, "open: %s" % str(exc)[:90]
    return fitz, doc, ""


def _rects_merge(rects: List[Tuple[float, float, float, float]],
                 pad: float = 1.5) -> List[Tuple[float, float, float, float]]:
    """توحيد المربعات المتقاطعة (الريفيرونس اللي تقطّع على جوج كلمات)."""
    out: List[Tuple[float, float, float, float]] = []
    for r in rects:
        x0, y0, x1, y1 = r[0] - pad, r[1] - pad, r[2] + pad, r[3] + pad
        merged = False
        for i, o in enumerate(out):
            if x0 <= o[2] and x1 >= o[0] and y0 <= o[3] and y1 >= o[1]:
                out[i] = (min(o[0], x0), min(o[1], y0), max(o[2], x1), max(o[3], y1))
                merged = True
                break
        if not merged:
            out.append((x0, y0, x1, y1))
    return out


def _pdf_ref_rects(page: Any, term: str, cap: int = 40) -> Tuple[List[Tuple[float, float, float, float]], str]:
    """مواضع الـ term فـ الصفحة (إحداثيات PDF). (rects، المصدر).

    exact   = search_for لقاه كيما هو
    compact = لقاه مضغوط (بلا نقط/شرطات/مسافات، حتى إلا كان متقطّع على جوج كلمات)
    parts   = غير أجزاء الريفيرونس
    none    = ما كاينش نص (PDF مسكانّي؟)
    """
    term = " ".join(str(term or "").split())
    if not term:
        return [], "none"
    try:
        rects = [(r.x0, r.y0, r.x1, r.y1) for r in page.search_for(term)]
    except Exception:  # noqa: BLE001
        rects = []
    if rects:
        return _rects_merge(rects)[:cap], "exact"
    key = _ref_key(term) or _COMPACT_RE.sub("", srch_norm(term))
    if key and len(key) >= 4:
        found: List[Tuple[float, float, float, float]] = []
        try:
            words = page.get_text("words")
        except Exception:  # noqa: BLE001
            words = []
        lines: Dict[Tuple[Any, Any], List[Any]] = {}
        for w in words:
            if len(w) < 8:
                continue
            lines.setdefault((w[5], w[6]), []).append(w)
        for ws in lines.values():
            ws.sort(key=lambda w: w[7])
            spans: List[Tuple[int, int, Any]] = []
            pieces: List[str] = []
            pos_c = 0
            for w in ws:
                comp = _COMPACT_RE.sub("", srch_norm(str(w[4])))
                if not comp:
                    continue
                spans.append((pos_c, pos_c + len(comp), w))
                pieces.append(comp)
                pos_c += len(comp)
            line_text = "".join(pieces)
            at = line_text.find(key)
            while at >= 0:
                end = at + len(key)
                sel = [w for (s, e, w) in spans if e > at and s < end]
                if sel:
                    found.append((min(w[0] for w in sel), min(w[1] for w in sel),
                                  max(w[2] for w in sel), max(w[3] for w in sel)))
                at = line_text.find(key, end)
                if len(found) >= cap:
                    break
            if len(found) >= cap:
                break
        if found:
            return _rects_merge(found)[:cap], "compact"
    parts = [t for t in _TERM_TOK.findall(srch_norm(term)) if len(t) >= 4][:6]
    found = []
    for part in parts:
        try:
            found.extend((r.x0, r.y0, r.x1, r.y1) for r in page.search_for(part))
        except Exception:  # noqa: BLE001
            continue
        if len(found) >= cap:
            break
    if found:
        return _rects_merge(found)[:cap], "parts"
    return [], "none"


_ICC_STATE: Dict[str, Any] = {"tried": False, "ok": False, "err": ""}
_ICC_LOCK = threading.Lock()


def _icc_on(fitz: Any) -> bool:
    """إدارة الألوان (ICC): كتخلي MuPDF يحوّل CMYK/ألوان الطباعة لـ sRGB صحيح.

    الاسم ديال الدالة كيتبدل بين نسخ PyMuPDF: set_icc(on) فـ 1.24،
    وset_icc(on, rgb.icc, cmyk.icc) فـ النسخ الجديدة. كنجربو بجوج ونرجعو
    False إلا ما كانش مدعوم فـ هاد البناء (الرسم كيكمل عادي).
    """
    with _ICC_LOCK:
        if _ICC_STATE["tried"]:
            return bool(_ICC_STATE["ok"])
        _ICC_STATE["tried"] = True
        setter = getattr(getattr(fitz, "TOOLS", None), "set_icc", None)
        ok = False
        err = "no set_icc"
        if setter is not None:
            try:
                setter(True)
                ok = True
                err = ""
            except Exception as exc:  # noqa: BLE001 - بناء بلا ICC
                err = "%s: %s" % (type(exc).__name__, str(exc)[:80])
        _ICC_STATE["ok"] = ok
        _ICC_STATE["err"] = err
        if ok:
            log.info("إدارة الألوان (ICC): مفعّلة")
        else:
            log.warning("إدارة الألوان (ICC) ما تفعّلتش (%s) - الرسم كيكمل بلاها.", err)
        return ok


def _page_pixmap(fitz: Any, page: Any, dpi: int) -> Any:
    """رسم الصفحة بـ sRGB بلا شفافية، مع إدارة الألوان إلا كانت متوفرة."""
    _icc_on(fitz)
    cs = getattr(fitz, "csRGB", None)
    pix = None
    if cs is not None:
        try:
            pix = page.get_pixmap(dpi=dpi, colorspace=cs, alpha=False)
        except Exception:  # noqa: BLE001 - نسخة قديمة بلا colorspace
            pix = None
    if pix is None:
        pix = page.get_pixmap(dpi=dpi)
    if int(getattr(pix, "n", 3) or 3) != 3:
        try:
            pix = fitz.Pixmap(cs or fitz.csRGB, pix)
        except Exception:  # noqa: BLE001
            pass
    return pix


def pdf_page_png(fid: str, page_no: int, term: str = "", sel: int = 0,
                 dpi: int = PDF_DPI, boxes: bool = True) -> Tuple[Optional[bytes], str]:
    """PNG ديال صفحة الـ PDF كيما هي، وفوقها المربعات (المختار بالبرتقالي)."""
    key = "img|c2|%s|%d|%d|%d|%s|%s" % (fid, page_no, dpi, 1 if boxes else 0, sel, term)
    data = _lru_get(_IMG_MEM, _IMG_MEM_SIZE, key)
    if data is not None:
        return data, ""
    fitz, doc, err = _pdf_doc(fid)
    if doc is None:
        return None, err
    try:
        if page_no < 1 or page_no > doc.page_count:
            return None, "page_out_of_range"
        page = doc[page_no - 1]
        if boxes and term:
            rects, _src = _pdf_ref_rects(page, term)
            total = len(rects)
            for i, r in enumerate(rects):
                cur = (i == (sel % total)) if total else False
                try:
                    page.draw_rect(
                        fitz.Rect(r[0], r[1], r[2], r[3]),
                        color=(0.90, 0.35, 0.02) if cur else (0.78, 0.60, 0.05),
                        fill=(1.0, 0.66, 0.10) if cur else (1.0, 0.92, 0.25),
                        fill_opacity=0.34 if cur else 0.24,
                        width=1.8 if cur else 0.9,
                    )
                except Exception:  # noqa: BLE001
                    continue
        pix = _page_pixmap(fitz, page, dpi)
        png = pix.tobytes("png")
        _lru_put(_IMG_MEM, _IMG_MEM_SIZE, key, png, IMG_MEM_BYTES)
        return png, ""
    except Exception as exc:  # noqa: BLE001 - الصفحة ما كتسقطش الموقع
        log.warning("تعذر رسم صفحة %s من %s: %s", page_no, fid, exc)
        return None, "render: %s" % str(exc)[:90]
    finally:
        try:
            doc.close()
        except Exception:  # noqa: BLE001
            pass


def pdf_page_view(fid: str, page_no: int, term: str = "") -> Dict[str, Any]:
    """بيانات صفحة العرض: مقاس الصفحة، المربعات بنسب مئوية، ومصدر التطابق."""
    out: Dict[str, Any] = {"ok": False, "w": 0.0, "h": 0.0, "rects": [], "source": "none",
                           "pages": 0, "err": ""}
    fitz, doc, err = _pdf_doc(fid)
    if doc is None:
        out["err"] = err
        return out
    try:
        out["pages"] = int(doc.page_count)
        if page_no < 1 or page_no > doc.page_count:
            out["err"] = "page_out_of_range"
            return out
        page = doc[page_no - 1]
        w = float(page.rect.width) or 1.0
        h = float(page.rect.height) or 1.0
        rects, src = _pdf_ref_rects(page, term) if term else ([], "none")
        out.update({
            "ok": True, "w": w, "h": h, "source": src,
            "rects": [[max(0.0, r[0] / w), max(0.0, r[1] / h),
                       min(1.0, r[2] / w), min(1.0, r[3] / h)] for r in rects],
        })
        return out
    finally:
        try:
            doc.close()
        except Exception:  # noqa: BLE001
            pass


def _page_fp(fid: str, page: Any) -> str:
    """بصمة نص الصفحة: باش نفس الكاتالوج المرفوع عدة مرات يتجمع فـ نتيجة وحدة."""
    info = page_hit(fid, page)
    text = " ".join(str((info or {}).get("text") or "").split())
    if len(text) < 40:
        return ""
    comp = _COMPACT_RE.sub("", srch_norm(text))[:6000]
    return hashlib.sha1(comp.encode("utf-8", "ignore")).hexdigest()


def _dedupe_ref(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """نتائج الريفيرونس: نفس الصفحة ونفس نصها = نسخة من نفس الكاتالوج."""
    out: List[Dict[str, Any]] = []
    seen: Dict[Tuple[Any, ...], Dict[str, Any]] = {}
    for it in items:
        page = it.get("page")
        fp = _page_fp(str(it.get("id") or ""), page)
        key: Tuple[Any, ...] = (page, fp) if fp else (_title_key(it.get("title")), page)
        first = seen.get(key)
        if first is None:
            it["copies"] = 1
            seen[key] = it
            out.append(it)
        else:
            first["copies"] = int(first.get("copies") or 1) + 1
    return out


_IMG_CSS = """
:root{--bg:#e9edf2;--fg:#0f172a;--line:#e2e8f0;--brand:#0b1220;--accent:#c2410c;
 color-scheme:only light}
*{box-sizing:border-box}
html,body{height:100%;margin:0;padding:0}
body{display:flex;flex-direction:column;background:var(--bg);color:var(--fg);
 font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;
 line-height:1.4;-webkit-text-size-adjust:100%}
header{flex:0 0 auto;background:var(--brand);color:#fff;
 padding:calc(9px + env(safe-area-inset-top)) 12px 9px}
header h1{margin:0;font-size:14px;font-weight:700;line-height:1.3;overflow-wrap:anywhere}
header p{margin:2px 0 0;font-size:11px;color:#9fb3c8;overflow-wrap:anywhere}
.bar{flex:0 0 auto;display:flex;align-items:center;gap:6px;flex-wrap:wrap;
 background:#fff;border-bottom:1px solid var(--line);padding:7px 10px;z-index:5}
.bar .sp{flex:1 1 auto}
.btn{display:inline-flex;align-items:center;gap:5px;height:34px;padding:0 11px;border-radius:9px;
 background:var(--brand);color:#fff;font-size:12px;font-weight:700;text-decoration:none;border:0;
 font-family:inherit;white-space:nowrap}
.btn.ghost{background:#f1f5f9;color:#0f172a;border:1px solid var(--line)}
.btn.mini{height:30px;padding:0 9px;font-size:11.5px}
.nav{width:34px;height:34px;border-radius:9px;border:1px solid var(--line);background:#fff;
 color:#0f172a;font-size:17px;font-weight:800;line-height:1;cursor:pointer;padding:0;font-family:inherit}
.nav:active{background:#eef4f8}
.nav[disabled]{opacity:.35}
.occ{font-size:12px;font-weight:800;color:var(--accent);background:#ffedd5;border-radius:999px;
 padding:4px 10px;white-space:nowrap;font-variant-numeric:tabular-nums}
.zgrp{display:inline-flex;align-items:center;gap:4px;flex:0 0 auto;white-space:nowrap}
.zlab{font-size:12px;font-weight:800;color:#334155;min-width:44px;text-align:center;
 font-variant-numeric:tabular-nums}
.term{font-size:11px;font-weight:800;color:#6d28d9;background:#7c3aed1a;border-radius:999px;
 padding:4px 9px;max-width:34vw;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
#stage{flex:1 1 auto;position:relative;overflow:auto;-webkit-overflow-scrolling:touch;
 padding:8px;text-align:center;background:#dfe4ea;overscroll-behavior:contain;touch-action:none}
#paper{position:relative;display:inline-block;width:100%;margin:0 auto;line-height:0;
 vertical-align:top;touch-action:none;-webkit-user-select:none;user-select:none;
 -webkit-touch-callout:none;-webkit-tap-highlight-color:transparent}
#paper img{width:100%;height:auto;display:block;background:#fff;border-radius:3px;touch-action:none;
 box-shadow:0 2px 16px #0f172a26;forced-color-adjust:none;-webkit-user-drag:none}
.box{position:absolute;border:2px solid #b45309;background:#fde04759;border-radius:2px;
 pointer-events:none;box-shadow:0 0 0 1px #fff8}
.box.cur{border-color:#ea580c;background:#fb923c8c;box-shadow:0 0 0 3px #ea580c55}
.note{flex:0 0 auto;margin:0;padding:9px 12px;font-size:12.5px;line-height:1.55;
 overflow-wrap:anywhere;text-align:start;border-left:0;border-right:0}
.note.warn{background:#fffbeb;color:#92400e;border-top:1px solid #fde68a;border-bottom:1px solid #fde68a}
.note.info{background:#eff6ff;color:#1e40af;border-top:1px solid #bfdbfe;border-bottom:1px solid #bfdbfe}
.note b{font-weight:800}
.load{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;
 font-size:13px;color:#475569;background:#dfe4ea}
/* dark (v61) */
html[data-theme="dark"] body{background:#0d1420;color:#e8eef6}
html[data-theme="dark"] header{background:#0b1220}
html[data-theme="dark"] .bar{background:#141d2b;border-color:#243246}
html[data-theme="dark"] .btn.ghost{background:#1b2637;color:#e8eef6;border-color:#243246}
html[data-theme="dark"] .nav{background:#1b2637;color:#e8eef6;border-color:#243246}
html[data-theme="dark"] .zlab{color:#cbd5e1}
html[data-theme="dark"] #stage{background:#0a1018}
html[data-theme="dark"] .note.warn{background:#3a2a06;color:#fcd34d;border-color:#5a4109}
html[data-theme="dark"] .note.info{background:#0f2438;color:#93c5fd;border-color:#1e3a5f}
html[data-theme="dark"] .occ{background:#7c2d12;color:#fed7aa}
html[data-theme="dark"] .load{background:#0a1018;color:#94a3b8}
"""

_IMG_JS = """
(function(){
  var RECTS = __RECTS__, SEL = __SEL__, Z0 = __ZOOM__;
  var paper = document.getElementById("paper");
  var stage = document.getElementById("stage");
  var img = document.getElementById("img");
  var occ = document.getElementById("occ");
  var zlab = document.getElementById("zlab");
  var zin = document.getElementById("zin");
  var zout = document.getElementById("zout");
  var STEPS = [100,130,170,220,280,360,450,560];
  var boxes = [], idx = 0, zoom = Z0 || 100;
  for (var i = 0; i < RECTS.length; i++){
    var r = RECTS[i], d = document.createElement("div");
    d.className = "box";
    d.style.left = (r[0] * 100) + "%";
    d.style.top = (r[1] * 100) + "%";
    d.style.width = ((r[2] - r[0]) * 100) + "%";
    d.style.height = ((r[3] - r[1]) * 100) + "%";
    paper.appendChild(d);
    boxes.push(d);
  }
  if (boxes.length){ idx = ((SEL % boxes.length) + boxes.length) % boxes.length; }
  function paint(){
    for (var i = 0; i < boxes.length; i++){
      boxes[i].className = (i === idx ? "box cur" : "box");
    }
    if (occ){ occ.textContent = boxes.length ? ((idx + 1) + "/" + boxes.length) : "0/0"; }
  }
  function center(where){
    if (!boxes.length) { return; }
    var b = boxes[idx];
    var x = paper.offsetLeft + b.offsetLeft + b.offsetWidth / 2;
    var y = paper.offsetTop + b.offsetTop + b.offsetHeight / 2;
    var left = Math.max(0, x - stage.clientWidth / 2);
    var top = Math.max(0, y - stage.clientHeight / 2);
    try { stage.scrollTo({left: left, top: top, behavior: where === "smooth" ? "smooth" : "auto"}); }
    catch (e) { stage.scrollLeft = left; stage.scrollTop = top; }
  }
  var MINZ = 60, MAXZ = 560;
  function maxZoom(){
    var cap = MAXZ;
    try {
      var cur = paper.offsetWidth || 0;
      var base = (cur && zoom) ? (cur * 100 / zoom) : (stage.clientWidth || 1);
      var nat = (img && img.naturalWidth) ? img.naturalWidth : 0;
      if (nat && base){ cap = Math.min(MAXZ, Math.round(nat / base * 100)); }
    } catch (e) {}
    return Math.max(150, cap);
  }
  function setZoom(z, keep){
    var hi = maxZoom();
    zoom = Math.max(MINZ, Math.min(hi, Math.round(z)));
    paper.style.width = zoom + "%";
    if (zlab){ zlab.textContent = zoom + "%"; }
    if (zin){ zin.disabled = zoom >= hi; }
    if (zout){ zout.disabled = zoom <= MINZ; }
    if (keep){ center("auto"); }
  }
  function anchorZoom(z, fx, fy){
    var before = paper.getBoundingClientRect();
    var px = before.width ? (fx - before.left) / before.width : 0.5;
    var py = before.height ? (fy - before.top) / before.height : 0.5;
    setZoom(z, false);
    var after = paper.getBoundingClientRect();
    stage.scrollLeft += (after.left + px * after.width) - fx;
    stage.scrollTop += (after.top + py * after.height) - fy;
  }
  window.__hitGo = function(d){
    if (!boxes.length) { return; }
    idx = ((idx + d) % boxes.length + boxes.length) % boxes.length;
    paint(); center("smooth");
  };
  window.__zoom = function(d){
    var next = zoom;
    for (var i = 0; i < STEPS.length; i++){
      if (d > 0 && STEPS[i] > zoom + 4){ next = STEPS[i]; break; }
    }
    if (d < 0){
      next = 60;
      for (var j = STEPS.length - 1; j >= 0; j--){
        if (STEPS[j] < zoom - 4){ next = STEPS[j]; break; }
      }
    }
    setZoom(next, true);
  };
  window.__fit = function(){ setZoom(100, true); };

  // v59: زووم بالإصبع (جوج صباع) + ضغطة مزدوجة، وسحب بإصبع وحدة
  var pinch = null, panning = false, panStart = null, lastTap = 0, tapX = 0, tapY = 0;
  function tdist(t){
    var dx = t[0].clientX - t[1].clientX, dy = t[0].clientY - t[1].clientY;
    return Math.sqrt(dx * dx + dy * dy) || 1;
  }
  try { stage.style.touchAction = "none"; } catch (e) {}
  // v60: منع الـ WebView من أكل حركة جوج صباع قبل ما توصل للـ JS
  try {
    ["gesturestart","gesturechange","gestureend"].forEach(function(n){
      document.addEventListener(n, function(e){ e.preventDefault(); }, {passive:false});
    });
  } catch (e) {}
  try {
    var _pv = document.querySelector('meta[name="viewport"]');
    if (_pv){ _pv.setAttribute("content", "width=device-width, initial-scale=1, minimum-scale=0.4, maximum-scale=6, user-scalable=yes, viewport-fit=cover"); }
  } catch (e) {}
  stage.addEventListener("touchstart", function(e){
    var t = e.touches;
    if (t.length >= 2){
      e.preventDefault();
      pinch = {d: tdist(t), z: zoom};
      panning = false; panStart = null; lastTap = 0;
      return;
    }
    if (t.length === 1){
      var now = Date.now(), x = t[0].clientX, y = t[0].clientY;
      if (now - lastTap < 320 && Math.abs(x - tapX) < 30 && Math.abs(y - tapY) < 30){
        e.preventDefault();
        lastTap = 0; panning = false; panStart = null;
        anchorZoom(zoom > 150 ? 100 : Math.min(maxZoom(), 300), x, y);
        return;
      }
      lastTap = now; tapX = x; tapY = y;
      panning = true; panStart = {x: x, y: y};
    }
  }, {passive: false});
  stage.addEventListener("touchmove", function(e){
    var t = e.touches;
    if (t.length >= 2 && pinch){
      e.preventDefault();
      anchorZoom(pinch.z * (tdist(t) / pinch.d),
                 (t[0].clientX + t[1].clientX) / 2, (t[0].clientY + t[1].clientY) / 2);
      return;
    }
    if (t.length === 1 && panning && panStart){
      e.preventDefault();
      stage.scrollLeft -= (t[0].clientX - panStart.x);
      stage.scrollTop -= (t[0].clientY - panStart.y);
      panStart = {x: t[0].clientX, y: t[0].clientY};
    }
  }, {passive: false});
  stage.addEventListener("touchend", function(e){
    if (e.touches.length < 2){ pinch = null; }
    if (e.touches.length === 0){ panning = false; panStart = null; }
    else { panning = false; panStart = null; }
  }, {passive: false});
  stage.addEventListener("touchcancel", function(){
    pinch = null; panning = false; panStart = null;
  });

  // v59: زر PDF كيحل الصفحة فـ تاب جديد، وإلا منعو النوافذ (WebView) كيمشي نفس الصفحة
  var pdflink = document.getElementById("pdflink");
  if (pdflink){
    pdflink.addEventListener("click", function(ev){
      var href = pdflink.href, w = null;
      ev.preventDefault();
      try { w = window.open(href, "_blank"); } catch (e) { w = null; }
      if (w){ try { w.opener = null; } catch (e) {} return; }
      setTimeout(function(){ if (!document.hidden){ location.href = href; } }, 120);
    });
  }
  if (img){
    img.addEventListener("error", function(){
      if (document.getElementById("imgerr")) { return; }
      var n = document.createElement("div");
      n.id = "imgerr";
      n.className = "note warn";
      n.textContent = "\u062a\u0639\u0630\u0631 \u062a\u062d\u0645\u064a\u0644 \u062a\u0635\u0648\u064a\u0631\u0629 \u0627\u0644\u0635\u0641\u062d\u0629. \u0627\u0633\u062a\u0639\u0645\u0644 \u0632\u0631 PDF \u2197";
      var host = document.getElementById("stage");
      if (host && host.parentNode){ host.parentNode.insertBefore(n, host); }
    });
  }
  if (img && !img.complete){
    img.addEventListener("load", function(){ setZoom(zoom, false); center("auto"); });
  } else {
    setZoom(zoom, false); center("auto");
  }
  paint();
  if (boxes.length){ setTimeout(function(){ center("auto"); }, 80); }
})();
"""


def page_image_page(fid: str, page: int, term: str, info: Optional[Dict[str, Any]],
                    sel: int = 0, zoom: int = 100) -> bytes:
    """صفحة العرض: تصويرة الـ PDF، الريفيرونس عليه مربعات، زووم وتنقّل."""
    name = html.escape(str(_WEB_META.get("name") or "Catalogue"))
    meta = (info or {}).get("file") or {}
    title = str(meta.get("t") or "")
    path = str(meta.get("p") or "")
    view = pdf_page_view(fid, page, term)
    if not view.get("ok"):
        return page_text_page(fid, page, term, info)
    pdf = _file_url(fid, title or "document", page)
    query: List[str] = []
    if term:
        query.append("q=" + quote(term, safe=""))
    query.append("view=text")
    text_url = "/p/%s/%d?%s" % (fid, page, "&".join(query))
    img_src = "/pg/%s/%d?dpi=%d&plain=1&cv=2" % (fid, page, PDF_DPI)
    if term:
        img_src += "&q=" + quote(term, safe="")
    rects = view.get("rects") or []
    src = str(view.get("source") or "none")
    sel = max(0, min(int(sel or 0), max(0, len(rects) - 1)))
    zoom = max(60, min(560, int(zoom or 100)))

    head = ("<header><h1>" + (esc(title) or t_html("pg_doc")) + "</h1><p>"
            + ((esc(path) + " · ") if path else "") + t_html("pg_page", n=page)
            + " / " + str(view.get("pages") or "") + "</p></header>")

    bar = ['<div class="bar">',
           '<a class="btn" id="pdflink" href="' + esc(pdf) + '" target="_blank" rel="noopener noreferrer">PDF ↗</a>',
           '<a class="btn ghost mini" href="' + esc(text_url) + '" rel="nofollow">'
           + t_html("pg_text") + '</a>',
           '<button class="btn ghost mini" type="button" '
           'onclick="if(history.length>1){history.back()}else{location.href=\'/\'}">'
           + t_html("back") + '</button>']
    if term:
        bar.append('<span class="term" dir="auto">' + esc(term) + '</span>')
    bar.append('<span class="sp"></span>')
    if rects:
        if len(rects) > 1:
            bar.append('<button class="nav" type="button" onclick="__hitGo(-1)" aria-label="'
                       + t_html("pg_prev") + '">‹</button>')
        bar.append('<span class="occ" id="occ">1/' + str(len(rects)) + '</span>')
        if len(rects) > 1:
            bar.append('<button class="nav" type="button" onclick="__hitGo(1)" aria-label="'
                       + t_html("pg_next") + '">›</button>')
    bar.append('<span class="zgrp">')
    bar.append('<button class="nav" type="button" onclick="__zoom(-1)" aria-label="'
               + t_html("pg_zoom_out") + '">−</button>')
    bar.append('<span class="zlab" id="zlab">' + str(zoom) + '%</span>')
    bar.append('<button class="nav" type="button" onclick="__zoom(1)" aria-label="'
               + t_html("pg_zoom_in") + '">+</button>')
    bar.append('</span></div>')

    notes: List[str] = []
    if term and src == "none":
        notes.append('<div class="note warn">'
                     + t_html("pg_ref_absent", q=term) + " "
                     + t_html("pg_diagram") + '</div>')
    elif term and src == "parts":
        notes.append('<div class="note info">' + t_html("pg_ref_partial") + '</div>')
    elif term and len(rects) > 1:
        notes.append('<div class="note info">' + t_html("pg_occurrences", n=len(rects))
                     + '</div>')

    js = (_IMG_JS
          .replace("__RECTS__", json.dumps([[round(float(v), 5) for v in r] for r in rects]))
          .replace("__SEL__", str(sel))
          .replace("__ZOOM__", str(zoom)))

    body = (
        "<!DOCTYPE html><html lang=\"" + cur_lang() + "\" dir=\"" + lang_dir()
        + "\" data-theme=\"light\"><head><meta charset=\"utf-8\">"
        "<script>" + THEME_BOOT_JS + "</script>"
        "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, "
        "maximum-scale=5, user-scalable=yes, viewport-fit=cover\">"
        "<meta name=\"theme-color\" content=\"#0b1220\"><meta name=\"robots\" content=\"noindex\">"
        "<meta name=\"color-scheme\" content=\"only light\">"
        "<title>" + (esc(title) or t_html("pg_doc")) + " · " + t_html("pg_page", n=page)
        + " · " + name + "</title>"
        "<style>" + _IMG_CSS + UI_BAR_CSS + _VIEWER_BAR_CSS + "</style></head><body>"
        + head + "".join(bar) + ui_bar_html()
        + "".join(notes)
        + '<div id="stage">'
        + '<div id="paper"><img id="img" src="' + esc(img_src)
        + '" alt="' + t_html("pg_page", n=page) + '" decoding="async"></div></div>'
        + "<script>" + js + "</script>"
        "<script>" + ui_bar_js() + "</script></body></html>"
    )
    return body.encode("utf-8")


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

    def _send_drive_file(self, path: str, send_body: bool, sess: Optional[Dict[str, Any]] = None,
                         hidden: Optional[set] = None) -> None:
        """يمرّر الملف من Drive عبر نطاقنا بالتدفق: بلا شاشة اختيار حساب وبلا انتظار طويل."""
        rest = path[len("/f/"):]
        parts = rest.split("/", 1)
        fid = parts[0].strip()
        fname = unquote(parts[1]) if len(parts) > 1 else "document"
        fname = " ".join(fname.split())[:120] or "document"
        if not re.fullmatch(r"[A-Za-z0-9_-]{10,80}", fid):
            self._send(b"bad id", "text/plain; charset=utf-8", send_body, cache="no-store", status=400)
            return
        if hidden and fid in hidden:
            self._send(b"forbidden", "text/plain; charset=utf-8", send_body, cache="no-store", status=403)
            return
        allowed = sess_allowed(sess)
        if allowed is not None:
            section = file_section(fid)
            if section is None:
                log.warning("صلاحيات: قسم الملف %s ما معروفش - سمحت (fail open).", fid)
            elif not _section_ok(section, allowed):
                self._send(b"forbidden", "text/plain; charset=utf-8", send_body, cache="no-store", status=403)
                return
        with _DRIVE_LOCK:
            known_ext = _DRIVE_FILES.get(fid)
        if _sa_on() and not _in_catalogue(fid):
            self._send(b"not found", "text/plain; charset=utf-8", send_body, cache="no-store", status=404)
            return
        try:
            if _sa_on():
                try:
                    upstream = _sa_download(fid, (known_ext or "").strip().lower())
                except Exception as exc:  # noqa: BLE001
                    log.warning("Drive SA: تعذر تنزيل %s (%s) - سأستعمل التنزيل العمومي", fid, exc)
                    upstream = requests.get(
                        "https://drive.usercontent.google.com/download",
                        params={"id": fid, "export": "download"},
                        headers={"User-Agent": DRIVE_UA},
                        stream=True,
                        timeout=(15, 180),
                    )
                    upstream.raise_for_status()
            else:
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
        if ext in ("", "file"):
            ext = fname.rsplit(".", 1)[-1].lower() if "." in fname else ""
        up_ct = (upstream.headers.get("Content-Type") or "").split(";")[0].strip().lower()
        if ext in ("", "file") and up_ct:
            ext = _CT_EXT.get(up_ct, "")
        if ext and ext != "file" and not fname.lower().endswith("." + ext):
            fname = fname + "." + ext
        inline_ok = ext in _INLINE_EXT
        ctype = _EXT_CT.get(ext) or (up_ct if up_ct and "octet-stream" not in up_ct else "") or "application/octet-stream"

        ascii_name = re.sub(r"[^A-Za-z0-9._ -]", "_", fname) or "document"
        if ext == "svg":
            try:
                raw = b"".join(c for c in upstream.iter_content(256 * 1024) if c)
            except Exception:  # noqa: BLE001
                raw = b""
            finally:
                try:
                    upstream.close()
                except Exception:  # noqa: BLE001
                    pass
            raw = _rewrite_svg_links(raw, fid)
            raw = _svg_fit(raw)
            if "raw=1" not in (self.path or ""):
                body = _svg_wrapper(ascii_name, raw)
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                if send_body:
                    self.wfile.write(body)
                return
            self.send_response(200)
            self.send_header("Content-Type", "image/svg+xml; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.send_header("Content-Disposition", 'inline; filename="%s"' % ascii_name)
            self.send_header("Cache-Control", "public, max-age=300")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.end_headers()
            if send_body:
                self.wfile.write(raw)
            return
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

    def _send_page_text(self, path: str, query: Dict[str, List[str]], send_body: bool,
                        sess: Optional[Dict[str, Any]], admin: bool,
                        hidden: Optional[set]) -> None:
        """v56: /p/<file_id>/<page>?q=<term> - نص الصفحة والريفيرونس مضوّي.

        نفس صلاحيات البحث: الملف المخفي ممنوع (المدير كيشوفو)، وقسم الملف
        كيتحقق منو بنفس _section_ok ديال /f/. ما كاين حتى استخراج جديد:
        النص هو نفس اللي فـ فهرس البحث.
        """
        rest = path[len("/p/"):]
        parts = rest.split("/", 1)
        fid = unquote(parts[0]).strip()
        raw_page = unquote(parts[1]).strip() if len(parts) > 1 else ""
        term = " ".join((query.get("q") or [""])[0].split())[:120]
        # v57: العرض الافتراضي تصويرة (الدياجرام)، و view=text كيرجع للنص القديم
        want_text = (query.get("view") or [""])[0].strip().lower() in ("text", "txt", "1")
        try:
            sel = int((query.get("i") or ["0"])[0])
        except ValueError:
            sel = 0
        try:
            zoom = int((query.get("z") or ["100"])[0])
        except ValueError:
            zoom = 100
        if not re.fullmatch(r"[A-Za-z0-9_-]{10,80}", fid) or not raw_page.isdigit():
            self._send(b"bad page", "text/plain; charset=utf-8", send_body, cache="no-store", status=400)
            return
        page = max(1, int(raw_page))
        if hidden and fid in hidden:
            self._send(forbidden_page("Ce fichier est masqué."), "text/html; charset=utf-8",
                       send_body, cache="no-store", status=403)
            return
        allowed = sess_allowed(sess)
        if allowed is not None:
            section = file_section(fid)
            if section is None:
                log.warning("صلاحيات: قسم الملف %s ما معروفش - سمحت (fail open).", fid)
            elif not _section_ok(section, allowed):
                self._send(forbidden_page("Cette section ne vous est pas ouverte."),
                           "text/html; charset=utf-8", send_body, cache="no-store", status=403)
                return
        if _sa_on() and not _in_catalogue(fid):
            self._send(b"not found", "text/plain; charset=utf-8", send_body, cache="no-store", status=404)
            return
        info = page_hit(fid, page)
        if want_text:
            body = page_text_page(fid, page, term, info)
        else:
            body = page_image_page(fid, page, term, info, sel, zoom)
        self._send(body, "text/html; charset=utf-8", send_body, cache="no-store")

    def _send_pdf_png(self, path: str, query: Dict[str, List[str]], send_body: bool,
                      sess: Optional[Dict[str, Any]], admin: bool,
                      hidden: Optional[set]) -> None:
        """v57: /pg/<file_id>/<page>?q=<term>&sel=<n>&dpi=<dpi>&plain=1 - PNG ديال الصفحة.

        نفس صلاحيات /p/: الملف المخفي ممنوع (المدير كيشوفو)، وقسم الملف كيتحقق بنفس
        _section_ok. المربعات كتترسم فوق الصفحة إلا كان q؛ plain=1 كيرجع الصفحة خالية
        (هي اللي كتستعملها صفحة العرض، والمربعات كتزاد فوقها فـ HTML باش التنقّل يبقى فوري).
        """
        rest = path[len("/pg/"):]
        parts = rest.split("/", 1)
        fid = unquote(parts[0]).strip()
        raw_page = unquote(parts[1]).strip() if len(parts) > 1 else ""
        term = " ".join((query.get("q") or [""])[0].split())[:120]
        plain = (query.get("plain") or [""])[0].strip().lower() in ("1", "true", "yes", "on")
        try:
            sel = int((query.get("sel") or ["0"])[0])
        except ValueError:
            sel = 0
        try:
            dpi = int((query.get("dpi") or [str(PDF_DPI)])[0])
        except ValueError:
            dpi = PDF_DPI
        dpi = max(PDF_DPI_MIN, min(PDF_DPI_MAX, dpi))
        if not re.fullmatch(r"[A-Za-z0-9_-]{10,80}", fid) or not raw_page.isdigit():
            self._send(b"bad page", "text/plain; charset=utf-8", send_body, cache="no-store", status=400)
            return
        page = max(1, int(raw_page))
        if hidden and fid in hidden:
            self._send(b"forbidden", "text/plain; charset=utf-8", send_body, cache="no-store", status=403)
            return
        allowed = sess_allowed(sess)
        if allowed is not None:
            section = file_section(fid)
            if section is None:
                log.warning("صلاحيات: قسم الملف %s ما معروفش - سمحت (fail open).", fid)
            elif not _section_ok(section, allowed):
                self._send(b"forbidden", "text/plain; charset=utf-8", send_body, cache="no-store", status=403)
                return
        if _sa_on() and not _in_catalogue(fid):
            self._send(b"not found", "text/plain; charset=utf-8", send_body, cache="no-store", status=404)
            return
        png, err = pdf_page_png(fid, page, "" if plain else term, sel, dpi, boxes=not plain)
        if png is None:
            log.warning("تعذر PNG ديال %s صفحة %s: %s", fid, page, err)
            self._send(b"unavailable", "text/plain; charset=utf-8", send_body,
                       cache="no-store", status=502)
            return
        self._send(png, "image/png", send_body, cache="private, max-age=900")

    # ---- v37: الدخول والخروج والجلسة -----------------------------------
    def do_POST(self) -> None:  # noqa: N802
        set_lang(_cookies(self).get(LANG_COOKIE, ""))
        path = urlsplit(self.path).path or "/"
        if path == "/login":
            self._handle_login()
            return
        if path == "/staff/hide":
            self._handle_hide()
            return
        if path in ("/staff/add", "/staff/code", "/staff/remove", "/staff/sections"):
            self._handle_staff(path)
            return
        if path == "/me/code":
            self._handle_me()
            return
        if path == "/downtime/plan":
            self._handle_plan()
            return
        if path == "/api/photo":
            # v58: البحث بالتصويرة
            self._handle_photo()
            return
        self.close_connection = True
        self._send(
            b'{"error":"not found"}',
            "application/json; charset=utf-8",
            True,
            cache="no-store",
            status=404,
        )

    def _form(self) -> Dict[str, str]:
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > 8192:
            return {}
        try:
            raw = self.rfile.read(length)
        except Exception:  # noqa: BLE001
            return {}
        parsed = parse_qs(raw.decode("utf-8", "replace"))
        return {key: (vals[0] if vals else "") for key, vals in parsed.items()}

    def _same_origin(self) -> bool:
        origin = (self.headers.get("Origin") or "").strip()
        # v40: بعض التطبيقات (WebView) كتصيفط Origin: null فـ POST، وكان كيرجع 403
        # "Accès refusé". الكوكي SameSite=Lax كافي ضد CSRF، إذن null = بحال بلا Origin.
        if not origin or origin.lower() == "null":
            return True
        host = (self.headers.get("Host") or "").strip()
        try:
            return urlsplit(origin).netloc.lower() == host.lower()
        except Exception:  # noqa: BLE001
            return False

    def _form_all(self) -> Dict[str, List[str]]:
        """v42: فورم بصناديق متعددة (sections): نفس القيم بزاف."""
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > 32768:
            return {}
        try:
            raw = self.rfile.read(length)
        except Exception:  # noqa: BLE001
            return {}
        return parse_qs(raw.decode("utf-8", "replace"))

    def _handle_staff(self, path: str) -> None:
        sess = session_of(self)
        if not (sess and sess.get("admin")) or not self._same_origin():
            self._send(
                forbidden_page(t("denied_admin")),
                "text/html; charset=utf-8",
                True,
                cache="no-store",
                status=403,
            )
            return
        form = self._form_all()

        def one(key: str) -> str:
            return (form.get(key) or [""])[0]

        def picked() -> Optional[List[str]]:
            """v43: الأقسام الفردية كتربح. «all» غير ملي ما كاين حتى قسم فردي."""
            keys = form.get("s") or []
            if keys:
                return keys
            if form.get("all"):
                return None
            return []

        if path == "/staff/add":
            err = users_add(one("name"), one("code"), bool(form.get("admin")), picked())
            msg = err or "added"
        elif path == "/staff/code":
            err = users_set_code(one("name"), one("code"))
            msg = err or "code"
        elif path == "/staff/sections":
            err = users_set_sections(one("name"), picked())
            msg = err or "sections"
        else:
            err = users_remove(one("name"))
            msg = err or "removed"
        self._redirect("/staff?m=" + quote(msg, safe=""))

    def _handle_hide(self) -> None:
        """v44: خبي/بين ملف. المدير وحدو. JSON للواجهة، وإلا رد على /staff."""
        sess = session_of(self)
        if not (sess and sess.get("admin")) or not self._same_origin():
            self._send(
                forbidden_page(t("denied_admin")),
                "text/html; charset=utf-8",
                True,
                cache="no-store",
                status=403,
            )
            return
        form = self._form_all()

        def one(key: str) -> str:
            return (form.get(key) or [""])[0]

        act = one("act")
        err = hidden_set(one("id"), act != "show", one("title"), one("path"))
        if form.get("json"):
            body = json.dumps({"ok": not err, "hidden": act != "show", "error": err},
                              ensure_ascii=False).encode("utf-8")
            self._send(body, "application/json; charset=utf-8", True, cache="no-store")
            return
        msg = err or ("shown" if act == "show" else "hidden")
        self._redirect("/staff?m=" + quote(msg, safe=""))

    def _handle_me(self) -> None:
        """v38: الكود ديالي. الاسم دائما من الجلسة - لا يمكن بدل كود شي حد آخر."""
        sess = session_of(self)
        if not sess or not self._same_origin():
            self._send(
                forbidden_page("Connectez-vous d'abord."),
                "text/html; charset=utf-8",
                True,
                cache="no-store",
                status=403,
            )
            return
        form = self._form()
        if form.get("new1", "") != form.get("new2", ""):
            self._redirect("/me?m=emismatch")
            return
        err = users_change_own_code(sess["name"], form.get("current", ""), form.get("new1", ""))
        self._redirect("/me?m=" + quote(err or "code", safe=""))

    def _handle_plan(self) -> None:
        """v54: تسجيل سطر واحد من Plan d'action (نفس بوابة /downtime: SEC_DT)."""
        sess = session_of(self)
        if not (sess and can_use(sess, SEC_DT)) or not self._same_origin():
            self._send(
                forbidden_page(t("denied_admin")),
                "text/html; charset=utf-8",
                True,
                cache="no-store",
                status=403,
            )
            return
        form = self._form()
        kind = (form.get("t") or "").strip().lower()
        err = plan_action_save(kind, form.get("k") or "", form)
        self._redirect("/downtime?pm=" + quote(err or "ok", safe="")
                       + "&pt=" + quote(kind, safe="") + "#plan")

    def _handle_photo(self) -> None:
        """v58: POST /api/photo - البحث بالتصويرة (نفس صلاحية البحث SEC_SEARCH).

        body = التصويرة الخام (image/*)، ?machine=<اسم الماكينة> للخطوة الثانية.
        التصويرة فـ الذاكرة غير: ما كتكتبش فـ القرص وما كتتسجلش، وكتتمحى من بعد الرد.
        """
        sess = session_of(self)
        if not can_use(sess, SEC_SEARCH) or not self._same_origin():
            self.close_connection = True
            self._send(b'{"ok":false,"error":"forbidden"}', "application/json; charset=utf-8",
                       True, cache="no-store", status=403)
            return
        try:
            query = parse_qs(urlsplit(self.path).query)
            machine = " ".join((query.get("machine") or [""])[0].split())[:80]
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            self.close_connection = True
            self._send(b'{"ok":false,"error":"empty"}', "application/json; charset=utf-8",
                       True, cache="no-store", status=400)
            return
        ctype = (self.headers.get("Content-Type") or "").split(";")[0].strip().lower()
        if length <= 0:
            self.close_connection = True
            self._send(b'{"ok":false,"error":"empty"}', "application/json; charset=utf-8",
                       True, cache="no-store", status=400)
            return
        if length > PHOTO_MAX_BYTES:
            # ما كنقراوش الجسم: خاصنا نسدو الاتصال باش ما يبقاش فـ الـ socket
            self.close_connection = True
            self._send(json.dumps({"ok": False, "error": "too_big", "max": PHOTO_MAX_BYTES}).encode("utf-8"),
                       "application/json; charset=utf-8", True, cache="no-store", status=413)
            return
        if ctype and not ctype.startswith("image/"):
            self.close_connection = True
            self._send(b'{"ok":false,"error":"bad_type"}', "application/json; charset=utf-8",
                       True, cache="no-store", status=415)
            return
        try:
            img = self.rfile.read(length)
        except Exception:  # noqa: BLE001
            self.close_connection = True
            self._send(b'{"ok":false,"error":"empty"}', "application/json; charset=utf-8",
                       True, cache="no-store", status=400)
            return
        sniffed = _photo_sniff(img)
        if not sniffed:
            self._send(b'{"ok":false,"error":"bad_image"}', "application/json; charset=utf-8",
                       True, cache="no-store", status=415)
            return
        admin = sess_is_admin(sess)
        payload = photo_payload(img, sniffed, sess_allowed(sess),
                                None if admin else hidden_ids(), admin, machine)
        del img  # ما كتخزنش: كتتمحى من الذاكرة دغيا
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self._send(body, "application/json; charset=utf-8", True, cache="no-store")

    def _handle_login(self) -> None:
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > 8192:
            self.close_connection = True
            self._redirect("/login?e=1")
            return
        try:
            raw = self.rfile.read(length)
        except Exception:  # noqa: BLE001
            self._redirect("/login?e=1")
            return
        form = parse_qs(raw.decode("utf-8", "replace"))
        name = (form.get("name") or [""])[0].strip()
        code = (form.get("code") or [""])[0].strip()
        nxt = (form.get("next") or ["/"])[0].strip()
        if not (nxt.startswith("/") and not nxt.startswith("//")):
            nxt = "/"
        if not auth_enabled():
            self._redirect("/")
            return
        ip = self.client_address[0] if self.client_address else ""
        if login_throttled(ip):
            self._redirect("/login?e=2")
            return
        user = find_user(name, code)
        if not user:
            note_login_failure(ip)
            log.info("login refusé (nom ou code incorrect)")
            self._redirect("/login?e=1&n=" + quote(name[:40], safe=""))
            return
        clear_login_failures(ip)
        token = make_session(user)
        log.info("login ok: %s%s", user["name"], " (admin)" if user["admin"] else "")
        self._redirect(nxt, cookie=session_cookie(self, token))

    def _redirect(self, location: str, cookie: str = "") -> None:
        self.send_response(303)
        self.send_header("Location", location)
        if cookie:
            self.send_header("Set-Cookie", cookie)
        self.send_header("Content-Length", "0")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Referrer-Policy", "no-referrer")
        self.end_headers()

    def _hist_note(self, path: str, sess: Optional[Dict[str, Any]]) -> None:
        """v62: كنسجلو الملف/الصفحة اللي حل المستعمل. أي خطأ كيتجاهل."""
        try:
            if not sess:
                return
            if path.startswith("/p/"):
                rest = path[len("/p/"):].split("/")
                fid = (rest[0] if rest else "").strip()
                if not re.fullmatch(r"[A-Za-z0-9_-]{10,80}", fid):
                    return
                try:
                    page = int(rest[1]) if len(rest) > 1 else 1
                except ValueError:
                    page = 1
                info = page_hit(fid, page) or {}
                meta = info.get("file") or {}
                hist_add(sess, "f", fid=fid, title=str(meta.get("t") or ""),
                         where=str(meta.get("p") or ""), page=page)
            elif path.startswith("/f/"):
                rest = path[len("/f/"):].split("/", 1)
                fid = (rest[0] if rest else "").strip()
                if not re.fullmatch(r"[A-Za-z0-9_-]{10,80}", fid):
                    return
                name = unquote(rest[1]) if len(rest) > 1 else ""
                hist_add(sess, "f", fid=fid, title=name, where="", page=0)
        except Exception:  # noqa: BLE001 - السجل ما كيسقطش الصفحة
            log.debug("سجل: تعذر التسجيل", exc_info=True)

    def _respond(self, send_body: bool) -> None:
        try:
            set_lang(_cookies(self).get(LANG_COOKIE, ""))
            parts = urlsplit(self.path)
            path = parts.path or "/"
            query = parse_qs(parts.query)
            sess = session_of(self)
            allowed = sess_allowed(sess)
            admin = sess_is_admin(sess)
            hidden = hidden_ids()

            # ---- البوابة: كل شيء خلف الدخول ما عدا صفحة الدخول والملفات التقنية
            if auth_enabled() and path not in PUBLIC_PATHS and not sess:
                if path.startswith("/api/"):
                    self._send(
                        b'{"error":"unauthorized"}',
                        "application/json; charset=utf-8",
                        send_body,
                        cache="no-store",
                        status=401,
                    )
                    return
                nxt = path + (("?" + parts.query) if parts.query else "")
                self._redirect("/login?next=" + quote(nxt, safe=""))
                return

            if path == "/login":
                if sess:
                    self._redirect("/")
                    return
                self._send(
                    login_page(
                        (query.get("e") or [""])[0],
                        (query.get("n") or [""])[0],
                        (query.get("next") or ["/"])[0],
                    ),
                    "text/html; charset=utf-8",
                    send_body,
                    cache="no-store",
                )
                return
            if path == "/logout":
                drop_session(sess)
                self._redirect("/login", cookie=clear_cookie(self))
                return
            if path == "/staff":
                if not (sess and sess.get("admin")):
                    self._send(
                        forbidden_page(t("denied_admin")),
                        "text/html; charset=utf-8",
                        send_body,
                        cache="no-store",
                        status=403,
                    )
                    return
                self._send(
                    staff_page(sess, (query.get("m") or [""])[0]),
                    "text/html; charset=utf-8",
                    send_body,
                    cache="no-store",
                )
                return
            if path == "/online":
                if not (sess and sess.get("admin")):
                    self._send(
                        forbidden_page(t("denied_admin")),
                        "text/html; charset=utf-8",
                        send_body,
                        cache="no-store",
                        status=403,
                    )
                    return
                self._send(online_page(sess), "text/html; charset=utf-8", send_body, cache="no-store")
                return
            if path == "/prevention":
                # v50: المدير دائما، وأي واحد عندو قسم Prévention. الباقي: نفس الرفض بحال /staff.
                if not (sess and can_use(sess, SEC_PREV)):
                    self._send(
                        forbidden_page(t("denied_admin")),
                        "text/html; charset=utf-8",
                        send_body,
                        cache="no-store",
                        status=403,
                    )
                    return
                self._send(
                    prevention_page(sess, (query.get("w") or [""])[0]),
                    "text/html; charset=utf-8",
                    send_body,
                    cache="no-store",
                )
                return
            if path == "/downtime":
                # v53: المدير دائما، وأي واحد عندو قسم Down time. الباقي: نفس الرفض بحال /staff.
                if not (sess and can_use(sess, SEC_DT)):
                    self._send(
                        forbidden_page(t("denied_admin")),
                        "text/html; charset=utf-8",
                        send_body,
                        cache="no-store",
                        status=403,
                    )
                    return
                self._send(
                    downtime_page(sess, (query.get("pm") or [""])[0], (query.get("pt") or [""])[0]),
                    "text/html; charset=utf-8",
                    send_body,
                    cache="no-store",
                )
                return
            if path == "/downtime/plan":
                # v54: ورقة الطباعة/PDF ديال Plan d'action - نفس بوابة /downtime.
                if not (sess and can_use(sess, SEC_DT)):
                    self._send(
                        forbidden_page(t("denied_admin")),
                        "text/html; charset=utf-8",
                        send_body,
                        cache="no-store",
                        status=403,
                    )
                    return
                self._send(
                    plan_sheet_page(sess),
                    "text/html; charset=utf-8",
                    send_body,
                    cache="no-store",
                )
                return
            if path == "/me":
                if not sess:
                    self._redirect("/login")
                    return
                self._send(
                    me_page(sess, (query.get("m") or [""])[0]),
                    "text/html; charset=utf-8",
                    send_body,
                    cache="no-store",
                )
                return

            if path in ("/", "/index.html", "/catalog", "/catalog/"):
                self._send(page_html(sess, path), "text/html; charset=utf-8", send_body, cache="no-cache")
            elif path.startswith("/pg/"):
                # v57: تصويرة صفحة الـ PDF (الدياجرام) مع مربعات الريفيرونس
                self._send_pdf_png(path, query, send_body, sess, admin, None if admin else hidden)
            elif path.startswith("/p/"):
                # v57: صفحة العرض بالتصويرة (view=text = النص القديم)
                self._hist_note(path, sess)
                self._send_page_text(path, query, send_body, sess, admin, None if admin else hidden)
            elif path.startswith("/f/"):
                self._hist_note(path, sess)
                self._send_drive_file(path, send_body, sess, None if admin else hidden)
            elif path == "/.well-known/assetlinks.json":
                self._send(ASSETLINKS_JSON.encode("utf-8"), "application/json", send_body, cache="public, max-age=3600")
            elif path == "/api/seal":
                if not can_use(sess, SEC_SEAL):
                    self._send(b'{"error":"forbidden"}', "application/json; charset=utf-8", send_body, cache="no-store", status=403)
                    return
                self._send(_SEAL_BODY, "application/json; charset=utf-8", send_body, cache="public, max-age=600")
            elif path.startswith("/img/seal/"):
                key = path.rsplit("/", 1)[-1].split(".")[0]
                b64 = _SEAL_IMGS.get(key)
                if not b64:
                    self.send_error(404)
                    return
                self._send(base64.b64decode(b64), "image/png", send_body, cache="public, max-age=604800")
            elif path == "/api/applicateurs":
                if not can_use(sess, SEC_APPS):
                    self._send(b'{"error":"forbidden"}', "application/json; charset=utf-8", send_body, cache="no-store", status=403)
                    return
                self._send(_APPS_BODY, "application/json; charset=utf-8", send_body, cache="public, max-age=600")
            elif path == "/api/search":
                q = (query.get("q") or [""])[0]
                try:
                    limit = int((query.get("limit") or ["20"])[0])
                except ValueError:
                    limit = 20
                if can_use(sess, SEC_SEARCH):
                    hist_add(sess, "q", text=q)
                body = json.dumps(search_payload(q, limit, allowed, hidden, admin),
                                  ensure_ascii=False).encode("utf-8")
                self._send(body, "application/json; charset=utf-8", send_body, cache="no-store")
            elif path == "/api/ask":
                if not can_use(sess, SEC_SEARCH):
                    self._send(b'{"ok":false,"error":"forbidden"}', "application/json; charset=utf-8", send_body, cache="no-store", status=403)
                    return
                q = (query.get("q") or [""])[0]
                hist_add(sess, "q", text=q)
                body = json.dumps(ask_payload(q, allowed, None if admin else hidden),
                                  ensure_ascii=False).encode("utf-8")
                self._send(body, "application/json; charset=utf-8", send_body, cache="no-store")
            elif path == "/api/history":
                if not sess:
                    self._send(b'{"ok":false,"error":"unauthorized"}',
                               "application/json; charset=utf-8", send_body, cache="no-store",
                               status=401)
                    return
                items = hist_for(sess)
                body = json.dumps({"ok": True, "items": items}, ensure_ascii=False).encode("utf-8")
                self._send(body, "application/json; charset=utf-8", send_body, cache="no-store")
            elif path == "/api/stock":
                if not can_use(sess, SEC_STOCK):
                    self._send(b'{"error":"forbidden"}', "application/json; charset=utf-8", send_body, cache="no-store", status=403)
                    return
                rows = stock_rows()
                body = json.dumps({"count": len(rows), "rows": rows}, ensure_ascii=False).encode("utf-8")
                self._send(body, "application/json; charset=utf-8", send_body, cache="no-store")
            elif path == "/api/list":
                folder_id = (query.get("id") or [""])[0].strip() or DRIVE_ROOT_ID
                if not _listing_allowed(folder_id, allowed):
                    self._send(b'{"error":"forbidden"}', "application/json; charset=utf-8", send_body, cache="no-store", status=403)
                    return
                if _sa_on() and not _in_catalogue(folder_id):
                    self._send(b'{"error":"forbidden"}', "application/json; charset=utf-8", send_body, cache="no-store", status=403)
                    return
                try:
                    payload = drive_children(folder_id)
                except PermissionError:
                    self._send(b'{"error":"forbidden"}', "application/json; charset=utf-8", send_body, cache="no-store", status=403)
                    return
                except Exception as exc:  # noqa: BLE001
                    log.warning("Drive: تعذر تحضير المجلد %s: %s", folder_id, exc)
                    self._send(b'{"error":"unavailable"}', "application/json; charset=utf-8", send_body, cache="no-store", status=502)
                    return
                body = json.dumps(filter_listing(payload, folder_id, allowed, hidden, admin),
                                  ensure_ascii=False).encode("utf-8")
                self._send(body, "application/json; charset=utf-8", send_body, cache="no-store")
            elif path == "/api/catalog":
                body = json.dumps(filter_catalog(catalog_payload(), allowed), ensure_ascii=False).encode("utf-8")
                self._send(body, "application/json; charset=utf-8", send_body, cache="no-store")
            elif path == "/api/support":
                is_open, start, end, now_local = support_window()
                body = json.dumps(
                    {
                        "open": is_open,
                        "url": support_link(sess, (query.get("p") or ["/"])[0]),
                        "hours_html": support_hours_html(),
                        "now": now_local,
                        "tz": SUPPORT_TZ,
                    },
                    ensure_ascii=False,
                ).encode("utf-8")
                self._send(body, "application/json; charset=utf-8", send_body, cache="no-store")
            elif path == "/api/whoami":
                body = json.dumps(
                    {
                        "auth": auth_enabled(),
                        "name": (sess or {}).get("name", ""),
                        "admin": bool((sess or {}).get("admin")),
                        "sections": allowed,
                    },
                    ensure_ascii=False,
                ).encode("utf-8")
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
            elif path == "/diag-" + _DIAG_TOKEN:
                self._send(diag_report().encode("utf-8"), "application/json; charset=utf-8", send_body, cache="no-store")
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
    users_boot()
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
    search_warmup()
    _WEB_META["server"] = server
    log.info("كتالوج الويب يعمل على 0.0.0.0:%s (خيط مستقل - البوت غير متأثر).", port)
    if auth_enabled():
        log.info("تسجيل الدخول مفعّل: %d مستخدم (المصدر: %s).", len(users_list()), users_source())
    else:
        log.warning("تسجيل الدخول غير مفعّل: الكتالوج مفتوح. زيد USERS_JSON أو ADMIN_CODE.")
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
            start_web_server()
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
