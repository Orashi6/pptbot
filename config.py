import hashlib
import logging
import os
import re
from dataclasses import dataclass
from typing import Dict, List, Optional, Set, Tuple

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
logger = logging.getLogger("ppt_bot")

RGB = Tuple[int, int, int]


def _parse_int_env(name: str, default: int) -> int:
    raw = os.getenv(name, "").strip()
    try:
        return int(raw) if raw else default
    except ValueError:
        logger.warning("Noto'g'ri %s=%r, standart qiymat (%d) ishlatiladi.", name, raw, default)
        return default


def _parse_api_keys() -> List[str]:
    """API_KEYS (vergul/nuqta-vergul/yangi qator bilan) va GEMINI_API_KEY ni yig'adi."""
    raw_sources = [
        os.getenv("API_KEYS", ""),
        os.getenv("GEMINI_API_KEY", ""),
    ]
    placeholders = {"YOUR_GEMINI_API_KEY", "YORU API KEYS", "YOUR_API_KEYS", ""}
    keys: List[str] = []
    seen: Set[str] = set()

    for raw in raw_sources:
        for item in re.split(r"[,;\n\r\s]+", raw.strip()):
            cleaned = item.strip().strip("'\"")
            if not cleaned or cleaned in placeholders or cleaned.upper().startswith("YOUR_"):
                continue
            if cleaned not in seen:
                seen.add(cleaned)
                keys.append(cleaned)
    return keys


def _parse_models() -> List[str]:
    default_models = [
        "gemini-3.5-flash-lite",
        "gemini-3.8-flash",
        "gemini-3.7-flash",
        "gemini-3.6-flash",
    ]
    raw = os.getenv("GEMINI_MODELS", "").strip()
    if not raw:
        return default_models
    parsed = [m.strip() for m in raw.split(",") if m.strip()]
    return parsed or default_models


# ==============================================================================
# ASOSIY SOZLAMALAR (ENVIRONMENT VARIABLES)
# ==============================================================================
BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
GEMINI_API_KEYS = _parse_api_keys()
GEMINI_MODELS = _parse_models()
GEMINI_IMAGE_MODEL = os.getenv("GEMINI_IMAGE_MODEL", "gemini-3.1-flash-image").strip()
GEMINI_TIMEOUT_SEC = _parse_int_env("GEMINI_TIMEOUT_SEC", 35)

# Zaxira AI provayderlar (Gemini band/503 bo'lganda avtomatik ishga tushadi)
GROQ_API_KEY = os.getenv("GROQ_API_KEY", "").strip()
GROQ_MODEL = os.getenv("GROQ_MODEL", "llama-3.3-70b-versatile").strip()
OPENROUTER_API_KEY = os.getenv("OPENROUTER_API_KEY", "").strip()
OPENROUTER_MODEL = os.getenv("OPENROUTER_MODEL", "meta-llama/llama-3.3-70b-instruct:free").strip()

# Rasm manbalari
PIXABAY_API_KEY = os.getenv("PIXABAY_API_KEY", "").strip()
PEXELS_API_KEY = os.getenv("PEXELS_API_KEY", "").strip()

# Baza va admin
DATABASE_URL = os.getenv("DATABASE_URL", "").strip()
ADMIN_ID = _parse_int_env("ADMIN_ID", 705345765)
GIFT_BOT_USERNAME = os.getenv("GIFT_BOT_USERNAME", "giftolishbot").lstrip("@").strip()
USE_CUSTOM_TEMPLATES = os.getenv("USE_CUSTOM_TEMPLATES", "false").strip().lower() == "true"

# Limitlar va RAM/navbat himoyasi
WEEKLY_FREE_LIMIT = _parse_int_env("WEEKLY_FREE_LIMIT", 3)
FREE_MAX_SLIDES = _parse_int_env("FREE_MAX_SLIDES", 10)
PRO_MAX_SLIDES = _parse_int_env("PRO_MAX_SLIDES", 20)
MIN_SLIDES = 3
MAX_CONCURRENT_BUILDS = max(1, _parse_int_env("MAX_CONCURRENT_BUILDS", 2))
PORT = _parse_int_env("PORT", 8080)

# Webhook sozlamalari (Render'da RENDER_EXTERNAL_URL avtomatik mavjud bo'ladi)
_explicit_webhook = os.getenv("WEBHOOK_URL", "").strip().rstrip("/")
_render_external_url = os.getenv("RENDER_EXTERNAL_URL", "").strip().rstrip("/")
USE_WEBHOOK_MODE = os.getenv("USE_WEBHOOK", "auto").strip().lower()  # "auto" | "true" | "false"
WEBHOOK_BASE_URL = _explicit_webhook or _render_external_url
WEBHOOK_SECRET = os.getenv("WEBHOOK_SECRET", "").strip() or (
    hashlib.sha256(f"pptbot:{BOT_TOKEN}".encode()).hexdigest()[:32] if BOT_TOKEN else "pptbot_secret"
)
WEBHOOK_PATH = f"/webhook/{WEBHOOK_SECRET}"


def should_use_webhook() -> bool:
    if USE_WEBHOOK_MODE == "false":
        return False
    if USE_WEBHOOK_MODE == "true":
        return bool(WEBHOOK_BASE_URL)
    # "auto": Render yoki WEBHOOK_URL mavjud bo'lsa avtomatik Webhook ishlaydi
    return bool(WEBHOOK_BASE_URL and WEBHOOK_BASE_URL.startswith("https://"))


# ==============================================================================
# TUGMA MATNLARI
# ==============================================================================
BTN_CREATE_PRES = "📊 Prezentatsiya yaratish"
BTN_PROFILE = "👤 Profil"
BTN_PRO = "⭐ PRO obuna"
BTN_HELP = "❓ Yordam"
BTN_CANCEL = "❌ Bekor qilish"

# ==============================================================================
# DIZAYN SHABLONLARI, RANG MATEMATIKASI, TILLAR VA USLUBLAR
# ==============================================================================
@dataclass(frozen=True)
class ThemePalette:
    label: str
    template_path: str
    bg_cover: RGB
    bg_slide: RGB
    header_bg: RGB
    header_text: RGB
    card_bg: RGB
    card_border: RGB
    primary: RGB
    secondary: RGB
    badge_text: RGB
    cover_title: RGB
    cover_subtitle: RGB
    body_text: RGB
    muted_text: RGB
    font_name: str = "DejaVu Sans"


THEMES: Dict[str, ThemePalette] = {
    "dark": ThemePalette(
        label="🌙 Dark Modern",
        template_path="templates/template_dark.pptx",
        bg_cover=(11, 17, 32),
        bg_slide=(15, 23, 42),
        header_bg=(22, 33, 58),
        header_text=(248, 250, 252),
        card_bg=(30, 41, 59),
        card_border=(56, 189, 248),
        primary=(56, 189, 248),
        secondary=(129, 140, 248),
        badge_text=(11, 17, 32),
        cover_title=(248, 250, 252),
        cover_subtitle=(186, 204, 226),
        body_text=(226, 232, 240),
        muted_text=(148, 163, 184),
    ),
    "business": ThemePalette(
        label="💼 Business",
        template_path="templates/template_business.pptx",
        bg_cover=(23, 37, 84),
        bg_slide=(232, 238, 246),
        header_bg=(30, 58, 138),
        header_text=(255, 255, 255),
        card_bg=(255, 255, 255),
        card_border=(191, 207, 228),
        primary=(30, 58, 138),
        secondary=(217, 119, 6),
        badge_text=(255, 255, 255),
        cover_title=(255, 255, 255),
        cover_subtitle=(219, 234, 254),
        body_text=(30, 41, 59),
        muted_text=(71, 85, 105),
    ),
    "minimal": ThemePalette(
        label="⚪ Minimalist",
        template_path="templates/template_minimal.pptx",
        bg_cover=(24, 24, 37),
        bg_slide=(241, 245, 249),
        header_bg=(255, 255, 255),
        header_text=(15, 23, 42),
        card_bg=(255, 255, 255),
        card_border=(203, 213, 225),
        primary=(79, 70, 229),
        secondary=(14, 165, 233),
        badge_text=(255, 255, 255),
        cover_title=(255, 255, 255),
        cover_subtitle=(203, 213, 225),
        body_text=(30, 41, 59),
        muted_text=(100, 116, 139),
    ),
    "academic": ThemePalette(
        label="🌿 Akademik",
        template_path="templates/template_academic.pptx",
        bg_cover=(20, 83, 45),
        bg_slide=(236, 244, 238),
        header_bg=(20, 83, 45),
        header_text=(255, 255, 255),
        card_bg=(255, 255, 255),
        card_border=(187, 222, 198),
        primary=(21, 128, 61),
        secondary=(202, 138, 4),
        badge_text=(255, 255, 255),
        cover_title=(255, 255, 255),
        cover_subtitle=(220, 252, 231),
        body_text=(28, 39, 51),
        muted_text=(75, 99, 85),
    ),
    "creative": ThemePalette(
        label="🚀 Kreativ Tech",
        template_path="templates/template_creative.pptx",
        bg_cover=(38, 13, 82),
        bg_slide=(26, 16, 61),
        header_bg=(46, 23, 102),
        header_text=(255, 255, 255),
        card_bg=(42, 27, 94),
        card_border=(168, 85, 247),
        primary=(168, 85, 247),
        secondary=(236, 72, 153),
        badge_text=(255, 255, 255),
        cover_title=(255, 255, 255),
        cover_subtitle=(233, 213, 255),
        body_text=(243, 232, 255),
        muted_text=(196, 181, 253),
    ),
}

LANGUAGES = {
    "uz": (
        "🇺🇿 O'zbek tili",
        "O'zbek tilida (lotin alifbosida, ravon va savodli)",
        "Xulosa va asosiy fikrlar",
        "E'tiboringiz uchun rahmat!",
    ),
    "ru": (
        "🇷🇺 Русский язык",
        "На русском языке (грамотно и структурированно)",
        "Выводы и ключевые итоги",
        "Спасибо за внимание!",
    ),
    "en": (
        "🇬🇧 English",
        "In English (clear, natural, and professional)",
        "Key Takeaways & Conclusion",
        "Thank you for your attention!",
    ),
}

STYLES = {
    "academic": ("🎓 Akademik / Ilmiy", "Ilmiy, tizimli, dalillar va aniq ta'riflarga tayangan uslubda"),
    "business": ("💼 Biznes / Rasmiy", "Rasmiy biznes uslubida, natijaga yo'naltirilgan, aniq metrika va amaliy fikrlar bilan"),
    "creative": ("🎨 Kreativ / Qiziqarli", "Qiziqarli, zamonaviy, jonli misollar va esda qolarli iboralar bilan"),
    "simple": ("⚡ Oddiy / Tushunarli", "Sodda, ravon va har qanday tinglovchi oson tushunadigan uslubda"),
}

LAYOUT_LABELS = {
    "image_text": "🖼 Rasmli",
    "two_columns": "⚖️ 2 ustun",
    "stats_cards": "📊 Statistika",
    "timeline": "🪜 Bosqichlar",
}


def _parse_hex_rgb(hex_str: str, fallback: RGB) -> RGB:
    cleaned = (hex_str or "").strip().lstrip("#")
    if len(cleaned) == 3:
        cleaned = "".join(c * 2 for c in cleaned)
    if re.fullmatch(r"[0-9a-fA-F]{6}", cleaned):
        return (int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))
    return fallback


def _luminance(rgb: RGB) -> float:
    return 0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]


def _mix_rgb(c1: RGB, c2: RGB, weight_c1: float) -> RGB:
    w = max(0.0, min(1.0, weight_c1))
    return (
        int(round(c1[0] * w + c2[0] * (1.0 - w))),
        int(round(c1[1] * w + c2[1] * (1.0 - w))),
        int(round(c1[2] * w + c2[2] * (1.0 - w))),
    )


def _contrast_text_on(bg: RGB) -> RGB:
    return (15, 23, 42) if _luminance(bg) > 155 else (255, 255, 255)


def build_theme_from_ai(ai_theme) -> ThemePalette:
    """AI tanlagan ranglarni kontrast va o'qilish qulayligi bo'yicha mukammallashtiradi."""
    if ai_theme is None:
        return THEMES["business"]

    mood = (getattr(ai_theme, "mood", None) or "light").strip().lower()
    is_dark = mood == "dark"

    raw_cover = _parse_hex_rgb(getattr(ai_theme, "bg_cover_hex", ""), (23, 37, 84) if not is_dark else (15, 23, 42))
    raw_primary = _parse_hex_rgb(getattr(ai_theme, "primary_hex", ""), (37, 99, 235))
    raw_secondary = _parse_hex_rgb(getattr(ai_theme, "secondary_hex", ""), (245, 158, 11))

    bg_cover = _mix_rgb(raw_cover, (10, 14, 26), 0.55) if _luminance(raw_cover) > 115 else raw_cover

    theme_name = (getattr(ai_theme, "theme_name", None) or "AI Avto-dizayn").strip()[:32]
    mood_badge = "To'q" if is_dark else "Yorug'"
    label = f"🤖 {theme_name} ({mood_badge})"

    if is_dark:
        primary = _mix_rgb(raw_primary, (255, 255, 255), 0.72) if _luminance(raw_primary) < 95 else raw_primary
        secondary = _mix_rgb(raw_secondary, (255, 255, 255), 0.75) if _luminance(raw_secondary) < 105 else raw_secondary
        bg_slide = _mix_rgb(bg_cover, (12, 16, 28), 0.45)
        header_bg = _mix_rgb(bg_cover, primary, 0.82)
        card_bg = _mix_rgb(bg_slide, (255, 255, 255), 0.90)
        card_border = _mix_rgb(primary, card_bg, 0.55)
        return ThemePalette(
            label=label,
            template_path="",
            bg_cover=bg_cover,
            bg_slide=bg_slide,
            header_bg=header_bg,
            header_text=(248, 250, 252),
            card_bg=card_bg,
            card_border=card_border,
            primary=primary,
            secondary=secondary,
            badge_text=_contrast_text_on(primary),
            cover_title=(248, 250, 252),
            cover_subtitle=(203, 213, 225),
            body_text=(232, 238, 246),
            muted_text=(156, 173, 196),
        )
    else:
        primary = _mix_rgb(raw_primary, (15, 23, 42), 0.75) if _luminance(raw_primary) > 165 else raw_primary
        secondary = _mix_rgb(raw_secondary, (20, 20, 30), 0.80) if _luminance(raw_secondary) > 195 else raw_secondary
        bg_slide = _mix_rgb(primary, (248, 250, 252), 0.10)
        header_bg = bg_cover
        card_bg = (255, 255, 255)
        card_border = _mix_rgb(primary, (226, 232, 240), 0.30)
        return ThemePalette(
            label=label,
            template_path="",
            bg_cover=bg_cover,
            bg_slide=bg_slide,
            header_bg=header_bg,
            header_text=_contrast_text_on(header_bg),
            card_bg=card_bg,
            card_border=card_border,
            primary=primary,
            secondary=secondary,
            badge_text=_contrast_text_on(primary),
            cover_title=(255, 255, 255),
            cover_subtitle=_mix_rgb(secondary, (235, 242, 252), 0.18),
            body_text=(28, 37, 50),
            muted_text=(82, 98, 118),
        )
