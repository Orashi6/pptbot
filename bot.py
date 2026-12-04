import asyncio
import html
import io
import os
import signal
import tempfile
import time
import uuid
from collections import OrderedDict
from dataclasses import dataclass
from typing import List, Optional, Set, Tuple

from aiogram import Bot, Dispatcher, F, Router
from aiogram.enums import ParseMode
from aiogram.filters import Command, CommandStart, StateFilter
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    BotCommand,
    CallbackQuery,
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)
from aiogram.webhook.aiohttp_server import SimpleRequestHandler, setup_application
from aiohttp import web
from google.genai import errors

from ai_service import (
    GeminiOverloadedError,
    extract_text_from_bytes,
    generate_presentation_content,
)
from config import (
    ADMIN_ID,
    BOT_TOKEN,
    BTN_CANCEL,
    BTN_CREATE_PRES,
    BTN_HELP,
    BTN_PRO,
    BTN_PROFILE,
    FREE_MAX_SLIDES,
    GEMINI_API_KEYS,
    GEMINI_MODELS,
    GIFT_BOT_USERNAME,
    GROQ_API_KEY,
    LANGUAGES,
    LAYOUT_LABELS,
    MAX_CONCURRENT_BUILDS,
    MIN_SLIDES,
    OPENROUTER_API_KEY,
    PEXELS_API_KEY,
    PIXABAY_API_KEY,
    PORT,
    PRO_MAX_SLIDES,
    STYLES,
    THEMES,
    ThemePalette,
    WEBHOOK_BASE_URL,
    WEBHOOK_PATH,
    WEBHOOK_SECRET,
    WEEKLY_FREE_LIMIT,
    build_theme_from_ai,
    logger,
    should_use_webhook,
)
from db import (
    check_and_get_user,
    close_db,
    get_admin_analytics,
    get_all_user_ids,
    get_ppt_pro_price,
    get_user_by_id,
    give_pro,
    increment_usage,
    init_db,
    log_generation,
    remove_pro,
    set_ppt_pro_price,
    user_max_slides,
)
from image_service import (
    close_http_session,
    fetch_all_slide_images,
    get_http_session,
    get_image_cache_size,
)
from keyboards import (
    get_cancel_keyboard,
    get_count_keyboard,
    get_lang_keyboard,
    get_main_menu_keyboard,
    get_outline_confirm_keyboard,
    get_post_gen_keyboard,
    get_pro_keyboard,
    get_restyle_keyboard,
    get_style_keyboard,
    get_template_keyboard,
)
from models import PresentationData
from pdf_builder import convert_pptx_to_pdf
from pptx_builder import build_pptx_with_template

router = Router()

# ==============================================================================
# RAM HIMOYASI (NAVBAT SEMAPHORE) VA TEZKOR KESHLAR (OUTLINE & RESTYLE)
# ==============================================================================
BUILD_SEMAPHORE = asyncio.Semaphore(MAX_CONCURRENT_BUILDS)
ACTIVE_GENERATIONS: Set[int] = set()
_waiting_in_queue = 0
_active_builds = 0

CACHE_TTL_SEC = 900  # 15 daqiqa
OUTLINE_CACHE_MAX = 40
RESTYLE_CACHE_MAX = 25


@dataclass
class PendingOutline:
    created_at: float
    source_text: str
    display_title: str
    is_document: bool
    slide_count: int
    lang_key: str
    style_key: str
    tpl_key: str
    is_auto_color: bool
    use_ai_images: bool
    author_name: str
    pres_data: PresentationData
    theme: ThemePalette
    provider_model: str


@dataclass
class RestyleEntry:
    created_at: float
    display_title: str
    lang_key: str
    style_label: str
    author_name: str
    pres_data: PresentationData
    images: List[Optional[bytes]]
    ai_theme: Optional[ThemePalette]


_PENDING_OUTLINES: "OrderedDict[int, PendingOutline]" = OrderedDict()
_RESTYLE_CACHE: "OrderedDict[int, RestyleEntry]" = OrderedDict()


def _put_outline(user_id: int, item: PendingOutline) -> None:
    _PENDING_OUTLINES[user_id] = item
    _PENDING_OUTLINES.move_to_end(user_id)
    while len(_PENDING_OUTLINES) > OUTLINE_CACHE_MAX:
        _PENDING_OUTLINES.popitem(last=False)


def _get_outline(user_id: int) -> Optional[PendingOutline]:
    item = _PENDING_OUTLINES.get(user_id)
    if not item:
        return None
    if time.monotonic() - item.created_at > CACHE_TTL_SEC:
        _PENDING_OUTLINES.pop(user_id, None)
        return None
    return item


def _put_restyle(user_id: int, item: RestyleEntry) -> None:
    _RESTYLE_CACHE[user_id] = item
    _RESTYLE_CACHE.move_to_end(user_id)
    while len(_RESTYLE_CACHE) > RESTYLE_CACHE_MAX:
        _RESTYLE_CACHE.popitem(last=False)


def _get_restyle(user_id: int) -> Optional[RestyleEntry]:
    item = _RESTYLE_CACHE.get(user_id)
    if not item:
        return None
    if time.monotonic() - item.created_at > CACHE_TTL_SEC:
        _RESTYLE_CACHE.pop(user_id, None)
        return None
    return item


# ==============================================================================
# FSM HOLATLARI
# ==============================================================================
class PresStates(StatesGroup):
    waiting_for_source = State()
    waiting_for_count = State()
    waiting_for_lang = State()
    waiting_for_style = State()
    waiting_for_template = State()
    waiting_for_outline_confirm = State()
    waiting_for_broadcast = State()


# ==============================================================================
# YORDAMCHI FUNKSIYALAR (OUTLINE MATNI VA FAYL YIG'ISH)
# ==============================================================================
def _format_outline_preview(outline: PendingOutline) -> str:
    pres = outline.pres_data
    lang_label = LANGUAGES[outline.lang_key][0]
    style_label = STYLES[outline.style_key][0]
    lines = [
        "📋 <b>Prezentatsiya rejasi tayyor!</b>\n",
        f"📌 <b>Sarlavha:</b> {html.escape(pres.main_title)}",
        f"🎨 <b>Dizayn:</b> {html.escape(outline.theme.label)}",
        f"🌐 {lang_label} | ✍️ {style_label}",
        f"🖼 <b>Rasmlar:</b> {'✨ AI illyustratsiya (PRO)' if outline.use_ai_images else '📸 Tezkor fotolar'}\n",
        "<b>Slaydlar tarkibi:</b>",
        "1. 🎬 Muqova slaydi",
    ]
    for i, slide in enumerate(pres.slides, start=2):
        layout_tag = LAYOUT_LABELS.get(slide.layout_type, "🖼 Rasmli")
        lines.append(f"{i}. {layout_tag} — {html.escape(slide.title)}")
    lines.append(f"{len(pres.slides) + 2}. ✅ Xulosa va rahmat\n")
    lines.append("<i>Shu reja bo'yicha .pptx va .pdf fayllarni yaratamizmi?</i>")
    return "\n".join(lines)


def _make_safe_filename(display_title: str) -> str:
    cleaned = "".join(c for c in display_title if c.isalnum() or c in (" ", "-", "_")).strip()[:35]
    return cleaned or "Prezentatsiya"


async def _build_and_send_files(
    message: Message,
    status_msg: Message,
    pres_data: PresentationData,
    images: List[Optional[bytes]],
    theme: ThemePalette,
    lang_key: str,
    style_label: str,
    author_name: str,
    display_title: str,
    header_line: str,
    has_restyle: bool,
) -> Tuple[int, int]:
    """RAM-xavfsiz navbat (Semaphore) orqali .pptx + .pdf yasab yuboradi."""
    global _waiting_in_queue, _active_builds

    if BUILD_SEMAPHORE.locked():
        _waiting_in_queue += 1
        pos = _waiting_in_queue
        try:
            await status_msg.edit_text(
                f"{header_line}\n\n⏳ <b>Navbatdasiz (#{pos}) — oldingi prezentatsiya yakunlanmoqda...</b>",
                parse_mode=ParseMode.HTML,
            )
        except Exception:
            pass
        async with BUILD_SEMAPHORE:
            _waiting_in_queue = max(0, _waiting_in_queue - 1)
            return await _run_locked_build(
                message,
                status_msg,
                pres_data,
                images,
                theme,
                lang_key,
                style_label,
                author_name,
                display_title,
                header_line,
                has_restyle,
            )
    else:
        async with BUILD_SEMAPHORE:
            return await _run_locked_build(
                message,
                status_msg,
                pres_data,
                images,
                theme,
                lang_key,
                style_label,
                author_name,
                display_title,
                header_line,
                has_restyle,
            )


async def _run_locked_build(
    message: Message,
    status_msg: Message,
    pres_data: PresentationData,
    images: List[Optional[bytes]],
    theme: ThemePalette,
    lang_key: str,
    style_label: str,
    author_name: str,
    display_title: str,
    header_line: str,
    has_restyle: bool,
) -> Tuple[int, int]:
    global _active_builds
    _active_builds += 1
    try:
        try:
            await status_msg.edit_text(
                f"{header_line}\n\n⚙️ <b>.pptx va .pdf fayllar yig'ilmoqda...</b>",
                parse_mode=ParseMode.HTML,
            )
        except Exception:
            pass

        with tempfile.TemporaryDirectory(prefix="pptbot_") as tmpdir:
            uid = uuid.uuid4().hex[:8]
            pptx_file = os.path.join(tmpdir, f"pres_{uid}.pptx")

            await asyncio.to_thread(
                build_pptx_with_template,
                pres_data,
                images,
                theme,
                lang_key,
                style_label,
                author_name,
                pptx_file,
            )
            pdf_file = await asyncio.to_thread(
                convert_pptx_to_pdf,
                pptx_file,
                tmpdir,
                pres_data,
                images,
                theme,
                lang_key,
                style_label,
                author_name,
            )

            safe_name = _make_safe_filename(display_title)
            found_imgs = sum(1 for img in images if img is not None)
            total_slides_built = len(pres_data.slides) + 2
            safe_main_title = html.escape(pres_data.main_title)
            safe_theme_label = html.escape(theme.label)

            await message.answer_document(
                document=FSInputFile(pptx_file, filename=f"{safe_name}.pptx"),
                caption=(
                    f"🎉 <b>Prezentatsiya tayyor!</b>\n\n"
                    f"📌 <b>Sarlavha:</b> {safe_main_title}\n"
                    f"🎨 <b>Dizayn:</b> {safe_theme_label}\n"
                    f"📑 <b>Slaydlar:</b> {total_slides_built} ta (Muqova + {len(pres_data.slides)} asosiy + Xulosa)\n"
                    f"🖼 <b>Rasmlar:</b> {found_imgs} ta"
                ),
                parse_mode=ParseMode.HTML,
            )

            if pdf_file and os.path.exists(pdf_file):
                await message.answer_document(
                    document=FSInputFile(pdf_file, filename=f"{safe_name}.pdf"),
                    caption="📱 Telefonda qulay ko'rish uchun PDF nusxasi",
                    reply_markup=get_post_gen_keyboard(has_restyle=has_restyle),
                )
            else:
                await message.answer(
                    "Yana biror amal tanlang:",
                    reply_markup=get_post_gen_keyboard(has_restyle=has_restyle),
                )

            return total_slides_built, found_imgs
    finally:
        _active_builds = max(0, _active_builds - 1)


# ==============================================================================
# FOYDALANUVCHI KOMANDALARI VA ASOSIY MENYU
# ==============================================================================
async def _prompt_new_presentation(message: Message, state: FSMContext, user_id: int, full_name: str) -> None:
    await state.clear()
    user = await check_and_get_user(user_id, full_name)
    if not user["is_pro"] and user_id != ADMIN_ID and user["weekly_used"] >= WEEKLY_FREE_LIMIT:
        kb = await get_pro_keyboard(user_id)
        await message.answer(
            f"🚫 <b>Haftalik bepul limitingiz tugadi ({WEEKLY_FREE_LIMIT}/{WEEKLY_FREE_LIMIT})!</b>\n\n"
            "Yangi limit ochilishini kutishingiz yoki cheksiz foydalanish uchun "
            "<b>PRO obuna</b> olishingiz mumkin:",
            parse_mode=ParseMode.HTML,
            reply_markup=kb,
        )
        return

    await message.answer(
        "📌 <b>Prezentatsiya mavzusini yozing</b>, uzun matn yuboring yoki "
        "<b>.pdf / .docx / .txt</b> fayl tashlang:\n\n"
        "<i>Masalan: Sun'iy intellektning ta'limdagi o'rni</i>",
        parse_mode=ParseMode.HTML,
        reply_markup=get_cancel_keyboard(),
    )
    await state.set_state(PresStates.waiting_for_source)


@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext):
    await state.clear()
    user = await check_and_get_user(message.from_user.id, message.from_user.full_name)
    first_name = html.escape(message.from_user.first_name or "Foydalanuvchi")

    if user["is_pro"] or message.from_user.id == ADMIN_ID:
        status_text = "💎 Tarif: <b>PRO (Cheksiz, 20 tagacha slayd)</b>"
    else:
        left = max(0, WEEKLY_FREE_LIMIT - user["weekly_used"])
        status_text = f"🆓 Haftalik bepul limit: <b>{left}/{WEEKLY_FREE_LIMIT} ta qoldi</b>"

    await message.answer(
        f"👋 Salom, <b>{first_name}</b>!\n"
        f"{status_text}\n\n"
        f"Prezentatsiya yaratish uchun pastdagi <b>«{BTN_CREATE_PRES}»</b> tugmasini bosing "
        "yoki mavzu / <b>.pdf / .docx / .txt</b> faylni to'g'ridan-to'g'ri yuboring!\n\n"
        "✨ <i>Yangiliklar: AI avto-ranglar, 4 xil professional slayd maketi, rejani oldindan ko'rish "
        "va tayyor prezentatsiya dizaynini 1 bosishda bepul almashtirish!</i>",
        parse_mode=ParseMode.HTML,
        reply_markup=get_main_menu_keyboard(),
    )


@router.message(F.text == BTN_CREATE_PRES)
async def btn_create_presentation(message: Message, state: FSMContext):
    await _prompt_new_presentation(message, state, message.from_user.id, message.from_user.full_name)


@router.callback_query(F.data == "action:new_pres")
async def cb_new_presentation(callback: CallbackQuery, state: FSMContext):
    await callback.answer()
    await _prompt_new_presentation(callback.message, state, callback.from_user.id, callback.from_user.full_name)


@router.message(Command("cancel"))
@router.message(F.text == BTN_CANCEL)
async def cmd_cancel(message: Message, state: FSMContext):
    await state.clear()
    _PENDING_OUTLINES.pop(message.from_user.id, None)
    await message.answer(
        f"❌ Amal bekor qilindi.\n\nYangi prezentatsiya yaratish uchun <b>«{BTN_CREATE_PRES}»</b> tugmasini bosing.",
        parse_mode=ParseMode.HTML,
        reply_markup=get_main_menu_keyboard(),
    )


@router.message(Command("help"))
@router.message(F.text == BTN_HELP)
async def cmd_help(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "❓ <b>Botdan foydalanish yo'riqnomasi:</b>\n\n"
        f"1️⃣ <b>«{BTN_CREATE_PRES}»</b> tugmasini bosing va mavzu yozing yoki "
        "<b>.pdf / .docx / .txt</b> hujjat yuboring.\n"
        f"2️⃣ Slaydlar sonini tanlang (Bepul: {MIN_SLIDES}–{FREE_MAX_SLIDES}, PRO: {MIN_SLIDES}–{PRO_MAX_SLIDES}).\n"
        "3️⃣ Til va taqdimot uslubini tanlang.\n"
        "4️⃣ Dizaynni tanlang — <b>🤖 AI Avto-dizayn</b> mavzuga mos ranglarni o'zi qo'yib beradi.\n"
        "5️⃣ Bot avval <b>slayd rejasini</b> ko'rsatadi — ma'qul bo'lsa tasdiqlaysiz yoki qayta tuzdirasiz!\n"
        "6️⃣ Tayyor bo'lgach, <b>«🎨 Boshqa dizaynda qayta yig'ish»</b> tugmasi bilan limit ketkazmasdan rangini almashtirishingiz mumkin.\n\n"
        "Komandalar: /start • /profile • /pro • /cancel",
        parse_mode=ParseMode.HTML,
        reply_markup=get_main_menu_keyboard(),
    )


@router.message(Command("profile"))
@router.message(F.text == BTN_PROFILE)
async def cmd_profile(message: Message, state: FSMContext):
    await state.clear()
    user = await check_and_get_user(message.from_user.id, message.from_user.full_name)
    full_name = html.escape(message.from_user.full_name or "Foydalanuvchi")
    is_pro = user["is_pro"] or message.from_user.id == ADMIN_ID

    if is_pro:
        tariff_line = "💎 Tarif: <b>PRO (Cheksiz)</b>"
        limit_line = f"📑 Maksimal slayd: <b>{PRO_MAX_SLIDES} ta</b>"
    else:
        left = max(0, WEEKLY_FREE_LIMIT - user["weekly_used"])
        reset_dt = user["week_reset_at"]
        reset_str = reset_dt.strftime("%d.%m.%Y") if reset_dt else "7 kun ichida"
        tariff_line = "🆓 Tarif: <b>Bepul</b>"
        limit_line = (
            f"📊 Haftalik limit: <b>{left}/{WEEKLY_FREE_LIMIT} ta qoldi</b> "
            f"(yangilanish: {reset_str})\n"
            f"📑 Maksimal slayd: <b>{FREE_MAX_SLIDES} ta</b>"
        )

    kb = None if is_pro else await get_pro_keyboard(message.from_user.id)
    await message.answer(
        f"👤 <b>Sizning profilingiz</b>\n\n"
        f"🏷 Ism: <b>{full_name}</b>\n"
        f"🆔 ID: <code>{message.from_user.id}</code>\n"
        f"{tariff_line}\n"
        f"{limit_line}\n"
        f"🎯 Jami yaratilgan prezentatsiyalar: <b>{user['total_generated']} ta</b>",
        parse_mode=ParseMode.HTML,
        reply_markup=kb or get_main_menu_keyboard(),
    )


@router.message(Command("pro"))
@router.message(F.text == BTN_PRO)
async def cmd_pro(message: Message, state: FSMContext):
    await state.clear()
    kb = await get_pro_keyboard(message.from_user.id)
    await message.answer(
        "⭐ <b>PRO obuna imkoniyatlari:</b>\n\n"
        f"• Haftalik {WEEKLY_FREE_LIMIT} talik cheklov olib tashlanadi (Cheksiz yaratish)\n"
        f"• {PRO_MAX_SLIDES} tagacha slayd yaratish imkoniyati (Bepulda {FREE_MAX_SLIDES} tagacha)\n"
        "• ✨ AI chizgan noyob illyustratsiyalar rejimi\n"
        "• Navbatsiz tezkor generatsiya\n\n"
        f"💳 To'lov rasmiy @{GIFT_BOT_USERNAME} orqali Telegram Stars bilan amalga oshiriladi va avtomatik faollashadi:",
        parse_mode=ParseMode.HTML,
        reply_markup=kb,
    )


# ==============================================================================
# PREZENTATSIYA YARATISH OQIMI
# SOURCE -> COUNT -> LANG -> STYLE -> TEMPLATE -> OUTLINE PREVIEW -> BUILD
# ==============================================================================
async def _handle_document_input(message: Message, state: FSMContext, bot: Bot) -> None:
    doc = message.document
    filename = doc.file_name or ""
    if not filename.lower().endswith((".pdf", ".docx", ".txt")):
        await message.answer(
            "⚠️ Faqat <b>.pdf</b>, <b>.docx</b> yoki <b>.txt</b> formatdagi fayllarni yuboring.",
            parse_mode=ParseMode.HTML,
        )
        return

    if (doc.file_size or 0) > 10 * 1024 * 1024:
        await message.answer("⚠️ Fayl hajmi 10 MB dan kichik bo'lishi kerak.")
        return

    wait_msg = await message.answer("📄 Fayl o'qilmoqda...")
    try:
        file_io = io.BytesIO()
        await bot.download(doc, destination=file_io)
        extracted_text = await asyncio.to_thread(extract_text_from_bytes, file_io.getvalue(), filename)
    except Exception:
        logger.exception("Fayl o'qishda xatolik:")
        await wait_msg.edit_text("⚠️ Faylni o'qishda xatolik yuz berdi. Boshqa fayl yuborib ko'ring.")
        return
    finally:
        try:
            await wait_msg.delete()
        except Exception:
            pass

    if len(extracted_text) < 80:
        await message.answer("⚠️ Fayl ichidan yetarli matn topilmadi (skaner qilingan rasm-PDF bo'lishi mumkin).")
        return

    user = await check_and_get_user(message.from_user.id, message.from_user.full_name)
    max_slides = user_max_slides(user, message.from_user.id)

    await state.update_data(source_text=extracted_text, display_title=filename, is_document=True)
    safe_filename = html.escape(filename)
    pro_hint = (
        f"\n<i>💎 PRO obunada {PRO_MAX_SLIDES} tagacha slayd yaratish mumkin (/pro)</i>"
        if max_slides < PRO_MAX_SLIDES
        else ""
    )
    await message.answer(
        f"✅ Fayl qabul qilindi: <b>{safe_filename}</b>\n\n"
        f"📊 <b>Nechta slayd kerak?</b> ({MIN_SLIDES} dan {max_slides} gacha):{pro_hint}",
        parse_mode=ParseMode.HTML,
        reply_markup=get_count_keyboard(max_slides),
    )
    await state.set_state(PresStates.waiting_for_count)


async def _handle_text_input(message: Message, state: FSMContext) -> None:
    text = (message.text or "").strip()
    if len(text) < 3:
        await message.answer("⚠️ Mavzu juda qisqa. Batafsilroq yozing:")
        return

    user = await check_and_get_user(message.from_user.id, message.from_user.full_name)
    max_slides = user_max_slides(user, message.from_user.id)

    is_long_text = len(text) > 150
    display_title = text[:45] + "..." if is_long_text else text

    await state.update_data(source_text=text, display_title=display_title, is_document=is_long_text)
    safe_title = html.escape(display_title)
    pro_hint = (
        f"\n<i>💎 PRO obunada {PRO_MAX_SLIDES} tagacha slayd yaratish mumkin (/pro)</i>"
        if max_slides < PRO_MAX_SLIDES
        else ""
    )
    await message.answer(
        f"✅ Qabul qilindi: <b>{safe_title}</b>\n\n"
        f"📊 <b>Nechta slayd kerak?</b> ({MIN_SLIDES} dan {max_slides} gacha):{pro_hint}",
        parse_mode=ParseMode.HTML,
        reply_markup=get_count_keyboard(max_slides),
    )
    await state.set_state(PresStates.waiting_for_count)


@router.message(PresStates.waiting_for_source, F.document)
async def process_document_source(message: Message, state: FSMContext, bot: Bot):
    await _handle_document_input(message, state, bot)


@router.message(PresStates.waiting_for_source, F.text, ~F.text.startswith("/"))
async def process_text_source(message: Message, state: FSMContext):
    await _handle_text_input(message, state)


@router.message(PresStates.waiting_for_count, F.text)
async def process_count(message: Message, state: FSMContext):
    text = (message.text or "").strip()
    user = await check_and_get_user(message.from_user.id, message.from_user.full_name)
    max_slides = user_max_slides(user, message.from_user.id)

    if not text.isdigit():
        await message.answer(f"⚠️ Iltimos, {MIN_SLIDES} dan {max_slides} gacha raqam kiriting:")
        return

    count = int(text)
    if count < MIN_SLIDES:
        await message.answer(f"⚠️ Minimal slaydlar soni — {MIN_SLIDES} ta:")
        return
    if count > max_slides:
        if max_slides < PRO_MAX_SLIDES:
            kb = await get_pro_keyboard(message.from_user.id)
            await message.answer(
                f"🔒 Bepul tarifda maksimal <b>{FREE_MAX_SLIDES} ta</b> slayd yaratish mumkin.\n"
                f"<b>{PRO_MAX_SLIDES} tagacha</b> slayd uchun PRO obunani faollashtiring yoki "
                f"{MIN_SLIDES}–{FREE_MAX_SLIDES} oralig'ida raqam kiriting:",
                parse_mode=ParseMode.HTML,
                reply_markup=kb,
            )
        else:
            await message.answer(f"⚠️ Maksimal slaydlar soni — {max_slides} ta:")
        return

    await state.update_data(slide_count=count)
    await message.answer(
        f"📑 Slaydlar soni: <b>{count} ta</b>",
        parse_mode=ParseMode.HTML,
        reply_markup=get_main_menu_keyboard(),
    )
    await message.answer(
        "🌐 <b>Prezentatsiya tilini tanlang:</b>",
        parse_mode=ParseMode.HTML,
        reply_markup=get_lang_keyboard(),
    )
    await state.set_state(PresStates.waiting_for_lang)


@router.callback_query(F.data == "nav:cancel")
async def nav_cancel(callback: CallbackQuery, state: FSMContext):
    await state.clear()
    _PENDING_OUTLINES.pop(callback.from_user.id, None)
    await callback.answer("Bekor qilindi")
    await callback.message.edit_text(
        f"❌ Prezentatsiya yaratish bekor qilindi.\n\nYana boshlash uchun «{BTN_CREATE_PRES}» tugmasini bosing."
    )


@router.callback_query(F.data == "nav:back_to_lang")
async def nav_back_to_lang(callback: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    if "source_text" not in data:
        await callback.answer("Sessiya eskirgan, qaytadan boshlang", show_alert=True)
        return
    await callback.answer()
    await callback.message.edit_text(
        "🌐 <b>Prezentatsiya tilini tanlang:</b>",
        parse_mode=ParseMode.HTML,
        reply_markup=get_lang_keyboard(),
    )
    await state.set_state(PresStates.waiting_for_lang)


@router.callback_query(F.data == "nav:back_to_style")
async def nav_back_to_style(callback: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    lang_key = data.get("lang_key")
    if not lang_key or lang_key not in LANGUAGES:
        await callback.answer("Sessiya eskirgan, qaytadan boshlang", show_alert=True)
        return
    await callback.answer()
    await callback.message.edit_text(
        f"🌐 Til: <b>{LANGUAGES[lang_key][0]}</b>\n\n"
        "✍️ <b>Prezentatsiya uslubini tanlang:</b>",
        parse_mode=ParseMode.HTML,
        reply_markup=get_style_keyboard(),
    )
    await state.set_state(PresStates.waiting_for_style)


@router.callback_query(PresStates.waiting_for_lang, F.data.startswith("lang:"))
async def process_lang(callback: CallbackQuery, state: FSMContext):
    lang_key = callback.data.split(":", 1)[1]
    if lang_key not in LANGUAGES:
        await callback.answer("Xato tanlov", show_alert=True)
        return

    await state.update_data(lang_key=lang_key)
    await callback.answer()
    await callback.message.edit_text(
        f"🌐 Til: <b>{LANGUAGES[lang_key][0]}</b>\n\n"
        "✍️ <b>Prezentatsiya uslubini tanlang:</b>",
        parse_mode=ParseMode.HTML,
        reply_markup=get_style_keyboard(),
    )
    await state.set_state(PresStates.waiting_for_style)


@router.callback_query(PresStates.waiting_for_style, F.data.startswith("style:"))
async def process_style(callback: CallbackQuery, state: FSMContext):
    style_key = callback.data.split(":", 1)[1]
    if style_key not in STYLES:
        await callback.answer("Xato tanlov", show_alert=True)
        return

    user = await check_and_get_user(callback.from_user.id, callback.from_user.full_name)
    is_pro = bool(user["is_pro"] or callback.from_user.id == ADMIN_ID)

    data = await state.get_data()
    lang_key = data.get("lang_key", "uz")
    await state.update_data(style_key=style_key)
    await callback.answer()
    await callback.message.edit_text(
        f"🌐 Til: <b>{LANGUAGES[lang_key][0]}</b> | ✍️ <b>{STYLES[style_key][0]}</b>\n\n"
        "🎨 <b>Rang va dizaynni tanlang:</b>\n"
        "<i>Tavsiya: «🤖 AI Avto-dizayn» mavzu va uslubga qarab eng mos ranglarni o'zi qo'yib beradi!</i>",
        parse_mode=ParseMode.HTML,
        reply_markup=get_template_keyboard(is_pro_user=is_pro),
    )
    await state.set_state(PresStates.waiting_for_template)


async def _generate_and_show_outline(
    callback: CallbackQuery,
    state: FSMContext,
    user_id: int,
    source_text: str,
    display_title: str,
    is_document: bool,
    slide_count: int,
    lang_key: str,
    style_key: str,
    tpl_key: str,
    is_auto_color: bool,
    use_ai_images: bool,
    author_name: str,
) -> None:
    lang_label, lang_instruction, _, _ = LANGUAGES[lang_key]
    style_label, style_instruction = STYLES[style_key]
    initial_theme_label = "🤖 AI Avto-dizayn" if is_auto_color else THEMES[tpl_key].label
    header_line = f"🎨 <b>{initial_theme_label}</b> | 🌐 {lang_label} | ✍️ {style_label}"

    status_msg = await callback.message.edit_text(
        f"{header_line}\n\n⏳ <b>1/3 — AI prezentatsiya rejasi va matnini tuzmoqda...</b>",
        parse_mode=ParseMode.HTML,
    )

    ACTIVE_GENERATIONS.add(user_id)
    try:
        http_session = await get_http_session()
        pres_data, provider_model = await generate_presentation_content(
            source_text=source_text,
            slide_count=slide_count,
            lang_instruction=lang_instruction,
            style_instruction=style_instruction,
            is_document=is_document,
            auto_color=is_auto_color,
            http_session=http_session,
        )
        theme = build_theme_from_ai(pres_data.color_theme) if is_auto_color else THEMES[tpl_key]

        outline = PendingOutline(
            created_at=time.monotonic(),
            source_text=source_text,
            display_title=display_title,
            is_document=is_document,
            slide_count=slide_count,
            lang_key=lang_key,
            style_key=style_key,
            tpl_key=tpl_key,
            is_auto_color=is_auto_color,
            use_ai_images=use_ai_images,
            author_name=author_name,
            pres_data=pres_data,
            theme=theme,
            provider_model=provider_model,
        )
        _put_outline(user_id, outline)
        await state.set_state(PresStates.waiting_for_outline_confirm)

        await status_msg.edit_text(
            _format_outline_preview(outline),
            parse_mode=ParseMode.HTML,
            reply_markup=get_outline_confirm_keyboard(),
        )
    except GeminiOverloadedError as e:
        logger.warning("AI overloaded: %s", e)
        await state.clear()
        await log_generation(user_id, display_title, slide_count, lang_key, style_key, initial_theme_label, "overloaded", 0, False)
        await status_msg.edit_text(
            "⏳ Sun'iy intellekt serverlarida hozir yuklama juda yuqori.\n"
            "Iltimos, 15–20 soniyadan so'ng qayta urinib ko'ring.",
            reply_markup=get_post_gen_keyboard(has_restyle=False),
        )
    except errors.ServerError as e:
        logger.exception("Gemini ServerError:")
        await state.clear()
        await log_generation(user_id, display_title, slide_count, lang_key, style_key, initial_theme_label, f"error:{getattr(e, 'code', 500)}", 0, False)
        await status_msg.edit_text(
            "⏳ AI serverida vaqtinchalik yuklama yuz berdi. 10–15 soniyadan so'ng qayta urinib ko'ring.",
            reply_markup=get_post_gen_keyboard(has_restyle=False),
        )
    except Exception as e:
        logger.exception("Reja tuzishda xatolik: %s", e)
        await state.clear()
        await log_generation(user_id, display_title, slide_count, lang_key, style_key, initial_theme_label, "error", 0, False)
        await status_msg.edit_text(
            "❌ Prezentatsiya rejasini tuzishda texnik xatolik yuz berdi.\n"
            "Iltimos, birozdan so'ng qayta urinib ko'ring.",
            reply_markup=get_post_gen_keyboard(has_restyle=False),
        )
    finally:
        ACTIVE_GENERATIONS.discard(user_id)


@router.callback_query(PresStates.waiting_for_template, F.data.startswith("tpl:"))
async def process_template(callback: CallbackQuery, state: FSMContext):
    raw_tpl = callback.data.split(":", 1)[1]
    use_ai_images = raw_tpl == "auto_ai_img"
    is_auto_color = raw_tpl in ("auto", "auto_ai_img")
    tpl_key = "auto" if is_auto_color else raw_tpl

    if not is_auto_color and tpl_key not in THEMES:
        await callback.answer("Xato shablon", show_alert=True)
        return

    user_id = callback.from_user.id
    if user_id in ACTIVE_GENERATIONS:
        await callback.answer("⏳ Oldingi so'rovingiz hali ishlanmoqda...", show_alert=True)
        return

    user = await check_and_get_user(user_id, callback.from_user.full_name)
    is_pro = bool(user["is_pro"] or user_id == ADMIN_ID)
    if not is_pro and user["weekly_used"] >= WEEKLY_FREE_LIMIT:
        await callback.answer()
        await state.clear()
        kb = await get_pro_keyboard(user_id)
        await callback.message.edit_text(
            f"🚫 <b>Haftalik bepul limitingiz tugadi ({WEEKLY_FREE_LIMIT}/{WEEKLY_FREE_LIMIT})!</b>\n\n"
            "Yangi limit ochilishini kutishingiz yoki cheksiz foydalanish uchun "
            "<b>PRO obuna</b> olishingiz mumkin:",
            parse_mode=ParseMode.HTML,
            reply_markup=kb,
        )
        return

    if use_ai_images and not is_pro:
        use_ai_images = False

    data = await state.get_data()
    if "source_text" not in data or "lang_key" not in data:
        await callback.answer("Sessiya eskirgan, qaytadan boshlang", show_alert=True)
        await state.clear()
        return

    await callback.answer()
    await _generate_and_show_outline(
        callback=callback,
        state=state,
        user_id=user_id,
        source_text=data["source_text"],
        display_title=data["display_title"],
        is_document=data["is_document"],
        slide_count=data["slide_count"],
        lang_key=data["lang_key"],
        style_key=data.get("style_key", "academic"),
        tpl_key=tpl_key,
        is_auto_color=is_auto_color,
        use_ai_images=use_ai_images,
        author_name=callback.from_user.full_name or "",
    )


@router.callback_query(PresStates.waiting_for_outline_confirm, F.data == "outline:regen")
async def process_outline_regen(callback: CallbackQuery, state: FSMContext):
    user_id = callback.from_user.id
    if user_id in ACTIVE_GENERATIONS:
        await callback.answer("⏳ Reja tuzilmoqda...", show_alert=True)
        return

    outline = _get_outline(user_id)
    if not outline:
        await callback.answer("Sessiya eskirgan, qaytadan boshlang", show_alert=True)
        await state.clear()
        return

    await callback.answer("🔄 Yangi reja tuzilmoqda...")
    await _generate_and_show_outline(
        callback=callback,
        state=state,
        user_id=user_id,
        source_text=outline.source_text,
        display_title=outline.display_title,
        is_document=outline.is_document,
        slide_count=outline.slide_count,
        lang_key=outline.lang_key,
        style_key=outline.style_key,
        tpl_key=outline.tpl_key,
        is_auto_color=outline.is_auto_color,
        use_ai_images=outline.use_ai_images,
        author_name=outline.author_name,
    )


@router.callback_query(PresStates.waiting_for_outline_confirm, F.data == "outline:confirm")
async def process_outline_confirm(callback: CallbackQuery, state: FSMContext):
    user_id = callback.from_user.id
    if user_id in ACTIVE_GENERATIONS:
        await callback.answer("⏳ Prezentatsiya allaqachon yig'ilmoqda...", show_alert=True)
        return

    outline = _get_outline(user_id)
    if not outline:
        await callback.answer("Sessiya eskirgan, qaytadan boshlang", show_alert=True)
        await state.clear()
        return

    _PENDING_OUTLINES.pop(user_id, None)
    await state.clear()
    await callback.answer()

    lang_label = LANGUAGES[outline.lang_key][0]
    style_label = STYLES[outline.style_key][0]
    header_line = f"🎨 <b>{html.escape(outline.theme.label)}</b> | 🌐 {lang_label} | ✍️ {style_label}"
    img_step_text = (
        "✨ <b>2/3 — AI rasmlar yaratilmoqda...</b>"
        if outline.use_ai_images
        else "🖼 <b>2/3 — Slaydlar uchun mos rasmlar yuklanmoqda...</b>"
    )
    status_msg = await callback.message.edit_text(
        f"{header_line}\n\n{img_step_text}",
        parse_mode=ParseMode.HTML,
    )

    started_at = time.monotonic()
    ACTIVE_GENERATIONS.add(user_id)
    try:
        images = await fetch_all_slide_images(outline.pres_data.slides, use_ai_images=outline.use_ai_images)

        # Restyle keshiga saqlaymiz (15 daqiqa davomida bepul dizayn almashtirish uchun)
        _put_restyle(
            user_id,
            RestyleEntry(
                created_at=time.monotonic(),
                display_title=outline.display_title,
                lang_key=outline.lang_key,
                style_label=style_label,
                author_name=outline.author_name,
                pres_data=outline.pres_data,
                images=images,
                ai_theme=outline.theme if outline.is_auto_color else None,
            ),
        )

        total_slides_built, _ = await _build_and_send_files(
            message=callback.message,
            status_msg=status_msg,
            pres_data=outline.pres_data,
            images=images,
            theme=outline.theme,
            lang_key=outline.lang_key,
            style_label=style_label,
            author_name=outline.author_name,
            display_title=outline.display_title,
            header_line=header_line,
            has_restyle=True,
        )

        elapsed_ms = int((time.monotonic() - started_at) * 1000)
        await increment_usage(user_id)
        await log_generation(
            user_id=user_id,
            topic=outline.display_title,
            slide_count=total_slides_built,
            lang_key=outline.lang_key,
            style_key=outline.style_key,
            theme_label=outline.theme.label,
            provider_model=outline.provider_model,
            duration_ms=elapsed_ms,
            success=True,
        )
        try:
            await status_msg.delete()
        except Exception:
            pass
    except Exception as e:
        logger.exception("Fayl yig'ishda xatolik: %s", e)
        await log_generation(
            user_id=user_id,
            topic=outline.display_title,
            slide_count=outline.slide_count,
            lang_key=outline.lang_key,
            style_key=outline.style_key,
            theme_label=outline.theme.label,
            provider_model=outline.provider_model,
            duration_ms=int((time.monotonic() - started_at) * 1000),
            success=False,
        )
        await status_msg.edit_text(
            "❌ Fayllarni yig'ishda xatolik yuz berdi. Qayta urinib ko'ring.",
            reply_markup=get_post_gen_keyboard(has_restyle=False),
        )
    finally:
        ACTIVE_GENERATIONS.discard(user_id)


# ==============================================================================
# BOSHQA DIZAYNDA QAYTA YIG'ISH (RESTYLE — AI SO'ROVSIZ VA BEPUL!)
# ==============================================================================
@router.callback_query(F.data == "restyle:menu")
async def cb_restyle_menu(callback: CallbackQuery):
    entry = _get_restyle(callback.from_user.id)
    if not entry:
        await callback.answer("⏳ Kesh muddati (15 daqiqa) tugagan. Yangi prezentatsiya yarating.", show_alert=True)
        return
    await callback.answer()
    await callback.message.answer(
        "🎨 <b>Qaysi dizaynda qayta yig'ib beray?</b>\n"
        "<i>AI limiti va haftalik kvotangiz sarflanmaydi (2 soniyada tayyor bo'ladi):</i>",
        parse_mode=ParseMode.HTML,
        reply_markup=get_restyle_keyboard(has_ai_theme=entry.ai_theme is not None),
    )


@router.callback_query(F.data == "restyle:close")
async def cb_restyle_close(callback: CallbackQuery):
    await callback.answer()
    try:
        await callback.message.delete()
    except Exception:
        pass


@router.callback_query(F.data.startswith("restyle:apply:"))
async def cb_restyle_apply(callback: CallbackQuery):
    user_id = callback.from_user.id
    if user_id in ACTIVE_GENERATIONS:
        await callback.answer("⏳ Hozir fayl yig'ilmoqda...", show_alert=True)
        return

    entry = _get_restyle(user_id)
    if not entry:
        await callback.answer("⏳ Kesh muddati tugagan. Yangi prezentatsiya yarating.", show_alert=True)
        return

    target_key = callback.data.split(":", 2)[2]
    if target_key == "ai" and entry.ai_theme is not None:
        theme = entry.ai_theme
    elif target_key in THEMES:
        theme = THEMES[target_key]
    else:
        await callback.answer("Xato dizayn", show_alert=True)
        return

    await callback.answer()
    header_line = f"🎨 <b>{html.escape(theme.label)}</b> (Qayta yig'ish)"
    status_msg = await callback.message.edit_text(
        f"{header_line}\n\n⚙️ <b>Yangi dizaynda qayta yig'ilmoqda...</b>",
        parse_mode=ParseMode.HTML,
    )

    ACTIVE_GENERATIONS.add(user_id)
    try:
        await _build_and_send_files(
            message=callback.message,
            status_msg=status_msg,
            pres_data=entry.pres_data,
            images=entry.images,
            theme=theme,
            lang_key=entry.lang_key,
            style_label=entry.style_label,
            author_name=entry.author_name,
            display_title=entry.display_title,
            header_line=header_line,
            has_restyle=True,
        )
        try:
            await status_msg.delete()
        except Exception:
            pass
    except Exception as e:
        logger.exception("Restyle xatosi: %s", e)
        await status_msg.edit_text("❌ Qayta yig'ishda xatolik yuz berdi.")
    finally:
        ACTIVE_GENERATIONS.discard(user_id)


# ==============================================================================
# ADMIN PANEL VA KENGAYTIRILGAN ANALITIKA
# ==============================================================================
@router.message(Command("admin"))
async def cmd_admin(message: Message):
    if message.from_user.id != ADMIN_ID:
        return

    stats = await get_admin_analytics()
    pro_price = await get_ppt_pro_price()

    models_text = (
        "\n".join(f"  • <code>{html.escape(m)}</code>: {cnt} ta" for m, cnt in stats["top_models"])
        or "  • Hali ma'lumot yo'q"
    )
    langs_text = (
        ", ".join(f"{k.upper()}: {cnt}" for k, cnt in stats["top_langs"]) or "Yo'q"
    )
    backups = []
    if GROQ_API_KEY:
        backups.append("Groq")
    if OPENROUTER_API_KEY:
        backups.append("OpenRouter")
    backup_str = ", ".join(backups) if backups else "Ulanmagan"

    img_sources = [s for s, k in [("Pixabay", PIXABAY_API_KEY), ("Pexels", PEXELS_API_KEY)] if k]
    img_sources.append("Wikimedia")
    mode_str = f"Webhook ({WEBHOOK_BASE_URL})" if should_use_webhook() else "Polling"

    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="📢 Barchaga xabar yuborish", callback_data="admin:broadcast")]
        ]
    )

    await message.answer(
        "🛠 <b>Admin Panel — Analitika</b>\n\n"
        f"👥 Foydalanuvchilar: <b>{stats['total_users']}</b> (+{stats['new_today']} bugun | +{stats['new_7d']} 7 kunda)\n"
        f"💎 PRO foydalanuvchilar: <b>{stats['pro_users']} ta</b> (Narx: {pro_price} Stars)\n"
        f"📊 Prezentatsiyalar: <b>{stats['total_ppts']}</b> (Bugun: <b>{stats['gens_today']}</b> | 7 kunda: <b>{stats['gens_7d_ok']}</b>)\n"
        f"✅ Muvaffaqiyat (7 kun): <b>{stats['success_rate']}%</b> | ⏱ O'rtacha: <b>{stats['avg_sec']}s</b>\n"
        f"🌐 Tillar (7 kun): <b>{langs_text}</b>\n\n"
        f"🤖 <b>Ishlagan AI modellar (7 kun):</b>\n{models_text}\n\n"
        f"⚙️ <b>Tizim holati:</b>\n"
        f"• Rejim: <code>{html.escape(mode_str)}</code>\n"
        f"• Gemini kalitlar: <b>{len(GEMINI_API_KEYS)}</b> | Zaxira AI: <b>{backup_str}</b>\n"
        f"• Rasm manbalari: <b>{', '.join(img_sources)}</b>\n"
        f"• Navbat: <b>{_active_builds}/{MAX_CONCURRENT_BUILDS}</b> faol ({_waiting_in_queue} kutmoqda)\n"
        f"• Kesh: <b>{get_image_cache_size()}</b> rasm | <b>{len(_RESTYLE_CACHE)}</b> restyle\n\n"
        "<i>Buyruqlar:</i>\n"
        "<code>/givepro USER_ID</code> • <code>/delpro USER_ID</code>\n"
        "<code>/userinfo USER_ID</code> • <code>/setprice STARS</code>",
        parse_mode=ParseMode.HTML,
        reply_markup=kb,
    )


@router.message(Command("givepro"))
async def cmd_give_pro(message: Message):
    if message.from_user.id != ADMIN_ID:
        return
    parts = (message.text or "").split()
    if len(parts) != 2 or not parts[1].isdigit():
        await message.answer("⚠️ Namuna: <code>/givepro 123456789</code>", parse_mode=ParseMode.HTML)
        return
    target_id = int(parts[1])
    await give_pro(target_id)
    await message.answer(f"✅ <code>{target_id}</code> foydalanuvchiga PRO berildi.", parse_mode=ParseMode.HTML)


@router.message(Command("delpro"))
async def cmd_del_pro(message: Message):
    if message.from_user.id != ADMIN_ID:
        return
    parts = (message.text or "").split()
    if len(parts) != 2 or not parts[1].isdigit():
        await message.answer("⚠️ Namuna: <code>/delpro 123456789</code>", parse_mode=ParseMode.HTML)
        return
    target_id = int(parts[1])
    await remove_pro(target_id)
    await message.answer(f"✅ <code>{target_id}</code> dan PRO olib tashlandi.", parse_mode=ParseMode.HTML)


@router.message(Command("setprice"))
async def cmd_set_price(message: Message):
    if message.from_user.id != ADMIN_ID:
        return
    parts = (message.text or "").split()
    if len(parts) != 2 or not parts[1].isdigit() or int(parts[1]) <= 0:
        await message.answer("⚠️ Namuna: <code>/setprice 50</code>", parse_mode=ParseMode.HTML)
        return
    price = int(parts[1])
    await set_ppt_pro_price(price)
    await message.answer(f"✅ PRO narxi <b>{price} Stars</b> etib belgilandi.", parse_mode=ParseMode.HTML)


@router.message(Command("userinfo"))
async def cmd_user_info(message: Message):
    if message.from_user.id != ADMIN_ID:
        return
    parts = (message.text or "").split()
    if len(parts) != 2 or not parts[1].isdigit():
        await message.answer("⚠️ Namuna: <code>/userinfo 123456789</code>", parse_mode=ParseMode.HTML)
        return
    target_id = int(parts[1])
    user = await get_user_by_id(target_id)
    if not user:
        await message.answer("❌ Bunday foydalanuvchi bazada topilmadi.")
        return
    safe_name = html.escape(user["full_name"] or "Noma'lum")
    await message.answer(
        f"👤 <b>Foydalanuvchi ma'lumoti</b>\n\n"
        f"🆔 ID: <code>{user['user_id']}</code>\n"
        f"🏷 Ism: <b>{safe_name}</b>\n"
        f"💎 PRO: <b>{'Ha' if user['is_pro'] else 'Yoʻq'}</b>\n"
        f"📊 Haftalik ishlatgan: <b>{user['weekly_used']}/{WEEKLY_FREE_LIMIT}</b>\n"
        f"🎯 Jami yaratgan: <b>{user['total_generated']} ta</b>",
        parse_mode=ParseMode.HTML,
    )


@router.callback_query(F.data == "admin:broadcast")
async def start_broadcast(callback: CallbackQuery, state: FSMContext):
    if callback.from_user.id != ADMIN_ID:
        return
    await callback.answer()
    await callback.message.answer(
        "📢 Barcha foydalanuvchilarga yuboriladigan xabarni yozing (bekor qilish uchun /cancel):",
        reply_markup=get_cancel_keyboard(),
    )
    await state.set_state(PresStates.waiting_for_broadcast)


@router.message(PresStates.waiting_for_broadcast)
async def send_broadcast(message: Message, state: FSMContext):
    if message.from_user.id != ADMIN_ID:
        return
    await state.clear()

    user_ids = await get_all_user_ids()
    total = len(user_ids)
    sent, failed = 0, 0
    status = await message.answer(f"⏳ Yuborilmoqda (0/{total})...", reply_markup=get_main_menu_keyboard())

    for i, uid in enumerate(user_ids, start=1):
        try:
            await message.copy_to(uid)
            sent += 1
        except Exception:
            failed += 1
        if i % 25 == 0 or i == total:
            try:
                await status.edit_text(f"⏳ Yuborilmoqda ({i}/{total})...")
            except Exception:
                pass
        await asyncio.sleep(0.05)

    await status.edit_text(
        f"✅ Xabar yuborildi: <b>{sent} ta</b>\n❌ Yetib bormadi: <b>{failed} ta</b>",
        parse_mode=ParseMode.HTML,
    )


# ==============================================================================
# FALLBACK HANDLERLAR (TO'G'RIDAN-TO'G'RI MAVZU YOKI FAYL YUBORILGANDA)
# ==============================================================================
@router.message(StateFilter(None), F.document)
async def fallback_document(message: Message, state: FSMContext, bot: Bot):
    await _handle_document_input(message, state, bot)


@router.message(StateFilter(None), F.text, ~F.text.startswith("/"))
async def fallback_text(message: Message, state: FSMContext):
    await _handle_text_input(message, state)


# ==============================================================================
# WEBHOOK VA POLLING ISHGA TUSHIRISH
# ==============================================================================
async def health_check(request: web.Request) -> web.Response:
    return web.Response(text="Bot is running!")


async def _register_commands(bot: Bot) -> None:
    await bot.set_my_commands(
        [
            BotCommand(command="start", description="Bosh menyu"),
            BotCommand(command="profile", description="Profil va haftalik limit"),
            BotCommand(command="pro", description="PRO obuna haqida"),
            BotCommand(command="help", description="Foydalanish yo'riqnomasi"),
            BotCommand(command="cancel", description="Joriy amalni bekor qilish"),
        ]
    )


async def main() -> None:
    if not BOT_TOKEN or BOT_TOKEN == "YOUR_PPT_BOT_TOKEN":
        raise RuntimeError("BOT_TOKEN environment variable sozlanmagan!")
    if not GEMINI_API_KEYS and not GROQ_API_KEY and not OPENROUTER_API_KEY:
        logger.warning("DIQQAT: Hech qanday AI API kaliti topilmadi! API_KEYS yoki GROQ_API_KEY ni sozlang.")

    await init_db()
    await get_http_session()

    bot = Bot(token=BOT_TOKEN)
    dp = Dispatcher()
    dp.include_router(router)
    use_webhook = should_use_webhook()

    app = web.Application()
    app.router.add_get("/", health_check)
    app.router.add_get("/health", health_check)

    if use_webhook:
        webhook_handler = SimpleRequestHandler(
            dispatcher=dp,
            bot=bot,
            secret_token=WEBHOOK_SECRET,
        )
        webhook_handler.register(app, path=WEBHOOK_PATH)
        setup_application(app, dp, bot=bot)

    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", PORT)
    await site.start()
    logger.info("HTTP server 0.0.0.0:%d da ishga tushdi (rejim=%s).", PORT, "WEBHOOK" if use_webhook else "POLLING")

    try:
        await _register_commands(bot)
        logger.info(
            "Prezentatsiya boti ishga tushdi | Gemini kalitlar: %d | Modellar: %s | Zaxira: Groq=%s OpenRouter=%s",
            len(GEMINI_API_KEYS),
            ", ".join(GEMINI_MODELS),
            bool(GROQ_API_KEY),
            bool(OPENROUTER_API_KEY),
        )

        if use_webhook:
            full_webhook_url = f"{WEBHOOK_BASE_URL}{WEBHOOK_PATH}"
            await bot.set_webhook(
                url=full_webhook_url,
                secret_token=WEBHOOK_SECRET,
                drop_pending_updates=True,
            )
            logger.info("Telegram Webhook ulandi: %s/webhook/***", WEBHOOK_BASE_URL)

            stop_event = asyncio.Event()
            loop = asyncio.get_running_loop()
            for sig in (signal.SIGINT, signal.SIGTERM):
                try:
                    loop.add_signal_handler(sig, stop_event.set)
                except NotImplementedError:
                    pass
            await stop_event.wait()
        else:
            await bot.delete_webhook(drop_pending_updates=True)
            await dp.start_polling(bot)
    finally:
        await runner.cleanup()
        await bot.session.close()
        await close_http_session()
        await close_db()


if __name__ == "__main__":
    asyncio.run(main())
