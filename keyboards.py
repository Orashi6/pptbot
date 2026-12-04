from aiogram.types import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
)

from config import (
    BTN_CANCEL,
    BTN_CREATE_PRES,
    BTN_HELP,
    BTN_PRO,
    BTN_PROFILE,
    GIFT_BOT_USERNAME,
    LANGUAGES,
    STYLES,
    THEMES,
)
from db import get_ppt_pro_price


def get_main_menu_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text=BTN_CREATE_PRES)],
            [KeyboardButton(text=BTN_PROFILE), KeyboardButton(text=BTN_PRO)],
            [KeyboardButton(text=BTN_HELP)],
        ],
        resize_keyboard=True,
    )


def get_cancel_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text=BTN_CANCEL)]],
        resize_keyboard=True,
    )


def get_count_keyboard(max_slides: int) -> ReplyKeyboardMarkup:
    if max_slides >= 20:
        buttons = [
            [KeyboardButton(text="5"), KeyboardButton(text="7"), KeyboardButton(text="10")],
            [KeyboardButton(text="12"), KeyboardButton(text="15"), KeyboardButton(text="20")],
            [KeyboardButton(text=BTN_CANCEL)],
        ]
    else:
        buttons = [
            [KeyboardButton(text="5"), KeyboardButton(text="7"), KeyboardButton(text="10")],
            [KeyboardButton(text=BTN_CANCEL)],
        ]
    return ReplyKeyboardMarkup(keyboard=buttons, resize_keyboard=True, one_time_keyboard=True)


def get_lang_keyboard() -> InlineKeyboardMarkup:
    buttons = [
        [InlineKeyboardButton(text=label, callback_data=f"lang:{key}")]
        for key, (label, _, _, _) in LANGUAGES.items()
    ]
    buttons.append([InlineKeyboardButton(text=BTN_CANCEL, callback_data="nav:cancel")])
    return InlineKeyboardMarkup(inline_keyboard=buttons)


def get_style_keyboard() -> InlineKeyboardMarkup:
    buttons = [
        [InlineKeyboardButton(text=label, callback_data=f"style:{key}")]
        for key, (label, _) in STYLES.items()
    ]
    buttons.append(
        [
            InlineKeyboardButton(text="⬅️ Orqaga", callback_data="nav:back_to_lang"),
            InlineKeyboardButton(text=BTN_CANCEL, callback_data="nav:cancel"),
        ]
    )
    return InlineKeyboardMarkup(inline_keyboard=buttons)


def get_template_keyboard(is_pro_user: bool = False) -> InlineKeyboardMarkup:
    buttons = [
        [
            InlineKeyboardButton(
                text="🤖 AI Avto-dizayn (Mavzuga mos ranglar) ✨",
                callback_data="tpl:auto",
            )
        ],
        [
            InlineKeyboardButton(text=THEMES["dark"].label, callback_data="tpl:dark"),
            InlineKeyboardButton(text=THEMES["business"].label, callback_data="tpl:business"),
        ],
        [
            InlineKeyboardButton(text=THEMES["minimal"].label, callback_data="tpl:minimal"),
            InlineKeyboardButton(text=THEMES["academic"].label, callback_data="tpl:academic"),
        ],
        [
            InlineKeyboardButton(text=THEMES["creative"].label, callback_data="tpl:creative"),
        ],
    ]
    if is_pro_user:
        buttons.append(
            [
                InlineKeyboardButton(
                    text="✨ AI Avto-dizayn + AI chizgan rasmlar (PRO)",
                    callback_data="tpl:auto_ai_img",
                )
            ]
        )
    buttons.append(
        [
            InlineKeyboardButton(text="⬅️ Orqaga", callback_data="nav:back_to_style"),
            InlineKeyboardButton(text=BTN_CANCEL, callback_data="nav:cancel"),
        ]
    )
    return InlineKeyboardMarkup(inline_keyboard=buttons)


def get_outline_confirm_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="✅ Yaratish (.pptx + .pdf)", callback_data="outline:confirm")],
            [
                InlineKeyboardButton(text="🔄 Rejani qayta tuzish", callback_data="outline:regen"),
                InlineKeyboardButton(text=BTN_CANCEL, callback_data="nav:cancel"),
            ],
        ]
    )


def get_post_gen_keyboard(has_restyle: bool = True) -> InlineKeyboardMarkup:
    rows = []
    if has_restyle:
        rows.append(
            [InlineKeyboardButton(text="🎨 Boshqa dizaynda qayta yig'ish (bepul)", callback_data="restyle:menu")]
        )
    rows.append([InlineKeyboardButton(text="➕ Yangi prezentatsiya yaratish", callback_data="action:new_pres")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def get_restyle_keyboard(has_ai_theme: bool) -> InlineKeyboardMarkup:
    rows = []
    if has_ai_theme:
        rows.append([InlineKeyboardButton(text="🤖 AI tanlagan ranglarga qaytish", callback_data="restyle:apply:ai")])
    rows.extend(
        [
            [
                InlineKeyboardButton(text=THEMES["dark"].label, callback_data="restyle:apply:dark"),
                InlineKeyboardButton(text=THEMES["business"].label, callback_data="restyle:apply:business"),
            ],
            [
                InlineKeyboardButton(text=THEMES["minimal"].label, callback_data="restyle:apply:minimal"),
                InlineKeyboardButton(text=THEMES["academic"].label, callback_data="restyle:apply:academic"),
            ],
            [
                InlineKeyboardButton(text=THEMES["creative"].label, callback_data="restyle:apply:creative"),
            ],
            [InlineKeyboardButton(text="✖️ Yopish", callback_data="restyle:close")],
        ]
    )
    return InlineKeyboardMarkup(inline_keyboard=rows)


async def get_pro_keyboard(user_id: int) -> InlineKeyboardMarkup:
    stars = await get_ppt_pro_price()
    pay_url = f"https://t.me/{GIFT_BOT_USERNAME}?start=pay_ppt_pro_{user_id}"
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"⭐ PRO obuna olish — {stars} Stars", url=pay_url)]
        ]
    )
