import io
import os
import re
import shutil
import subprocess
import textwrap
from datetime import datetime
from typing import List, Optional

from PIL import Image, ImageDraw, ImageFont, ImageOps

from config import LANGUAGES, RGB, ThemePalette, logger
from models import PresentationData, SlideContent


def _load_ttf(size: int, bold: bool = False) -> ImageFont.ImageFont:
    candidates = (
        [
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
            "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
            "/System/Library/Fonts/Helvetica.ttc",
        ]
        if bold
        else [
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/System/Library/Fonts/Supplemental/Arial.ttf",
            "/System/Library/Fonts/Helvetica.ttc",
        ]
    )
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                continue
    return ImageFont.load_default()


def _draw_wrapped_text(
    draw: ImageDraw.ImageDraw,
    text: str,
    x: int,
    y: int,
    max_width_px: int,
    font: ImageFont.ImageFont,
    color: RGB,
    line_spacing: int = 10,
    max_lines: int = 10,
    center_in_width: Optional[int] = None,
) -> int:
    words = (text or "").split()
    lines: List[str] = []
    current = ""
    for word in words:
        candidate = f"{current} {word}".strip()
        bbox = draw.textbbox((0, 0), candidate, font=font)
        if bbox[2] - bbox[0] <= max_width_px or not current:
            current = candidate
        else:
            lines.append(current)
            current = word
            if len(lines) >= max_lines - 1:
                break
    if current and len(lines) < max_lines:
        lines.append(current)

    cur_y = y
    for line in lines:
        bbox = draw.textbbox((0, 0), line, font=font)
        lw = bbox[2] - bbox[0]
        lh = bbox[3] - bbox[1]
        draw_x = x + max(0, (center_in_width - lw) // 2) if center_in_width else x
        draw.text((draw_x, cur_y), line, font=font, fill=color)
        cur_y += lh + line_spacing
    return cur_y


def _draw_pdf_image_text(
    page: Image.Image,
    d: ImageDraw.ImageDraw,
    s: SlideContent,
    img_bytes: Optional[bytes],
    theme: ThemePalette,
    idx: int,
) -> None:
    has_img = img_bytes is not None
    img_left_side = has_img and (idx % 2 == 1)
    if has_img:
        if img_left_side:
            img_box = (78, 230, 708, 702)
            card_box = (750, 194, 1522, 806)
        else:
            card_box = (78, 194, 850, 806)
            img_box = (892, 230, 1522, 702)

        d.rectangle([img_box[0] + 14, img_box[1] + 14, img_box[2] + 14, img_box[3] + 14], fill=theme.secondary)
        try:
            with Image.open(io.BytesIO(img_bytes)) as pil_img:
                resized = ImageOps.fit(
                    pil_img.convert("RGB"),
                    (img_box[2] - img_box[0], img_box[3] - img_box[1]),
                    method=Image.Resampling.LANCZOS,
                )
                page.paste(resized, (img_box[0], img_box[1]))
        except Exception:
            pass
    else:
        card_box = (78, 194, 1522, 806)

    d.rounded_rectangle(card_box, radius=18, fill=theme.card_bg, outline=theme.card_border, width=2)
    d.rectangle([card_box[0], card_box[1] + 30, card_box[0] + 12, card_box[3] - 30], fill=theme.primary)

    text_x = card_box[0] + 44
    text_w = (card_box[2] - card_box[0]) - 80
    cur_y = card_box[1] + 48
    body_font = _load_ttf(22 if has_img else 26, bold=False)
    for point in s.points:
        d.text((text_x, cur_y), "•", font=_load_ttf(26, bold=True), fill=theme.primary)
        cur_y = _draw_wrapped_text(d, point.strip(), text_x + 28, cur_y + 2, text_w - 30, body_font, theme.body_text, 8, 4)
        cur_y += 18
        if cur_y > card_box[3] - 40:
            break


def _draw_pdf_two_columns(d: ImageDraw.ImageDraw, s: SlideContent, theme: ThemePalette) -> None:
    pts = s.points or []
    mid = max(1, (len(pts) + 1) // 2)
    left_pts = pts[:mid]
    right_pts = pts[mid:] or pts[:1]
    col_titles = s.column_titles if len(s.column_titles) >= 2 else ["01", "02"]

    specs = [
        (78, 778, col_titles[0], left_pts, theme.primary),
        (822, 1522, col_titles[1], right_pts, theme.secondary),
    ]
    f_col_h = _load_ttf(28, bold=True)
    f_body = _load_ttf(23, bold=False)

    for x1, x2, heading, col_pts, accent in specs:
        d.rounded_rectangle([x1, 200, x2, 800], radius=18, fill=theme.card_bg, outline=theme.card_border, width=2)
        d.rectangle([x1, 200, x2, 218], fill=accent)
        _draw_wrapped_text(d, heading, x1 + 38, 240, (x2 - x1) - 76, f_col_h, accent, 6, 2)
        d.rectangle([x1 + 38, 315, x1 + 210, 322], fill=accent)

        cur_y = 352
        for pt_text in col_pts:
            d.text((x1 + 38, cur_y), "•", font=_load_ttf(24, bold=True), fill=accent)
            cur_y = _draw_wrapped_text(d, pt_text.strip(), x1 + 66, cur_y + 2, (x2 - x1) - 104, f_body, theme.body_text, 8, 4)
            cur_y += 20
            if cur_y > 760:
                break


def _draw_pdf_stats_cards(d: ImageDraw.ImageDraw, s: SlideContent, theme: ThemePalette) -> None:
    stats = s.stats[:3]
    if len(stats) < 3:
        cards = [(f"0{i}", pt) for i, pt in enumerate(s.points[:3], start=1)]
        while len(cards) < 3:
            cards.append((f"0{len(cards) + 1}", s.title))
    else:
        cards = [(st.value, st.label) for st in stats]

    card_w = 452
    gap = 44
    start_x = 78
    for i, (val_text, desc_text) in enumerate(cards):
        x1 = start_x + i * (card_w + gap)
        x2 = x1 + card_w
        accent = theme.primary if i % 2 == 0 else theme.secondary
        d.rounded_rectangle([x1, 222, x2, 768], radius=18, fill=theme.card_bg, outline=theme.card_border, width=2)
        d.rectangle([x1, 222, x2, 242], fill=accent)

        f_val = _load_ttf(40 if len(val_text) > 10 else 54, bold=True)
        _draw_wrapped_text(d, val_text, x1 + 28, 310, card_w - 56, f_val, accent, 8, 2, center_in_width=card_w - 56)
        d.rectangle([x1 + 145, 456, x2 - 145, 464], fill=accent)
        _draw_wrapped_text(
            d, desc_text, x1 + 34, 495, card_w - 68, _load_ttf(22, bold=False), theme.body_text, 10, 6, center_in_width=card_w - 68
        )


def _draw_pdf_timeline(d: ImageDraw.ImageDraw, s: SlideContent, theme: ThemePalette) -> None:
    steps = (s.points or [s.title])[:4]
    n = len(steps)
    total_w = 1444
    gap = 34
    step_w = (total_w - gap * (n - 1)) // n
    start_x = 78

    d.rectangle([start_x + 60, 286, start_x + total_w - 60, 296], fill=theme.secondary)

    for i, step_text in enumerate(steps):
        x1 = start_x + i * (step_w + gap)
        x2 = x1 + step_w
        accent = theme.primary if i % 2 == 0 else theme.secondary

        bx1 = x1 + (step_w - 96) // 2
        d.rounded_rectangle([bx1, 242, bx1 + 96, 338], radius=18, fill=accent)
        d.text((bx1 + 28, 272), f"0{i + 1}", font=_load_ttf(28, bold=True), fill=theme.badge_text)

        d.rounded_rectangle([x1, 376, x2, 786], radius=18, fill=theme.card_bg, outline=theme.card_border, width=2)
        d.rectangle([x1, 376, x2, 390], fill=accent)
        f_step = _load_ttf(21 if n >= 4 else 23, bold=False)
        _draw_wrapped_text(
            d, step_text, x1 + 26, 435, step_w - 52, f_step, theme.body_text, 10, 8, center_in_width=step_w - 52
        )


def render_slides_to_pdf_pillow(
    data: PresentationData,
    images: List[Optional[bytes]],
    theme: ThemePalette,
    lang_key: str,
    style_label: str,
    author_name: str,
    pdf_path: str,
) -> Optional[str]:
    """LibreOffice o'rnatilmagan serverlarda ham barcha 4 xil maketli HD PDF chizib beradi."""
    try:
        _, _, conclusion_heading, thank_you_text = LANGUAGES[lang_key]
        W, H = 1600, 900
        total_slides = len(data.slides) + 2
        today_str = datetime.now().strftime("%d.%m.%Y")
        clean_style = re.sub(r"^[^\w]+", "", style_label).strip().upper() or "PRESENTATION"
        pages: List[Image.Image] = []

        f_cover_title = _load_ttf(56 if len(data.main_title) <= 50 else 44, bold=True)
        f_cover_sub = _load_ttf(28, bold=False)
        f_badge = _load_ttf(18, bold=True)
        f_header = _load_ttf(34, bold=True)
        f_meta = _load_ttf(18, bold=False)
        f_closing_title = _load_ttf(46, bold=True)
        f_thanks = _load_ttf(40, bold=True)

        # 1. Cover slide
        img = Image.new("RGB", (W, H), theme.bg_cover)
        d = ImageDraw.Draw(img)
        d.rectangle([0, 0, 42, H], fill=theme.primary)
        d.rectangle([1265, 0, W, H], fill=theme.primary)
        d.rectangle([1222, 0, 1265, H], fill=theme.secondary)
        d.rounded_rectangle([1335, 130, 1530, 320], radius=16, fill=theme.bg_cover)
        d.rounded_rectangle([1335, 370, 1530, 398], radius=10, fill=theme.secondary)

        d.rounded_rectangle([115, 110, 520, 170], radius=14, fill=theme.primary)
        d.text((145, 128), clean_style[:26], font=f_badge, fill=theme.badge_text)

        y_after = _draw_wrapped_text(d, data.main_title, 115, 225, 1050, f_cover_title, theme.cover_title, 14, 4)
        bar_y = max(y_after + 24, 490)
        d.rectangle([115, bar_y, 385, bar_y + 10], fill=theme.secondary)
        _draw_wrapped_text(d, data.subtitle, 115, bar_y + 36, 1030, f_cover_sub, theme.cover_subtitle, 10, 4)
        footer_meta = f"{author_name}  •  {today_str}" if author_name else today_str
        d.text((115, 795), footer_meta, font=f_meta, fill=theme.cover_subtitle)
        pages.append(img)

        # 2. Content slides (4 layouts)
        short_title = textwrap.shorten(data.main_title, width=55, placeholder="...")
        for idx, (s, img_bytes) in enumerate(zip(data.slides, images), start=2):
            page = Image.new("RGB", (W, H), theme.bg_slide)
            d = ImageDraw.Draw(page)
            d.rectangle([0, 0, W, 146], fill=theme.header_bg)
            d.rectangle([0, 146, W, 154], fill=theme.secondary)

            d.rounded_rectangle([72, 38, 158, 108], radius=12, fill=theme.primary)
            d.text((95, 55), f"{idx - 1:02d}", font=_load_ttf(26, bold=True), fill=theme.badge_text)
            _draw_wrapped_text(d, s.title, 185, 45, 1340, f_header, theme.header_text, 6, 2)

            if s.layout_type == "two_columns":
                _draw_pdf_two_columns(d, s, theme)
            elif s.layout_type == "stats_cards":
                _draw_pdf_stats_cards(d, s, theme)
            elif s.layout_type == "timeline":
                _draw_pdf_timeline(d, s, theme)
            else:
                _draw_pdf_image_text(page, d, s, img_bytes, theme, idx)

            d.text((78, 842), short_title, font=f_meta, fill=theme.muted_text)
            d.text((1440, 842), f"{idx} / {total_slides}", font=f_meta, fill=theme.muted_text)
            pages.append(page)

        # 3. Closing slide
        closing = Image.new("RGB", (W, H), theme.bg_cover)
        d = ImageDraw.Draw(closing)
        d.rectangle([0, 0, W, 22], fill=theme.primary)
        d.rectangle([0, H - 22, W, H], fill=theme.secondary)
        d.text((115, 92), conclusion_heading, font=f_closing_title, fill=theme.cover_title)
        d.rectangle([115, 175, 405, 185], fill=theme.secondary)

        conclusions = data.conclusion_points or [s.title for s in data.slides[:3]]
        cur_y = 235
        for pt in conclusions[:4]:
            d.text((115, cur_y), "✓", font=_load_ttf(28, bold=True), fill=theme.primary)
            cur_y = _draw_wrapped_text(d, pt.strip(), 160, cur_y, 1320, f_cover_sub, theme.cover_title, 10, 3)
            cur_y += 24
        d.text((115, 695), thank_you_text, font=f_thanks, fill=theme.secondary)
        pages.append(closing)

        pages[0].save(pdf_path, "PDF", resolution=150.0, save_all=True, append_images=pages[1:])
        return pdf_path if os.path.exists(pdf_path) else None
    except Exception as e:
        logger.warning("Pillow PDF yaratishda xatolik: %s", e)
        return None


def convert_pptx_to_pdf(
    pptx_path: str,
    output_dir: str,
    data: PresentationData,
    images: List[Optional[bytes]],
    theme: ThemePalette,
    lang_key: str,
    style_label: str,
    author_name: str,
) -> Optional[str]:
    pdf_path = pptx_path.rsplit(".", 1)[0] + ".pdf"

    if shutil.which("soffice"):
        profile_dir = os.path.join(output_dir, "lo_profile")
        try:
            subprocess.run(
                [
                    "soffice",
                    f"-env:UserInstallation=file://{profile_dir}",
                    "--headless",
                    "--norestore",
                    "--convert-to",
                    "pdf",
                    pptx_path,
                    "--outdir",
                    output_dir,
                ],
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=45,
            )
            if os.path.exists(pdf_path):
                return pdf_path
        except Exception as e:
            logger.warning("LibreOffice PDF konvertatsiya xatosi, Pillow fallback ishlatiladi: %s", e)

    return render_slides_to_pdf_pillow(
        data=data,
        images=images,
        theme=theme,
        lang_key=lang_key,
        style_label=style_label,
        author_name=author_name,
        pdf_path=pdf_path,
    )
