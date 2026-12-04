import io
import os
import re
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from typing import List, Optional

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from config import LANGUAGES, RGB, ThemePalette, USE_CUSTOM_TEMPLATES, logger
from models import PresentationData, SlideContent

_INVALID_XML_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def _clean_xml_text(text: str) -> str:
    return _INVALID_XML_CHARS_RE.sub("", text or "").strip()


def calculate_optimal_font_size(points: List[str], has_image: bool) -> Pt:
    total_chars = sum(len(p) for p in points)
    count = len(points)
    if has_image:
        if total_chars > 380 or count >= 5:
            return Pt(14)
        if total_chars > 270:
            return Pt(16)
        if total_chars > 180:
            return Pt(17)
        return Pt(19)
    else:
        if total_chars > 460 or count >= 5:
            return Pt(16)
        if total_chars > 320:
            return Pt(18)
        return Pt(20)


def _add_rect(
    slide,
    left,
    top,
    width,
    height,
    color: RGB,
    rounded: bool = False,
    border_color: Optional[RGB] = None,
    border_pt: int = 1,
):
    """Toza OOXML to'rtburchak (PowerPoint / iOS / Keynote da 100% bexato ochiladi)."""
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*color)

    if border_color is not None:
        shape.line.color.rgb = RGBColor(*border_color)
        shape.line.width = Pt(border_pt)
    else:
        shape.line.color.rgb = RGBColor(*color)
        shape.line.width = Pt(0)
    return shape


def _set_slide_bg(slide, color: RGB) -> None:
    _add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(7.5), color)


def _set_run_text(
    paragraph,
    text: str,
    font_name: str,
    font_size: Pt,
    color: RGB,
    bold: bool = False,
    align: Optional[PP_ALIGN] = None,
) -> None:
    if align is not None:
        paragraph.alignment = align
    run = paragraph.add_run()
    run.text = _clean_xml_text(text)
    run.font.name = font_name
    run.font.size = font_size
    run.font.bold = bold
    run.font.color.rgb = RGBColor(*color)


def _validate_pptx_archive(pptx_path: str) -> None:
    with zipfile.ZipFile(pptx_path, "r") as zf:
        bad_file = zf.testzip()
        if bad_file:
            raise RuntimeError(f"PPTX ZIP buzilgan: {bad_file}")
        for name in zf.namelist():
            if name.endswith((".xml", ".rels")):
                ET.fromstring(zf.read(name))


def _draw_slide_chrome(
    slide,
    theme: ThemePalette,
    slide_num: int,
    total_slides: int,
    slide_title: str,
    short_main_title: str,
) -> None:
    """Har bir asosiy slayd uchun yagona header banner + raqam nishoni + footer."""
    _set_slide_bg(slide, theme.bg_slide)
    _add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(1.22), theme.header_bg)
    _add_rect(slide, Inches(0), Inches(1.22), Inches(13.333), Inches(0.06), theme.secondary)

    _add_rect(slide, Inches(0.6), Inches(0.32), Inches(0.72), Inches(0.58), theme.primary, rounded=True)
    num_tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.32), Inches(0.72), Inches(0.58))
    num_tf = num_tb.text_frame
    num_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    _set_run_text(
        num_tf.paragraphs[0],
        f"{slide_num - 1:02d}",
        theme.font_name,
        Pt(16),
        theme.badge_text,
        bold=True,
        align=PP_ALIGN.CENTER,
    )

    clean_title = _clean_xml_text(slide_title)
    st_box = slide.shapes.add_textbox(Inches(1.5), Inches(0.24), Inches(11.2), Inches(0.76))
    st_tf = st_box.text_frame
    st_tf.word_wrap = True
    st_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    _set_run_text(
        st_tf.paragraphs[0],
        clean_title,
        theme.font_name,
        Pt(23 if len(clean_title) > 48 else 26),
        theme.header_text,
        bold=True,
    )

    f_left = slide.shapes.add_textbox(Inches(0.65), Inches(6.95), Inches(9.5), Inches(0.35))
    _set_run_text(f_left.text_frame.paragraphs[0], short_main_title, theme.font_name, Pt(10), theme.muted_text)

    f_right = slide.shapes.add_textbox(Inches(11.3), Inches(6.95), Inches(1.38), Inches(0.35))
    _set_run_text(
        f_right.text_frame.paragraphs[0],
        f"{slide_num} / {total_slides}",
        theme.font_name,
        Pt(10),
        theme.muted_text,
        bold=True,
        align=PP_ALIGN.RIGHT,
    )


def _render_layout_image_text(
    slide,
    slide_info: SlideContent,
    img_bytes: Optional[bytes],
    theme: ThemePalette,
    idx: int,
) -> None:
    has_image = img_bytes is not None
    image_on_left = has_image and (idx % 2 == 1)

    if has_image:
        if image_on_left:
            img_left, card_left = Inches(0.65), Inches(6.25)
            img_width, card_width = Inches(5.25), Inches(6.43)
        else:
            card_left, img_left = Inches(0.65), Inches(7.43)
            card_width, img_width = Inches(6.43), Inches(5.25)

        img_top = Inches(1.92)
        img_height = Inches(3.94)
        _add_rect(slide, img_left + Inches(0.12), img_top + Inches(0.12), img_width, img_height, theme.secondary)
        try:
            slide.shapes.add_picture(
                io.BytesIO(img_bytes),
                left=img_left,
                top=img_top,
                width=img_width,
                height=img_height,
            )
        except Exception as img_err:
            logger.warning("Rasm joylashtirishda xatolik (slayd %d): %s", idx, img_err)
    else:
        card_left = Inches(0.65)
        card_width = Inches(12.03)

    card_top = Inches(1.62)
    card_height = Inches(5.1)
    _add_rect(
        slide,
        card_left,
        card_top,
        card_width,
        card_height,
        theme.card_bg,
        rounded=True,
        border_color=theme.card_border,
        border_pt=1,
    )
    _add_rect(slide, card_left, card_top + Inches(0.25), Inches(0.1), card_height - Inches(0.5), theme.primary)

    body_box = slide.shapes.add_textbox(
        card_left + Inches(0.35),
        card_top + Inches(0.28),
        card_width - Inches(0.6),
        card_height - Inches(0.52),
    )
    tf = body_box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    font_size = calculate_optimal_font_size(slide_info.points, has_image=has_image)

    for p_idx, point in enumerate(slide_info.points):
        p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
        p.space_after = Pt(14 if len(slide_info.points) <= 4 else 10)
        p.line_spacing = 1.22
        _set_run_text(p, "▪  ", theme.font_name, font_size, theme.primary, bold=True)
        _set_run_text(p, point, theme.font_name, font_size, theme.body_text)


def _render_layout_two_columns(slide, slide_info: SlideContent, theme: ThemePalette) -> None:
    pts = slide_info.points or []
    mid = max(1, (len(pts) + 1) // 2)
    left_pts = pts[:mid]
    right_pts = pts[mid:] or pts[:1]
    col_titles = slide_info.column_titles if len(slide_info.column_titles) >= 2 else ["01", "02"]

    col_specs = [
        (Inches(0.65), col_titles[0], left_pts, theme.primary),
        (Inches(6.85), col_titles[1], right_pts, theme.secondary),
    ]
    col_w = Inches(5.83)
    card_top = Inches(1.68)
    card_h = Inches(4.98)

    for col_x, col_heading, col_points, accent in col_specs:
        _add_rect(
            slide,
            col_x,
            card_top,
            col_w,
            card_h,
            theme.card_bg,
            rounded=True,
            border_color=theme.card_border,
            border_pt=1,
        )
        # Ustun yuqori aksent chizig'i va sarlavha
        _add_rect(slide, col_x, card_top, col_w, Inches(0.14), accent)
        h_box = slide.shapes.add_textbox(col_x + Inches(0.32), card_top + Inches(0.32), col_w - Inches(0.64), Inches(0.6))
        h_tf = h_box.text_frame
        h_tf.word_wrap = True
        _set_run_text(h_tf.paragraphs[0], col_heading, theme.font_name, Pt(20), accent, bold=True)

        _add_rect(slide, col_x + Inches(0.32), card_top + Inches(0.96), Inches(1.4), Inches(0.05), accent)

        b_box = slide.shapes.add_textbox(
            col_x + Inches(0.32),
            card_top + Inches(1.2),
            col_w - Inches(0.64),
            card_h - Inches(1.45),
        )
        tf = b_box.text_frame
        tf.word_wrap = True
        font_size = Pt(16 if sum(len(x) for x in col_points) > 190 else 18)
        for p_idx, pt_text in enumerate(col_points):
            p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
            p.space_after = Pt(14)
            p.line_spacing = 1.22
            _set_run_text(p, "▪  ", theme.font_name, font_size, accent, bold=True)
            _set_run_text(p, pt_text, theme.font_name, font_size, theme.body_text)


def _render_layout_stats_cards(slide, slide_info: SlideContent, theme: ThemePalette) -> None:
    stats = slide_info.stats[:3]
    if len(stats) < 3:
        # Agar AI stats ni kam bergan bo'lsa, points dan chiroyli kartalar yasaymiz
        fallback_items = []
        for i, pt_text in enumerate(slide_info.points[:3], start=1):
            fallback_items.append((f"0{i}", pt_text))
        while len(fallback_items) < 3:
            fallback_items.append((f"0{len(fallback_items) + 1}", slide_info.title))
        cards = fallback_items
    else:
        cards = [(s.value, s.label) for s in stats]

    card_w = Inches(3.78)
    gap = Inches(0.34)
    start_x = Inches(0.65)
    card_top = Inches(1.85)
    card_h = Inches(4.55)

    for idx, (val_text, desc_text) in enumerate(cards):
        cx = start_x + idx * (card_w + gap)
        accent = theme.primary if idx % 2 == 0 else theme.secondary
        _add_rect(
            slide,
            cx,
            card_top,
            card_w,
            card_h,
            theme.card_bg,
            rounded=True,
            border_color=theme.card_border,
            border_pt=1,
        )
        _add_rect(slide, cx, card_top, card_w, Inches(0.16), accent)

        val_box = slide.shapes.add_textbox(cx + Inches(0.28), card_top + Inches(0.55), card_w - Inches(0.56), Inches(1.25))
        vtf = val_box.text_frame
        vtf.word_wrap = True
        vtf.vertical_anchor = MSO_ANCHOR.MIDDLE
        val_size = Pt(28 if len(val_text) > 10 else 38)
        _set_run_text(vtf.paragraphs[0], val_text, theme.font_name, val_size, accent, bold=True, align=PP_ALIGN.CENTER)

        _add_rect(slide, cx + Inches(1.15), card_top + Inches(1.95), Inches(1.48), Inches(0.06), accent)

        lbl_box = slide.shapes.add_textbox(cx + Inches(0.3), card_top + Inches(2.2), card_w - Inches(0.6), Inches(2.05))
        ltf = lbl_box.text_frame
        ltf.word_wrap = True
        _set_run_text(
            ltf.paragraphs[0],
            desc_text,
            theme.font_name,
            Pt(16),
            theme.body_text,
            align=PP_ALIGN.CENTER,
        )


def _render_layout_timeline(slide, slide_info: SlideContent, theme: ThemePalette) -> None:
    steps = (slide_info.points or [slide_info.title])[:4]
    n = len(steps)
    total_w = 12.03
    gap = 0.28
    step_w = (total_w - gap * (n - 1)) / n
    start_x = 0.65

    # Gorizontal ulovchi chiziq
    line_y = 2.38
    _add_rect(slide, Inches(start_x + 0.5), Inches(line_y), Inches(total_w - 1.0), Inches(0.08), theme.secondary)

    for idx, step_text in enumerate(steps):
        sx = start_x + idx * (step_w + gap)
        accent = theme.primary if idx % 2 == 0 else theme.secondary

        # Doira / bosqich raqami bloki
        badge_w = 0.86
        badge_x = sx + (step_w - badge_w) / 2
        _add_rect(slide, Inches(badge_x), Inches(1.98), Inches(badge_w), Inches(0.86), accent, rounded=True)
        b_tb = slide.shapes.add_textbox(Inches(badge_x), Inches(1.98), Inches(badge_w), Inches(0.86))
        b_tf = b_tb.text_frame
        b_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        _set_run_text(
            b_tf.paragraphs[0],
            f"0{idx + 1}",
            theme.font_name,
            Pt(20),
            theme.badge_text,
            bold=True,
            align=PP_ALIGN.CENTER,
        )

        # Pastki bosqich kartasi
        card_y = 3.12
        card_h = 3.45
        _add_rect(
            slide,
            Inches(sx),
            Inches(card_y),
            Inches(step_w),
            Inches(card_h),
            theme.card_bg,
            rounded=True,
            border_color=theme.card_border,
            border_pt=1,
        )
        _add_rect(slide, Inches(sx), Inches(card_y), Inches(step_w), Inches(0.1), accent)

        t_box = slide.shapes.add_textbox(
            Inches(sx + 0.22),
            Inches(card_y + 0.3),
            Inches(step_w - 0.44),
            Inches(card_h - 0.5),
        )
        ttf = t_box.text_frame
        ttf.word_wrap = True
        ttf.vertical_anchor = MSO_ANCHOR.MIDDLE
        _set_run_text(
            ttf.paragraphs[0],
            step_text,
            theme.font_name,
            Pt(15 if n >= 4 else 17),
            theme.body_text,
            align=PP_ALIGN.CENTER,
        )


def _build_styled_pptx(
    data: PresentationData,
    images: List[Optional[bytes]],
    theme: ThemePalette,
    lang_key: str,
    style_label: str,
    author_name: str,
    output_path: str,
) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    _, _, conclusion_heading, thank_you_text = LANGUAGES[lang_key]
    total_slides = len(data.slides) + 2
    today_str = datetime.now().strftime("%d.%m.%Y")
    clean_style_badge = re.sub(r"^[^\w]+", "", style_label).strip().upper() or "PRESENTATION"
    main_title_clean = _clean_xml_text(data.main_title)
    subtitle_clean = _clean_xml_text(data.subtitle)

    # 1. MUQOVA SLAYDI
    cover = prs.slides.add_slide(blank_layout)
    _set_slide_bg(cover, theme.bg_cover)
    _add_rect(cover, Inches(0), Inches(0), Inches(0.35), Inches(7.5), theme.primary)
    _add_rect(cover, Inches(10.55), Inches(0), Inches(2.783), Inches(7.5), theme.primary)
    _add_rect(cover, Inches(10.18), Inches(0), Inches(0.37), Inches(7.5), theme.secondary)
    _add_rect(cover, Inches(11.15), Inches(1.1), Inches(1.6), Inches(1.6), theme.bg_cover, rounded=True)
    _add_rect(cover, Inches(11.15), Inches(3.15), Inches(1.6), Inches(0.22), theme.secondary)
    _add_rect(cover, Inches(11.15), Inches(3.6), Inches(1.1), Inches(0.22), theme.bg_cover)

    _add_rect(cover, Inches(0.95), Inches(0.95), Inches(3.4), Inches(0.5), theme.primary, rounded=True)
    badge_tb = cover.shapes.add_textbox(Inches(0.95), Inches(0.95), Inches(3.4), Inches(0.5))
    badge_tf = badge_tb.text_frame
    badge_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    _set_run_text(
        badge_tf.paragraphs[0],
        clean_style_badge,
        theme.font_name,
        Pt(11),
        theme.badge_text,
        bold=True,
        align=PP_ALIGN.CENTER,
    )

    title_box = cover.shapes.add_textbox(Inches(0.95), Inches(1.8), Inches(8.8), Inches(2.45))
    title_tf = title_box.text_frame
    title_tf.word_wrap = True
    _set_run_text(
        title_tf.paragraphs[0],
        main_title_clean,
        theme.font_name,
        Pt(34 if len(main_title_clean) > 55 else 42),
        theme.cover_title,
        bold=True,
    )

    _add_rect(cover, Inches(0.95), Inches(4.4), Inches(2.3), Inches(0.09), theme.secondary)

    sub_box = cover.shapes.add_textbox(Inches(0.95), Inches(4.72), Inches(8.6), Inches(1.35))
    sub_tf = sub_box.text_frame
    sub_tf.word_wrap = True
    _set_run_text(sub_tf.paragraphs[0], subtitle_clean, theme.font_name, Pt(19), theme.cover_subtitle)

    clean_author = _clean_xml_text(author_name)
    footer_meta = f"{clean_author}  •  {today_str}" if clean_author else today_str
    meta_box = cover.shapes.add_textbox(Inches(0.95), Inches(6.55), Inches(8.5), Inches(0.45))
    _set_run_text(meta_box.text_frame.paragraphs[0], footer_meta, theme.font_name, Pt(13), theme.cover_subtitle)

    # 2. MAZMUNLI SLAYDLAR (4 XIL MAKET)
    short_main_title = main_title_clean[:48] + ("..." if len(main_title_clean) > 48 else "")

    for idx, (slide_info, img_bytes) in enumerate(zip(data.slides, images), start=2):
        slide = prs.slides.add_slide(blank_layout)
        _draw_slide_chrome(slide, theme, idx, total_slides, slide_info.title, short_main_title)

        layout = slide_info.layout_type
        if layout == "two_columns":
            _render_layout_two_columns(slide, slide_info, theme)
        elif layout == "stats_cards":
            _render_layout_stats_cards(slide, slide_info, theme)
        elif layout == "timeline":
            _render_layout_timeline(slide, slide_info, theme)
        else:
            _render_layout_image_text(slide, slide_info, img_bytes, theme, idx)

    # 3. YAKUNIY XULOSA VA RAHMAT SLAYDI
    closing = prs.slides.add_slide(blank_layout)
    _set_slide_bg(closing, theme.bg_cover)
    _add_rect(closing, Inches(0), Inches(0), Inches(13.333), Inches(0.18), theme.primary)
    _add_rect(closing, Inches(0), Inches(7.32), Inches(13.333), Inches(0.18), theme.secondary)

    ch_box = closing.shapes.add_textbox(Inches(0.95), Inches(0.72), Inches(11.4), Inches(0.85))
    _set_run_text(ch_box.text_frame.paragraphs[0], conclusion_heading, theme.font_name, Pt(32), theme.cover_title, bold=True)
    _add_rect(closing, Inches(0.95), Inches(1.62), Inches(2.4), Inches(0.08), theme.secondary)

    conclusions = data.conclusion_points or [s.title for s in data.slides[:3]]
    c_box = closing.shapes.add_textbox(Inches(0.95), Inches(2.0), Inches(11.4), Inches(3.25))
    c_tf = c_box.text_frame
    c_tf.word_wrap = True
    for c_idx, point in enumerate(conclusions[:4]):
        p = c_tf.paragraphs[0] if c_idx == 0 else c_tf.add_paragraph()
        p.space_after = Pt(16)
        p.line_spacing = 1.25
        _set_run_text(p, "✓  ", theme.font_name, Pt(20), theme.primary, bold=True)
        _set_run_text(p, point, theme.font_name, Pt(19), theme.cover_title)

    ty_box = closing.shapes.add_textbox(Inches(0.95), Inches(5.65), Inches(11.4), Inches(0.9))
    _set_run_text(ty_box.text_frame.paragraphs[0], thank_you_text, theme.font_name, Pt(28), theme.secondary, bold=True)

    prs.save(output_path)
    _validate_pptx_archive(output_path)


def build_pptx_with_template(
    data: PresentationData,
    images: List[Optional[bytes]],
    theme: ThemePalette,
    lang_key: str,
    style_label: str,
    author_name: str,
    output_path: str,
) -> None:
    if USE_CUSTOM_TEMPLATES and theme.template_path and os.path.exists(theme.template_path):
        prs = Presentation(theme.template_path)
        for i in range(len(prs.slides) - 1, -1, -1):
            rId = prs.slides._sldIdLst[i].rId
            prs.part.drop_rel(rId)
            del prs.slides._sldIdLst[i]

        cover = prs.slides.add_slide(prs.slide_layouts[0])
        if cover.shapes.title:
            cover.shapes.title.text = _clean_xml_text(data.main_title)
        for shape in cover.placeholders:
            if shape.placeholder_format.idx == 1:
                shape.text = _clean_xml_text(data.subtitle)
                break

        content_layout = prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0]
        for slide_info, img_bytes in zip(data.slides, images):
            slide = prs.slides.add_slide(content_layout)
            if slide.shapes.title:
                slide.shapes.title.text = _clean_xml_text(slide_info.title)
            body_shape = next((s for s in slide.placeholders if s.placeholder_format.idx == 1), None)
            if body_shape:
                if img_bytes:
                    body_shape.left = Inches(0.7)
                    body_shape.width = Inches(6.3)
                tf = body_shape.text_frame
                tf.clear()
                tf.word_wrap = True
                font_size = calculate_optimal_font_size(slide_info.points, has_image=bool(img_bytes))
                for i, point in enumerate(slide_info.points):
                    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    _set_run_text(p, point, theme.font_name, font_size, theme.body_text)
            if img_bytes:
                try:
                    slide.shapes.add_picture(
                        io.BytesIO(img_bytes), left=Inches(7.4), top=Inches(1.8), width=Inches(5.2), height=Inches(3.9)
                    )
                except Exception as img_err:
                    logger.warning("Shablonda rasm qo'yishda xato: %s", img_err)

        prs.save(output_path)
        _validate_pptx_archive(output_path)
        return

    _build_styled_pptx(
        data=data,
        images=images,
        theme=theme,
        lang_key=lang_key,
        style_label=style_label,
        author_name=author_name,
        output_path=output_path,
    )
