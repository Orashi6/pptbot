from typing import List, Optional

from pydantic import BaseModel, Field, field_validator

VALID_LAYOUTS = {"image_text", "two_columns", "stats_cards", "timeline"}


class AIColorTheme(BaseModel):
    theme_name: str = Field(
        description="Mavzuga mos qisqa dizayn nomi (masalan: 'Tibbiyot moviy', 'Ekologiya yashil', 'Kiber tungi')"
    )
    mood: str = Field(
        description="Dizayn kayfiyati: texnologiya/kosmos/kiber/kreativ uchun 'dark', ta'lim/tibbiyot/biznes/ekologiya/tarix uchun 'light'"
    )
    bg_cover_hex: str = Field(description="Muqova slaydi uchun chuqur asosiy HEX rang (masalan #0F2942)")
    primary_hex: str = Field(description="Mavzuga mos asosiy aksent HEX rang (masalan #0284C7)")
    secondary_hex: str = Field(description="Uyg'un qo'shimcha bezak HEX rang (masalan #F59E0B)")


class StatItem(BaseModel):
    value: str = Field(description="Katta ko'rsatkich yoki asosiy qisqa sarlavha (masalan: '85%', '3x tezroq', '2030-yil')")
    label: str = Field(description="Ushbu ko'rsatkichga 6-12 so'zlik aniq izoh")


class SlideContent(BaseModel):
    title: str = Field(description="Slayd sarlavhasi (qisqa, 3-7 so'z)")
    layout_type: str = Field(
        default="image_text",
        description=(
            "Slayd maketi turi: 'image_text' (rasm + punktlar), "
            "'two_columns' (2 ustunli taqqoslash/guruhlash), "
            "'stats_cards' (3 ta asosiy raqam/fakt kartasi), "
            "'timeline' (3-4 bosqichli ketma-ket jarayon)"
        ),
    )
    points: List[str] = Field(description="Slaydning asosiy fikrlari (3-4 ta aniq va qisqa punkt)")
    stats: List[StatItem] = Field(
        default_factory=list,
        description="Faqat layout_type='stats_cards' bo'lganda to'ldiriladigan 3 ta muhim ko'rsatkich/fakt",
    )
    column_titles: List[str] = Field(
        default_factory=list,
        description="Faqat layout_type='two_columns' bo'lganda 2 ta ustun sarlavhasi (masalan: ['Afzalliklari', 'Kamchiliklari'])",
    )
    image_query: str = Field(
        default="",
        description="Rasm qidirish yoki AI chizishi uchun 2-4 so'zdan iborat INGLIZCHA kalit so'z",
    )
    speaker_notes: str = Field(
        default="",
        description="Ma'ruzachi (taqdimotchi) ushbu slaydda aytishi uchun 2 jumlalik qisqa nutq eslatmasi",
    )

    @field_validator("layout_type", mode="before")
    @classmethod
    def _normalize_layout(cls, v: str) -> str:
        cleaned = str(v or "image_text").strip().lower()
        return cleaned if cleaned in VALID_LAYOUTS else "image_text"


class PresentationData(BaseModel):
    main_title: str = Field(description="Prezentatsiyaning asosiy sarlavhasi")
    subtitle: str = Field(description="Muqova slaydi uchun qisqa tavsif (1 jumla)")
    slides: List[SlideContent] = Field(description="Asosiy mazmunli slaydlar ro'yxati")
    conclusion_points: List[str] = Field(
        default_factory=list,
        description="Yakuniy xulosa slaydi uchun 2-3 ta eng muhim xulosa punkti",
    )
    color_theme: Optional[AIColorTheme] = Field(
        default=None,
        description="Mavzu, uslub va vaziyatga qarab AI tomonidan tanlangan mos ranglar palitrasi",
    )
