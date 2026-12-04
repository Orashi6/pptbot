import asyncio
import io
import json
import re
import time
from typing import Dict, List, Optional, Set, Tuple

import aiohttp
import docx
from google import genai
from google.genai import errors, types
from pypdf import PdfReader

from config import (
    GEMINI_API_KEYS,
    GEMINI_MODELS,
    GEMINI_TIMEOUT_SEC,
    GROQ_API_KEY,
    GROQ_MODEL,
    OPENROUTER_API_KEY,
    OPENROUTER_MODEL,
    logger,
)
from models import PresentationData

_gemini_clients: Dict[str, genai.Client] = {}
_model_cooldown_until: Dict[str, float] = {}
_key_model_cooldown_until: Dict[Tuple[str, str], float] = {}


class GeminiOverloadedError(RuntimeError):
    """Barcha AI provayderlar vaqtincha band (503 / timeout) bo'lganda."""


def extract_text_from_bytes(file_bytes: bytes, filename: str) -> str:
    """PDF, DOCX (matn + jadvallar) va TXT fayllardan matn ajratib oladi."""
    ext = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""
    text_parts: List[str] = []

    if ext == "pdf":
        reader = PdfReader(io.BytesIO(file_bytes))
        for page in reader.pages[:20]:
            extracted = page.extract_text()
            if extracted and extracted.strip():
                text_parts.append(extracted.strip())
    elif ext == "docx":
        document = docx.Document(io.BytesIO(file_bytes))
        for para in document.paragraphs:
            if para.text.strip():
                text_parts.append(para.text.strip())
        for table in document.tables:
            for row in table.rows:
                row_cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                if row_cells:
                    text_parts.append(" | ".join(row_cells))
    elif ext == "txt":
        for encoding in ("utf-8", "cp1251", "latin-1"):
            try:
                text_parts.append(file_bytes.decode(encoding))
                break
            except UnicodeDecodeError:
                continue

    full_text = "\n".join(text_parts).strip()
    return full_text[:18000]


def get_gemini_client(api_key: str) -> genai.Client:
    client = _gemini_clients.get(api_key)
    if client is None:
        client = genai.Client(api_key=api_key)
        _gemini_clients[api_key] = client
    return client


def _is_invalid_key_error(err: errors.APIError) -> bool:
    code = getattr(err, "code", None)
    msg = str(err).upper()
    if code in (401, 403):
        return True
    if code == 400 and ("API_KEY" in msg or "API KEY" in msg or "PERMISSION" in msg):
        return True
    return False


def _extract_json_payload(raw_text: str) -> str:
    text = (raw_text or "").strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
        text = re.sub(r"\s*```$", "", text)
    # Agar JSON atrofiga qo'shimcha matn qo'shilgan bo'lsa, birinchi '{' dan oxirgi '}' gacha olamiz
    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end != -1 and end > start:
        return text[start : end + 1]
    return text.strip()


async def _generate_via_gemini(
    prompt: str,
    config: types.GenerateContentConfig,
) -> Tuple[object, str]:
    if not GEMINI_API_KEYS:
        raise RuntimeError("Gemini API kalitlari topilmadi")

    last_error: Optional[Exception] = None
    bad_keys: Set[str] = set()
    dead_models: Set[str] = set()
    saw_overload = False

    for pass_idx in range(2):
        now = time.monotonic()
        if pass_idx == 0:
            active_models = [
                m for m in GEMINI_MODELS
                if m not in dead_models and _model_cooldown_until.get(m, 0) <= now
            ]
            cooling_models = [
                m for m in GEMINI_MODELS
                if m not in dead_models and _model_cooldown_until.get(m, 0) > now
            ]
            ordered_models = active_models + cooling_models
        else:
            if not saw_overload:
                break
            await asyncio.sleep(2.0)
            ordered_models = [m for m in GEMINI_MODELS if m not in dead_models]

        for model_name in ordered_models:
            skip_model = False
            keys_order = (
                GEMINI_API_KEYS[1:] + GEMINI_API_KEYS[:1]
                if pass_idx == 1 and len(GEMINI_API_KEYS) > 1
                else GEMINI_API_KEYS
            )

            for key_idx, api_key in enumerate(keys_order, start=1):
                if api_key in bad_keys:
                    continue
                if _key_model_cooldown_until.get((model_name, api_key), 0) > time.monotonic():
                    continue

                client = get_gemini_client(api_key)
                try:
                    response = await asyncio.wait_for(
                        client.aio.models.generate_content(
                            model=model_name,
                            contents=prompt,
                            config=config,
                        ),
                        timeout=GEMINI_TIMEOUT_SEC,
                    )
                    if response and (getattr(response, "parsed", None) or getattr(response, "text", None)):
                        logger.info(
                            "Gemini javob berdi | model=%s | key=#%d | pass=%d",
                            model_name,
                            key_idx,
                            pass_idx + 1,
                        )
                        return response, f"gemini:{model_name}"
                    raise RuntimeError(f"Gemini bo'sh javob qaytardi (model={model_name})")

                except asyncio.TimeoutError:
                    saw_overload = True
                    last_error = TimeoutError(f"Gemini timeout ({GEMINI_TIMEOUT_SEC}s) model={model_name}")
                    logger.warning(
                        "Gemini timeout (%ds) | model=%s | key=#%d -> keyingi modelga o'tilmoqda",
                        GEMINI_TIMEOUT_SEC,
                        model_name,
                        key_idx,
                    )
                    _model_cooldown_until[model_name] = time.monotonic() + 60
                    skip_model = True
                    break

                except errors.APIError as e:
                    last_error = e
                    code = getattr(e, "code", None)
                    err_text = str(e)
                    logger.warning(
                        "Gemini APIError | model=%s | key=#%d | code=%s | %s",
                        model_name,
                        key_idx,
                        code,
                        err_text[:220],
                    )

                    if code == 404:
                        dead_models.add(model_name)
                        _model_cooldown_until[model_name] = time.monotonic() + 3600
                        skip_model = True
                        break

                    if code in (500, 502, 503, 504):
                        saw_overload = True
                        _model_cooldown_until[model_name] = time.monotonic() + 60
                        skip_model = True
                        break

                    if _is_invalid_key_error(e):
                        bad_keys.add(api_key)
                        continue

                    if code == 429:
                        cooldown = 1800 if ("PerDay" in err_text or "per day" in err_text.lower()) else 60
                        _key_model_cooldown_until[(model_name, api_key)] = time.monotonic() + cooldown
                        continue

                    if (
                        code == 400
                        and "thinking" in err_text.lower()
                        and getattr(config, "thinking_config", None) is not None
                    ):
                        try:
                            plain_cfg = config.model_copy(update={"thinking_config": None})
                            response = await asyncio.wait_for(
                                client.aio.models.generate_content(
                                    model=model_name,
                                    contents=prompt,
                                    config=plain_cfg,
                                ),
                                timeout=GEMINI_TIMEOUT_SEC,
                            )
                            if response and (getattr(response, "parsed", None) or getattr(response, "text", None)):
                                logger.info("Gemini javob berdi (thinking_config siz) | model=%s", model_name)
                                return response, f"gemini:{model_name}"
                        except Exception:
                            pass

                    skip_model = True
                    break

                except Exception as e:
                    last_error = e
                    logger.warning("Gemini kutilmagan xato | model=%s | key=#%d | %s", model_name, key_idx, e)
                    continue

            if skip_model:
                continue

    if saw_overload:
        raise GeminiOverloadedError(f"Gemini serverlari vaqtincha band: {last_error}")
    raise RuntimeError(f"Barcha Gemini modellar/kalitlarda xatolik yuz berdi: {last_error}")


async def _generate_via_openai_compat(
    session: aiohttp.ClientSession,
    provider_name: str,
    endpoint_url: str,
    api_key: str,
    model_name: str,
    prompt: str,
    extra_headers: Optional[Dict[str, str]] = None,
) -> Tuple[PresentationData, str]:
    """Groq yoki OpenRouter (OpenAI-compatible) orqali zaxira JSON generatsiya."""
    schema_hint = json.dumps(PresentationData.model_json_schema(), ensure_ascii=False)
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }
    if extra_headers:
        headers.update(extra_headers)

    payload = {
        "model": model_name,
        "temperature": 0.6,
        "response_format": {"type": "json_object"},
        "messages": [
            {
                "role": "system",
                "content": (
                    "You are an expert presentation designer. Respond ONLY with a single valid JSON object "
                    f"strictly matching this JSON Schema (no markdown, no explanation):\n{schema_hint}"
                ),
            },
            {"role": "user", "content": prompt},
        ],
    }

    async with session.post(
        endpoint_url,
        headers=headers,
        json=payload,
        timeout=aiohttp.ClientTimeout(total=GEMINI_TIMEOUT_SEC),
    ) as resp:
        body = await resp.text()
        if resp.status != 200:
            raise RuntimeError(f"{provider_name} HTTP {resp.status}: {body[:220]}")
        data = json.loads(body)
        content = data["choices"][0]["message"]["content"]
        pres = PresentationData.model_validate_json(_extract_json_payload(content))
        logger.info("Zaxira AI javob berdi | provider=%s | model=%s", provider_name, model_name)
        return pres, f"{provider_name}:{model_name}"


async def generate_presentation_content(
    source_text: str,
    slide_count: int,
    lang_instruction: str,
    style_instruction: str,
    is_document: bool = False,
    auto_color: bool = False,
    http_session: Optional[aiohttp.ClientSession] = None,
) -> Tuple[PresentationData, str]:
    """Prezentatsiya matni, xilma-xil maketlar va (ixtiyoriy) AI ranglar palitrasini yaratadi."""
    content_slides_count = max(1, slide_count - 2)

    if is_document:
        task_desc = (
            "Quyidagi hujjat/matn mazmunini chuqur tahlil qilib, uning eng muhim g'oyalaridan "
            "professional prezentatsiya tuzib ber:\n\n"
            f"--- MATN BOSHI ---\n{source_text}\n--- MATN OXIRI ---"
        )
    else:
        task_desc = f"Mavzu: '{source_text}'. Ushbu mavzu bo'yicha professional prezentatsiya tayyorla."

    color_requirement = (
        "\n9. 'color_theme' maydonini ALBATTA to'ldir: mavzu, uslub va taqdimot vaziyatiga eng mos "
        "professional ranglar palitrasini tanla! Masalan: IT/kiber/kosmos/AI uchun to'q ('dark') zamonaviy ranglar; "
        "tibbiyot/ta'lim/ekologiya/biznes/tarix/san'at uchun esa mavzuga xos yorug' ('light') yoki chuqur "
        "garmonik HEX ranglar (bg_cover_hex, primary_hex, secondary_hex) tanla."
        if auto_color
        else ""
    )

    prompt = (
        f"{task_desc}\n\n"
        "Qat'iy talablar:\n"
        f"1. Til: {lang_instruction}.\n"
        f"2. Uslub: {style_instruction}.\n"
        f"3. 'slides' ro'yxatida AYNAN {content_slides_count} ta mazmunli slayd bo'lsin "
        f"(muqova va yakuniy xulosa slaydi bilan jami {slide_count} ta slayd chiqadi).\n"
        "4. Prezentatsiya chiroyli va xilma-xil chiqishi uchun slaydlar orasida 'layout_type' ni aralashtir:\n"
        "   - 'image_text': rasm + 3-4 ta aniq punkt (ko'pchilik slaydlar uchun, taxminan yarmi)\n"
        "   - 'two_columns': 2 ustunli taqqoslash/guruhlash (column_titles ga 2 ta sarlavha, points ga 4 ta punkt — 2 tasi chap, 2 tasi o'ng)\n"
        "   - 'stats_cards': 3 ta muhim raqam/fakt kartasi (stats ro'yxatiga aynan 3 ta {value, label} yoz)\n"
        "   - 'timeline': 3-4 bosqichli ketma-ket jarayon/tarix/reja (points ga 3-4 ta bosqich yoz)\n"
        "5. Har bir punkt qisqa, tushunarli va 10-16 so'z atrofida bo'lsin.\n"
        "6. 'image_query' maydoniga (ayniqsa 'image_text' slaydlar uchun) rasm qidirishga qulay 2-4 so'zdan iborat INGLIZCHA kalit so'z yoz.\n"
        "7. 'speaker_notes' maydoniga ma'ruzachi og'zaki aytishi uchun 1-2 ta qisqa jumla yoz.\n"
        "8. 'conclusion_points' maydoniga prezentatsiyani yakunlovchi 3 ta eng muhim xulosa punktini yoz."
        f"{color_requirement}"
    )

    config_kwargs = {
        "response_mime_type": "application/json",
        "response_schema": PresentationData,
        "temperature": 0.6,
    }
    if hasattr(types, "AutomaticFunctionCallingConfig"):
        config_kwargs["automatic_function_calling"] = types.AutomaticFunctionCallingConfig(disable=True)
    if hasattr(types, "ThinkingConfig"):
        try:
            config_kwargs["thinking_config"] = types.ThinkingConfig(thinking_level="low")
        except Exception:
            pass
    config = types.GenerateContentConfig(**config_kwargs)

    # 1. Asosiy provayder: Gemini
    gemini_err: Optional[Exception] = None
    if GEMINI_API_KEYS:
        for _ in range(2):
            try:
                response, provider_used = await _generate_via_gemini(prompt, config)
                parsed = getattr(response, "parsed", None)
                if isinstance(parsed, PresentationData):
                    pres = parsed
                else:
                    raw_text = getattr(response, "text", "") or ""
                    pres = PresentationData.model_validate_json(_extract_json_payload(raw_text))
                if pres.slides:
                    pres.slides = pres.slides[:content_slides_count]
                    return pres, provider_used
            except Exception as err:
                gemini_err = err
                if isinstance(err, GeminiOverloadedError):
                    break
                logger.warning("Gemini javobini olishda xatolik: %s", err)

    # 2. Zaxira provayderlar: Groq -> OpenRouter
    backup_providers = []
    if GROQ_API_KEY:
        backup_providers.append(
            ("groq", "https://api.groq.com/openai/v1/chat/completions", GROQ_API_KEY, GROQ_MODEL, None)
        )
    if OPENROUTER_API_KEY:
        backup_providers.append(
            (
                "openrouter",
                "https://openrouter.ai/api/v1/chat/completions",
                OPENROUTER_API_KEY,
                OPENROUTER_MODEL,
                {"HTTP-Referer": "https://t.me/prezentatsiya6bot", "X-Title": "PPTBot"},
            )
        )

    if backup_providers:
        own_session = http_session is None
        session = http_session or aiohttp.ClientSession()
        try:
            for pname, url, key, model, extra_h in backup_providers:
                try:
                    pres, provider_used = await _generate_via_openai_compat(
                        session, pname, url, key, model, prompt, extra_h
                    )
                    if pres.slides:
                        pres.slides = pres.slides[:content_slides_count]
                        return pres, provider_used
                except Exception as b_err:
                    logger.warning("Zaxira AI xatosi (%s): %s", pname, b_err)
        finally:
            if own_session:
                await session.close()

    if isinstance(gemini_err, GeminiOverloadedError):
        raise gemini_err
    raise RuntimeError(f"Barcha AI provayderlarda xatolik yuz berdi: {gemini_err}")
