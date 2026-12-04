import asyncio
import io
import time
from collections import OrderedDict
from typing import Dict, List, Optional, Set, Tuple

import aiohttp
from google.genai import types
from PIL import Image, ImageOps

from ai_service import get_gemini_client
from config import (
    GEMINI_API_KEYS,
    GEMINI_IMAGE_MODEL,
    PEXELS_API_KEY,
    PIXABAY_API_KEY,
    logger,
)
from models import SlideContent

# ==============================================================================
# UMUMIY HTTP SESSION VA RAM-XAVFSIZ RASM KESHI
# ==============================================================================
_shared_session: Optional[aiohttp.ClientSession] = None

IMAGE_CACHE_MAX_ITEMS = 80
IMAGE_CACHE_TTL_SEC = 1800  # 30 daqiqa
# query_lower -> (timestamp, jpeg_bytes)
_image_cache: "OrderedDict[str, Tuple[float, bytes]]" = OrderedDict()


async def get_http_session() -> aiohttp.ClientSession:
    global _shared_session
    if _shared_session is None or _shared_session.closed:
        connector = aiohttp.TCPConnector(limit=20, ttl_dns_cache=300)
        _shared_session = aiohttp.ClientSession(connector=connector)
    return _shared_session


async def close_http_session() -> None:
    global _shared_session
    if _shared_session is not None and not _shared_session.closed:
        await _shared_session.close()
    _shared_session = None


def get_image_cache_size() -> int:
    return len(_image_cache)


def _cache_get(key: str) -> Optional[bytes]:
    entry = _image_cache.get(key)
    if not entry:
        return None
    ts, data = entry
    if time.monotonic() - ts > IMAGE_CACHE_TTL_SEC:
        _image_cache.pop(key, None)
        return None
    _image_cache.move_to_end(key)
    return data


def _cache_put(key: str, data: bytes) -> None:
    if not data:
        return
    _image_cache[key] = (time.monotonic(), data)
    _image_cache.move_to_end(key)
    while len(_image_cache) > IMAGE_CACHE_MAX_ITEMS:
        _image_cache.popitem(last=False)


# ==============================================================================
# PILLOW RASM TEKSHIRUVI VA 4:3 OPTIMALLASHTIRISH
# ==============================================================================
def process_image_bytes(
    raw_bytes: bytes,
    target_width: int = 1040,
    target_height: int = 780,
) -> Optional[bytes]:
    """Rasmni tekshiradi, orientatsiyasini to'g'rilaydi va aniq 4:3 nisbatda JPEG bytes qaytaradi."""
    try:
        with Image.open(io.BytesIO(raw_bytes)) as img:
            img = ImageOps.exif_transpose(img)
            if img.width < 220 or img.height < 160:
                return None

            if img.mode in ("RGBA", "LA", "P"):
                rgba = img.convert("RGBA")
                bg = Image.new("RGB", rgba.size, (255, 255, 255))
                bg.paste(rgba, mask=rgba.split()[-1])
                img = bg
            elif img.mode != "RGB":
                img = img.convert("RGB")

            fitted = ImageOps.fit(
                img,
                (target_width, target_height),
                method=Image.Resampling.LANCZOS,
                centering=(0.5, 0.5),
            )
            out = io.BytesIO()
            fitted.save(out, format="JPEG", quality=86, optimize=True)
            return out.getvalue()
    except Exception:
        return None


async def _download_valid_image(
    session: aiohttp.ClientSession,
    img_url: str,
    headers: Optional[Dict[str, str]] = None,
) -> Optional[bytes]:
    try:
        async with session.get(
            img_url,
            headers=headers,
            timeout=aiohttp.ClientTimeout(total=12),
        ) as resp:
            if resp.status != 200:
                return None
            content_type = resp.headers.get("Content-Type", "").lower()
            if "image" not in content_type or "svg" in content_type:
                return None
            raw = await resp.read()
            if len(raw) > 12 * 1024 * 1024:
                return None
            return await asyncio.to_thread(process_image_bytes, raw)
    except Exception:
        return None


# ==============================================================================
# STOCK RASM MANBALARI (PIXABAY -> PEXELS -> WIKIMEDIA)
# ==============================================================================
async def _fetch_pixabay(
    session: aiohttp.ClientSession,
    query: str,
    used_urls: Set[str],
) -> Optional[bytes]:
    if not PIXABAY_API_KEY:
        return None
    params = {
        "key": PIXABAY_API_KEY,
        "q": query[:100],
        "image_type": "photo",
        "orientation": "horizontal",
        "per_page": 6,
        "safesearch": "true",
    }
    try:
        async with session.get(
            "https://pixabay.com/api/",
            params=params,
            timeout=aiohttp.ClientTimeout(total=10),
        ) as resp:
            if resp.status != 200:
                return None
            data = await resp.json()
            for hit in data.get("hits", []):
                img_url = hit.get("largeImageURL") or hit.get("webformatURL")
                if not img_url or img_url in used_urls:
                    continue
                img_bytes = await _download_valid_image(session, img_url)
                if img_bytes:
                    used_urls.add(img_url)
                    return img_bytes
    except Exception:
        return None
    return None


async def _fetch_pexels(
    session: aiohttp.ClientSession,
    query: str,
    used_urls: Set[str],
) -> Optional[bytes]:
    if not PEXELS_API_KEY:
        return None
    headers = {"Authorization": PEXELS_API_KEY}
    params = {"query": query[:100], "orientation": "landscape", "per_page": 6}
    try:
        async with session.get(
            "https://api.pexels.com/v1/search",
            headers=headers,
            params=params,
            timeout=aiohttp.ClientTimeout(total=10),
        ) as resp:
            if resp.status != 200:
                return None
            data = await resp.json()
            for photo in data.get("photos", []):
                img_url = photo.get("src", {}).get("large") or photo.get("src", {}).get("medium")
                if not img_url or img_url in used_urls:
                    continue
                img_bytes = await _download_valid_image(session, img_url)
                if img_bytes:
                    used_urls.add(img_url)
                    return img_bytes
    except Exception:
        return None
    return None


async def _fetch_wikimedia(
    session: aiohttp.ClientSession,
    query: str,
    used_urls: Set[str],
) -> Optional[bytes]:
    headers = {"User-Agent": "TelegramPresentationBot/3.0 (https://t.me/prezentatsiya6bot)"}
    params = {
        "action": "query",
        "format": "json",
        "generator": "search",
        "gsrsearch": f"filetype:bitmap {query}",
        "gsrnamespace": 6,
        "gsrlimit": 5,
        "prop": "imageinfo",
        "iiprop": "url|mime",
        "iiurlwidth": 1200,
    }
    try:
        async with session.get(
            "https://commons.wikimedia.org/w/api.php",
            headers=headers,
            params=params,
            timeout=aiohttp.ClientTimeout(total=10),
        ) as resp:
            if resp.status != 200:
                return None
            data = await resp.json()
            pages = data.get("query", {}).get("pages", {})
            for page in pages.values():
                info = (page.get("imageinfo") or [{}])[0]
                mime = info.get("mime", "").lower()
                if mime and not mime.startswith(("image/jpeg", "image/png", "image/webp")):
                    continue
                img_url = info.get("thumburl") or info.get("url")
                if not img_url or img_url in used_urls:
                    continue
                img_bytes = await _download_valid_image(session, img_url, headers=headers)
                if img_bytes:
                    used_urls.add(img_url)
                    return img_bytes
    except Exception:
        return None
    return None


# ==============================================================================
# AI RASM GENERATSIYASI (PRO / IXTIYORIY REJIM — LIMIT TUGASA STOCK GA O'TADI)
# ==============================================================================
async def _generate_ai_slide_image(query: str, slide_title: str) -> Optional[bytes]:
    if not GEMINI_API_KEYS or not GEMINI_IMAGE_MODEL:
        return None

    prompt = (
        f"Clean modern editorial presentation illustration for a slide titled '{slide_title}'. "
        f"Subject: {query}. High resolution, minimal text, no watermarks, vibrant balanced lighting, 4:3 composition."
    )
    for api_key in GEMINI_API_KEYS[:2]:
        try:
            client = get_gemini_client(api_key)
            cfg = types.GenerateContentConfig(response_modalities=["IMAGE"])
            resp = await asyncio.wait_for(
                client.aio.models.generate_content(
                    model=GEMINI_IMAGE_MODEL,
                    contents=prompt,
                    config=cfg,
                ),
                timeout=22,
            )
            candidates = getattr(resp, "candidates", None) or []
            for cand in candidates:
                parts = getattr(getattr(cand, "content", None), "parts", None) or []
                for part in parts:
                    inline = getattr(part, "inline_data", None)
                    raw_data = getattr(inline, "data", None) if inline else None
                    if raw_data:
                        processed = await asyncio.to_thread(process_image_bytes, raw_data)
                        if processed:
                            return processed
        except Exception as e:
            logger.debug("AI rasm generatsiya fallback (%s): %s", GEMINI_IMAGE_MODEL, e)
            continue
    return None


async def fetch_slide_image(
    session: aiohttp.ClientSession,
    slide: SlideContent,
    used_urls: Set[str],
    sem: asyncio.Semaphore,
    use_ai_images: bool = False,
) -> Optional[bytes]:
    # Faqat image_text slaydlariga rasm yuklaymiz (stats_cards, two_columns, timeline o'z vizual maketiga ega)
    if slide.layout_type != "image_text":
        return None

    clean_query = (slide.image_query or "").strip()
    if not clean_query:
        return None

    cache_key = f"{'ai:' if use_ai_images else 'st:'}{clean_query.lower()}"
    cached = _cache_get(cache_key)
    if cached is not None:
        return cached

    async with sem:
        if use_ai_images:
            ai_img = await _generate_ai_slide_image(clean_query, slide.title)
            if ai_img:
                _cache_put(cache_key, ai_img)
                return ai_img

        for fetcher in (_fetch_pixabay, _fetch_pexels, _fetch_wikimedia):
            img_bytes = await fetcher(session, clean_query, used_urls)
            if img_bytes:
                _cache_put(cache_key, img_bytes)
                return img_bytes

        short_q = " ".join(clean_query.split()[:2])
        if short_q and short_q != clean_query:
            for fetcher in (_fetch_pixabay, _fetch_pexels, _fetch_wikimedia):
                img_bytes = await fetcher(session, short_q, used_urls)
                if img_bytes:
                    _cache_put(cache_key, img_bytes)
                    return img_bytes

    return None


async def fetch_all_slide_images(
    slides: List[SlideContent],
    use_ai_images: bool = False,
) -> List[Optional[bytes]]:
    session = await get_http_session()
    used_urls: Set[str] = set()
    sem = asyncio.Semaphore(3 if use_ai_images else 4)
    tasks = [
        fetch_slide_image(session, slide, used_urls, sem, use_ai_images=use_ai_images)
        for slide in slides
    ]
    return list(await asyncio.gather(*tasks))
