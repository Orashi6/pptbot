from datetime import datetime, timedelta, timezone
from typing import Any, Dict, List, Optional

import asyncpg

from config import ADMIN_ID, DATABASE_URL, FREE_MAX_SLIDES, PRO_MAX_SLIDES, logger

db_pool: Optional[asyncpg.Pool] = None


async def init_db() -> None:
    global db_pool
    if not DATABASE_URL:
        raise RuntimeError("DATABASE_URL environment variable sozlanmagan!")
    dsn = DATABASE_URL.replace("postgres://", "postgresql://", 1)
    db_pool = await asyncpg.create_pool(
        dsn,
        min_size=1,
        max_size=5,
        statement_cache_size=0,
        max_inactive_connection_lifetime=240,
    )

    async with db_pool.acquire() as conn:
        await conn.execute(
            """
            CREATE TABLE IF NOT EXISTS ppt_users (
                user_id BIGINT PRIMARY KEY,
                full_name TEXT,
                weekly_used INT DEFAULT 0,
                week_reset_at TIMESTAMPTZ DEFAULT NOW() + INTERVAL '7 days',
                is_pro BOOLEAN DEFAULT FALSE,
                total_generated INT DEFAULT 0,
                created_at TIMESTAMPTZ DEFAULT NOW()
            );
            CREATE TABLE IF NOT EXISTS bot_settings (
                key TEXT PRIMARY KEY,
                value INT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS ppt_generations (
                id BIGSERIAL PRIMARY KEY,
                user_id BIGINT NOT NULL,
                topic TEXT,
                slide_count INT DEFAULT 0,
                lang_key TEXT,
                style_key TEXT,
                theme_label TEXT,
                provider_model TEXT,
                duration_ms INT DEFAULT 0,
                success BOOLEAN DEFAULT TRUE,
                created_at TIMESTAMPTZ DEFAULT NOW()
            );
            CREATE INDEX IF NOT EXISTS idx_ppt_generations_created_at ON ppt_generations (created_at DESC);
            INSERT INTO bot_settings (key, value) VALUES ('ppt_pro', 50) ON CONFLICT (key) DO NOTHING;
            """
        )


async def close_db() -> None:
    global db_pool
    if db_pool is not None:
        await db_pool.close()
        db_pool = None


async def get_ppt_pro_price() -> int:
    assert db_pool is not None
    val = await db_pool.fetchval("SELECT value FROM bot_settings WHERE key='ppt_pro'")
    return int(val) if val and int(val) > 0 else 50


async def set_ppt_pro_price(price: int) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        await conn.execute(
            """
            INSERT INTO bot_settings (key, value) VALUES ('ppt_pro', $1)
            ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value
            """,
            price,
        )


async def check_and_get_user(user_id: int, full_name: str) -> asyncpg.Record:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        user = await conn.fetchrow("SELECT * FROM ppt_users WHERE user_id = $1", user_id)
        now = datetime.now(timezone.utc)

        if not user:
            user = await conn.fetchrow(
                """
                INSERT INTO ppt_users (user_id, full_name, weekly_used, week_reset_at)
                VALUES ($1, $2, 0, $3)
                RETURNING *
                """,
                user_id,
                full_name,
                now + timedelta(days=7),
            )
        else:
            reset_at = user["week_reset_at"]
            if reset_at is None or now >= reset_at:
                user = await conn.fetchrow(
                    """
                    UPDATE ppt_users
                    SET weekly_used = 0, week_reset_at = $1, full_name = $2
                    WHERE user_id = $3
                    RETURNING *
                    """,
                    now + timedelta(days=7),
                    full_name,
                    user_id,
                )
            elif user["full_name"] != full_name:
                user = await conn.fetchrow(
                    "UPDATE ppt_users SET full_name = $1 WHERE user_id = $2 RETURNING *",
                    full_name,
                    user_id,
                )
        return user


async def increment_usage(user_id: int) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        await conn.execute(
            """
            UPDATE ppt_users
            SET weekly_used = weekly_used + 1,
                total_generated = total_generated + 1
            WHERE user_id = $1
            """,
            user_id,
        )


async def log_generation(
    user_id: int,
    topic: str,
    slide_count: int,
    lang_key: str,
    style_key: str,
    theme_label: str,
    provider_model: str,
    duration_ms: int,
    success: bool = True,
) -> None:
    if db_pool is None:
        return
    try:
        async with db_pool.acquire() as conn:
            await conn.execute(
                """
                INSERT INTO ppt_generations
                    (user_id, topic, slide_count, lang_key, style_key, theme_label, provider_model, duration_ms, success)
                VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9)
                """,
                user_id,
                (topic or "")[:120],
                slide_count,
                lang_key,
                style_key,
                (theme_label or "")[:80],
                (provider_model or "")[:80],
                duration_ms,
                success,
            )
    except Exception as e:
        logger.warning("Generatsiyani loglashda xatolik: %s", e)


async def give_pro(target_id: int) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        await conn.execute(
            """
            INSERT INTO ppt_users (user_id, is_pro) VALUES ($1, TRUE)
            ON CONFLICT (user_id) DO UPDATE SET is_pro = TRUE
            """,
            target_id,
        )


async def remove_pro(target_id: int) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        await conn.execute("UPDATE ppt_users SET is_pro = FALSE WHERE user_id = $1", target_id)


async def get_user_by_id(target_id: int) -> Optional[asyncpg.Record]:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        return await conn.fetchrow("SELECT * FROM ppt_users WHERE user_id = $1", target_id)


async def get_all_user_ids() -> List[int]:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        rows = await conn.fetch("SELECT user_id FROM ppt_users")
    return [row["user_id"] for row in rows]


async def get_admin_analytics() -> Dict[str, Any]:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        total_users = await conn.fetchval("SELECT COUNT(*) FROM ppt_users")
        pro_users = await conn.fetchval("SELECT COUNT(*) FROM ppt_users WHERE is_pro = TRUE")
        total_ppts = await conn.fetchval("SELECT COALESCE(SUM(total_generated), 0) FROM ppt_users")
        new_today = await conn.fetchval(
            "SELECT COUNT(*) FROM ppt_users WHERE created_at >= NOW() - INTERVAL '24 hours'"
        )
        new_7d = await conn.fetchval(
            "SELECT COUNT(*) FROM ppt_users WHERE created_at >= NOW() - INTERVAL '7 days'"
        )
        gens_today = await conn.fetchval(
            "SELECT COUNT(*) FROM ppt_generations WHERE success = TRUE AND created_at >= NOW() - INTERVAL '24 hours'"
        )
        gens_7d_total = await conn.fetchval(
            "SELECT COUNT(*) FROM ppt_generations WHERE created_at >= NOW() - INTERVAL '7 days'"
        )
        gens_7d_ok = await conn.fetchval(
            "SELECT COUNT(*) FROM ppt_generations WHERE success = TRUE AND created_at >= NOW() - INTERVAL '7 days'"
        )
        avg_ms_7d = await conn.fetchval(
            "SELECT COALESCE(AVG(duration_ms), 0) FROM ppt_generations WHERE success = TRUE AND created_at >= NOW() - INTERVAL '7 days'"
        )
        top_models = await conn.fetch(
            """
            SELECT provider_model, COUNT(*) AS cnt
            FROM ppt_generations
            WHERE success = TRUE AND created_at >= NOW() - INTERVAL '7 days'
            GROUP BY provider_model
            ORDER BY cnt DESC
            LIMIT 4
            """
        )
        top_langs = await conn.fetch(
            """
            SELECT lang_key, COUNT(*) AS cnt
            FROM ppt_generations
            WHERE success = TRUE AND created_at >= NOW() - INTERVAL '7 days'
            GROUP BY lang_key
            ORDER BY cnt DESC
            LIMIT 3
            """
        )

    success_rate = round((gens_7d_ok / gens_7d_total) * 100, 1) if gens_7d_total else 100.0
    return {
        "total_users": total_users or 0,
        "pro_users": pro_users or 0,
        "total_ppts": total_ppts or 0,
        "new_today": new_today or 0,
        "new_7d": new_7d or 0,
        "gens_today": gens_today or 0,
        "gens_7d_ok": gens_7d_ok or 0,
        "success_rate": success_rate,
        "avg_sec": round((avg_ms_7d or 0) / 1000.0, 1),
        "top_models": [(r["provider_model"] or "noma'lum", r["cnt"]) for r in top_models],
        "top_langs": [(r["lang_key"] or "uz", r["cnt"]) for r in top_langs],
    }


def user_max_slides(user: asyncpg.Record, user_id: int) -> int:
    if user["is_pro"] or user_id == ADMIN_ID:
        return PRO_MAX_SLIDES
    return FREE_MAX_SLIDES
