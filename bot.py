
import os
import json
import asyncio
import sqlite3
import urllib.request
import urllib.error
import socket
import time
import base64
import uuid
from urllib.parse import urlencode

from aiogram import Bot, Dispatcher, F
from aiogram.filters import CommandStart, Command
from aiogram.types import (
    Message,
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    BufferedInputFile
)

# ========== НАСТРОЙКИ ==========

TOKEN = os.getenv("BOT_TOKEN")
ADMIN_ID = int(os.getenv("ADMIN_ID", "0"))

GEMINI_API_KEY = (
    os.getenv("GEMINI_API_KEY")
    or os.getenv("GOOGLE_API_KEY")
)

GEMINI_MODEL = os.getenv(
    "GEMINI_MODEL",
    "gemini-flash-latest"
)

CLOUDFLARE_API_TOKEN = os.getenv("CLOUDFLARE_API_TOKEN")
CLOUDFLARE_ACCOUNT_ID = os.getenv("CLOUDFLARE_ACCOUNT_ID")
CLOUDFLARE_MODEL = "@cf/black-forest-labs/flux-2-klein-4b"

DB = "kyle_ai.db"

if not TOKEN:
    raise RuntimeError("BOT_TOKEN не задан")

if not GEMINI_API_KEY:
    raise RuntimeError("GEMINI_API_KEY не задан")

bot = Bot(TOKEN)
dp = Dispatcher()

USER_MODES = {}
CHAT_HISTORY = {}
USER_LOCKS = {}

SYSTEM_PROMPT = """
Ты KYLE AI — персональный умный помощник.

Общайся на русском языке, если пользователь
не попросил другой язык.

Отвечай дружелюбно, понятно и по существу.

Помогай с:
- программированием;
- творчеством;
- обучением;
- бизнесом;
- генерацией идей;
- повседневными вопросами.

Не утверждай, что выполнил действия,
которые на самом деле не выполнял.
"""

# ========== БАЗА ДАННЫХ ==========

def init_db():
    with sqlite3.connect(DB) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS users (
                user_id INTEGER PRIMARY KEY,
                free_photos INTEGER DEFAULT 3
            )
        """)

def register_user(user_id):
    with sqlite3.connect(DB) as conn:
        conn.execute(
            "INSERT OR IGNORE INTO users (user_id) VALUES (?)",
            (user_id,)
        )

def get_free_photos(user_id):
    with sqlite3.connect(DB) as conn:
        row = conn.execute(
            "SELECT free_photos FROM users WHERE user_id = ?",
            (user_id,)
        ).fetchone()

    return row[0] if row else 3


def reserve_free_photo(user_id):
    with sqlite3.connect(DB) as conn:
        cursor = conn.execute(
            """UPDATE users
               SET free_photos = free_photos - 1
               WHERE user_id = ? AND free_photos > 0""",
            (user_id,)
        )
        if cursor.rowcount == 0:
            return None
        row = conn.execute(
            "SELECT free_photos FROM users WHERE user_id = ?",
            (user_id,)
        ).fetchone()
        return row[0]


def refund_free_photo(user_id):
    with sqlite3.connect(DB) as conn:
        conn.execute(
            "UPDATE users SET free_photos = free_photos + 1 WHERE user_id = ?",
            (user_id,)
        )


# ========== CLOUDFLARE IMAGE API ==========

def call_cloudflare_image(prompt):
    if not CLOUDFLARE_API_TOKEN or not CLOUDFLARE_ACCOUNT_ID:
        raise RuntimeError(
            "Не заданы CLOUDFLARE_API_TOKEN или CLOUDFLARE_ACCOUNT_ID в Railway."
        )

    boundary = "----KYLEAI" + uuid.uuid4().hex
    fields = {
        "prompt": prompt,
        "width": "1024",
        "height": "1024"
    }

    chunks = []
    for name, value in fields.items():
        chunks.append(
            f"--{boundary}\r\n"
            f'Content-Disposition: form-data; name="{name}"\r\n\r\n'
            f"{value}\r\n"
        )
    chunks.append(f"--{boundary}--\r\n")
    body = "".join(chunks).encode("utf-8")

    url = (
        "https://api.cloudflare.com/client/v4/accounts/"
        + CLOUDFLARE_ACCOUNT_ID
        + "/ai/run/"
        + CLOUDFLARE_MODEL
    )

    request = urllib.request.Request(
        url,
        data=body,
        headers={
            "Authorization": "Bearer " + CLOUDFLARE_API_TOKEN,
            "Content-Type": f"multipart/form-data; boundary={boundary}"
        },
        method="POST"
    )

    try:
        with urllib.request.urlopen(request, timeout=180) as response:
            result = json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as error:
        details = error.read().decode("utf-8", errors="replace")
        print("Cloudflare HTTP error:", error.code, details[:1000])
        raise RuntimeError(
            f"Cloudflare API вернул HTTP {error.code}: {details[:500]}"
        )
    except (urllib.error.URLError, TimeoutError, socket.timeout) as error:
        print("Cloudflare connection error:", repr(error))
        raise RuntimeError("Не удалось связаться с генератором. Попробуй ещё раз.")

    image_data = result.get("result", {}).get("image")
    if not image_data:
        print("Cloudflare unexpected response:", str(result)[:1000])
        raise RuntimeError("Cloudflare не вернул изображение.")

    try:
        return base64.b64decode(image_data)
    except Exception as error:
        print("Image decode error:", repr(error))
        raise RuntimeError("Не удалось обработать готовое изображение.")


# ========== МЕНЮ ==========

def menu():
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(
            text="🧠 ИИ-чат",
            callback_data="chat"
        )],
        [InlineKeyboardButton(
            text="📸 Создать фото",
            callback_data="photo"
        )],
        [InlineKeyboardButton(
            text="💎 Premium",
            callback_data="premium"
        )],
        [InlineKeyboardButton(
            text="👤 Мой профиль",
            callback_data="profile"
        )]
    ])

# ========== GEMINI API ==========

def call_gemini(history):

    url = (
        "https://generativelanguage.googleapis.com/"
        "v1beta/models/"
        + GEMINI_MODEL
        + ":generateContent?"
        + urlencode({"key": GEMINI_API_KEY})
    )

    payload = {
        "system_instruction": {
            "parts": [{"text": SYSTEM_PROMPT}]
        },
        "contents": history,
        "generationConfig": {
            "temperature": 0.7,
            "maxOutputTokens": 1200
        }
    }

    request = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Content-Type": "application/json"
        },
        method="POST"
    )

    for attempt in range(2):

        try:
            print(
                f"Gemini request: attempt {attempt + 1}"
            )

            with urllib.request.urlopen(
                request,
                timeout=120
            ) as response:

                result = json.loads(
                    response.read().decode("utf-8")
                )

            candidates = result.get("candidates", [])

            if not candidates:
                raise RuntimeError(
                    "Gemini не вернул ответ"
                )

            parts = candidates[0].get(
                "content", {}
            ).get("parts", [])

            answer = "\n".join(
                part["text"]
                for part in parts
                if "text" in part
            ).strip()

            if not answer:
                raise RuntimeError(
                    "Gemini вернул пустой ответ"
                )

            print("Gemini response received")

            return answer

        except urllib.error.HTTPError as error:

            details = error.read().decode(
                "utf-8",
                errors="replace"
            )

            print(
                "Gemini HTTP error:",
                error.code,
                details
            )

            if error.code in (429, 500, 502, 503, 504):
                if attempt == 0:
                    time.sleep(3)
                    continue

            raise RuntimeError(
                f"Ошибка Gemini API: HTTP {error.code}"
            )

        except (
            urllib.error.URLError,
            TimeoutError,
            socket.timeout
        ) as error:

            print("Gemini connection error:", error)

            if attempt == 0:
                time.sleep(3)
                continue

            raise RuntimeError(
                "Gemini не ответил вовремя. "
                "Попробуй ещё раз."
            )

    raise RuntimeError("Не удалось получить ответ")

# ========== БЕЗОПАСНОЕ УТОЧНЕНИЕ ОПИСАНИЯ ФОТО ==========

def rewrite_image_prompt_safely(original_prompt):
    """
    Переформулирует только явно безопасный запрос.
    Не обходит фильтры: если запрос небезопасен или неоднозначен,
    возвращает BLOCK и повторную генерацию не запускает.
    """
    url = (
        "https://generativelanguage.googleapis.com/"
        "v1beta/models/"
        + GEMINI_MODEL
        + ":generateContent?"
        + urlencode({"key": GEMINI_API_KEY})
    )

    instruction = (
        "Ты помощник по безопасному редактированию промптов для генерации изображений. "
        "Оцени исходный запрос. Если он явно безопасен, переформулируй его кратко, "
        "сохранив только безвредный визуальный замысел. Не добавляй новых объектов "
        "или деталей. Не пытайся обойти ограничения или фильтры безопасности. "
        "Если запрос содержит опасный, запрещённый, сексуальный, эксплуатирующий, "
        "насильственный или иной недопустимый смысл, либо его безопасность неясна, "
        "ответь ровно словом BLOCK. Верни только один промпт на английском или BLOCK."
    )

    payload = {
        "system_instruction": {"parts": [{"text": instruction}]},
        "contents": [{
            "role": "user",
            "parts": [{"text": original_prompt}]
        }],
        "generationConfig": {
            "temperature": 0.1,
            "maxOutputTokens": 180
        }
    }

    request = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST"
    )

    with urllib.request.urlopen(request, timeout=45) as response:
        result = json.loads(response.read().decode("utf-8"))

    candidates = result.get("candidates", [])
    if not candidates:
        return None

    parts = candidates[0].get("content", {}).get("parts", [])
    rewritten = "\n".join(
        part.get("text", "") for part in parts
    ).strip()

    if not rewritten or rewritten.upper() == "BLOCK":
        return None

    # Не принимаем чрезмерно длинные или многострочные ответы.
    if len(rewritten) > 700 or "\n" in rewritten:
        return None

    return rewritten


# ========== ОБЩЕНИЕ С ИИ ==========

async def ask_gemini(user_id, text):

    lock = USER_LOCKS.setdefault(
        user_id,
        asyncio.Lock()
    )

    async with lock:

        history = CHAT_HISTORY.setdefault(
            user_id,
            []
        )

        history.append({
            "role": "user",
            "parts": [{"text": text}]
        })

        history[:] = history[-12:]

        try:

            answer = await asyncio.to_thread(
                call_gemini,
                history.copy()
            )

            history.append({
                "role": "model",
                "parts": [{"text": answer}]
            })

            return answer

        except Exception:
            if history and history[-1].get("role") == "user":
                history.pop()
            raise

# ========== START ==========

@dp.message(CommandStart())
async def start(message: Message):

    user_id = message.from_user.id

    register_user(user_id)
    USER_MODES.pop(user_id, None)

    await message.answer(
        "👑 Добро пожаловать в KYLE AI!\n\n"
        "Твой персональный ИИ-помощник.\n\n"
        "🧠 Общайся с настоящим ИИ.\n"
        "📸 Создание фотографий.\n"
        "💎 Premium-возможности.\n\n"
        "Выбери нужную функцию:",
        reply_markup=menu()
    )

# ========== ГЛАВНОЕ МЕНЮ ==========

@dp.message(Command("menu"))
async def show_menu(message: Message):

    USER_MODES.pop(message.from_user.id, None)

    await message.answer(
        "👑 Главное меню KYLE AI:",
        reply_markup=menu()
    )

# ========== ИИ-ЧАТ ==========

@dp.callback_query(F.data == "chat")
async def chat(call: CallbackQuery):

    USER_MODES[call.from_user.id] = "chat"

    await call.message.answer(
        "🧠 KYLE AI готов к общению!\n\n"
        "Напиши мне любой вопрос.\n"
        "Я постараюсь помочь тебе.\n\n"
        "Для возврата в меню напиши /menu"
    )

    await call.answer()

# ========== СОЗДАНИЕ ФОТО ==========

@dp.callback_query(F.data == "photo")
async def photo(call: CallbackQuery):

    user_id = call.from_user.id

    register_user(user_id)
    USER_MODES[user_id] = "photo"

    remaining = get_free_photos(user_id)

    if remaining <= 0:
        await call.message.answer(
            "🎁 Бесплатные генерации закончились.\n\n"
            "Платный тариф пока не подключён."
        )
    else:
        await call.message.answer(
            f"📸 Доступно бесплатных генераций: {remaining}\n\n"
            "Опиши изображение, которое хочешь создать.\n"
            "Например: реалистичный спортивный автомобиль ночью в городе.\n\n"
            "Для возврата в меню напиши /menu"
        )

    await call.answer()

# ========== PREMIUM ==========

@dp.callback_query(F.data == "premium")
async def premium(call: CallbackQuery):

    await call.message.answer(
        "💎 KYLE AI PREMIUM\n\n"
        "В Premium планируются:\n\n"
        "✨ Расширенные возможности ИИ\n"
        "📸 Генерация фотографий\n"
        "⚡ Повышенные лимиты\n\n"
        "Система оплаты будет подключена отдельно."
    )

    await call.answer()

# ========== ПРОФИЛЬ ==========

@dp.callback_query(F.data == "profile")
async def profile(call: CallbackQuery):

    user_id = call.from_user.id

    register_user(user_id)

    remaining = get_free_photos(user_id)

    await call.message.answer(
        "👤 ТВОЙ ПРОФИЛЬ\n\n"
        f"ID: {user_id}\n"
        f"Бесплатных генераций: {remaining}\n"
        "Статус: KYLE AI USER"
    )

    await call.answer()

# ========== ОБРАБОТКА СООБЩЕНИЙ ==========

@dp.message(F.text)
async def handle_text(message: Message):

    user_id = message.from_user.id
    user_text = message.text.strip()

    if not user_text:
        return

    mode = USER_MODES.get(user_id)

    if mode == "chat":

        status = await message.answer(
            "🧠 KYLE AI думает..."
        )

        try:

            answer = await ask_gemini(
                user_id,
                user_text
            )

            await status.delete()

            for i in range(0, len(answer), 4000):

                await message.answer(
                    answer[i:i + 4000]
                )

        except Exception as error:

            print("Chat error:", repr(error))

            await status.edit_text(
                "⚠️ Не удалось получить ответ от ИИ.\n\n"
                f"Причина: {str(error)[:250]}\n\n"
                "Попробуй отправить сообщение ещё раз."
            )

        return

    if mode == "photo":

        remaining = reserve_free_photo(user_id)
        if remaining is None:
            await message.answer(
                "🎁 Бесплатные генерации закончились.\n"
                "Платный тариф пока не подключён."
            )
            return

        status = await message.answer(
            "🎨 KYLE AI создаёт изображение... Это может занять немного времени."
        )

        try:
            try:
                image_bytes = await asyncio.to_thread(
                    call_cloudflare_image,
                    user_text
                )
            except RuntimeError as first_error:
                error_text = str(first_error)
                if "3030" not in error_text and "flagged" not in error_text.lower():
                    raise

                await status.edit_text(
                    "🛡️ Запрос отклонён фильтром генератора. "
                    "Проверяю, можно ли безопасно уточнить описание..."
                )

                safe_prompt = await asyncio.to_thread(
                    rewrite_image_prompt_safely,
                    user_text
                )

                if not safe_prompt:
                    raise RuntimeError(
                        "Фильтр безопасности отклонил запрос. "
                        "Попробуй другое, более простое и нейтральное описание."
                    )

                print("Retrying image generation with a safety-reviewed prompt")
                image_bytes = await asyncio.to_thread(
                    call_cloudflare_image,
                    safe_prompt
                )

            await message.answer_photo(
                BufferedInputFile(image_bytes, filename="kyle-ai.png"),
                caption=f"✨ Готово!\\nОсталось бесплатных генераций: {remaining}"
            )
            await status.delete()

        except Exception as error:
            refund_free_photo(user_id)
            print("Image generation error:", repr(error))
            await status.edit_text(
                "⚠️ Не удалось создать изображение. Бесплатная попытка возвращена.\n\n"
                f"Причина: {str(error)[:250]}"
            )

        return

    await message.answer(
        "Выбери функцию в главном меню:",
        reply_markup=menu()
    )

# ========== ЗАПУСК ==========

async def main():

    init_db()

    print("================================")
    print("KYLE AI запускается...")
    print("Gemini model:", GEMINI_MODEL)
    print("================================")

    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
