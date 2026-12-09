
import os
import asyncio
import sqlite3

from aiogram import Bot, Dispatcher, F
from aiogram.filters import CommandStart
from aiogram.types import Message, CallbackQuery, InlineKeyboardButton, InlineKeyboardMarkup

TOKEN = os.getenv("BOT_TOKEN")
ADMIN_ID = int(os.getenv("ADMIN_ID", "0"))
DB = "kyle_ai.db"

if not TOKEN:
    raise RuntimeError("BOT_TOKEN не задан")

bot = Bot(TOKEN)
dp = Dispatcher()


def init_db():
    with sqlite3.connect(DB) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS users (
                user_id INTEGER PRIMARY KEY,
                free_photos INTEGER DEFAULT 3
            )
        """)


def menu():
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="🧠 ИИ-чат", callback_data="chat")],
        [InlineKeyboardButton(text="📸 Создать фото", callback_data="photo")],
        [InlineKeyboardButton(text="💎 Premium", callback_data="premium")],
        [InlineKeyboardButton(text="👤 Мой профиль", callback_data="profile")]
    ])


@dp.message(CommandStart())
async def start(message: Message):
    with sqlite3.connect(DB) as conn:
        conn.execute(
            "INSERT OR IGNORE INTO users (user_id) VALUES (?)",
            (message.from_user.id,)
        )

    await message.answer(
        "👑 Добро пожаловать в KYLE AI!\n\n"
        "Твой персональный ИИ-помощник.\n\n"
        "📸 Первые 3 генерации фото бесплатны!\n"
        "Выбери нужную функцию:",
        reply_markup=menu()
    )


@dp.callback_query(F.data == "photo")
async def photo(call: CallbackQuery):
    with sqlite3.connect(DB) as conn:
        row = conn.execute(
            "SELECT free_photos FROM users WHERE user_id = ?",
            (call.from_user.id,)
        ).fetchone()

    if not row:
        await call.answer("Сначала нажми /start", show_alert=True)
        return

    if row[0] <= 0:
        await call.message.answer(
            "🎁 Бесплатные попытки закончились.\n"
            "Скоро здесь появится платная генерация."
        )
    else:
        await call.message.answer(
            f"📸 У тебя осталось бесплатных генераций: {row[0]}.\n\n"
            "Опиши фотографию, которую хочешь создать.\n"
            "Подключение генератора будет следующим этапом."
        )

    await call.answer()


@dp.message(F.text)
async def photo_prompt(message: Message):
    with sqlite3.connect(DB) as conn:
        row = conn.execute(
            "SELECT free_photos FROM users WHERE user_id = ?",
            (message.from_user.id,)
        ).fetchone()

    if row and row[0] > 0:
        await message.answer(
            "✨ Получил описание!\n"
            "Настоящий генератор изображений подключим следующим шагом."
        )


@dp.callback_query(F.data == "chat")
async def chat(call: CallbackQuery):
    await call.message.answer(
        "🧠 ИИ-чат пока настраивается.\n"
        "Скоро сможешь общаться со мной прямо здесь."
    )
    await call.answer()


@dp.callback_query(F.data == "premium")
async def premium(call: CallbackQuery):
    await call.message.answer(
        "💎 KYLE AI PREMIUM\n\n"
        "Платная генерация и расширенные возможности скоро появятся."
    )
    await call.answer()


@dp.callback_query(F.data == "profile")
async def profile(call: CallbackQuery):
    with sqlite3.connect(DB) as conn:
        row = conn.execute(
            "SELECT free_photos FROM users WHERE user_id = ?",
            (call.from_user.id,)
        ).fetchone()

    remaining = row[0] if row else 3

    await call.message.answer(
        f"👤 ТВОЙ ПРОФИЛЬ\n\n"
        f"ID: {call.from_user.id}\n"
        f"Бесплатных генераций осталось: {remaining}"
    )
    await call.answer()


async def main():
    init_db()
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
