import asyncio
import os
from aiogram import Bot, Dispatcher, F
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.filters import CommandStart
from aiogram.types import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)

BOT_TOKEN = (os.getenv("BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
# Hozircha Telegram havolasi; keyin Mini App URL ga almashtirasiz
TELEGRAM_LINK = os.getenv("TELEGRAM_LINK", "https://t.me/Slayd_promax_bot")

BUTTONS = {
    "presentation": "Taqdimot",
    "presentation_3d": "3D taqdimot Pro",
    "independent": "Mustaqil ish",
    "essay": "Referat",
    "coursework": "Kurs ishi",
    "cabinet": "Kabinetim",
    "help": "Yordam",
    "settings": "Sozlamalar",
}


def main_menu() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text=BUTTONS["presentation"]), KeyboardButton(text=BUTTONS["presentation_3d"])],
            [KeyboardButton(text=BUTTONS["independent"]), KeyboardButton(text=BUTTONS["essay"])],
            [KeyboardButton(text=BUTTONS["coursework"]), KeyboardButton(text=BUTTONS["cabinet"])],
            [KeyboardButton(text=BUTTONS["help"]), KeyboardButton(text=BUTTONS["settings"])],
        ],
        resize_keyboard=True,
    )


def link_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="Mini App", url=TELEGRAM_LINK)]
        ]
    )


dp = Dispatcher()


@dp.message(CommandStart())
async def cmd_start(message: Message) -> None:
    await message.answer(
        "Kerakli bo‘limni tanlang:",
        reply_markup=main_menu(),
    )


@dp.message(F.text.in_(set(BUTTONS.values())))
async def open_section(message: Message) -> None:
    title = message.text
    await message.answer(
        f"<b>{title}</b> bo‘limini ochish uchun quyidagi tugmani bosing:",
        reply_markup=link_keyboard(),
    )


async def main() -> None:
    bot = Bot(token=BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
