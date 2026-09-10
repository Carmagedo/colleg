import asyncio
import logging
import os
import sys
from datetime import datetime

import pandas as pd
from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import Command
from aiogram.utils.keyboard import InlineKeyboardBuilder

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("schedule_bot")

# Токен берём из переменной окружения BOT_TOKEN (задаётся в Railway → Variables),
# никогда не хардкодим в коде.
TOKEN = os.environ.get("BOT_TOKEN")
if not TOKEN:
    log.critical("Переменная окружения BOT_TOKEN не задана. Остановка.")
    sys.exit(1)

SCHEDULE_FILE = "Расписание_1_полугодие_2026-2027.xlsx"
CLASS_COLUMN = 25  # колонка 4В в таблице (0-индексация pandas)

# Единое расписание звонков (с утра до вечера, без смен, 8-й урок исправлен)
BELLS = {
    1: "08:00 - 08:45",
    2: "08:50 - 09:35",
    3: "09:45 - 10:30",
    4: "10:35 - 11:20",
    5: "11:50 - 12:35",
    6: "12:40 - 13:25",
    7: "13:45 - 14:30",
    8: "14:35 - 15:20",
    9: "15:25 - 16:10",
    10: "16:20 - 17:05",
    11: "17:10 - 17:55",
    12: "18:00 - 18:45",
}

# Блоки строк для каждого дня недели в таблице
DAY_ROWS = {
    "Понедельник": slice(8, 21),
    "Вторник": slice(21, 35),
    "Среда": slice(35, 49),
    "Четверг": slice(49, 63),
    "Пятница": slice(63, 77),
    "Суббота": slice(77, 91),
}

DAYS_ORDER = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"]

# python's weekday(): Monday=0 ... Sunday=6. Воскресенье в расписании отсутствует (выходной).
WEEKDAY_TO_DAY = {
    0: "Понедельник",
    1: "Вторник",
    2: "Среда",
    3: "Четверг",
    4: "Пятница",
    5: "Суббота",
}

# Кэш готовых текстов расписания по дням — заполняется один раз при старте,
# дальше просто читается из памяти, без повторного обращения к Excel.
SCHEDULE_CACHE: dict[str, str] = {}


def build_schedule_cache() -> dict[str, str]:
    """Читает Excel ОДИН раз и заранее рендерит текст расписания для каждого дня."""
    try:
        df = pd.read_excel(SCHEDULE_FILE, sheet_name=0, header=None)
    except FileNotFoundError:
        log.critical("Файл расписания '%s' не найден рядом с bot.py.", SCHEDULE_FILE)
        sys.exit(1)
    except Exception:
        log.critical("Не удалось прочитать файл расписания.", exc_info=True)
        sys.exit(1)

    cache: dict[str, str] = {}

    for day, rows in DAY_ROWS.items():
        chunk = df.iloc[rows]
        lessons = []
        lesson_counter = 1

        for _, row in chunk.iterrows():
            subject = row.iloc[CLASS_COLUMN]
            if pd.notna(subject) and str(subject).strip() not in ("", "4В"):
                time_slot = BELLS.get(lesson_counter, "Время уточняется")
                lessons.append(f"<b>{lesson_counter} пара ({time_slot})</b>\n📚 {subject}\n")
                lesson_counter += 1

        if lessons:
            cache[day] = f"📅 <b>Расписание для 4 «В» на {day}:</b>\n\n" + "\n".join(lessons)
        else:
            cache[day] = f"🎉 На <b>{day}</b> у 4 «В» пар нет (или выходной)!"

    return cache


def get_day_label(day: str) -> str:
    """Возвращает день с пометкой (Сегодня) / (Завтра), если применимо."""
    today_name = WEEKDAY_TO_DAY.get(datetime.now().weekday())
    tomorrow_name = WEEKDAY_TO_DAY.get((datetime.now().weekday() + 1) % 7)
    if day == today_name:
        return f"{day} (сегодня)"
    if day == tomorrow_name:
        return f"{day} (завтра)"
    return day


def days_keyboard() -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    today_name = WEEKDAY_TO_DAY.get(datetime.now().weekday())
    tomorrow_name = WEEKDAY_TO_DAY.get((datetime.now().weekday() + 1) % 7)

    # Быстрые кнопки сверху, если сегодня/завтра — учебный день
    if today_name:
        builder.button(text="☀️ Сегодня", callback_data=f"day_{today_name}")
    if tomorrow_name:
        builder.button(text="🌙 Завтра", callback_data=f"day_{tomorrow_name}")

    for day in DAYS_ORDER:
        builder.button(text=day, callback_data=f"day_{day}")

    # Первая строка — 2 быстрые кнопки (если есть), дальше дни по 2 в ряд
    sizes = []
    if today_name:
        sizes.append(1)
    if tomorrow_name:
        sizes.append(1)
    sizes += [2] * ((len(DAYS_ORDER) + 1) // 2)
    builder.adjust(*sizes)
    return builder.as_markup()


def back_keyboard() -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="🔙 Назад к дням", callback_data="back_to_menu")
    return builder.as_markup()


bot = Bot(token=TOKEN)
dp = Dispatcher()


@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    await message.answer(
        "👋 Привет! Это удобный бот с расписанием для <b>4 «В»</b> класса.\n\n"
        "⏰ Время идёт сплошным потоком с утра до вечера (без смен), "
        "8-й урок исправлен (14:35–15:20).\n\n"
        "👇 Выбери день недели:",
        reply_markup=days_keyboard(),
        parse_mode="HTML",
    )


@dp.callback_query(F.data.startswith("day_"))
async def process_day(callback: types.CallbackQuery):
    day = callback.data.split("_", 1)[1]
    schedule_text = SCHEDULE_CACHE.get(day, "День не найден.")

    await callback.message.edit_text(
        schedule_text, reply_markup=back_keyboard(), parse_mode="HTML"
    )
    await callback.answer()


@dp.callback_query(F.data == "back_to_menu")
async def back_to_menu(callback: types.CallbackQuery):
    await callback.message.edit_text(
        "👇 Выбери день недели:",
        reply_markup=days_keyboard(),
        parse_mode="HTML",
    )
    await callback.answer()


async def main():
    global SCHEDULE_CACHE
    SCHEDULE_CACHE = build_schedule_cache()
    log.info("Расписание загружено и закэшировано для всех дней.")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
