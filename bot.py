import asyncio
import logging
import os
import re
import sys
from datetime import datetime

import pandas as pd
from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import Command
from aiogram.utils.keyboard import InlineKeyboardBuilder

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("schedule_bot")

TOKEN = os.environ.get("BOT_TOKEN")
if not TOKEN:
    log.critical("Переменная окружения BOT_TOKEN не задана. Остановка.")
    sys.exit(1)

SCHEDULE_FILE = "Расписание_1_полугодие_2026-2027.xlsx"
CLASS_COLUMN = 25  # 4В, 0-индексация pandas

# Время берём именно из фото «РАСПИСАНИЕ ЗВОНКОВ».
# ВАЖНО: здесь НЕ используются названия «1 смена» и «2 смена».
# После первых 6 уроков строки 7/1, 8/2, 3, 4, 5, 6
# идут просто последовательно по времени второй части дня.
# Поэтому:
#   7/1 -> 13:45–14:30
#   8/2 -> 14:35–15:20
#   3   -> 15:25–16:10
#   4   -> 16:20–17:05
#   5   -> 17:10–17:55
#   6   -> 18:00–18:45
BELLS = {
    1: ("08:00", "08:45"),
    2: ("08:50", "09:35"),
    3: ("09:45", "10:30"),
    4: ("10:35", "11:20"),
    5: ("11:50", "12:35"),
    6: ("12:40", "13:25"),
    7: ("13:45", "14:30"),
    8: ("14:35", "15:20"),
    9: ("15:25", "16:10"),
    10: ("16:20", "17:05"),
    11: ("17:10", "17:55"),
    12: ("18:00", "18:45"),
}

# Только понедельник–пятница. Суббота полностью игнорируется.
DAY_ROWS = {
    "Понедельник": slice(8, 22),
    "Вторник": slice(22, 36),
    "Среда": slice(36, 50),
    "Четверг": slice(50, 64),
    "Пятница": slice(64, 78),
}

DAYS_ORDER = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница"]

WEEKDAY_TO_DAY = {
    0: "Понедельник",
    1: "Вторник",
    2: "Среда",
    3: "Четверг",
    4: "Пятница",
}

SUBJECT_PATTERN = re.compile(
    r"^(?P<subject>.+?)\s+"
    r"(?P<teacher>[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.?\s?[А-ЯЁ]\.)"
    r"\s*,\s*(?P<room>\d+)\s*к\.?\s*$"
)

SCHEDULE_CACHE: dict[str, str] = {}


def parse_lesson(raw_subject: str):
    match = SUBJECT_PATTERN.match(raw_subject.strip())
    if not match:
        return raw_subject.strip(), None, None
    return (
        match.group("subject").strip(),
        match.group("teacher").strip(),
        match.group("room").strip(),
    )


def get_slot_number(label, after_second_shift: bool):
    if pd.isna(label):
        return None

    text = str(label).strip()

    if not after_second_shift:
        if text.isdigit():
            number = int(text)
            if 1 <= number <= 6:
                return number
        return None

    # Это НЕ номера 9–12 из расписания.
    # Мы лишь превращаем продолжение таблицы в последовательные
    # временные слоты, чтобы получить реальное время из фото.
    special = {
        "7/1": 7,
        "8/2": 8,
        "3": 9,
        "4": 10,
        "5": 11,
        "6": 12,
    }
    return special.get(text)


def build_schedule_cache():
    try:
        df = pd.read_excel(SCHEDULE_FILE, sheet_name=0, header=None)
    except FileNotFoundError:
        log.critical("Файл расписания '%s' не найден рядом с bot.py.", SCHEDULE_FILE)
        sys.exit(1)
    except Exception:
        log.critical("Не удалось прочитать файл расписания.", exc_info=True)
        sys.exit(1)

    cache = {}

    for day, rows in DAY_ROWS.items():
        chunk = df.iloc[rows]
        raw_lessons = []
        after_second_shift = False

        for _, row in chunk.iterrows():
            label = row.iloc[1]

            if pd.notna(label) and str(label).strip() == "7/1":
                after_second_shift = True

            slot = get_slot_number(label, after_second_shift)
            if slot is None:
                continue

            cell = row.iloc[CLASS_COLUMN]
            if pd.isna(cell):
                continue

            text = str(cell).strip()
            if not text or text == "4В":
                continue

            subject, teacher, room = parse_lesson(text)
            raw_lessons.append((slot, subject, teacher, room))

        raw_lessons.sort(key=lambda item: item[0])

        cards = []
        i = 0

        while i < len(raw_lessons):
            no, subject, teacher, room = raw_lessons[i]
            start, _ = BELLS[no]
            is_pair = False

            if i + 1 < len(raw_lessons):
                no2, subject2, teacher2, room2 = raw_lessons[i + 1]
                if (
                    no2 == no + 1
                    and teacher
                    and (subject, teacher, room) == (subject2, teacher2, room2)
                ):
                    is_pair = True

            if is_pair:
                _, end = BELLS[raw_lessons[i + 1][0]]
                cards.append(("Пара", start, end, subject, teacher, room))
                i += 2
            else:
                _, end = BELLS[no]
                cards.append(("Урок", start, end, subject, teacher, room))
                i += 1

        if not cards:
            cache[day] = "<b>Занятий нет.</b>"
            continue

        lines = [f"<b>📚 4В</b>", f"<b>{day}</b>", ""]

        for kind, start, end, subject, teacher, room in cards:
            # Telegram не поддерживает произвольный цвет текста,
            # поэтому название предмета выделяем жирным.
            lines.append(f"<b>{kind}</b> · ⏰ {start} → {end}")
            lines.append(f"<b>{subject}</b>")
            if teacher:
                lines.append(f"👤 {teacher}")
            if room:
                lines.append(f"🚪 {room} каб.")
            lines.append("")

        cache[day] = "\n".join(lines).strip()

    return cache


def days_keyboard():
    builder = InlineKeyboardBuilder()
    today = datetime.now().weekday()
    today_name = WEEKDAY_TO_DAY.get(today)
    tomorrow_name = WEEKDAY_TO_DAY.get((today + 1) % 7)

    if today_name:
        builder.button(text=f"📅 Сегодня · {today_name}", callback_data=f"day_{today_name}")
    if tomorrow_name:
        builder.button(text=f"🌙 Завтра · {tomorrow_name}", callback_data=f"day_{tomorrow_name}")

    for day in DAYS_ORDER:
        builder.button(text=day, callback_data=f"day_{day}")

    sizes = []
    if today_name:
        sizes.append(1)
    if tomorrow_name:
        sizes.append(1)
    sizes += [2] * ((len(DAYS_ORDER) + 1) // 2)
    builder.adjust(*sizes)
    return builder.as_markup()


def back_keyboard():
    builder = InlineKeyboardBuilder()
    builder.button(text="🔙 Назад к дням", callback_data="back_to_menu")
    return builder.as_markup()


bot = Bot(token=TOKEN)
dp = Dispatcher()


@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    await message.answer("👋 Привет! Выбери день:", reply_markup=days_keyboard(), parse_mode="HTML")


@dp.callback_query(F.data.startswith("day_"))
async def process_day(callback: types.CallbackQuery):
    day = callback.data.split("_", 1)[1]
    schedule_text = SCHEDULE_CACHE.get(day, "День не найден.")
    await callback.message.edit_text(schedule_text, reply_markup=back_keyboard(), parse_mode="HTML")
    await callback.answer()


@dp.callback_query(F.data == "back_to_menu")
async def back_to_menu(callback: types.CallbackQuery):
    await callback.message.edit_text("👋 Привет! Выбери день:", reply_markup=days_keyboard(), parse_mode="HTML")
    await callback.answer()


async def main():
    global SCHEDULE_CACHE
    SCHEDULE_CACHE = build_schedule_cache()
    log.info("Расписание 4В загружено: понедельник–пятница.")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
