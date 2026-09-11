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

# Реальное расписание звонков по времени.
# Первые 6: 1-я часть дня, затем продолжается вечернее расписание.
# Субботу намеренно не читаем и не показываем.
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

# Строки Excel без субботы.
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
    r"(?P<teacher>[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.)"
    r"\s*,\s*(?P<room>\d+)\s*к\.?\s*$"
)

SCHEDULE_CACHE: dict[str, str] = {}


def parse_lesson(raw_subject: str) -> tuple[str, str | None, str | None]:
    match = SUBJECT_PATTERN.match(raw_subject.strip())
    if not match:
        return raw_subject.strip(), None, None
    return (
        match.group("subject").strip(),
        match.group("teacher").strip(),
        match.group("room").strip(),
    )


def get_slot_number(label, after_second_shift: bool) -> int | None:
    """Переводит подпись строки Excel в реальный временной слот.

    После 6-го урока Excel начинает вторую часть таблицы с 7/1, 8/2,
    а затем снова пишет 3,4,5,6. Эти подписи НЕ являются номерами
    3-6 по времени, поэтому переводим их в 7-12.
    """
    if pd.isna(label):
        return None

    text = str(label).strip()

    if not after_second_shift:
        if text.isdigit():
            number = int(text)
            if 1 <= number <= 6:
                return number
        return None

    return {
        "7/1": 7,
        "8/2": 8,
        "3": 9,
        "4": 10,
        "5": 11,
        "6": 12,
    }.get(text)


def render_day(day: str, cards: list[tuple]) -> str:
    if not cards:
        return f"<b>{day}</b>\n\nУроков нет — выходной!"

    today_name = WEEKDAY_TO_DAY.get(datetime.now().weekday())
    tomorrow_name = WEEKDAY_TO_DAY.get((datetime.now().weekday() + 1) % 7)

    label = day
    if day == today_name:
        label += " (сегодня)"
    elif day == tomorrow_name:
        label += " (завтра)"

    blocks = [f"<b>📚 4В</b>", f"<b>{label}</b>"]

    for idx, (kind, start, end, subject, teacher, room) in enumerate(cards, start=1):
        time_range = f"{start}–{end}"
        header = f"<b>{idx}. {time_range} · {kind}</b>"
        lines = [header, subject]

        if teacher or room:
            meta = []
            if teacher:
                meta.append(f"👤 {teacher}")
            if room:
                meta.append(f"🚪 {room} каб.")
            lines.append(" · ".join(meta))

        # Сохраняем красивое оформление с цитатой для каждого урока.
        blocks.append("<blockquote>" + "\n".join(lines) + "</blockquote>")

    return "\n\n".join(blocks)


def build_schedule_cache() -> dict[str, str]:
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
                # Пустой урок не удаляем из временной сетки.
                # Просто там нет карточки.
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
            start, end = BELLS[no]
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
                cards.append(("Урок", start, end, subject, teacher, room))
                i += 1

        cache[day] = render_day(day, cards)

    return cache


def main_menu_keyboard() -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="📚 Расписание", callback_data="schedule_menu")
    return builder.as_markup()


def days_keyboard() -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    today_name = WEEKDAY_TO_DAY.get(datetime.now().weekday())
    tomorrow_name = WEEKDAY_TO_DAY.get((datetime.now().weekday() + 1) % 7)

    # Быстрые кнопки сверху.
    if today_name:
        builder.button(text="☀️ Сегодня", callback_data=f"day_{today_name}")
    if tomorrow_name:
        builder.button(text="🌙 Завтра", callback_data=f"day_{tomorrow_name}")

    for day in DAYS_ORDER:
        builder.button(text=day, callback_data=f"day_{day}")

    # Сегодня/завтра отдельно, дни по два в ряд.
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
    builder.button(text="🔙 Назад", callback_data="back_to_main")
    return builder.as_markup()


bot = Bot(token=TOKEN)
dp = Dispatcher()


@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    await message.answer(
        "👋 Привет!\n\nВыбери раздел:",
        reply_markup=main_menu_keyboard(),
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "schedule_menu")
async def schedule_menu(callback: types.CallbackQuery):
    await callback.message.edit_text(
        "📚 <b>Расписание 4В</b>\n\nВыбери день:",
        reply_markup=days_keyboard(),
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("day_"))
async def process_day(callback: types.CallbackQuery):
    day = callback.data.split("_", 1)[1]
    schedule_text = SCHEDULE_CACHE.get(day, "День не найден.")
    await callback.message.edit_text(
        schedule_text,
        reply_markup=back_keyboard(),
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data == "back_to_main")
async def back_to_main(callback: types.CallbackQuery):
    await callback.message.edit_text(
        "👋 Привет!\n\nВыбери раздел:",
        reply_markup=main_menu_keyboard(),
        parse_mode="HTML",
    )
    await callback.answer()


async def main():
    global SCHEDULE_CACHE
    SCHEDULE_CACHE = build_schedule_cache()
    log.info("Расписание 4В загружено: понедельник–пятница.")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
