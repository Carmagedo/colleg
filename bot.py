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

# Токен берём из переменной окружения BOT_TOKEN (задаётся в Railway → Variables),
# никогда не хардкодим в коде.
TOKEN = os.environ.get("BOT_TOKEN")
if not TOKEN:
    log.critical("Переменная окружения BOT_TOKEN не задана. Остановка.")
    sys.exit(1)

SCHEDULE_FILE = "Расписание_1_полугодие_2026-2027.xlsx"
CLASS_COLUMN = 25  # колонка 4В в таблице (0-индексация pandas)

# Единое расписание звонков: номер урока -> (начало, конец)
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

# Блоки строк для каждого дня недели в таблице
DAY_ROWS = {
    "Понедельник": slice(8, 21),
    "Вторник": slice(21, 35),
    "Среда": slice(35, 49),
    "Четверг": slice(49, 63),
    "Пятница": slice(63, 77),
}

DAYS_ORDER = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница"]

# python's weekday(): Monday=0 ... Sunday=6. Воскресенье в расписании отсутствует (выходной).
WEEKDAY_TO_DAY = {
    0: "Понедельник",
    1: "Вторник",
    2: "Среда",
    3: "Четверг",
    4: "Пятница",
    5: "Суббота",
}

# "Предмет ... Фамилия И.О.,NNк." -> (предмет, препод, кабинет). Допускает лишние пробелы
# перед запятой/после инициалов, встречающиеся в файле ("Репина  Н.В.,35к.").
SUBJECT_PATTERN = re.compile(
    r"^(?P<subject>.+?)\s+(?P<teacher>[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.)\s*,\s*(?P<room>\d+)\s*к\.?\s*$"
)

# Кэш готовых текстов расписания по дням — заполняется один раз при старте,
# дальше просто читается из памяти, без повторного обращения к Excel.
SCHEDULE_CACHE: dict[str, str] = {}


def parse_lesson(raw_subject: str) -> tuple[str, str | None, str | None]:
    """Разбирает ячейку на (предмет, преподаватель, кабинет).

    Если формат не распознан (например служебная запись вроде "ПРАКТИКА"),
    возвращает исходный текст как предмет и None для препода/кабинета.
    """
    match = SUBJECT_PATTERN.match(raw_subject.strip())
    if not match:
        return raw_subject.strip(), None, None
    return (
        match.group("subject").strip(),
        match.group("teacher").strip(),
        match.group("room").strip(),
    )


def build_schedule_cache() -> dict[str, str]:
    """Читает расписание 4В из Excel без сдвига времени из-за пустых ячеек.

    В таблице после первых шести уроков используются метки 7/1, 8/2,
    затем снова 3, 4, 5, 6. Они означают слоты 7–12 соответственно.
    Поэтому номер временного слота определяется по метке строки, а не
    по количеству заполненных предметов.
    """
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
        lessons: dict[int, tuple[str, str | None, str | None]] = {}
        second_shift = False

        for _, row in df.iloc[rows].iterrows():
            raw_label = row.iloc[1]
            if pd.isna(raw_label):
                continue

            label = str(raw_label).strip()

            if label == "7/1":
                slot = 7
                second_shift = True
            elif label == "8/2":
                slot = 8
                second_shift = True
            elif label in {"1", "2", "3", "4", "5", "6"}:
                number = int(label)
                # После 7/1 и 8/2 метки 3–6 означают слоты 9–12.
                slot = number + 6 if second_shift and number >= 3 else number
            else:
                continue

            cell = row.iloc[CLASS_COLUMN]
            if pd.notna(cell) and str(cell).strip() not in ("", "4В"):
                lessons[slot] = parse_lesson(str(cell))

        cards = []
        slot = 1
        while slot <= 12:
            if slot not in lessons:
                slot += 1
                continue

            subject, teacher, room = lessons[slot]
            start, end = BELLS[slot]

            # Объединяем только два соседних временных слота.
            if slot + 1 in lessons:
                subject2, teacher2, room2 = lessons[slot + 1]
                if (subject, teacher, room) == (subject2, teacher2, room2):
                    cards.append((
                        "Пара",
                        start,
                        BELLS[slot + 1][1],
                        subject,
                        teacher,
                        room,
                    ))
                    slot += 2
                    continue

            cards.append(("Урок", start, end, subject, teacher, room))
            slot += 1

        cache[day] = render_day(day, cards)

    return cache

def render_day(day: str, cards: list[tuple]) -> str:
    if not cards:
        return f"<b>{day}</b>\n\nУроков нет — выходной!"

    blocks = [f"<b>{day}</b>"]
    for idx, (kind, start, end, subject, teacher, room) in enumerate(cards, start=1):
        time_range = f"{start}–{end}" if start and end else "время уточняется"
        header = f"<b>{idx}. {time_range} · {kind}</b>"
        lines = [header, subject]
        if teacher or room:
            meta = []
            if teacher:
                meta.append(teacher)
            if room:
                meta.append(f"каб. {room}")
            lines.append(" · ".join(meta))
        # <blockquote> рисует в Telegram отдельный блок с полосой слева — так каждый
        # урок визуально отделён от соседних, а не сливается в сплошной список.
        blocks.append("<blockquote>" + "\n".join(lines) + "</blockquote>")

    return "\n\n".join(blocks)


def get_day_label(day: str) -> str:
    """Возвращает день с пометкой (Сегодня) / (Завтра), если применимо."""
    today_name = WEEKDAY_TO_DAY.get(datetime.now().weekday())
    tomorrow_name = WEEKDAY_TO_DAY.get((datetime.now().weekday() + 1) % 7)
    if day == today_name:
        return f"{day} (сегодня)"
    if day == tomorrow_name:
        return f"{day} (завтра)"
    return day


def main_keyboard() -> types.InlineKeyboardMarkup:
    """Простое главное меню: Сегодня / Завтра / Звонки и дни недели."""
    builder = InlineKeyboardBuilder()

    today_name = WEEKDAY_TO_DAY.get(datetime.now().weekday())
    tomorrow_name = WEEKDAY_TO_DAY.get((datetime.now().weekday() + 1) % 7)

    # Верхняя строка — три основные кнопки.
    builder.button(text="☀️ Сегодня", callback_data=f"quick_today:{today_name or 'none'}")
    builder.button(text="🌙 Завтра", callback_data=f"quick_tomorrow:{tomorrow_name or 'none'}")
    builder.button(text="🔔 Звонки", callback_data="bells")

    # Дни недели без субботы.
    for day in DAYS_ORDER:
        builder.button(text=day, callback_data=f"day_{day}")

    # 3 кнопки сверху, дни — по 2 в ряд.
    builder.adjust(3, 2, 2, 1)
    return builder.as_markup()


def back_keyboard() -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="🔙 Назад", callback_data="back_to_menu")
    return builder.as_markup()


def render_bells() -> str:
    blocks = ["<b>🔔 Расписание звонков</b>"]
    for number, (start, end) in BELLS.items():
        blocks.append(f"<blockquote><b>{number}. {start}–{end}</b></blockquote>")
    return "\n\n".join(blocks)

bot = Bot(token=TOKEN)
dp = Dispatcher()


@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    await message.answer(
        "👋 <b>Расписание 4В</b>\n\nВыбери нужный раздел:",
        reply_markup=main_keyboard(),
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "bells")
async def process_bells(callback: types.CallbackQuery):
    await callback.message.edit_text(
        render_bells(), reply_markup=back_keyboard(), parse_mode="HTML"
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("quick_today:"))
async def process_today(callback: types.CallbackQuery):
    day = callback.data.split(":", 1)[1]
    if day == "none":
        text = "<b>☀️ Сегодня</b>\n\nСегодня занятий по расписанию нет."
    else:
        text = SCHEDULE_CACHE.get(day, "<b>☀️ Сегодня</b>\n\nСегодня занятий по расписанию нет.")
    await callback.message.edit_text(text, reply_markup=back_keyboard(), parse_mode="HTML")
    await callback.answer()


@dp.callback_query(F.data.startswith("quick_tomorrow:"))
async def process_tomorrow(callback: types.CallbackQuery):
    day = callback.data.split(":", 1)[1]
    if day == "none":
        text = "<b>🌙 Завтра</b>\n\nЗавтра занятий по расписанию нет."
    else:
        text = SCHEDULE_CACHE.get(day, "<b>🌙 Завтра</b>\n\nЗавтра занятий по расписанию нет.")
    await callback.message.edit_text(text, reply_markup=back_keyboard(), parse_mode="HTML")
    await callback.answer()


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
        "👋 <b>Расписание 4В</b>\n\nВыбери нужный раздел:",
        reply_markup=main_keyboard(),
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
