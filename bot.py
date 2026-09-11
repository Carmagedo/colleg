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
    """Читает Excel ОДИН раз, склеивает подряд идущие одинаковые уроки в «пары»
    и заранее рендерит готовый текст для каждого дня. Дальше бот только читает
    этот кэш из памяти — без повторных обращений к файлу."""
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

        # В таблице после 6-го урока встречаются строки "7/1" и "8/2".
        # Это обозначения второй смены, а не 7-й и 8-й уроки 4В.
        # Поэтому для первой смены берём только номера 1-6 из колонки №.
        raw_lessons = []
        for _, row in chunk.iterrows():
            raw_no = row.iloc[1]  # колонка "№" в Excel

            if raw_no not in (1, 2, 3, 4, 5, 6):
                continue

            cell = row.iloc[CLASS_COLUMN]
            if pd.notna(cell) and str(cell).strip() not in ("", "4В"):
                subject, teacher, room = parse_lesson(str(cell))
                raw_lessons.append((int(raw_no), subject, teacher, room))

        # Склеиваем два подряд идущих урока с одинаковым предметом/преподом/кабинетом в пару.
        cards = []
        i = 0
        while i < len(raw_lessons):
            no, subject, teacher, room = raw_lessons[i]
            start, _ = BELLS.get(no, (None, None))

            is_pair = False
            if i + 1 < len(raw_lessons):
                no2, subject2, teacher2, room2 = raw_lessons[i + 1]

                # Пара только если это действительно соседние уроки
                # (например 1+2 или 3+4).
                if (
                    no2 == no + 1
                    and teacher
                    and (subject, teacher, room) == (subject2, teacher2, room2)
                ):
                    is_pair = True

            if is_pair:
                _, end = BELLS.get(raw_lessons[i + 1][0], (None, None))
                cards.append(("Пара", start, end, subject, teacher, room))
                i += 2
            else:
                _, end = BELLS.get(no, (None, None))
                cards.append(("Урок", start, end, subject, teacher, room))
                i += 1

        cache[day] = render_day(day, cards)

    return cache


def render_day(day: str, cards: list[tuple]) -> str:
    if not cards:
        return f"<b>{day}</b>\n\nУроков нет — выходной!"

    blocks = [f"<b>{day}</b>"]
    for idx, (kind, start, end, subject, teacher, room) in enumerate(cards, start=1):
        time_range = f"{start}–{end}" if start and end else "время уточняется"
        header = f"<b>{idx}. {time_range} · {kind}</b>"
        # Telegram Bot API не поддерживает цвет шрифта в HTML-разметке.
        # Поэтому предмет выделяем жирным, чтобы он визуально был главным элементом карточки.
        lines = [header, f"<b>{subject}</b>"]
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
        "👋 Привет! Выбери день:",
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
        "👋 Привет! Выбери день:",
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
