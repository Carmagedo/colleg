import asyncio
import html
import logging
import os
import re
import sys
from datetime import date, datetime

import pandas as pd
from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import Command
from aiogram.types import FSInputFile
from aiogram.utils.keyboard import InlineKeyboardBuilder

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("schedule_bot")

# Токен задаётся в Railway → Variables как BOT_TOKEN.
TOKEN = os.environ.get("BOT_TOKEN")
if not TOKEN:
    log.critical("Переменная окружения BOT_TOKEN не задана. Остановка.")
    sys.exit(1)

SCHEDULE_FILE = "Расписание_1_полугодие_2026-2027.xlsx"
START_GIF = "start.gif"

# Единое расписание звонков.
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

DAY_ROWS = {
    "Понедельник": slice(8, 21),
    "Вторник": slice(21, 35),
    "Среда": slice(35, 49),
    "Четверг": slice(49, 63),
    "Пятница": slice(63, 77),
}

DAYS_ORDER = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница"]
WEEKDAY_TO_DAY = {i: day for i, day in enumerate(DAYS_ORDER)}

SUBJECT_PATTERN = re.compile(
    r"^(?P<subject>.+?)\s+(?P<teacher>[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.)\s*,\s*(?P<room>\d+)\s*к\.?\s*$"
)
SLOT_LABEL_PATTERN = re.compile(r"^(\d+)(?:/(\d+))?$")

# Популярные ежегодные праздники. Бот сам берёт ближайший.
HOLIDAYS = [
    (1, 1, "🎄", "Новый год"),
    (1, 7, "✨", "Рождество"),
    (2, 14, "💘", "День святого Валентина"),
    (2, 23, "🛡️", "23 февраля"),
    (3, 8, "🌷", "8 марта"),
    (4, 12, "🚀", "День космонавтики"),
    (5, 1, "🌿", "1 мая"),
    (5, 9, "⭐", "9 мая"),
    (6, 12, "🇷🇺", "День России"),
    (9, 1, "🎒", "1 сентября"),
    (10, 5, "🍎", "День учителя"),
    (10, 31, "👻", "Хэллоуин"),
    (11, 4, "🇷🇺", "День народного единства"),
]

DAY_PHRASES = {
    "Понедельник": [
        "Понедельник. Система снова запущена.",
        "Понедельник. Неделя решила начаться без спроса.",
    ],
    "Вторник": [
        "Вторник. Уже не понедельник.",
        "Вторник. Полёт нормальный.",
    ],
    "Среда": [
        "Среда. Неделя пока не победила.",
        "Среда. Финиш уже где-то впереди.",
    ],
    "Четверг": [
        "Четверг. Финиш уже виден.",
        "Четверг. Ещё немного человеческой жизни.",
    ],
    "Пятница": [
        "Пятница. Ну всё. Почти свобода.",
        "Пятница. Можно выжить ещё один день.",
    ],
}

SCHEDULE_CACHE: dict[str, str] = {}


def find_class_column(df: pd.DataFrame, class_name: str = "4В") -> int:
    """Ищет колонку класса по строке заголовка, а не надеется на магическую цифру 25."""
    for col in range(df.shape[1]):
        value = str(df.iloc[8, col]).strip()
        if value == class_name:
            return col
    raise ValueError(f"Колонка класса {class_name!r} не найдена в Excel.")


def parse_lesson(raw: str) -> tuple[str, str | None, str | None]:
    raw = raw.strip()
    match = SUBJECT_PATTERN.match(raw)
    if not match:
        return raw, None, None
    return (
        match.group("subject").strip(),
        match.group("teacher").strip(),
        match.group("room").strip(),
    )


def extract_slot_label(row: pd.Series) -> str | None:
    """Находит номер строки урока: 1..6, 7/1, 8/2 и т.д."""
    for value in row.iloc[:12]:
        if pd.isna(value):
            continue
        text = str(value).strip()
        if SLOT_LABEL_PATTERN.fullmatch(text):
            return text
    return None


def label_to_slot(label: str, after_second_shift: bool) -> tuple[int | None, bool]:
    """Переводит Excel-обозначение в единый номер урока 1..12."""
    match = SLOT_LABEL_PATTERN.fullmatch(label)
    if not match:
        return None, after_second_shift

    first = int(match.group(1))
    second = match.group(2)

    if first == 7 and second == 1:
        return 7, False
    if first == 8 and second == 2:
        return 8, True

    if after_second_shift and first in (3, 4, 5, 6):
        return first + 6, True

    if 1 <= first <= 6:
        return first, after_second_shift

    return None, after_second_shift


def build_schedule_cache() -> dict[str, str]:
    try:
        df = pd.read_excel(SCHEDULE_FILE, sheet_name=0, header=None)
    except FileNotFoundError:
        log.critical("Файл расписания '%s' не найден рядом с bot.py.", SCHEDULE_FILE)
        sys.exit(1)
    except Exception:
        log.critical("Не удалось прочитать Excel.", exc_info=True)
        sys.exit(1)

    try:
        class_column = find_class_column(df, "4В")
    except ValueError as exc:
        log.critical(str(exc))
        sys.exit(1)

    cache: dict[str, str] = {}

    for day, rows in DAY_ROWS.items():
        chunk = df.iloc[rows]
        slots: dict[int, tuple[str, str | None, str | None]] = {}
        after_second_shift = False

        for _, row in chunk.iterrows():
            label = extract_slot_label(row)
            if not label:
                continue

            slot, after_second_shift = label_to_slot(label, after_second_shift)
            if slot is None:
                continue

            cell = row.iloc[class_column]
            if pd.isna(cell) or str(cell).strip() in ("", "4В"):
                continue

            subject, teacher, room = parse_lesson(str(cell))
            slots[slot] = (subject, teacher, room)

        cards = []
        slot = 1

        while slot <= 12:
            lesson = slots.get(slot)
            if lesson is None:
                slot += 1
                continue

            subject, teacher, room = lesson

            # Практика занимает часть дня, поэтому показываем только "Практика".
            if "практик" in subject.lower():
                cards.append(("Практика", None, None, "Практика", None, None))
                slot += 1
                continue

            # Особенность Excel: 7/1 может быть заполнен, а 8/2 пуст.
            # Для 4В это всё равно одна пара 13:45–15:20.
            if slot == 7 and slots.get(8) is None:
                cards.append(("Пара", BELLS[7][0], BELLS[8][1], subject, teacher, room))
                slot += 2
                continue

            next_lesson = slots.get(slot + 1)
            if next_lesson is not None and next_lesson == lesson:
                cards.append(
                    (
                        "Пара",
                        BELLS[slot][0],
                        BELLS[slot + 1][1],
                        subject,
                        teacher,
                        room,
                    )
                )
                slot += 2
                continue

            cards.append(
                (
                    "Урок",
                    BELLS[slot][0],
                    BELLS[slot][1],
                    subject,
                    teacher,
                    room,
                )
            )
            slot += 1

        cache[day] = render_day(day, cards)

    return cache


def render_day(day: str, cards: list[tuple]) -> str:
    if not cards:
        return f"<b>{html.escape(day)}</b>\n\nУроков нет — выходной!"

    blocks = [f"<b>{html.escape(day)}</b>"]

    for idx, (kind, start, end, subject, teacher, room) in enumerate(cards, start=1):
        if kind == "Практика":
            blocks.append("<blockquote><b>Практика</b></blockquote>")
            continue

        time_range = f"{start}–{end}"
        lines = [
            f"<b>{idx}. {time_range} · {kind}</b>",
            html.escape(subject),
        ]

        if teacher or room:
            meta = []
            if teacher:
                meta.append(html.escape(teacher))
            if room:
                meta.append(f"каб. {html.escape(room)}")
            lines.append(" · ".join(meta))

        blocks.append("<blockquote>" + "\n".join(lines) + "</blockquote>")

    return "\n\n".join(blocks)


def next_holiday(today: date | None = None):
    today = today or date.today()
    candidates = []

    for month, day, icon, name in HOLIDAYS:
        year = today.year
        holiday_date = date(year, month, day)
        if holiday_date < today:
            holiday_date = date(year + 1, month, day)
        candidates.append((holiday_date, icon, name))

    return min(candidates, key=lambda item: item[0])


def days_until(target: date, today: date | None = None) -> int:
    today = today or date.today()
    return (target - today).days


def get_day_phrase(day_name: str) -> str:
    phrases = DAY_PHRASES.get(day_name)
    if not phrases:
        return "Расписание готово."

    # Выбираем фразу по дню месяца, чтобы она менялась, но не прыгала случайно.
    return phrases[date.today().day % len(phrases)]


def start_text() -> str:
    today = date.today()
    day_name = WEEKDAY_TO_DAY.get(today.weekday())
    weekday = today.strftime("%A")

    # Названия дней явно задаём на русском, чтобы серверная локаль не влияла.
    weekday_ru = {
        0: "Понедельник",
        1: "Вторник",
        2: "Среда",
        3: "Четверг",
        4: "Пятница",
        5: "Суббота",
        6: "Воскресенье",
    }[today.weekday()]

    holiday_date, icon, holiday_name = next_holiday(today)
    remaining = days_until(holiday_date, today)

    if remaining == 0:
        holiday_line = f"{icon} <b>{html.escape(holiday_name)}</b> — сегодня"
    elif remaining == 1:
        holiday_line = f"{icon} <b>{html.escape(holiday_name)}</b> — завтра"
    else:
        holiday_line = f"{icon} <b>{html.escape(holiday_name)}</b> — через {remaining} дней"

    return (
        f"<b>{today.strftime('%d.%m.%Y')} · {weekday_ru}</b>\n\n"
        f"{holiday_line}\n\n"
        f"{html.escape(get_day_phrase(day_name or ''))}"
    )


def menu_keyboard() -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()

    builder.button(text="☀️ Сегодня", callback_data="quick_today")
    builder.button(text="🌙 Завтра", callback_data="quick_tomorrow")
    builder.button(text="🔔 Звонки", callback_data="bells")

    for day in DAYS_ORDER:
        builder.button(text=day, callback_data=f"day_{day}")

    # Всё строго вертикально.
    builder.adjust(1)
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


async def send_start(message: types.Message):
    # Сначала дата/праздник, затем GIF. Если GIF не найден, бот всё равно запускается.
    await message.answer(start_text(), reply_markup=menu_keyboard(), parse_mode="HTML")

    if os.path.exists(START_GIF):
        try:
            await message.answer_animation(FSInputFile(START_GIF))
        except Exception:
            log.exception("Не удалось отправить стартовую GIF.")


@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    await send_start(message)


@dp.callback_query(F.data == "quick_today")
async def quick_today(callback: types.CallbackQuery):
    day = WEEKDAY_TO_DAY.get(datetime.now().weekday())
    if day is None:
        text = "Сегодня занятий по расписанию нет."
        await callback.message.edit_text(text, reply_markup=back_keyboard())
    else:
        await callback.message.edit_text(
            SCHEDULE_CACHE.get(day, "Расписание не найдено."),
            reply_markup=back_keyboard(),
            parse_mode="HTML",
        )
    await callback.answer()


@dp.callback_query(F.data == "quick_tomorrow")
async def quick_tomorrow(callback: types.CallbackQuery):
    tomorrow_weekday = (datetime.now().weekday() + 1) % 7
    day = WEEKDAY_TO_DAY.get(tomorrow_weekday)
    if day is None:
        text = "Завтра занятий по расписанию нет."
        await callback.message.edit_text(text, reply_markup=back_keyboard())
    else:
        await callback.message.edit_text(
            SCHEDULE_CACHE.get(day, "Расписание не найдено."),
            reply_markup=back_keyboard(),
            parse_mode="HTML",
        )
    await callback.answer()


@dp.callback_query(F.data == "bells")
async def bells(callback: types.CallbackQuery):
    await callback.message.edit_text(
        render_bells(), reply_markup=back_keyboard(), parse_mode="HTML"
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


@dp.callback_query(F.data == "back_to_menu")
async def back_to_menu(callback: types.CallbackQuery):
    await callback.message.edit_text(
        start_text(),
        reply_markup=menu_keyboard(),
        parse_mode="HTML",
    )
    await callback.answer()


async def main():
    global SCHEDULE_CACHE
    SCHEDULE_CACHE = build_schedule_cache()
    log.info("Расписание 4В загружено и закэшировано.")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
