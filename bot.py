import asyncio
import logging
import os
import re
import sys
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from html import escape

import pandas as pd
from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import Command
from aiogram.utils.keyboard import InlineKeyboardBuilder


# ============================================================
# НАСТРОЙКИ
# ============================================================

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("schedule_bot")

TOKEN = os.environ.get("BOT_TOKEN")

if not TOKEN:
    log.critical("Переменная окружения BOT_TOKEN не задана. Остановка.")
    sys.exit(1)

SCHEDULE_FILE = "Расписание_1_полугодие_2026-2027.xlsx"

# Колонка 4В в Excel, pandas использует индексацию с 0
CLASS_COLUMN = 25

# Часовой пояс расписания
TIMEZONE = ZoneInfo("Europe/Moscow")


# ============================================================
# ЗВОНКИ
# ============================================================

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


# ============================================================
# СТРОКИ EXCEL
# ============================================================

DAY_ROWS = {
    "Понедельник": slice(8, 21),
    "Вторник": slice(21, 35),
    "Среда": slice(35, 49),
    "Четверг": slice(49, 63),
    "Пятница": slice(63, 77),
    "Суббота": slice(77, 91),
}

DAYS_ORDER = [
    "Понедельник",
    "Вторник",
    "Среда",
    "Четверг",
    "Пятница",
    "Суббота",
]

WEEKDAY_TO_DAY = {
    0: "Понедельник",
    1: "Вторник",
    2: "Среда",
    3: "Четверг",
    4: "Пятница",
    5: "Суббота",
}


# ============================================================
# ПАРСИНГ ПРЕДМЕТА
# ============================================================

SUBJECT_PATTERN = re.compile(
    r"^(?P<subject>.+?)\s+"
    r"(?P<teacher>[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.)"
    r"\s*,\s*"
    r"(?P<room>\d+)\s*к\.?\s*$"
)


def parse_lesson(raw_subject: str) -> tuple[str, str | None, str | None]:
    """
    Возвращает:
        предмет, преподаватель, кабинет

    Например:
        История России Малева Т.П.,18к.
    ->
        История России
        Малева Т.П.
        18
    """

    match = SUBJECT_PATTERN.match(raw_subject.strip())

    if not match:
        return raw_subject.strip(), None, None

    return (
        match.group("subject").strip(),
        match.group("teacher").strip(),
        match.group("room").strip(),
    )


# ============================================================
# ВРЕМЯ
# ============================================================

def time_to_minutes(value: str) -> int:
    """08:50 -> 530"""
    hours, minutes = map(int, value.split(":"))
    return hours * 60 + minutes


def duration_text(start: str, end: str) -> str:
    """08:50 -> 10:30 = 1 ч 40 мин"""

    total = time_to_minutes(end) - time_to_minutes(start)

    hours = total // 60
    minutes = total % 60

    if hours and minutes:
        return f"{hours} ч {minutes} мин"

    if hours:
        return f"{hours} ч"

    return f"{minutes} мин"


def now_minutes() -> int:
    now = datetime.now(TIMEZONE)
    return now.hour * 60 + now.minute


def get_status(day: str, start: str, end: str) -> str:
    """
    Определяет состояние урока для сегодняшнего дня.

    Возвращает:
        current  - сейчас
        next     - следующий
        done     - закончился
        ""       - обычный день
    """

    today = WEEKDAY_TO_DAY.get(datetime.now(TIMEZONE).weekday())

    if day != today:
        return ""

    current = now_minutes()
    start_min = time_to_minutes(start)
    end_min = time_to_minutes(end)

    if start_min <= current < end_min:
        return "current"

    if current < start_min:
        return "next"

    return "done"


def minutes_until(start: str) -> int:
    """Сколько минут до начала урока."""

    current = now_minutes()
    return max(0, time_to_minutes(start) - current)


# ============================================================
# КЭШ РАСПИСАНИЯ
# ============================================================

SCHEDULE_CACHE: dict[str, list[tuple]] = {}


def build_schedule_cache() -> dict[str, list[tuple]]:
    """
    Читает Excel один раз при запуске.
    Возвращает список уроков для каждого дня.
    """

    try:
        df = pd.read_excel(
            SCHEDULE_FILE,
            sheet_name=0,
            header=None
        )

    except FileNotFoundError:
        log.critical(
            "Файл расписания '%s' не найден рядом с bot.py.",
            SCHEDULE_FILE
        )
        sys.exit(1)

    except Exception:
        log.critical(
            "Не удалось прочитать файл расписания.",
            exc_info=True
        )
        sys.exit(1)

    cache = {}

    for day, rows in DAY_ROWS.items():

        chunk = df.iloc[rows]

        raw_lessons = []
        lesson_no = 1

        for _, row in chunk.iterrows():

            cell = row.iloc[CLASS_COLUMN]

            if pd.notna(cell) and str(cell).strip() not in ("", "4В"):

                subject, teacher, room = parse_lesson(str(cell))

                raw_lessons.append(
                    (
                        lesson_no,
                        subject,
                        teacher,
                        room
                    )
                )

                lesson_no += 1

        cards = []
        i = 0

        while i < len(raw_lessons):

            no, subject, teacher, room = raw_lessons[i]

            start, _ = BELLS.get(
                no,
                (None, None)
            )

            is_pair = False

            if i + 1 < len(raw_lessons):

                no2, subject2, teacher2, room2 = raw_lessons[i + 1]

                if teacher and (
                    subject,
                    teacher,
                    room
                ) == (
                    subject2,
                    teacher2,
                    room2
                ):
                    is_pair = True

            if is_pair:

                _, end = BELLS.get(
                    raw_lessons[i + 1][0],
                    (None, None)
                )

                cards.append(
                    (
                        "Пара",
                        start,
                        end,
                        subject,
                        teacher,
                        room
                    )
                )

                i += 2

            else:

                _, end = BELLS.get(
                    no,
                    (None, None)
                )

                cards.append(
                    (
                        "Урок",
                        start,
                        end,
                        subject,
                        teacher,
                        room
                    )
                )

                i += 1

        cache[day] = cards

    return cache


# ============================================================
# НАЗВАНИЕ ДНЯ
# ============================================================

MONTHS = {
    1: "января",
    2: "февраля",
    3: "марта",
    4: "апреля",
    5: "мая",
    6: "июня",
    7: "июля",
    8: "августа",
    9: "сентября",
    10: "октября",
    11: "ноября",
    12: "декабря",
}


def day_title(day: str) -> str:

    now = datetime.now(TIMEZONE)

    today = WEEKDAY_TO_DAY.get(now.weekday())
    tomorrow = WEEKDAY_TO_DAY.get(
        (now.weekday() + 1) % 7
    )

    if day == today:
        label = "СЕГОДНЯ"

    elif day == tomorrow:
        label = "ЗАВТРА"

    else:
        label = day.upper()

    # Для текущего дня показываем дату
    if day == today:

        date_text = (
            f"{now.day} {MONTHS[now.month]}"
        )

        return f"{label} · {date_text}"

    return label


# ============================================================
# РЕНДЕР УРОКА
# ============================================================

def render_lesson(
    number: int,
    day: str,
    card: tuple
) -> str:

    kind, start, end, subject, teacher, room = card

    if not start or not end:
        start = "??:??"
        end = "??:??"

    status = get_status(
        day,
        start,
        end
    )

    subject_safe = escape(subject)

    # --------------------------------------------------------
    # Статус
    # --------------------------------------------------------

    status_line = ""

    if status == "current":

        status_line = (
            "\n<b>● СЕЙЧАС</b>"
        )

    elif status == "next":

        minutes = minutes_until(start)

        if minutes <= 60:

            status_line = (
                f"\n<b>◷ через {minutes} мин</b>"
            )

        else:

            hours = minutes // 60
            mins = minutes % 60

            if mins:
                status_line = (
                    f"\n<b>◷ через {hours} ч {mins} мин</b>"
                )
            else:
                status_line = (
                    f"\n<b>◷ через {hours} ч</b>"
                )

    elif status == "done":

        status_line = (
            "\n<i>завершён</i>"
        )

    # --------------------------------------------------------
    # Информация
    # --------------------------------------------------------

    meta = []

    if teacher:
        meta.append(
            f"👤 {escape(teacher)}"
        )

    if room:
        meta.append(
            f"🚪 {escape(room)} каб."
        )

    meta_text = ""

    if meta:
        meta_text = (
            "\n" + "  ·  ".join(meta)
        )

    duration = duration_text(
        start,
        end
    )

    # --------------------------------------------------------
    # Визуальный блок
    # --------------------------------------------------------

    if status == "current":

        prefix = "▰"

    elif status == "done":

        prefix = "▱"

    else:

        prefix = "▰"

    return (
        f"{prefix} <b>{start} → {end}</b>\n"
        f"<b>{subject_safe}</b>\n"
        f"{meta_text}\n"
        f"<i>{kind} · {duration}</i>"
        f"{status_line}"
    )


# ============================================================
# РЕНДЕР ДНЯ
# ============================================================

def render_day(day: str) -> str:

    cards = SCHEDULE_CACHE.get(
        day,
        []
    )

    if not cards:

        return (
            f"<b>{day_title(day)}</b>\n\n"
            "Нет занятий."
        )

    today_name = WEEKDAY_TO_DAY.get(
        datetime.now(TIMEZONE).weekday()
    )

    lines = []

    # Заголовок
    lines.append(
        f"<b>📚 4В</b>\n"
        f"<b>{day_title(day)}</b>"
    )

    # Для сегодняшнего дня показываем текущую дату
    if day == today_name:

        lines.append(
            "<i>Расписание на сегодня</i>"
        )

    lines.append("")

    # Уроки
    for index, card in enumerate(
        cards,
        start=1
    ):

        lesson = render_lesson(
            index,
            day,
            card
        )

        lines.append(
            f"<b>{index}</b>  {lesson}"
        )

        if index != len(cards):
            lines.append(
                "\n──────────────"
            )

    # Итог
    pairs = sum(
        1
        for card in cards
        if card[0] == "Пара"
    )

    lessons_text = (
        f"{len(cards)} "
        "занят."
    )

    pairs_text = (
        f"{pairs} "
        "пар"
    )

    lines.append("")
    lines.append(
        f"<i>{lessons_text} · {pairs_text}</i>"
    )

    return "\n".join(lines)


# ============================================================
# КНОПКИ
# ============================================================

def days_keyboard() -> types.InlineKeyboardMarkup:

    builder = InlineKeyboardBuilder()

    now = datetime.now(TIMEZONE)

    today = WEEKDAY_TO_DAY.get(
        now.weekday()
    )

    tomorrow = WEEKDAY_TO_DAY.get(
        (now.weekday() + 1) % 7
    )

    # Быстрые кнопки
    if today:

        builder.button(
            text="Сегодня",
            callback_data=f"day_{today}"
        )

    if tomorrow:

        builder.button(
            text="Завтра",
            callback_data=f"day_{tomorrow}"
        )

    # Дни недели
    for day in DAYS_ORDER:

        builder.button(
            text=day,
            callback_data=f"day_{day}"
        )

    # Навигация
    builder.adjust(
        2,
        2,
        2,
        2,
        2,
    )

    return builder.as_markup()


def day_navigation(
    current_day: str
) -> types.InlineKeyboardMarkup:

    builder = InlineKeyboardBuilder()

    try:
        index = DAYS_ORDER.index(
            current_day
        )
    except ValueError:
        index = 0

    # Предыдущий / следующий
    if index > 0:

        builder.button(
            text="‹ Предыдущий",
            callback_data=(
                f"day_{DAYS_ORDER[index - 1]}"
            )
        )

    if index < len(DAYS_ORDER) - 1:

        builder.button(
            text="Следующий ›",
            callback_data=(
                f"day_{DAYS_ORDER[index + 1]}"
            )
        )

    # Главное меню
    builder.button(
        text="⌂ Все дни",
        callback_data="back_to_menu"
    )

    if index > 0 and index < len(DAYS_ORDER) - 1:
        builder.adjust(2, 1)
    else:
        builder.adjust(1, 1)

    return builder.as_markup()


# ============================================================
# BOT
# ============================================================

bot = Bot(
    token=TOKEN
)

dp = Dispatcher()


# ============================================================
# /START
# ============================================================

@dp.message(Command("start"))
async def cmd_start(
    message: types.Message
):

    await message.answer(
        "<b>📚 Расписание 4В</b>\n\n"
        "Выбери нужный день:",
        reply_markup=days_keyboard(),
        parse_mode="HTML"
    )


# ============================================================
# ВЫБОР ДНЯ
# ============================================================

@dp.callback_query(
    F.data.startswith("day_")
)
async def process_day(
    callback: types.CallbackQuery
):

    day = callback.data.split(
        "_",
        1
    )[1]

    if day not in SCHEDULE_CACHE:

        await callback.answer(
            "День не найден",
            show_alert=True
        )
        return

    text = render_day(day)

    try:

        await callback.message.edit_text(
            text,
            reply_markup=day_navigation(day),
            parse_mode="HTML"
        )

    except Exception as e:

        log.warning(
            "Не удалось изменить сообщение: %s",
            e
        )

    await callback.answer()


# ============================================================
# НАЗАД
# ============================================================

@dp.callback_query(
    F.data == "back_to_menu"
)
async def back_to_menu(
    callback: types.CallbackQuery
):

    await callback.message.edit_text(
        "<b>📚 Расписание 4В</b>\n\n"
        "Выбери нужный день:",
        reply_markup=days_keyboard(),
        parse_mode="HTML"
    )

    await callback.answer()


# ============================================================
# ОБНОВЛЕНИЕ РАСПИСАНИЯ
# ============================================================

@dp.callback_query(
    F.data == "refresh"
)
async def refresh_schedule(
    callback: types.CallbackQuery
):

    global SCHEDULE_CACHE

    SCHEDULE_CACHE = build_schedule_cache()

    await callback.answer(
        "Расписание обновлено"
    )


# ============================================================
# MAIN
# ============================================================

async def main():

    global SCHEDULE_CACHE

    SCHEDULE_CACHE = build_schedule_cache()

    log.info(
        "Расписание загружено: %s дней.",
        len(SCHEDULE_CACHE)
    )

    await dp.start_polling(
        bot
    )


if __name__ == "__main__":

    asyncio.run(main())