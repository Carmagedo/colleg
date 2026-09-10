import asyncio
import logging
import os
import re
import sys
from datetime import datetime
from html import escape
from zoneinfo import ZoneInfo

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
CLASS_COLUMN = 25
TIMEZONE = ZoneInfo("Europe/Moscow")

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
    "Суббота": slice(77, 91),
}

DAYS_ORDER = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"]
WEEKDAY_TO_DAY = {
    0: "Понедельник",
    1: "Вторник",
    2: "Среда",
    3: "Четверг",
    4: "Пятница",
    5: "Суббота",
}

DAY_SHORT = {
    "Понедельник": "Пн",
    "Вторник": "Вт",
    "Среда": "Ср",
    "Четверг": "Чт",
    "Пятница": "Пт",
    "Суббота": "Сб",
}

MONTHS = {
    1: "января", 2: "февраля", 3: "марта", 4: "апреля",
    5: "мая", 6: "июня", 7: "июля", 8: "августа",
    9: "сентября", 10: "октября", 11: "ноября", 12: "декабря",
}

SUBJECT_PATTERN = re.compile(
    r"^(?P<subject>.+?)\s+"
    r"(?P<teacher>[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.?\s?[А-ЯЁ]\.)"
    r"\s*,\s*(?P<room>\d+)\s*к\.?\s*$"
)

# day -> list of cards
# card = {
#   kind, start, end, subject, teacher, room,
#   lesson_numbers: tuple[int, ...]
# }
SCHEDULE_CACHE: dict[str, list[dict]] = {}


def parse_lesson(raw_subject: str) -> tuple[str, str | None, str | None]:
    match = SUBJECT_PATTERN.match(raw_subject.strip())
    if not match:
        return raw_subject.strip(), None, None
    return (
        match.group("subject").strip(),
        match.group("teacher").strip(),
        match.group("room").strip(),
    )


def time_to_minutes(value: str) -> int:
    hours, minutes = map(int, value.split(":"))
    return hours * 60 + minutes


def now_minutes() -> int:
    now = datetime.now(TIMEZONE)
    return now.hour * 60 + now.minute


def get_today_name() -> str | None:
    return WEEKDAY_TO_DAY.get(datetime.now(TIMEZONE).weekday())


def day_date_text(day: str) -> str:
    now = datetime.now(TIMEZONE)
    today = get_today_name()
    if day == today:
        return f"{now.day} {MONTHS[now.month]}"
    return day


def get_day_status(day: str, start: str, end: str) -> str:
    if day != get_today_name():
        return "future"
    current = now_minutes()
    start_m = time_to_minutes(start)
    end_m = time_to_minutes(end)
    if start_m <= current < end_m:
        return "current"
    if current < start_m:
        return "next"
    return "done"


def minutes_until(start: str) -> int:
    return max(0, time_to_minutes(start) - now_minutes())


def compact_subject(subject: str, limit: int = 34) -> str:
    subject = re.sub(r"\s+", " ", subject).strip()
    if len(subject) <= limit:
        return subject
    return subject[: limit - 1].rstrip() + "…"


def build_schedule_cache() -> dict[str, list[dict]]:
    try:
        df = pd.read_excel(SCHEDULE_FILE, sheet_name=0, header=None)
    except FileNotFoundError:
        log.critical("Файл расписания '%s' не найден рядом с bot.py.", SCHEDULE_FILE)
        sys.exit(1)
    except Exception:
        log.critical("Не удалось прочитать файл расписания.", exc_info=True)
        sys.exit(1)

    cache: dict[str, list[dict]] = {}

    for day, rows in DAY_ROWS.items():
        chunk = df.iloc[rows]
        raw_lessons = []
        lesson_no = 1

        for _, row in chunk.iterrows():
            cell = row.iloc[CLASS_COLUMN]
            if pd.notna(cell) and str(cell).strip() not in ("", "4В"):
                subject, teacher, room = parse_lesson(str(cell))
                raw_lessons.append((lesson_no, subject, teacher, room))
                lesson_no += 1

        cards: list[dict] = []
        i = 0
        while i < len(raw_lessons):
            no, subject, teacher, room = raw_lessons[i]
            start, end = BELLS.get(no, (None, None))

            is_pair = False
            if i + 1 < len(raw_lessons):
                no2, subject2, teacher2, room2 = raw_lessons[i + 1]
                if teacher and (subject, teacher, room) == (subject2, teacher2, room2):
                    is_pair = True

            if is_pair:
                _, end2 = BELLS.get(raw_lessons[i + 1][0], (None, None))
                cards.append({
                    "kind": "Пара",
                    "start": start,
                    "end": end2,
                    "subject": subject,
                    "teacher": teacher,
                    "room": room,
                    "lesson_numbers": (no, no2),
                })
                i += 2
            else:
                cards.append({
                    "kind": "Урок",
                    "start": start,
                    "end": end,
                    "subject": subject,
                    "teacher": teacher,
                    "room": room,
                    "lesson_numbers": (no,),
                })
                i += 1

        cache[day] = cards

    return cache


def pair_parts(card: dict) -> list[tuple[str, str]]:
    """Возвращает реальные интервалы звонков, а не выдуманные границы."""
    parts = []
    for number in card["lesson_numbers"]:
        start, end = BELLS[number]
        parts.append((start, end))
    return parts


def render_home() -> str:
    now = datetime.now(TIMEZONE)
    today = get_today_name()
    tomorrow = WEEKDAY_TO_DAY.get((now.weekday() + 1) % 7)

    today_line = ""
    if today:
        today_line = f"\n<b>Сегодня:</b> {today}, {now.day} {MONTHS[now.month]}"

    return (
        "<b>📚 Расписание 4В</b>\n"
        "<i>Выбери день</i>"
        f"{today_line}"
    )


def render_day(day: str) -> str:
    cards = SCHEDULE_CACHE.get(day, [])
    today = get_today_name()
    now = datetime.now(TIMEZONE)

    title = f"<b>{DAY_SHORT.get(day, day).upper()} · {day}</b>"
    if day == today:
        title += f"\n<i>{now.day} {MONTHS[now.month]} · сегодня</i>"
    else:
        title += "\n<i>расписание на этот день</i>"

    if not cards:
        return f"{title}\n\n<i>Занятий нет.</i>"

    current_index = None
    for idx, card in enumerate(cards):
        if get_day_status(day, card["start"], card["end"]) == "current":
            current_index = idx
            break

    parts = [title, ""]
    for idx, card in enumerate(cards):
        status = get_day_status(day, card["start"], card["end"])
        marker = "●" if status == "current" else "·"
        time_line = f"<b>{card['start']} — {card['end']}</b>"
        subject = escape(card["subject"])
        if status == "current":
            tag = "  <b>СЕЙЧАС</b>"
        elif status == "next":
            mins = minutes_until(card["start"])
            tag = f"  <i>через {mins} мин</i>" if mins <= 60 else ""
        else:
            tag = ""

        parts.append(f"{marker} {time_line}{tag}\n{subject}")

        meta = []
        if card["teacher"]:
            meta.append(escape(card["teacher"]))
        if card["room"]:
            meta.append(f"{escape(card['room'])} каб.")
        if meta:
            parts.append(f"<i>{' · '.join(meta)}</i>")

        if idx != len(cards) - 1:
            parts.append("")

    summary = f"{len(cards)} занятий"
    if current_index is not None:
        summary += f" · сейчас занятие №{current_index + 1}"

    parts.extend(["", f"<i>{summary}</i>"])
    return "\n".join(parts)


def days_keyboard() -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    now = datetime.now(TIMEZONE)
    today = WEEKDAY_TO_DAY.get(now.weekday())
    tomorrow = WEEKDAY_TO_DAY.get((now.weekday() + 1) % 7)

    if today:
        builder.button(text=f"Сегодня · {DAY_SHORT[today]}", callback_data=f"day_{today}")
    if tomorrow:
        builder.button(text=f"Завтра · {DAY_SHORT[tomorrow]}", callback_data=f"day_{tomorrow}")

    for day in DAYS_ORDER:
        builder.button(
            text=f"{DAY_SHORT[day]} · {day_date_text(day)}",
            callback_data=f"day_{day}",
        )

    builder.adjust(2, 2, 2, 2)
    return builder.as_markup()


def day_keyboard(day: str) -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    cards = SCHEDULE_CACHE.get(day, [])

    # Каждый урок отдельной кнопкой. Нажатие открывает подробности.
    for index, card in enumerate(cards):
        status = get_day_status(day, card["start"], card["end"])
        prefix = "● " if status == "current" else ""
        subject = compact_subject(card["subject"])
        label = f"{prefix}{card['start']}–{card['end']}  {subject}"
        builder.button(
            text=label,
            callback_data=f"lesson_{day}_{index}",
        )

    try:
        index = DAYS_ORDER.index(day)
    except ValueError:
        index = 0

    nav = []
    if index > 0:
        builder.button(
            text=f"‹ {DAY_SHORT[DAYS_ORDER[index - 1]]}",
            callback_data=f"day_{DAYS_ORDER[index - 1]}",
        )
        nav.append(1)
    if index < len(DAYS_ORDER) - 1:
        builder.button(
            text=f"{DAY_SHORT[DAYS_ORDER[index + 1]]} ›",
            callback_data=f"day_{DAYS_ORDER[index + 1]}",
        )
        nav.append(1)

    if index > 0 or index < len(DAYS_ORDER) - 1:
        builder.adjust(*([1] * len(cards)), *(nav or []), 1)
    else:
        builder.adjust(*([1] * len(cards)), 1)

    builder.button(text="⌂ Все дни", callback_data="back_to_menu")
    return builder.as_markup()


def render_lesson_detail(day: str, index: int) -> str:
    cards = SCHEDULE_CACHE.get(day, [])
    if index < 0 or index >= len(cards):
        return "Занятие не найдено."

    card = cards[index]
    status = get_day_status(day, card["start"], card["end"])
    title = f"<b>{DAY_SHORT.get(day, day).upper()} · {day}</b>"

    status_line = ""
    if status == "current":
        status_line = "\n<b>● СЕЙЧАС</b>"
    elif status == "next":
        mins = minutes_until(card["start"])
        status_line = f"\n<i>◷ через {mins} мин</i>"
    elif status == "done":
        status_line = "\n<i>занятие завершено</i>"

    text = [
        title,
        "",
        f"<b>{card['start']}  →  {card['end']}</b>",
        "",
        f"<b>{escape(card['subject'])}</b>",
    ]

    if card["teacher"]:
        text.append(f"\n👤 {escape(card['teacher'])}")
    if card["room"]:
        text.append(f"🚪 {escape(card['room'])} кабинет")

    if card["kind"] == "Пара":
        text.extend(["", "<b>Две части:</b>"])
        for part_no, (start, end) in enumerate(pair_parts(card), 1):
            text.append(f"{part_no}.  <b>{start} → {end}</b>")
    else:
        text.append("\n<b>1 занятие</b>")

    text.append(status_line)
    return "\n".join(text).strip()


def lesson_keyboard(day: str, index: int) -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    cards = SCHEDULE_CACHE.get(day, [])

    if index > 0:
        builder.button(
            text="‹ Предыдущее",
            callback_data=f"lesson_{day}_{index - 1}",
        )
    if index < len(cards) - 1:
        builder.button(
            text="Следующее ›",
            callback_data=f"lesson_{day}_{index + 1}",
        )

    nav_count = int(index > 0) + int(index < len(cards) - 1)
    if nav_count == 2:
        builder.adjust(2, 1)
    else:
        builder.adjust(1, 1)

    builder.button(text="← К расписанию", callback_data=f"day_{day}")
    return builder.as_markup()


bot = Bot(token=TOKEN)
dp = Dispatcher()


@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    await message.answer(
        render_home(),
        reply_markup=days_keyboard(),
        parse_mode="HTML",
    )


@dp.callback_query(F.data.startswith("day_"))
async def process_day(callback: types.CallbackQuery):
    day = callback.data.split("_", 1)[1]
    if day not in SCHEDULE_CACHE:
        await callback.answer("День не найден", show_alert=True)
        return

    await callback.message.edit_text(
        render_day(day),
        reply_markup=day_keyboard(day),
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("lesson_"))
async def process_lesson(callback: types.CallbackQuery):
    payload = callback.data[len("lesson_"):]
    try:
        day, raw_index = payload.rsplit("_", 1)
        index = int(raw_index)
    except (ValueError, TypeError):
        await callback.answer("Не удалось открыть занятие", show_alert=True)
        return

    if day not in SCHEDULE_CACHE:
        await callback.answer("День не найден", show_alert=True)
        return

    await callback.message.edit_text(
        render_lesson_detail(day, index),
        reply_markup=lesson_keyboard(day, index),
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data == "back_to_menu")
async def back_to_menu(callback: types.CallbackQuery):
    await callback.message.edit_text(
        render_home(),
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
