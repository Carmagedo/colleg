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


def esc(value: str | None) -> str:
    return escape(str(value)) if value is not None else ""


def get_current_card() -> tuple[str, dict] | None:
    today = get_today_name()
    if not today:
        return None

    cards = SCHEDULE_CACHE.get(today, [])
    for card in cards:
        if get_day_status(today, card["start"], card["end"]) == "current":
            return today, card

    for card in cards:
        if get_day_status(today, card["start"], card["end"]) == "next":
            return today, card

    return None


def render_home() -> str:
    now = datetime.now(TIMEZONE)
    today = get_today_name()

    if not today:
        return "<b>📚 Расписание 4В</b>"

    cards = SCHEDULE_CACHE.get(today, [])
    current = get_current_card()

    text = [
        "<b>📚 4В</b>",
        f"<i>{now.day} {MONTHS[now.month]} · {DAY_SHORT[today]}</i>",
        "",
    ]

    if current:
        _, card = current
        status = get_day_status(today, card["start"], card["end"])

        if status == "current":
            text += [
                "🟢 <b>Сейчас</b>",
                f"<b>{esc(card['subject'])}</b>",
                f"🕐 {card['start']} — {card['end']}",
            ]
        else:
            mins = minutes_until(card["start"])
            text += [
                "⏭ <b>Ближайшее занятие</b>",
                f"<b>{esc(card['subject'])}</b>",
                f"🕐 {card['start']} — {card['end']}"
                + (f" · через {mins} мин" if mins <= 60 else ""),
            ]

        meta = []
        if card["teacher"]:
            meta.append(f"👤 {esc(card['teacher'])}")
        if card["room"]:
            meta.append(f"🚪 {esc(card['room'])} каб.")
        if meta:
            text.append(" · ".join(meta))
    else:
        text += [
            "🌿 <b>На сегодня занятий больше нет</b>",
            "",
            "Можно спокойно выдохнуть.",
        ]

    text += [
        "",
        "👇 <b>Выбери день</b>",
    ]

    return "\n".join(text)


def render_day(day: str) -> str:
    cards = SCHEDULE_CACHE.get(day, [])
    today = get_today_name()
    now = datetime.now(TIMEZONE)

    is_today = day == today
    date_line = (
        f"{now.day} {MONTHS[now.month]} · сегодня"
        if is_today
        else "расписание на этот день"
    )

    text = [
        f"<b>📅 {DAY_SHORT.get(day, day)} · {day}</b>",
        f"<i>{date_line}</i>",
        "",
    ]

    if not cards:
        text.append("🌿 <i>Занятий нет.</i>")
        return "\n".join(text)

    for index, card in enumerate(cards, 1):
        status = get_day_status(day, card["start"], card["end"])

        if status == "current":
            marker = "🟢"
            status_text = " · <b>СЕЙЧАС</b>"
        elif status == "next":
            marker = "🟡"
            mins = minutes_until(card["start"])
            status_text = f" · <i>через {mins} мин</i>" if mins <= 60 else ""
        elif status == "done":
            marker = "⚪"
            status_text = ""
        else:
            marker = "🔵"
            status_text = ""

        text.append(
            f"{marker} <b>{index}. {card['start']} — {card['end']}</b>{status_text}"
        )
        text.append(f"<b>{esc(card['subject'])}</b>")

        meta = []
        if card["teacher"]:
            meta.append(f"👤 {esc(card['teacher'])}")
        if card["room"]:
            meta.append(f"🚪 {esc(card['room'])} каб.")

        if meta:
            text.append("<i>" + " · ".join(meta) + "</i>")

        if index != len(cards):
            text.append("")

    text += [
        "",
        f"<i>Всего: {len(cards)} занятий</i>",
    ]

    return "\n".join(text)


def days_keyboard() -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()

    now = datetime.now(TIMEZONE)
    today = WEEKDAY_TO_DAY.get(now.weekday())
    tomorrow = WEEKDAY_TO_DAY.get((now.weekday() + 1) % 7)

    # Самые полезные действия всегда сверху.
    if today:
        builder.button(
            text=f"📍 Сегодня · {DAY_SHORT[today]}",
            callback_data=f"day_{today}",
        )

    if tomorrow:
        builder.button(
            text=f"➡️ Завтра · {DAY_SHORT[tomorrow]}",
            callback_data=f"day_{tomorrow}",
        )

    # Остальные дни.
    for day in DAYS_ORDER:
        if day in (today, tomorrow):
            continue

        builder.button(
            text=f"{DAY_SHORT[day]} · {day}",
            callback_data=f"day_{day}",
        )

    builder.adjust(2, 2, 2)

    return builder.as_markup()


def day_keyboard(day: str) -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    cards = SCHEDULE_CACHE.get(day, [])

    # Каждое занятие отдельной компактной кнопкой.
    for index, card in enumerate(cards):
        status = get_day_status(day, card["start"], card["end"])

        if status == "current":
            prefix = "🟢 "
        elif status == "next":
            prefix = "🟡 "
        elif status == "done":
            prefix = "⚪ "
        else:
            prefix = "🔵 "

        subject = compact_subject(card["subject"], 28)
        label = f"{prefix}{card['start']}  {subject}"

        builder.button(
            text=label,
            callback_data=f"lesson_{day}_{index}",
        )

    # Навигация между днями.
    try:
        index = DAYS_ORDER.index(day)
    except ValueError:
        index = 0

    nav_buttons = []

    if index > 0:
        builder.button(
            text=f"‹ {DAY_SHORT[DAYS_ORDER[index - 1]]}",
            callback_data=f"day_{DAYS_ORDER[index - 1]}",
        )
        nav_buttons.append(1)

    if index < len(DAYS_ORDER) - 1:
        builder.button(
            text=f"{DAY_SHORT[DAYS_ORDER[index + 1]]} ›",
            callback_data=f"day_{DAYS_ORDER[index + 1]}",
        )
        nav_buttons.append(1)

    # Сначала занятия по одному в строке, затем навигация.
    layout = [1] * len(cards)
    if nav_buttons:
        layout.append(len(nav_buttons))

    builder.adjust(*layout)

    builder.row(
        types.InlineKeyboardButton(
            text="🏠 Главное меню",
            callback_data="back_to_menu",
        )
    )

    return builder.as_markup()


def render_lesson_detail(day: str, index: int) -> str:
    cards = SCHEDULE_CACHE.get(day, [])

    if index < 0 or index >= len(cards):
        return "❌ Занятие не найдено."

    card = cards[index]
    status = get_day_status(day, card["start"], card["end"])

    status_line = {
        "current": "🟢 <b>СЕЙЧАС</b>",
        "next": f"🟡 <i>через {minutes_until(card['start'])} мин</i>",
        "done": "⚪ <i>занятие завершено</i>",
        "future": "🔵 <i>предстоящее занятие</i>",
    }.get(status, "")

    text = [
        f"<b>📚 {DAY_SHORT.get(day, day)} · {day}</b>",
        "",
        f"<b>🕐 {card['start']} → {card['end']}</b>",
        "",
        f"<b>{esc(card['subject'])}</b>",
    ]

    if card["teacher"]:
        text.append(f"👤 {esc(card['teacher'])}")

    if card["room"]:
        text.append(f"🚪 {esc(card['room'])} кабинет")

    if card["kind"] == "Пара":
        text += [
            "",
            "<b>⏱ Части пары</b>",
        ]

        for part_no, (start, end) in enumerate(pair_parts(card), 1):
            text.append(f"{part_no}. {start} → {end}")
    else:
        text += [
            "",
            "📖 <i>Обычное занятие</i>",
        ]

    if status_line:
        text += ["", status_line]

    return "\n".join(text)


def lesson_keyboard(day: str, index: int) -> types.InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    cards = SCHEDULE_CACHE.get(day, [])

    # Переключение между занятиями.
    nav = []

    if index > 0:
        builder.button(
            text="‹ Предыдущее",
            callback_data=f"lesson_{day}_{index - 1}",
        )
        nav.append(1)

    if index < len(cards) - 1:
        builder.button(
            text="Следующее ›",
            callback_data=f"lesson_{day}_{index + 1}",
        )
        nav.append(1)

    if nav:
        builder.adjust(len(nav))

    builder.row(
        types.InlineKeyboardButton(
            text="← К расписанию",
            callback_data=f"day_{day}",
        ),
        types.InlineKeyboardButton(
            text="🏠 Меню",
            callback_data="back_to_menu",
        ),
    )

    return builder.as_markup()


bot = Bot(token=TOKEN)
dp = Dispatcher()


@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    await message.answer(
        "👋 <b>Привет!</b>\n\n" + render_home(),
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
