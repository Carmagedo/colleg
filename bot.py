import asyncio
import logging
import os
import json
import re
import sys
import urllib.parse
import urllib.request
from datetime import datetime

import openpyxl
from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import Command
from aiogram.types import FSInputFile
from aiogram.utils.keyboard import InlineKeyboardBuilder

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("schedule_bot")

TOKEN = os.environ.get("BOT_TOKEN")
if not TOKEN:
    log.critical("Переменная окружения BOT_TOKEN не задана. Остановка.")
    sys.exit(1)

SCHEDULE_FILE = "Расписание_1_полугодие_2026-2027.xlsx"
START_GIF = "start.gif"
START_STICKER = "sticker.webm"

# Погода для Усмани. Запрашивается с Open-Meteo без дополнительного API-ключа.
WEATHER_LATITUDE = 52.0445
WEATHER_LONGITUDE = 39.7330
WEATHER_TIMEZONE = "Europe/Moscow"

# В Excel номера уроков находятся в колонке W (0-based = 22),
# а расписание 4В находится в колонке Z (0-based = 25).
LABEL_COLUMN = 23
CLASS_NAME = "4В"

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
    "Понедельник": (9, 22),
    "Вторник": (24, 36),
    "Среда": (38, 50),
    "Четверг": (52, 64),
    "Пятница": (66, 77),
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
    r"^(?P<subject>.+?)\s+(?P<teacher>[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.)\s*,\s*(?P<room>\d+)\s*к\.?\s*$"
)

SCHEDULE_CACHE: dict[str, str] = {}


def parse_lesson(raw: str):
    raw = raw.strip()
    match = SUBJECT_PATTERN.match(raw)
    if not match:
        return raw, None, None
    return (
        match.group("subject").strip(),
        match.group("teacher").strip(),
        match.group("room").strip(),
    )


def find_class_column(ws, class_name: str) -> int:
    # Ищем заголовок 4В в первых строках Excel.
    for row in ws.iter_rows(min_row=1, max_row=min(15, ws.max_row)):
        for cell in row:
            if cell.value is not None and str(cell.value).strip() == class_name:
                return cell.column
    raise ValueError(f"Колонка класса {class_name!r} не найдена.")


def label_to_slot(label: str, second_shift: bool) -> tuple[int | None, bool]:
    """Переводит именно метки Excel в реальные слоты.

    1..6 до 7/1 = слоты 1..6
    7/1 = слот 7
    8/2 = слот 8
    3..6 после 8/2 = слоты 9..12
    """
    label = label.strip()

    if label == "7/1":
        return 7, True
    if label == "8/2":
        return 8, True

    if label in {"1", "2", "3", "4", "5", "6"}:
        n = int(label)
        if second_shift and n >= 3:
            return n + 6, True
        return n, second_shift

    return None, second_shift


def merged_slot_span(ws, class_col: int, row: int) -> tuple[int, int] | None:
    """Возвращает диапазон слотов для объединённой ячейки 4В.

    Именно объединённые/толстые клетки Excel считаем явным признаком пары.
    """
    for merged in ws.merged_cells.ranges:
        if merged.min_col <= class_col <= merged.max_col and merged.min_row <= row <= merged.max_row:
            # Для нашего расписания объединение всегда вертикальное в колонке 4В.
            if merged.min_col == class_col and merged.max_col == class_col:
                return merged.min_row, merged.max_row
    return None


def build_schedule_cache() -> dict[str, str]:
    try:
        wb = openpyxl.load_workbook(SCHEDULE_FILE, data_only=True)
        ws = wb.worksheets[0]
        class_col = find_class_column(ws, CLASS_NAME)
    except FileNotFoundError:
        log.critical("Файл расписания '%s' не найден рядом с bot.py.", SCHEDULE_FILE)
        sys.exit(1)
    except Exception:
        log.critical("Не удалось прочитать файл расписания.", exc_info=True)
        sys.exit(1)

    cache = {}

    for day, (start_row, end_row) in DAY_ROWS.items():
        lessons = {}
        explicit_pairs = set()
        practice_slots = set()
        second_shift = False

        # Сначала извлекаем ВСЕ строки 4В вместе с реальными метками 1,2,...,7/1,8/2.
        row_info = []
        for row in range(start_row, end_row + 1):
            label_value = ws.cell(row, LABEL_COLUMN).value
            if label_value is None:
                continue

            label = str(label_value).strip()
            slot, second_shift = label_to_slot(label, second_shift)
            if slot is None:
                continue

            cell = ws.cell(row, class_col)
            raw = "" if cell.value is None else str(cell.value).strip()
            row_info.append((row, slot, raw))

            if raw:
                lessons[slot] = parse_lesson(raw)

        # Определяем пары по реальным объединённым клеткам Excel.
        # Например Z28:Z29 = 5/6, поэтому 11:50–13:25 обязательно "Пара".
        for row, slot, raw in row_info:
            span = merged_slot_span(ws, class_col, row)
            if span:
                min_row, max_row = span
                slots_in_merge = []
                for rr, ss, _ in row_info:
                    if min_row <= rr <= max_row:
                        slots_in_merge.append(ss)
                if len(slots_in_merge) >= 2:
                    explicit_pairs.add(tuple(sorted(set(slots_in_merge))))

        # Практика в Excel объединена с 1 по 6 урок. Это отдельная запись без времени.
        for pair in explicit_pairs:
            if 1 in pair and len(pair) >= 2:
                # Проверяем, что в начале объединения действительно ПРАКТИКА.
                if lessons.get(min(pair), ("", None, None))[0].lower().startswith("практик"):
                    practice_slots.update(pair)

        cards = []
        slot = 1

        while slot <= 12:
            if slot in practice_slots:
                cards.append(("Практика", None, None, "Практика", None, None))
                # Практика занимает весь объединённый блок 1-6.
                slot = max(practice_slots) + 1
                continue

            if slot not in lessons:
                slot += 1
                continue

            subject, teacher, room = lessons[slot]

            if "практик" in subject.lower():
                cards.append(("Практика", None, None, "Практика", None, None))
                slot += 1
                continue

            start, end = BELLS[slot]

            # Сначала смотрим явную объединённую клетку Excel.
            explicit_pair = None
            for pair in explicit_pairs:
                if slot in pair and min(pair) == slot and len(pair) >= 2:
                    explicit_pair = pair
                    break

            if explicit_pair:
                last_slot = max(explicit_pair)
                cards.append((
                    "Пара",
                    start,
                    BELLS[last_slot][1],
                    subject,
                    teacher,
                    room,
                ))
                slot = last_slot + 1
                continue

            # Если Excel не объединяет клетки, но две соседние строки содержат
            # один и тот же предмет/преподавателя/кабинет, это тоже пара.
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
        if kind == "Практика":
            lines = [f"<b>{idx}. Практика</b>"]
        else:
            lines = [f"<b>{idx}. {start}–{end} · {kind}</b>", subject]
            meta = []
            if teacher:
                meta.append(teacher)
            if room:
                meta.append(f"каб. {room}")
            if meta:
                lines.append(" · ".join(meta))

        blocks.append("<blockquote>" + "\n".join(lines) + "</blockquote>")

    return "\n\n".join(blocks)


# Популярные фиксированные праздники.
FIXED_HOLIDAYS = [
    (1, 1, "🎄 Новый год"),
    (1, 7, "✨ Рождество"),
    (2, 14, "💘 День святого Валентина"),
    (2, 23, "🪖 День защитника Отечества"),
    (3, 8, "🌷 8 Марта"),
    (4, 12, "🚀 День космонавтики"),
    (5, 1, "🌸 1 Мая"),
    (5, 9, "🏆 День Победы"),
    (6, 12, "🇷🇺 День России"),
    (9, 1, "🏫 День знаний"),
    (10, 5, "🍎 День учителя"),
    (10, 31, "👻 Хэллоуин"),
    (11, 4, "🇷🇺 День народного единства"),
]

START_PHRASES = {
    0: "Понедельник. Система снова запущена.",
    1: "Вторник. Неделя уже началась, деваться некуда.",
    2: "Среда. Половина недели пережита.",
    3: "Четверг. Финиш уже виден.",
    4: "Пятница. Ну всё. Почти свобода.",
    5: "Суббота. Сегодня можно выдохнуть.",
    6: "Воскресенье. Завтра система снова запустится.",
}


WEATHER_CODES = {
    0: "☀️ Ясно",
    1: "🌤 Преимущественно ясно",
    2: "⛅ Переменная облачность",
    3: "☁️ Пасмурно",
    45: "🌫 Туман",
    48: "🌫 Инейный туман",
    51: "🌦 Лёгкая морось",
    53: "🌦 Морось",
    55: "🌧 Сильная морось",
    61: "🌦 Небольшой дождь",
    63: "🌧 Дождь",
    65: "🌧 Сильный дождь",
    71: "🌨 Небольшой снег",
    73: "❄️ Снег",
    75: "❄️ Сильный снег",
    80: "🌦 Ливневый дождь",
    81: "🌧 Ливень",
    82: "⛈ Сильный ливень",
    95: "⛈ Гроза",
    96: "⛈ Гроза с градом",
    99: "⛈ Сильная гроза с градом",
}


def get_weather_sync() -> str:
    """Возвращает одну компактную строку с текущей погодой."""
    params = urllib.parse.urlencode({
        "latitude": WEATHER_LATITUDE,
        "longitude": WEATHER_LONGITUDE,
        "current": "temperature_2m,relative_humidity_2m,wind_speed_10m,weather_code",
        "timezone": WEATHER_TIMEZONE,
    })
    url = f"https://api.open-meteo.com/v1/forecast?{params}"

    try:
        request = urllib.request.Request(
            url,
            headers={"User-Agent": "4V-Schedule-Bot/1.0"},
        )
        with urllib.request.urlopen(request, timeout=3) as response:
            data = json.loads(response.read().decode("utf-8"))

        current = data["current"]
        temp = round(float(current["temperature_2m"]))
        humidity = round(float(current["relative_humidity_2m"]))
        wind = round(float(current["wind_speed_10m"]))
        code = int(current["weather_code"])
        condition = WEATHER_CODES.get(code, "🌡 Погода обновляется")

        return f"{condition} · {temp:+d}°C · 💨 {wind} м/с · 💧 {humidity}%"
    except Exception:
        log.warning("Не удалось получить погоду.", exc_info=True)
        return "🌤 Погода временно недоступна"


async def get_weather() -> str:
    return await asyncio.to_thread(get_weather_sync)


def nearest_holiday(now: datetime):
    candidates = []
    for year in (now.year, now.year + 1):
        for month, day, title in FIXED_HOLIDAYS:
            date = datetime(year, month, day)
            if date.date() >= now.date():
                candidates.append((date, title))
    holiday_date, title = min(candidates, key=lambda item: item[0])
    return title, (holiday_date.date() - now.date()).days


async def render_start_info() -> str:
    now = datetime.now()
    weekdays = [
        "Понедельник", "Вторник", "Среда", "Четверг",
        "Пятница", "Суббота", "Воскресенье"
    ]
    holiday, days = nearest_holiday(now)
    if days == 0:
        holiday_line = f"{holiday} — сегодня"
    elif days == 1:
        holiday_line = f"{holiday} — завтра"
    else:
        holiday_line = f"{holiday} — через {days} дн."

    weather = await get_weather()

    # Компактное оформление стартового сообщения:
    # дата — заголовок, погода — отдельный визуальный блок,
    # праздник — акцент, фраза — лёгкое завершение.
    return (
        f"<b>{now:%d.%m.%Y} · {weekdays[now.weekday()]}</b>\n\n"
        f"<blockquote>{weather}</blockquote>\n"
        f"🍎 <b>{holiday_line}</b> 🍎\n\n"
        f"<i>{START_PHRASES[now.weekday()]}</i>"
    )


def main_keyboard():
    builder = InlineKeyboardBuilder()
    today = WEEKDAY_TO_DAY.get(datetime.now().weekday())
    tomorrow = WEEKDAY_TO_DAY.get((datetime.now().weekday() + 1) % 7)

    builder.button(text="☀️ Сегодня", callback_data=f"quick_today:{today or 'none'}")
    builder.button(text="🌙 Завтра", callback_data=f"quick_tomorrow:{tomorrow or 'none'}")
    builder.button(text="🔔 Звонки", callback_data="bells")
    for day in DAYS_ORDER:
        builder.button(text=day, callback_data=f"day_{day}")
    # Компактное меню: Сегодня/Завтра рядом, затем звонки и дни по два в ряд.
    builder.adjust(2, 1, 2, 2, 1)
    return builder.as_markup()


def back_keyboard():
    builder = InlineKeyboardBuilder()
    builder.button(text="🔙 Назад", callback_data="back_to_menu")
    return builder.as_markup()


def render_bells():
    blocks = ["<b>🔔 Расписание звонков</b>"]
    for number, (start, end) in BELLS.items():
        blocks.append(f"<blockquote><b>{number}. {start}–{end}</b></blockquote>")
    return "\n\n".join(blocks)


bot = Bot(token=TOKEN)
dp = Dispatcher()


@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    # Сначала отправляем найденный пользователем анимированный стикер.
    # WEBM здесь отправляется именно как Telegram video sticker.
    if os.path.exists(START_STICKER):
        try:
            await message.answer_sticker(FSInputFile(START_STICKER))
        except Exception:
            log.exception("Не удалось отправить sticker.webm, продолжаем без стикера.")
    elif os.path.exists(START_GIF):
        # Запасной вариант, если стикера рядом нет.
        await message.answer_animation(FSInputFile(START_GIF))

    await message.answer(await render_start_info(), reply_markup=main_keyboard(), parse_mode="HTML")


@dp.callback_query(F.data == "bells")
async def process_bells(callback: types.CallbackQuery):
    await callback.message.edit_text(render_bells(), reply_markup=back_keyboard(), parse_mode="HTML")
    await callback.answer()


@dp.callback_query(F.data.startswith("quick_today:"))
async def process_today(callback: types.CallbackQuery):
    day = callback.data.split(":", 1)[1]
    text = SCHEDULE_CACHE.get(day) if day != "none" else None
    await callback.message.edit_text(
        text or "<b>☀️ Сегодня</b>\n\nСегодня занятий по расписанию нет.",
        reply_markup=back_keyboard(),
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("quick_tomorrow:"))
async def process_tomorrow(callback: types.CallbackQuery):
    day = callback.data.split(":", 1)[1]
    text = SCHEDULE_CACHE.get(day) if day != "none" else None
    await callback.message.edit_text(
        text or "<b>🌙 Завтра</b>\n\nЗавтра занятий по расписанию нет.",
        reply_markup=back_keyboard(),
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("day_"))
async def process_day(callback: types.CallbackQuery):
    day = callback.data.split("_", 1)[1]
    await callback.message.edit_text(
        SCHEDULE_CACHE.get(day, "День не найден."),
        reply_markup=back_keyboard(),
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data == "back_to_menu")
async def back_to_menu(callback: types.CallbackQuery):
    await callback.message.edit_text(
        await render_start_info(), reply_markup=main_keyboard(), parse_mode="HTML"
    )
    await callback.answer()


async def main():
    global SCHEDULE_CACHE
    SCHEDULE_CACHE = build_schedule_cache()
    log.info("Расписание 4В загружено. Слоты берутся по меткам Excel, пары — по объединённым клеткам и одинаковым соседним урокам.")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
