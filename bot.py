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


# =========================================================
# НАСТРОЙКИ
# =========================================================

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("schedule_bot")

TOKEN = os.environ.get("BOT_TOKEN")

if not TOKEN:
    log.critical("Переменная окружения BOT_TOKEN не задана. Остановка.")
    sys.exit(1)


SCHEDULE_FILE = "Расписание_1_полугодие_2026-2027.xlsx"


# =========================================================
# РАСПИСАНИЕ ЗВОНКОВ
# =========================================================

BELLS = {
    1: ("08:00", "08:45"),
    2: ("08:50", "09:35"),
    3: ("09:45", "10:30"),
    4: ("10:35", "11:20"),
    5: ("11:50", "12:35"),
    6: ("12:40", "13:25"),

    # Продолжение дня
    7: ("13:45", "14:30"),
    8: ("14:35", "15:20"),
    9: ("15:25", "16:10"),
    10: ("16:20", "17:05"),
    11: ("17:10", "17:55"),
    12: ("18:00", "18:45"),
}


# =========================================================
# СТРОКИ ДНЕЙ В EXCEL
# =========================================================

DAY_ROWS = {
    "Понедельник": slice(8, 21),
    "Вторник": slice(21, 35),
    "Среда": slice(35, 49),
    "Четверг": slice(49, 63),
    "Пятница": slice(63, 77),
}

DAYS_ORDER = [
    "Понедельник",
    "Вторник",
    "Среда",
    "Четверг",
    "Пятница",
]


# =========================================================
# СООТВЕТСТВИЕ ДНЕЙ
# =========================================================

WEEKDAY_TO_DAY = {
    0: "Понедельник",
    1: "Вторник",
    2: "Среда",
    3: "Четверг",
    4: "Пятница",
}


# =========================================================
# РАЗБОР ПРЕДМЕТА
# =========================================================

SUBJECT_PATTERN = re.compile(
    r"^(?P<subject>.+?)\s+"
    r"(?P<teacher>[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.)"
    r"\s*,\s*"
    r"(?P<room>\d+)"
    r"\s*к\.?\s*$"
)


SCHEDULE_CACHE: dict[str, str] = {}


def parse_lesson(
    raw_subject: str,
) -> tuple[str, str | None, str | None]:
    """
    Разбирает ячейку Excel:

    Предмет Фамилия И.О.,20к.

    в:

    предмет
    преподаватель
    кабинет
    """

    match = SUBJECT_PATTERN.match(raw_subject.strip())

    if not match:
        return raw_subject.strip(), None, None

    return (
        match.group("subject").strip(),
        match.group("teacher").strip(),
        match.group("room").strip(),
    )


# =========================================================
# ПОИСК КОЛОНКИ 4В
# =========================================================

def find_class_column(
    df: pd.DataFrame,
    class_name: str = "4В",
) -> int:

    for row_idx in range(min(15, len(df))):

        for col_idx in range(df.shape[1]):

            value = df.iloc[row_idx, col_idx]

            if (
                pd.notna(value)
                and str(value).strip() == class_name
            ):
                return col_idx

    raise ValueError(
        f"Колонка класса {class_name!r} не найдена в Excel."
    )


# =========================================================
# ПОСТРОЕНИЕ РАСПИСАНИЯ
# =========================================================

def build_schedule_cache() -> dict[str, str]:

    """
    Читаем только 4В.

    В Excel номера после первой части дня выглядят так:

        7/1
        8/2
        3
        4
        5
        6

    Для нашего расписания это:

        7/1 -> слот 7
        8/2 -> слот 8
        3   -> слот 9
        4   -> слот 10
        5   -> слот 11
        6   -> слот 12

    Смены нас не интересуют.
    Нам нужен единый порядок с 08:00 до 18:45.
    """

    try:

        df = pd.read_excel(
            SCHEDULE_FILE,
            sheet_name=0,
            header=None,
        )

        class_column = find_class_column(
            df,
            "4В",
        )

    except FileNotFoundError:

        log.critical(
            "Файл расписания '%s' не найден рядом с bot.py.",
            SCHEDULE_FILE,
        )

        sys.exit(1)

    except Exception:

        log.critical(
            "Не удалось прочитать файл расписания.",
            exc_info=True,
        )

        sys.exit(1)


    cache: dict[str, str] = {}


    # =====================================================
    # КАЖДЫЙ ДЕНЬ
    # =====================================================

    for day, rows in DAY_ROWS.items():

        lessons: dict[
            int,
            tuple[str, str | None, str | None]
        ] = {}

        second_shift = False


        # -------------------------------------------------
        # Читаем строки Excel
        # -------------------------------------------------

        for _, row in df.iloc[rows].iterrows():

            raw_label = row.iloc[1]

            if pd.isna(raw_label):
                continue


            label = str(raw_label).strip()


            # ---------------------------------------------
            # 7/1
            # ---------------------------------------------

            if label == "7/1":

                slot = 7
                second_shift = True


            # ---------------------------------------------
            # 8/2
            # ---------------------------------------------

            elif label == "8/2":

                slot = 8
                second_shift = True


            # ---------------------------------------------
            # Обычные 1-6
            # ---------------------------------------------

            elif label in {
                "1",
                "2",
                "3",
                "4",
                "5",
                "6",
            }:

                number = int(label)

                # После 7/1 и 8/2
                # номера 3-6 продолжают день.
                if (
                    second_shift
                    and number >= 3
                ):

                    slot = number + 6

                else:

                    slot = number


            else:

                continue


            # -------------------------------------------------
            # Предмет 4В
            # -------------------------------------------------

            cell = row.iloc[class_column]

            if (
                pd.notna(cell)
                and str(cell).strip()
                not in ("", "4В")
            ):

                lessons[slot] = parse_lesson(
                    str(cell)
                )


        # =====================================================
        # ФОРМИРУЕМ КАРТОЧКИ УРОКОВ
        # =====================================================

        cards = []

        slot = 1


        while slot <= 12:


            # -------------------------------------------------
            # Пустой слот
            # -------------------------------------------------

            if slot not in lessons:

                # Особый случай:
                #
                # 7/1 заполнен
                # 8/2 пустой
                #
                # В таблице это означает,
                # что предмет занимает оба временных слота.
                #
                # Получаем:
                #
                # 13:45–15:20 · Пара

                if (
                    slot == 8
                    and 7 in lessons
                    and 8 not in lessons
                ):

                    subject, teacher, room = lessons[7]

                    start = BELLS[7][0]
                    end = BELLS[8][1]

                    cards.append(
                        (
                            "Пара",
                            start,
                            end,
                            subject,
                            teacher,
                            room,
                        )
                    )

                slot += 1
                continue


            # -------------------------------------------------
            # Текущий урок
            # -------------------------------------------------

            subject, teacher, room = lessons[slot]

            start, end = BELLS[slot]


            # -------------------------------------------------
            # Проверяем следующий слот
            # -------------------------------------------------

            if slot + 1 in lessons:

                subject2, teacher2, room2 = lessons[
                    slot + 1
                ]


                # Если два соседних временных слота
                # имеют одинаковые предмет/преподавателя/кабинет,
                # это одна пара.

                if (
                    subject,
                    teacher,
                    room,
                ) == (
                    subject2,
                    teacher2,
                    room2,
                ):

                    cards.append(
                        (
                            "Пара",
                            start,
                            BELLS[slot + 1][1],
                            subject,
                            teacher,
                            room,
                        )
                    )

                    slot += 2
                    continue


            # -------------------------------------------------
            # Специальный случай 7/1 + 8/2
            # -------------------------------------------------

            if (
                slot == 7
                and 8 not in lessons
            ):

                cards.append(
                    (
                        "Пара",
                        start,
                        BELLS[8][1],
                        subject,
                        teacher,
                        room,
                    )
                )

                slot += 2
                continue


            # -------------------------------------------------
            # Обычный урок
            # -------------------------------------------------

            cards.append(
                (
                    "Урок",
                    start,
                    end,
                    subject,
                    teacher,
                    room,
                )
            )

            slot += 1


        # -----------------------------------------------------
        # Готовый текст дня
        # -----------------------------------------------------

        cache[day] = render_day(
            day,
            cards,
        )


    return cache


# =========================================================
# ОФОРМЛЕНИЕ РАСПИСАНИЯ
# =========================================================

def render_day(
    day: str,
    cards: list[tuple],
) -> str:

    if not cards:

        return (
            f"<b>{day}</b>\n\n"
            "Уроков нет — выходной!"
        )


    blocks = [
        f"<b>{day}</b>"
    ]


    for idx, (
        kind,
        start,
        end,
        subject,
        teacher,
        room,
    ) in enumerate(
        cards,
        start=1,
    ):


        time_range = (
            f"{start}–{end}"
            if start and end
            else "время уточняется"
        )


        header = (
            f"<b>{idx}. "
            f"{time_range} · {kind}</b>"
        )


        lines = [
            header,
            subject,
        ]


        if teacher or room:

            meta = []

            if teacher:
                meta.append(teacher)

            if room:
                meta.append(
                    f"каб. {room}"
                )

            lines.append(
                " · ".join(meta)
            )


        blocks.append(
            "<blockquote>"
            + "\n".join(lines)
            + "</blockquote>"
        )


    return "\n\n".join(blocks)


# =========================================================
# ГЛАВНОЕ МЕНЮ
# =========================================================

def main_keyboard() -> types.InlineKeyboardMarkup:

    builder = InlineKeyboardBuilder()


    today_name = WEEKDAY_TO_DAY.get(
        datetime.now().weekday()
    )

    tomorrow_name = WEEKDAY_TO_DAY.get(
        (
            datetime.now().weekday() + 1
        ) % 7
    )


    # =====================================================
    # ВСЁ СТРОГО ОДНИМ СТОЛБИКОМ
    # =====================================================

    builder.button(
        text="☀️ Сегодня",
        callback_data=(
            f"quick_today:"
            f"{today_name or 'none'}"
        ),
    )


    builder.button(
        text="🌙 Завтра",
        callback_data=(
            f"quick_tomorrow:"
            f"{tomorrow_name or 'none'}"
        ),
    )


    builder.button(
        text="🔔 Звонки",
        callback_data="bells",
    )


    for day in DAYS_ORDER:

        builder.button(
            text=day,
            callback_data=f"day_{day}",
        )


    # Один столбец
    builder.adjust(1)


    return builder.as_markup()


# =========================================================
# КНОПКА НАЗАД
# =========================================================

def back_keyboard() -> types.InlineKeyboardMarkup:

    builder = InlineKeyboardBuilder()

    builder.button(
        text="🔙 Назад",
        callback_data="back_to_menu",
    )

    return builder.as_markup()


# =========================================================
# ЗВОНКИ
# =========================================================

def render_bells() -> str:

    blocks = [
        "<b>🔔 Расписание звонков</b>"
    ]


    for number, (
        start,
        end,
    ) in BELLS.items():

        blocks.append(
            "<blockquote>"
            f"<b>{number}. "
            f"{start}–{end}</b>"
            "</blockquote>"
        )


    return "\n\n".join(blocks)


# =========================================================
# TELEGRAM
# =========================================================

bot = Bot(
    token=TOKEN
)

dp = Dispatcher()


# =========================================================
# /start
# =========================================================

@dp.message(Command("start"))
async def cmd_start(
    message: types.Message,
):

    await message.answer(
        "📚",
        reply_markup=main_keyboard(),
        parse_mode="HTML",
    )


# =========================================================
# ЗВОНКИ
# =========================================================

@dp.callback_query(
    F.data == "bells"
)
async def process_bells(
    callback: types.CallbackQuery,
):

    await callback.message.edit_text(
        render_bells(),
        reply_markup=back_keyboard(),
        parse_mode="HTML",
    )

    await callback.answer()


# =========================================================
# СЕГОДНЯ
# =========================================================

@dp.callback_query(
    F.data.startswith("quick_today:")
)
async def process_today(
    callback: types.CallbackQuery,
):

    day = callback.data.split(
        ":",
        1,
    )[1]


    if day == "none":

        text = (
            "<b>☀️ Сегодня</b>\n\n"
            "Сегодня занятий по расписанию нет."
        )

    else:

        text = SCHEDULE_CACHE.get(
            day,
            (
                "<b>☀️ Сегодня</b>\n\n"
                "Сегодня занятий по расписанию нет."
            ),
        )


    await callback.message.edit_text(
        text,
        reply_markup=back_keyboard(),
        parse_mode="HTML",
    )

    await callback.answer()


# =========================================================
# ЗАВТРА
# =========================================================

@dp.callback_query(
    F.data.startswith("quick_tomorrow:")
)
async def process_tomorrow(
    callback: types.CallbackQuery,
):

    day = callback.data.split(
        ":",
        1,
    )[1]


    if day == "none":

        text = (
            "<b>🌙 Завтра</b>\n\n"
            "Завтра занятий по расписанию нет."
        )

    else:

        text = SCHEDULE_CACHE.get(
            day,
            (
                "<b>🌙 Завтра</b>\n\n"
                "Завтра занятий по расписанию нет."
            ),
        )


    await callback.message.edit_text(
        text,
        reply_markup=back_keyboard(),
        parse_mode="HTML",
    )

    await callback.answer()


# =========================================================
# ДЕНЬ НЕДЕЛИ
# =========================================================

@dp.callback_query(
    F.data.startswith("day_")
)
async def process_day(
    callback: types.CallbackQuery,
):

    day = callback.data.split(
        "_",
        1,
    )[1]


    schedule_text = SCHEDULE_CACHE.get(
        day,
        "День не найден.",
    )


    await callback.message.edit_text(
        schedule_text,
        reply_markup=back_keyboard(),
        parse_mode="HTML",
    )

    await callback.answer()


# =========================================================
# НАЗАД
# =========================================================

@dp.callback_query(
    F.data == "back_to_menu"
)
async def back_to_menu(
    callback: types.CallbackQuery,
):

    await callback.message.edit_text(
        "📚",
        reply_markup=main_keyboard(),
        parse_mode="HTML",
    )

    await callback.answer()


# =========================================================
# ЗАПУСК
# =========================================================

async def main():

    global SCHEDULE_CACHE

    SCHEDULE_CACHE = build_schedule_cache()

    log.info(
        "Расписание загружено и закэшировано для всех дней."
    )

    await dp.start_polling(
        bot
    )


if __name__ == "__main__":
    asyncio.run(main())