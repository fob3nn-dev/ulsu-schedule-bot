# -*- coding: utf-8 -*-
"""
Телеграм-бот расписаний.

Парсит Осень-2026-2027.xlsx при старте и показывает расписание по группам:
- меню: курс -> направление (лист) -> группа -> неделя -> день;
- свободный ввод: «ис-о-26/1», «ис 26» и т.п.

Расписание берётся из xlsx рядом со скриптом (или из папки Downloads,
если рядом его нет). Токен — из BOT_TOKEN или .env рядом со скриптом.
"""

import io
import json
import os
import re
import sys
from collections import OrderedDict
from datetime import date, timedelta

import openpyxl
import telebot
from telebot import types

# ========== НАСТРОЙКИ ==========

DAY_NAMES = ("ПОНЕДЕЛЬНИК", "ВТОРНИК", "СРЕДА", "ЧЕТВЕРГ", "ПЯТНИЦА", "СУББОТА")
GROUP_RE = re.compile(r"^[А-ЯЁA-Z][А-ЯЁA-Z\-]*-О-\d+/\d+$")
WEEK_RE = re.compile(r"^(\d)\s*неделя", re.IGNORECASE)


# ========== ПАРСИНГ РАСПИСАНИЯ ==========


def norm(text):
    """Схлопывает пробелы и переносы строк в один (значение ячейки остаётся как есть)."""
    return re.sub(r"[ \t]+", " ", str(text)).strip()


def norm_group(text):
    """'ИС-О-26/1 ' -> 'ИС-О-26/1'; дефисы/тире/пробелы схлопываются."""
    s = norm(text).upper().replace("–", "-").replace("—", "-")
    s = re.sub(r"\s+", "", s)
    return s


def load_grid(wb):
    """Сетка значений с раскрытыми merged-диапазонами (значение -> весь диапазон)."""
    grids = {}
    for name in wb.sheetnames:
        ws = wb[name]
        grid = [[ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
                for r in range(1, ws.max_row + 1)]
        for mr in ws.merged_cells.ranges:
            v = grid[mr.min_row - 1][mr.min_col - 1]
            for r in range(mr.min_row, mr.max_row + 1):
                for c in range(mr.min_col, mr.max_col + 1):
                    grid[r - 1][c - 1] = v
        grids[name] = grid
    return grids


def find_header(ws, grid):
    """(week_num, header_row_idx0, day_col_idx0, pair_col_idx0, groups OrderedDict{col_idx: name})."""
    week = header_row = None
    for r in range(min(10, len(grid))):
        for c in range(len(grid[r])):
            v = grid[r][c]
            if v is None:
                continue
            m = WEEK_RE.match(norm(v))
            if m:
                week, header_row = int(m.group(1)), r
    if header_row is None:
        raise ValueError(f"{ws.title}: не найдена метка недели")

    groups = OrderedDict()
    for c, v in enumerate(grid[header_row]):
        if v is not None and GROUP_RE.match(norm(v)):
            groups[c] = norm_group(v)

    # колонка дней: ищем ПОНЕДЕЛЬНИК ниже заголовка
    day_col = pair_col = None
    for r in range(header_row + 1, len(grid)):
        for c, v in enumerate(grid[r]):
            if v is None:
                continue
            if isinstance(v, str) and norm(v).upper() in DAY_NAMES:
                day_col, pair_col = c, c + 1
                break
        if day_col is not None:
            break
    if day_col is None:
        raise ValueError(f"{ws.title}: не найдена колонка дней")
    return week, header_row, day_col, pair_col, groups


def parse_workbook(path):
    """sheet_name -> {"week": int, "days": OrderedDict{день: [rows]}, "groups": [...]}"""
    wb = openpyxl.load_workbook(path, data_only=True)
    grids = load_grid(wb)
    schedule = {}
    for name, grid in grids.items():
        ws = wb[name]
        week, header_row, day_col, pair_col, groups = find_header(ws, grid)
        days = OrderedDict()
        cur_day = None
        for r in range(header_row + 1, len(grid)):
            dv = grid[r][day_col]
            pv = grid[r][pair_col]
            day = norm(dv).upper() if isinstance(dv, str) else None
            if day in DAY_NAMES:
                cur_day = day
                days.setdefault(cur_day, [])
            if cur_day is None:
                continue
            try:
                pair = int(pv)
            except (TypeError, ValueError):
                continue
            row = {"pair": pair, "cells": {}}
            has_content = False
            for c, gname in groups.items():
                v = grid[r][c]
                if v is not None and norm(v):
                    row["cells"][gname] = norm(v)
                    has_content = True
            if has_content:
                days[cur_day].append(row)
        schedule[name] = {"week": week, "days": days, "groups": list(groups.values())}
    return schedule


def find_xlsx():
    """xlsx рядом со скриптом, иначе копия в Downloads."""
    base = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        os.path.join(base, "Осень-2026-2027.xlsx"),
        r"C:\Users\shimi\Downloads\Telegram Desktop\Осень-2026-2027.xlsx",
    ]
    for p in candidates:
        if os.path.isfile(p):
            return p
    return None


# ========== ДАННЫЕ РАСПИСАНИЯ ==========

SCHEDULE = None
XLSX_PATH = None
# sheet -> {"course": int|None, "label": str}
SHEET_INFO = {}
# нормализованная группа -> {"sheets": [sheet,...], "prefix": str, "display": str}
GROUP_INDEX = {}


def sheet_course(name):
    """ФИТТ-11/12 -> 1, ФИТТ-21 -> 2, ..., ФИТТ-М2 -> None (магистратура)."""
    m = re.search(r"(\d)", name)
    if not name.upper().startswith("ФИТТ") or m is None:
        return None
    return int(m.group(1))


def group_display(name):
    """ИС-О-26/1 -> ИС-О-26/1 (как в файле)."""
    return norm_group(name)


def build_index():
    """Строит GROUP_INDEX и SHEET_INFO из SCHEDULE."""
    global SHEET_INFO, GROUP_INDEX
    SHEET_INFO = {}
    GROUP_INDEX = {}
    for sheet, info in SCHEDULE.items():
        course = sheet_course(sheet)
        SHEET_INFO[sheet] = {"course": course, "week": info["week"]}
        for g in info["groups"]:
            entry = GROUP_INDEX.setdefault(g, {"sheets": [], "prefix": g.split("-")[0]})
            if sheet not in entry["sheets"]:
                entry["sheets"].append(sheet)


def group_course(g):
    """Курс группы: минимум из курсов её листов (ФИТТ-11 -> 1, М1 -> магистратура)."""
    entry = GROUP_INDEX.get(g)
    if not entry:
        return None
    courses = [SHEET_INFO[s]["course"] for s in entry["sheets"] if SHEET_INFO[s]["course"] is not None]
    return min(courses) if courses else None


def find_groups(query):
    """Поиск групп по свободному тексту: 'ис 26', 'ис-о-26/1', 'пм26'."""
    q = norm_group(query)
    if not q:
        return []
    exact = [g for g in GROUP_INDEX if g == q]
    if exact:
        return exact
    contains = [g for g in GROUP_INDEX if q in g]
    if contains:
        return sorted(contains)
    # частичное: части запроса (буквы и цифры отдельно) должны встречаться в имени
    # «пм26» -> «пм», «26»
    tokens = [t.lower() for t in re.findall(r"[А-Яа-яЁёA-Za-z]+|\d+", query)]
    if tokens:
        fuzzy = []
        for g in GROUP_INDEX:
            compact = norm_group(g).replace("-", "").replace("/", "").lower()
            if all(t in compact for t in tokens):
                fuzzy.append(g)
        if fuzzy:
            return sorted(fuzzy)
    return []


def schedule_text(group, sheet, day, week):
    """Текст расписания группы на день для выбранной недели (None = любая)."""
    if week is not None:
        entry = GROUP_INDEX.get(group)
        sheets = entry["sheets"] if entry else []
        candidates = [s for s in sheets if SCHEDULE[s]["week"] == week]
        if candidates:
            sheet = candidates[0]
        elif SCHEDULE[sheet]["week"] != week:
            return None
    info = SCHEDULE[sheet]
    rows = info["days"].get(day, [])
    rows = [r for r in rows if group in r["cells"]]
    rows.sort(key=lambda r: r["pair"])

    lines = [f"📅 {day.title()}, {group} — {info['week']}-я неделя"]
    if not rows:
        lines.append("\nПар нет 🎉")
        return "\n".join(lines)

    for r in rows:
        cell = norm(r["cells"][group])
        lines.append(f"\n🕐 {r['pair']}-я пара")
        lines.append(cell)
    return "\n".join(lines)


def today_or_tomorrow_day():
    """(день_недели, неделя_по_чётности) для сегодня или завтра."""
    d = date.today()
    # Понедельник=0 ... Суббота=5; воскресенье -> None
    idx = d.weekday()
    if idx > 5:
        idx = 0
        d = d + timedelta(days=1)
    day = DAY_NAMES[idx]
    # ISO-неделя: чётная -> 2-я, нечётная -> 1-я
    iso_week = d.isocalendar()[1]
    week = 2 if iso_week % 2 == 0 else 1
    return day, week


# ========== TELEGRAM ==========


def load_token() -> str:
    token = os.environ.get("BOT_TOKEN", "").strip()
    if token:
        return token
    env_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")
    try:
        with open(env_path, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, _, value = line.partition("=")
                if key.strip() == "BOT_TOKEN":
                    return value.strip().strip('"').strip("'")
    except FileNotFoundError:
        pass
    return ""


BOT_TOKEN = load_token()
if not BOT_TOKEN:
    print("Ошибка: не задан токен.\n")
    print("Вставь токен от @BotFather одним из способов:")
    print("  1) переменная окружения:  set BOT_TOKEN=твой_токен")
    print("  2) файл .env рядом с course_bot.py:  BOT_TOKEN=твой_токен")
    sys.exit(1)

bot = telebot.TeleBot(BOT_TOKEN)

# Состояние: {chat_id: {"course": int|None, "sheet": str, "group": str, "week": int}}
state: dict[int, dict] = {}

# ========== НАСТРОЙКИ ПОЛЬЗОВАТЕЛЕЙ (персистентные) ==========

SETTINGS_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "user_settings.json")
# {str(chat_id): {"sheet": str, "group": str, "week": int|None}}
user_settings: dict[str, dict] = {}


def load_user_settings():
    """Читает user_settings.json (если есть) в user_settings."""
    global user_settings
    try:
        with open(SETTINGS_PATH, encoding="utf-8") as f:
            data = json.load(f)
        user_settings = data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        user_settings = {}


def save_user_settings():
    """Пишет user_settings на диск; ошибки только логирует."""
    try:
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(user_settings, f, ensure_ascii=False, indent=2)
    except OSError as e:
        print(f"[settings] не удалось сохранить: {e}")


def remember(chat_id, **fields):
    """Запоминает выбор пользователя (sheet/group/week) между запусками."""
    user_settings.setdefault(str(chat_id), {}).update(fields)
    save_user_settings()


def course_kb() -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=3)
    courses = sorted({c for c in (sheet_course(s) for s in SCHEDULE) if c is not None})
    for c in courses:
        kb.add(types.InlineKeyboardButton(f"{c} курс", callback_data=f"cr:{c}"))
    if any(sheet_course(s) is None for s in SCHEDULE):
        kb.add(types.InlineKeyboardButton("Магистратура", callback_data="cr:м"))
    return kb


def sheet_kb(course) -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=2)
    for sheet, info in SHEET_INFO.items():
        if course == "м":
            if info["course"] is not None:
                continue
        elif info["course"] != course:
            continue
        label = f"{sheet} ({info['week']}-я неделя)"
        kb.add(types.InlineKeyboardButton(label, callback_data=f"sh:{sheet}"))
    kb.add(types.InlineKeyboardButton("◀️ Назад", callback_data="back:main"))
    return kb


def group_kb(sheet) -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=2)
    for g in SCHEDULE[sheet]["groups"]:
        kb.add(types.InlineKeyboardButton(g, callback_data=f"gr:{sheet}|{g}"))
    kb.add(types.InlineKeyboardButton("◀️ Назад", callback_data="back:course:" +
              (str(SHEET_INFO[sheet]["course"]) if SHEET_INFO[sheet]["course"] is not None else "м")))
    return kb


def week_kb() -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=3)
    kb.add(types.InlineKeyboardButton("1 неделя", callback_data="wk:1"))
    kb.add(types.InlineKeyboardButton("2 неделя", callback_data="wk:2"))
    kb.add(types.InlineKeyboardButton("Сегодня/завтра", callback_data="wk:today"))
    kb.add(types.InlineKeyboardButton("◀️ Назад", callback_data="back:groups"))
    return kb


def day_kb(week, back="back:groups") -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=2)
    for day in DAY_NAMES:
        kb.add(types.InlineKeyboardButton(day.title(), callback_data=f"dy:{week}|{day}"))
    kb.add(types.InlineKeyboardButton("◀️ Назад", callback_data=back))
    return kb


@bot.message_handler(commands=["start", "help"])
def cmd_start(message: types.Message):
    chat_id = message.chat.id
    state.pop(chat_id, None)

    # если пользователь уже выбирал группу — сразу показываем её дни
    saved = user_settings.get(str(chat_id))
    if saved and saved.get("sheet") and saved.get("group"):
        sheet, group = saved["sheet"], saved["group"]
        if group in GROUP_INDEX and sheet in GROUP_INDEX[group]["sheets"]:
            week = saved.get("week") or SHEET_INFO[sheet]["week"]
            st = state.setdefault(chat_id, {})
            st["sheet"] = sheet
            st["group"] = group
            st["week"] = week
            kb = day_kb(week)
            kb.add(types.InlineKeyboardButton(
                "🔁 Сменить группу", callback_data="back:main",
            ))
            bot.send_message(
                chat_id,
                f"С возвращением! Твоя группа: {group}\n"
                f"{week}-я неделя. Выбери день:",
                reply_markup=kb,
            )
            return

    bot.send_message(
        chat_id,
        "Привет! 👋 Я показываю расписание занятий.\n\n"
        "Выбери курс кнопками или отправь название группы текстом, "
        "например: ис-о-26/1, ис 26.",
        reply_markup=course_kb(),
    )


@bot.callback_query_handler(func=lambda call: True)
def handle_callback(call: types.CallbackQuery):
    kind, _, value = call.data.partition(":")
    chat_id = call.message.chat.id
    st = state.setdefault(chat_id, {})

    try:
        if kind == "cr":  # курс -> листы (направления)
            course = None if value == "м" else int(value)
            st["course"] = course
            label = "магистратура" if course is None else f"{course} курс"
            bot.edit_message_text(
                f"{label} — выбери направление (лист):",
                chat_id, call.message.message_id, reply_markup=sheet_kb(course),
            )
        elif kind == "sh":  # лист -> группы
            sheet = value
            st["sheet"] = sheet
            info = SHEET_INFO[sheet]
            course_label = "магистратура" if info["course"] is None else f"{info['course']} курс"
            bot.edit_message_text(
                f"{sheet} ({course_label}, {info['week']}-я неделя) — выбери группу:",
                chat_id, call.message.message_id, reply_markup=group_kb(sheet),
            )
        elif kind == "gr":  # группа -> дни (неделя уже задана выбранным листом)
            sheet, group = value.split("|")
            st["sheet"] = sheet
            st["group"] = group
            st["week"] = SHEET_INFO[sheet]["week"]
            week = st["week"]
            remember(chat_id, sheet=sheet, group=group)
            bot.edit_message_text(
                f"Группа {group} — {week}-я неделя.\nВыбери день:",
                chat_id, call.message.message_id, reply_markup=day_kb(week),
            )
        elif kind == "wk":  # неделя -> дни
            group = st.get("group")
            if value == "today":
                day, week = today_or_tomorrow_day()
                st["week"] = week
                bot.edit_message_text(
                    f"{group} — расписание на сегодня/завтра ({week}-я неделя):\n\n"
                    f"Выбери день:",
                    chat_id, call.message.message_id, reply_markup=day_kb(week),
                )
            else:
                week = int(value)
                st["week"] = week
                remember(chat_id, week=week)
                bot.edit_message_text(
                    f"{group} — {week}-я неделя.\nВыбери день:",
                    chat_id, call.message.message_id, reply_markup=day_kb(week),
                )
        elif kind == "dy":  # день -> расписание
            week, day = value.split("|")
            group = st.get("group")
            sheet = st.get("sheet")
            text = schedule_text(group, sheet, day, int(week))
            if text is None:
                text = "Эта неделя не найдена в расписании."
            bot.edit_message_text(
                text,
                chat_id, call.message.message_id,
                reply_markup=types.InlineKeyboardMarkup().add(
                    types.InlineKeyboardButton("◀️ К дням", callback_data="back:days"),
                    types.InlineKeyboardButton("🏠 Меню", callback_data="back:main"),
                ),
            )
        elif kind == "back":  # назад
            step = value
            if step == "main" or "course" not in st:
                bot.edit_message_text(
                    "Выбери курс:",
                    chat_id, call.message.message_id, reply_markup=course_kb(),
                )
            elif step == "days":
                week = st.get("week")
                if week is None:  # неделя не задана — сбрасываем в главное меню
                    bot.edit_message_text(
                        "Выбери курс:",
                        chat_id, call.message.message_id, reply_markup=course_kb(),
                    )
                else:
                    bot.edit_message_text(
                        f"Группа {st['group']} — {week}-я неделя.\nВыбери день:",
                        chat_id, call.message.message_id, reply_markup=day_kb(week),
                    )
            elif step == "groups":
                sheet = st.get("sheet")
                bot.edit_message_text(
                    f"{sheet} — выбери группу:",
                    chat_id, call.message.message_id, reply_markup=group_kb(sheet),
                )
            elif step.startswith("course:"):
                course = None if step.split(":")[1] == "м" else int(step.split(":")[1])
                st["course"] = course
                label = "магистратура" if course is None else f"{course} курс"
                bot.edit_message_text(
                    f"{label} — выбери направление (лист):",
                    chat_id, call.message.message_id, reply_markup=sheet_kb(course),
                )
        elif kind == "grn":  # выбор группы из результатов поиска
            group = value
            sheets = GROUP_INDEX.get(group, {}).get("sheets", [])
            if not sheets:
                bot.edit_message_text("Группа не найдена.", chat_id, call.message.message_id)
            else:
                # берём лист 1-й недели (или первый доступный)
                sheet = next((s for s in sheets if SHEET_INFO[s]["week"] == 1), sheets[0])
                st["sheet"] = sheet
                st["group"] = group
                st["week"] = None
                remember(chat_id, sheet=sheet, group=group)
                bot.edit_message_text(
                    f"Группа {group}\n\nВыбери неделю:",
                    chat_id, call.message.message_id, reply_markup=week_kb(),
                )

        bot.answer_callback_query(call.id)
    except Exception as e:
        print(f"[ошибка] {e}")
        bot.answer_callback_query(call.id, "Ошибка 😿")


@bot.message_handler(func=lambda m: True)
def handle_text(message: types.Message):
    """Свободный ввод: ищем группу по тексту."""
    query = (message.text or "").strip()
    found = find_groups(query)
    if not found:
        bot.reply_to(
            message,
            "Не нашёл такую группу 😅\n"
            "Попробуй: ис-о-26/1, пм 26 или нажми /start.",
        )
        return

    if len(found) == 1:
        g = found[0]
        sheets = GROUP_INDEX[g]["sheets"]
        sheet = next((s for s in sheets if SHEET_INFO[s]["week"] == 1), sheets[0])
        st = state.setdefault(message.chat.id, {})
        st["group"] = g
        st["sheet"] = sheet
        st["week"] = None
        remember(message.chat.id, sheet=sheet, group=g)
        bot.reply_to(
            message,
            f"Нашёл группу {g}!\n\nВыбери неделю:",
            reply_markup=week_kb(),
        )
    else:
        kb = types.InlineKeyboardMarkup(row_width=2)
        for g in found[:20]:
            kb.add(types.InlineKeyboardButton(g, callback_data=f"grn:{g}"))
        bot.reply_to(
            message,
            f"Нашёл несколько групп по «{query}»:",
            reply_markup=kb,
        )


# ========== ЗАПУСК ==========

if __name__ == "__main__":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

    XLSX_PATH = find_xlsx()
    if not XLSX_PATH:
        print("Ошибка: не найден файл Осень-2026-2027.xlsx")
        print("Положи его рядом с course_bot.py или в папку Downloads.")
        sys.exit(1)

    print(f"Парсю расписание: {XLSX_PATH}")
    SCHEDULE = parse_workbook(XLSX_PATH)
    build_index()
    load_user_settings()
    print(f"Готово: листов {len(SCHEDULE)}, групп {len(GROUP_INDEX)}, "
          f"сохранённых настроек: {len(user_settings)}")

    print("Бот запущен. Остановить: Ctrl+C")
    bot.infinity_polling()