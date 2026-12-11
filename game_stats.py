#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""game_stats.py — трекер сессий Valorant: аккаунты, ранги, RR, Excel, оверлей.

Установка:
    pip install customtkinter openpyxl keyboard

Запуск:
    python game_stats.py

Глобальные горячие клавиши (работают поверх игры):
    Insert — победа, Delete — поражение.

Логика рангов:
    * «Железо 1» … «Расцвет 3» — порог 100 RR: >= 100 повышение на ступень
      с вычетом 100, < 0 понижение на ступень с прибавкой 100.
    * «Бессмертный 1» и выше — RR не сбрасывается, ранг меняется вручную.
"""

from __future__ import annotations

import ctypes
import json
import queue
import re
import sys
import time
import tkinter as tk
from datetime import date, datetime
from pathlib import Path
from tkinter import messagebox

import customtkinter as ctk
from PIL import Image
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import keyboard
except Exception:                      # на Linux нужны права root
    keyboard = None

# ===========================================================================
# WinAPI: сквозные клики (Click-Through) для оверлея
# ===========================================================================

IS_WINDOWS = sys.platform.startswith("win")

GWL_EXSTYLE = -20
WS_EX_LAYERED = 0x00080000          # нужно для -alpha
WS_EX_TRANSPARENT = 0x00000020      # окно прозрачно для мыши
WS_EX_NOACTIVATE = 0x08000000       # клик не забирает фокус у игры

SWP_NOSIZE = 0x0001
SWP_NOMOVE = 0x0002
SWP_NOZORDER = 0x0004
SWP_NOACTIVATE = 0x0010
SWP_FRAMECHANGED = 0x0020
LWA_ALPHA = 0x00000002

if IS_WINDOWS:
    _user32 = ctypes.windll.user32
    _user32.SetLayeredWindowAttributes.restype = ctypes.c_bool
    _user32.SetLayeredWindowAttributes.argtypes = [
        ctypes.c_void_p, ctypes.c_uint32, ctypes.c_uint8, ctypes.c_uint32,
    ]


# Глобальная клавиша блокировки оверлея: "f9" или, например, "home"
LOCK_HOTKEY = "f9"

if IS_WINDOWS:
    _user32 = ctypes.windll.user32
    _use_ptr = hasattr(_user32, "GetWindowLongPtrW")      # 64-битная сборка
    _get_style = _user32.GetWindowLongPtrW if _use_ptr else _user32.GetWindowLongW
    _set_style = _user32.SetWindowLongPtrW if _use_ptr else _user32.SetWindowLongW
    _long_t = ctypes.c_ssize_t if _use_ptr else ctypes.c_long

    _get_style.restype = _long_t
    _get_style.argtypes = [ctypes.c_void_p, ctypes.c_int]
    _set_style.restype = _long_t
    _set_style.argtypes = [ctypes.c_void_p, ctypes.c_int, _long_t]

    _user32.GetParent.restype = ctypes.c_void_p
    _user32.GetParent.argtypes = [ctypes.c_void_p]
    _user32.IsWindow.restype = ctypes.c_bool
    _user32.IsWindow.argtypes = [ctypes.c_void_p]
    _user32.SetWindowPos.restype = ctypes.c_bool
    _user32.SetWindowPos.argtypes = [
        ctypes.c_void_p, ctypes.c_void_p, ctypes.c_int, ctypes.c_int,
        ctypes.c_int, ctypes.c_int, ctypes.c_uint,
    ]
else:
    _user32 = None


def _window_handles(widget) -> list[int]:
    """HWND окна Tk и его обёртки — стиль ставим на оба, так надёжнее."""
    handles: list[int] = []
    if not IS_WINDOWS:
        return handles
    try:
        own = int(widget.winfo_id())
    except Exception:
        return handles
    parent = int(_user32.GetParent(ctypes.c_void_p(own)) or 0)
    for hwnd in (own, parent):
        if hwnd and hwnd not in handles and _user32.IsWindow(ctypes.c_void_p(hwnd)):
            handles.append(hwnd)
    return handles


def set_click_through(widget, enabled: bool) -> bool:
    """True — мышь проходит сквозь окно, False — окно снова ловит клики.

    Возвращает True, если стиль удалось применить (только Windows).
    """
    if not IS_WINDOWS:
        return False
    applied = False
    for hwnd in _window_handles(widget):
        try:
            style = int(_get_style(ctypes.c_void_p(hwnd), GWL_EXSTYLE) or 0)
            new_style = style | WS_EX_LAYERED
            if enabled:
                new_style |= WS_EX_TRANSPARENT | WS_EX_NOACTIVATE
            else:
                new_style &= ~(WS_EX_TRANSPARENT | WS_EX_NOACTIVATE)
            if new_style != style:
                _set_style(ctypes.c_void_p(hwnd), GWL_EXSTYLE, new_style)
            _user32.SetWindowPos(
                ctypes.c_void_p(hwnd), None, 0, 0, 0, 0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER
                | SWP_NOACTIVATE | SWP_FRAMECHANGED,
            )
            applied = True
        except Exception:
            continue
    return applied
# ===========================================================================
# Пути и палитра
# ===========================================================================

if getattr(sys, "frozen", False):
    APP_DIR = Path(sys.executable).resolve().parent
else:
    APP_DIR = Path(__file__).resolve().parent

CONFIG_FILE = APP_DIR / "config.json"
STATS_FILE = APP_DIR / "stats.xlsx"

BG = "#0f1115"
CARD = "#191c22"
CARD_HOVER = "#232833"
BORDER_CLR = "#2b3038"
ACCENT = "#4f8cff"
GREEN = "#2fbf71"
GREEN_HOVER = "#28a862"
RED = "#e5534b"
RED_HOVER = "#c9453d"
TEXT = "#e9ecf1"
MUTED = "#8b93a1"
FONT = "Segoe UI"

# ===========================================================================
# Ранги Valorant
# ===========================================================================

RANKS: list[str] = [
    "Железо 1", "Железо 2", "Железо 3",
    "Бронза 1", "Бронза 2", "Бронза 3",
    "Серебро 1", "Серебро 2", "Серебро 3",
    "Золото 1", "Золото 2", "Золото 3",
    "Платина 1", "Платина 2", "Платина 3",
    "Алмаз 1", "Алмаз 2", "Алмаз 3",
    "Расцвет 1", "Расцвет 2", "Расцвет 3",
    "Бессмертный 1", "Бессмертный 2", "Бессмертный 3",
    "Радиант",
]

RR_THRESHOLD = 100
IMMORTAL_INDEX = RANKS.index("Бессмертный 1")      # 21
MAX_RANK_INDEX = len(RANKS) - 1                    # 24 — Радиант

_RU_TIERS = ["Железо", "Бронза", "Серебро", "Золото",
             "Платина", "Алмаз", "Расцвет", "Бессмертный"]
_EN_TIERS = ["Iron", "Bronze", "Silver", "Gold",
             "Platinum", "Diamond", "Ascendant", "Immortal"]


def _build_aliases() -> dict[str, int]:
    aliases: dict[str, int] = {}
    for index, name in enumerate(RANKS):
        aliases[name.lower()] = index
        aliases[name.replace(" ", "").lower()] = index
    for tier, (ru, en) in enumerate(zip(_RU_TIERS, _EN_TIERS)):
        for number in (1, 2, 3):
            index = tier * 3 + (number - 1)
            for alias in (f"{ru} {number}", f"{ru}{number}",
                          f"{en} {number}", f"{en}{number}"):
                aliases[alias.lower()] = index
    aliases["радиант"] = len(RANKS) - 1
    aliases["radiant"] = len(RANKS) - 1
    return aliases


ALIASES = _build_aliases()


def rank_name(index: int) -> str:
    """Название ранга по индексу (0…24)."""
    return RANKS[max(0, min(int(index), MAX_RANK_INDEX))]


def rank_to_index(value, default: int = 0) -> int:
    """Индекс ранга из числа, названия на русском или английском."""
    if isinstance(value, bool):
        return default
    if isinstance(value, int):
        return value if 0 <= value <= MAX_RANK_INDEX else default
    if isinstance(value, float):
        return int(value) if 0 <= value <= MAX_RANK_INDEX else default
    if isinstance(value, str):
        key = value.strip().lower()
        if key in ALIASES:
            return ALIASES[key]
        squashed = re.sub(r"[\s\-_]+", "", key)
        if squashed in ALIASES:
            return ALIASES[squashed]
    return default


def normalize_rank_rr(index: int, rr: int) -> tuple[int, int]:
    """Приводит пару (ранг, RR) в допустимое состояние по правилам игры."""
    idx = max(0, min(int(index), MAX_RANK_INDEX))
    points = int(rr)

    # повышение: только до «Бессмертный 1»
    while points >= RR_THRESHOLD and idx < IMMORTAL_INDEX:
        idx += 1
        points -= RR_THRESHOLD

    # понижение: работает и из «Бессмертного»/«Радианта»
    while points < 0 and idx > 0:
        idx -= 1
        points += RR_THRESHOLD

    if points < 0:
        points = 0
    return idx, points


def apply_rr_change(index: int, rr: int, delta: int) -> tuple[int, int]:
    """Прибавляет delta RR и пересчитывает ранг."""
    return normalize_rank_rr(index, int(rr) + int(delta))


def net_rr(start_index: int, start_rr: int, end_index: int, end_rr: int) -> int:
    """Итоговое изменение RR с учётом переходов между рангами."""
    return (end_index - start_index) * RR_THRESHOLD + (end_rr - start_rr)

# ===========================================================================
# Иконки рангов: <папка скрипта>/icons/<Название ранга>.png
# ===========================================================================

ICONS_DIR = APP_DIR / "icons"
ICON_SIZE = 52           # кнопка ранга
ICON_SIZE_SMALL = 22     # строка в списке выбора

_icon_cache: dict[tuple[str, int], object] = {}


def rank_icon_path(index: int) -> Path:
    """icons/Алмаз 3.png — имя файла совпадает с названием ранга."""
    return ICONS_DIR / f"{rank_name(index)}.png"


def rank_icon(index: int, size: int = ICON_SIZE):
    """CTkImage с иконкой ранга или None, если файла нет или он битый."""
    key = (rank_name(index), int(size))
    if key in _icon_cache:
        return _icon_cache[key]

    image = None
    path = rank_icon_path(index)
    if path.is_file():
        try:
            pil = Image.open(path).convert("RGBA")
            pil = pil.resize((int(size), int(size)), Image.LANCZOS)
            image = ctk.CTkImage(light_image=pil, dark_image=pil,
                                 size=(int(size), int(size)))
            image._pil_ref = pil        # держим PIL-объект живым
        except Exception:
            image = None
    _icon_cache[key] = image
    return image

# ===========================================================================
# Вспомогательные функции
# ===========================================================================

def _to_int(value, default: int = 0) -> int:
    try:
        return int(round(float(value)))
    except (TypeError, ValueError):
        return default


def _to_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                continue
    return None


def _parse_delta(text: str, sign: int | None = None):
    """'21' -> 21, '-16' -> -16, пусто/мусор -> None.

    sign=+1/-1 — подставить этот знак, если число введено без знака.
    Явно набранный знак (например, «-5» на победе) сохраняется как есть.
    """
    cleaned = (text or "").strip().replace("−", "-").replace("–", "-")
    if not cleaned:
        return None
    if not re.fullmatch(r"[+-]?\d{1,4}", cleaned):
        return None
    explicit = cleaned[0] in "+-"
    value = int(cleaned)
    if sign and not explicit:
        value = abs(value) * (1 if sign > 0 else -1)
    return value

# ===========================================================================
# config.json
# ===========================================================================

def _default_config() -> dict:
    return {
        "accounts": {
            "Основа": {"rank_index": 17, "rr": 42},   # Алмаз 3
            "Твинк": {"rank_index": 10, "rr": 12},    # Золото 2
        },
        "last_account": "Основа",
        "settings": {
            "overlay_alpha": 0.92,
            "overlay_pos": None,
            "overlay_locked": False,        # сквозные клики
        },
    }

def load_config() -> dict:
    cfg = _default_config()
    if not CONFIG_FILE.exists():
        return cfg
    try:
        raw = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        return cfg
    if not isinstance(raw, dict):
        return cfg

    accounts_raw = raw.get("accounts")
    if isinstance(accounts_raw, dict):
        clean: dict[str, dict] = {}
        for name, data in accounts_raw.items():
            if not isinstance(name, str) or not name.strip():
                continue
            name = name.strip()[:31]
            data = data if isinstance(data, dict) else {}
            index = data.get("rank_index")
            if index is None:
                index = rank_to_index(data.get("rank"), 0)
            index, rr = normalize_rank_rr(_to_int(index, 0), _to_int(data.get("rr"), 0))
            clean[name] = {"rank_index": index, "rr": rr}
        if clean:
            cfg["accounts"] = clean

    if isinstance(raw.get("last_account"), str):
        cfg["last_account"] = raw["last_account"]
    if cfg["last_account"] not in cfg["accounts"]:
        cfg["last_account"] = next(iter(cfg["accounts"]))

    settings = raw.get("settings")
    if isinstance(settings, dict):
        for key in cfg["settings"]:
            if key in settings:
                cfg["settings"][key] = settings[key]
    # старые версии config.json могли хранить значения RR по умолчанию — убираем
    for legacy in ("rr_win", "rr_loss"):
        cfg["settings"].pop(legacy, None)

    try:
        cfg["settings"]["overlay_alpha"] = max(
            0.35, min(1.0, float(cfg["settings"].get("overlay_alpha", 0.92)))
        )
    except (TypeError, ValueError):
        cfg["settings"]["overlay_alpha"] = 0.92

    # было случайно вложено в except — вынесли наверх
    cfg["settings"]["overlay_locked"] = bool(
        cfg["settings"].get("overlay_locked", False)
    )
    return cfg


def save_config(cfg: dict) -> None:
    try:
        CONFIG_FILE.write_text(
            json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    except OSError:
        pass

# ===========================================================================
# Excel: лист на каждый аккаунт
# ===========================================================================

HEADERS = [
    "Дата",
    "Ранг",
    "Начальный RR",
    "Конечный RR",
    "Изменение RR",
    "Всего игр",
    "Побед",
    "Поражений",
    "Винрейт (%)",
]

HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
_THIN = Side(style="thin", color="B7C0CC")
CELL_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
CENTER = Alignment(horizontal="center", vertical="center")


def sheet_name_for(account: str) -> str:
    """Имя листа: без запрещённых символов, максимум 31 символ."""
    name = re.sub(r"[\\/*?:\[\]]", "-", (account or "").strip()).strip("'")
    return (name or "Аккаунт")[:31]


def _write_header(ws) -> None:
    for col, title in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = CELL_BORDER
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"


def _style_row(ws, row: int) -> None:
    for col in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=row, column=col)
        cell.border = CELL_BORDER
        cell.alignment = CENTER
    ws.cell(row=row, column=1).number_format = "DD.MM.YYYY"
    ws.cell(row=row, column=5).number_format = "+0;-0;0"
    ws.cell(row=row, column=9).number_format = "0.0"


def _autofit(ws) -> None:
    """Ширина столбцов по самому длинному значению."""
    for col in range(1, len(HEADERS) + 1):
        width = 0
        for row in range(1, ws.max_row + 1):
            value = ws.cell(row=row, column=col).value
            if value is None:
                continue
            if isinstance(value, (datetime, date)):
                text = value.strftime("%d.%m.%Y")
            elif isinstance(value, float):
                text = f"{value:.1f}"
            else:
                text = str(value)
            width = max(width, len(text))
        ws.column_dimensions[get_column_letter(col)].width = min(max(width + 4, 11), 34)


def _find_row_for_date(ws, target: date):
    for row in range(ws.max_row, 1, -1):
        if _to_date(ws.cell(row=row, column=1).value) == target:
            return row
    return None


def save_session_to_excel(*, account: str, start_rank: str, end_rank: str,
                          start_rr: int, end_rr: int, net: int,
                          games: int, wins: int, losses: int):
    """Пишет итоги сессии на лист аккаунта. Возвращает (имя листа, номер строки)."""
    sheet = sheet_name_for(account)

    if STATS_FILE.exists():
        wb = load_workbook(STATS_FILE)
    else:
        wb = Workbook()
        wb.remove(wb.active)

    if sheet in wb.sheetnames:
        ws = wb[sheet]
        if ws["A1"].value is None:
            _write_header(ws)
    else:
        ws = wb.create_sheet(sheet)
        _write_header(ws)

    # убрать пустые служебные листы
    for other_name in list(wb.sheetnames):
        if other_name == ws.title:
            continue
        other = wb[other_name]
        if other.max_row <= 1 and other.max_column <= 1 and other["A1"].value is None:
            try:
                wb.remove(other)
            except Exception:
                pass

    today = date.today()
    row = _find_row_for_date(ws, today)

    if row is not None:
        begin_rr = _to_int(ws.cell(row=row, column=3).value, start_rr)
        prev_net = _to_int(ws.cell(row=row, column=5).value, 0)
        total_games = _to_int(ws.cell(row=row, column=6).value) + games
        total_wins = _to_int(ws.cell(row=row, column=7).value) + wins
        total_losses = _to_int(ws.cell(row=row, column=8).value) + losses
        prev_text = str(ws.cell(row=row, column=2).value or "").strip()
        day_start_rank = prev_text.split("→")[0].strip() if "→" in prev_text else prev_text
        net_total = prev_net + net
    else:
        row = max(ws.max_row + 1, 2)
        begin_rr = start_rr
        total_games, total_wins, total_losses = games, wins, losses
        day_start_rank = start_rank
        net_total = net

    rank_text = day_start_rank or start_rank
    if rank_text != end_rank:
        rank_text = f"{rank_text} → {end_rank}"

    winrate = round(total_wins / total_games * 100, 1) if total_games else 0.0
    values = [today, rank_text, begin_rr, end_rr, net_total,
              total_games, total_wins, total_losses, winrate]
    for col, value in enumerate(values, start=1):
        ws.cell(row=row, column=col, value=value)

    _style_row(ws, row)
    _autofit(ws)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{max(ws.max_row, 2)}"

    wb.save(STATS_FILE)
    wb.close()
    return ws.title, row


def rename_account_sheet(old_name: str, new_name: str) -> bool:
    """Переименовывает лист аккаунта в stats.xlsx, если он существует."""
    if not STATS_FILE.exists():
        return False
    old_sheet = sheet_name_for(old_name)
    new_sheet = sheet_name_for(new_name)
    if old_sheet == new_sheet:
        return True
    try:
        wb = load_workbook(STATS_FILE)
    except Exception:
        return False
    try:
        if old_sheet in wb.sheetnames and new_sheet not in wb.sheetnames:
            wb[old_sheet].title = new_sheet
            wb.save(STATS_FILE)
            return True
        return False
    except Exception:
        return False
    finally:
        try:
            wb.close()
        except Exception:
            pass

# ===========================================================================
# Окно ввода изменения RR
# ===========================================================================

class RRDialog(tk.Toplevel):
    """Мини-окно «изменение RR за матч». Enter — сохранить, Esc — отмена."""

    def __init__(self, app: "GameStatsApp", win: bool):
        super().__init__(app.root)
        self.app = app
        self.win = win
        self._closed = False
        accent = GREEN if win else RED

        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.configure(bg=accent)          # рамка цветом результата
        self.resizable(False, False)

        body = tk.Frame(self, bg=CARD)
        body.pack(fill="both", expand=True, padx=2, pady=2)

        tk.Label(body, text="ПОБЕДА" if win else "ПОРАЖЕНИЕ", bg=CARD, fg=accent,
                 font=(FONT, 11, "bold")).pack(anchor="w", padx=14, pady=(12, 0))
        sign_hint = "+" if win else "−"
        tk.Label(body, text=f"Изменение RR за матч (знак «{sign_hint}» подставится сам)",
                 bg=CARD, fg=MUTED, font=(FONT, 9)).pack(anchor="w", padx=14, pady=(0, 8))

        self.entry = tk.Entry(
            body, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat",
            justify="center", font=(FONT, 22, "bold"), width=8,
            highlightthickness=1, highlightbackground=BORDER_CLR,
            highlightcolor=accent,
        )
        self.entry.pack(fill="x", padx=14, pady=(0, 8), ipady=6)
        # поле остаётся пустым — курсор уже в нём, можно сразу печатать

        chips = tk.Frame(body, bg=CARD)
        chips.pack(fill="x", padx=14)
        quick = [15, 20, 25, 0] if win else [-10, -15, -20, 0]
        for value in quick:
            label = f"{value:+d}" if value else "0"
            tk.Button(chips, text=label, bg=CARD_HOVER, fg=TEXT,
                      activebackground=BORDER_CLR, activeforeground=TEXT,
                      relief="flat", bd=0, font=(FONT, 9, "bold"), width=4,
                      command=lambda v=value: self._set_value(v)
                      ).pack(side="left", expand=True, fill="x", padx=2, pady=2)

        buttons = tk.Frame(body, bg=CARD)
        buttons.pack(fill="x", padx=14, pady=(10, 14))
        tk.Button(buttons, text="Сохранить (Enter)", bg=accent, fg="#0b0d11",
                  activebackground=accent, activeforeground="#0b0d11",
                  relief="flat", bd=0, font=(FONT, 10, "bold"),
                  command=self._confirm
                  ).pack(side="left", expand=True, fill="x", padx=(0, 4), ipady=6)
        tk.Button(buttons, text="Отмена", bg=CARD_HOVER, fg=MUTED,
                  activebackground=BORDER_CLR, activeforeground=TEXT,
                  relief="flat", bd=0, font=(FONT, 10),
                  command=self._cancel
                  ).pack(side="left", padx=(4, 0), ipady=6)

        for sequence in ("<Return>", "<KP_Enter>"):
            self.bind(sequence, lambda _e: self._confirm())
            self.entry.bind(sequence, lambda _e: self._confirm())
        self.bind("<Escape>", lambda _e: self._cancel())
        self.protocol("WM_DELETE_WINDOW", self._cancel)

        self.update_idletasks()
        width = max(self.winfo_reqwidth(), 300)
        height = self.winfo_reqheight()
        screen_w, screen_h = self.winfo_screenwidth(), self.winfo_screenheight()
        x = max(0, (screen_w - width) // 2)
        y = max(30, int(screen_h * 0.16))
        self.geometry(f"{width}x{height}+{x}+{y}")
        self.lift()
        self.after(30, self._focus_entry)

    # ---------------- внутреннее ----------------

    def _focus_entry(self) -> None:
        try:
            self.focus_force()
            self.entry.focus_set()
            self.entry.select_range(0, "end")
        except Exception:
            pass

    def _set_value(self, value: int) -> None:
        self.entry.delete(0, "end")
        self.entry.insert(0, str(value))
        self._focus_entry()

    def _confirm(self) -> None:
        value = _parse_delta(self.entry.get(), sign=1 if self.win else -1)
        if value is None:
            self.entry.configure(highlightbackground=RED, highlightcolor=RED)
            self._focus_entry()
            return
        win = self.win
        self._close()
        self.app.apply_game(win, value)

    def _cancel(self) -> None:
        self._close()

    def _close(self) -> None:
        if self._closed:
            return
        self._closed = True
        if self.app is not None:
            self.app._dialog = None
        try:
            self.destroy()
        except Exception:
            pass

class RankPicker(ctk.CTkToplevel):
    """Компактный список всех рангов с мини-иконками."""

    def __init__(self, master, current: int, on_pick, anchor=None):
        super().__init__(master)
        self._on_pick = on_pick
        self._current = int(current)
        self._closed = False

        self.title("Выбор ранга")
        self.configure(fg_color=BG)
        self.resizable(False, False)
        self.transient(master)
        self.attributes("-topmost", True)

        wrap = ctk.CTkFrame(self, fg_color="transparent")
        wrap.pack(fill="both", expand=True, padx=8, pady=8)

        ctk.CTkLabel(wrap, text="Выберите ранг", text_color=MUTED,
                     font=ctk.CTkFont(family=FONT, size=10)
                     ).pack(anchor="w", padx=6, pady=(0, 4))

        self.list = ctk.CTkScrollableFrame(wrap, fg_color="transparent",
                                           width=240, height=372)
        self.list.pack(fill="both", expand=True)

        for index, name in enumerate(RANKS):
            is_current = index == self._current
            ctk.CTkButton(
                self.list, text=name, anchor="w", height=30,
                image=rank_icon(index, ICON_SIZE_SMALL), compound="left",
                fg_color=ACCENT if is_current else "transparent",
                hover_color=CARD_HOVER,
                text_color="#08111f" if is_current else TEXT,
                font=ctk.CTkFont(family=FONT, size=12),
                command=lambda i=index: self._pick(i),
            ).pack(fill="x", pady=1)

        self.bind("<Escape>", lambda _e: self._close())
        self.protocol("WM_DELETE_WINDOW", self._close)

        self.update_idletasks()
        width, height = max(self.winfo_reqwidth(), 268), 430
        if anchor is not None:
            x = anchor.winfo_rootx()
            y = anchor.winfo_rooty() + anchor.winfo_height() + 4
        else:
            x = master.winfo_rootx() + 40
            y = master.winfo_rooty() + 80
        x = max(0, min(x, self.winfo_screenwidth() - width - 8))
        y = max(0, min(y, self.winfo_screenheight() - height - 8))
        self.geometry(f"{width}x{height}+{x}+{y}")
        try:
            self.grab_set()
        except Exception:
            pass
        self.after(50, self._focus_self)

    def _focus_self(self) -> None:
        try:
            self.focus_force()
        except Exception:
            pass

    def _pick(self, index: int) -> None:
        callback = self._on_pick
        self._close()
        if callback is not None:
            callback(int(index))

    def _close(self) -> None:
        if self._closed:
            return
        self._closed = True
        try:
            self.grab_release()
        except Exception:
            pass
        try:
            self.destroy()
        except Exception:
            pass

# ===========================================================================
# Компактный оверлей
# ===========================================================================

class Overlay(tk.Toplevel):
    """Мини-окно поверх всех окон: игры, W/L, ранг и RR. Перетаскивается мышью."""

    def __init__(self, app: "GameStatsApp"):
        super().__init__(app.root)
        self.app = app
        self._dx = 0
        self._dy = 0
        self.locked = False
        self.click_through_ok = False

        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.configure(bg=BORDER_CLR)

        alpha = float(app.cfg["settings"].get("overlay_alpha", 0.92))
        try:
            self.attributes("-alpha", alpha)
        except Exception:
            pass

        body = tk.Frame(self, bg=CARD)
        body.pack(fill="both", expand=True, padx=1, pady=1)

        bold = (FONT, 10, "bold")
        normal = (FONT, 10)

        self.lbl_games = tk.Label(body, text="0", bg=CARD, fg=TEXT, font=bold)
        self.lbl_games.pack(side="left", padx=(10, 3), pady=5)
        tk.Label(body, text="игр", bg=CARD, fg=MUTED, font=normal
                 ).pack(side="left", padx=(0, 8))
        self.lbl_w = tk.Label(body, text="0W", bg=CARD, fg=GREEN, font=bold)
        self.lbl_w.pack(side="left", padx=(0, 4))
        self.lbl_l = tk.Label(body, text="0L", bg=CARD, fg=RED, font=bold)
        self.lbl_l.pack(side="left", padx=(0, 10))
        self.lbl_rank = tk.Label(body, text="", bg=CARD, fg=TEXT, font=bold)
        self.lbl_rank.pack(side="left", padx=(0, 10))
        self.lbl_lock = tk.Label(body, text="", bg=CARD, fg=ACCENT, font=normal)
        self.lbl_lock.pack(side="left", padx=(0, 8))

        widgets = [self, body] + list(body.winfo_children())
        for widget in widgets:
            widget.bind("<Button-1>", self._drag_start)
            widget.bind("<B1-Motion>", self._drag_move)
            widget.bind("<ButtonRelease-1>", self._drag_end)
            widget.bind("<MouseWheel>", self._wheel_alpha)
            widget.bind("<Button-4>", self._wheel_alpha)
            widget.bind("<Button-5>", self._wheel_alpha)
            widget.bind("<Button-3>", self._on_right_click)

        self.update_idletasks()
        self._restore_position()
        self.set_locked(bool(app.cfg["settings"].get("overlay_locked", False)))
        self.lift()

        self.update_idletasks()
        self._restore_position()
        self.lift()

    # ---------------- позиция и прозрачность ----------------

    def _restore_position(self) -> None:
        screen_w, screen_h = self.winfo_screenwidth(), self.winfo_screenheight()
        pos = self.app.cfg["settings"].get("overlay_pos")
        x, y = 40, 40
        if isinstance(pos, (list, tuple)) and len(pos) == 2:
            try:
                x, y = int(pos[0]), int(pos[1])
            except (TypeError, ValueError):
                x, y = 40, 40
        if x < 0 or y < 0 or x > screen_w - 80 or y > screen_h - 40:
            x, y = 40, 40
        self.geometry(f"+{x}+{y}")

    def _drag_start(self, event) -> None:
        if self.locked:                 # окно прозрачно для мыши
            return
        self._dx = event.x_root - self.winfo_x()
        self._dy = event.y_root - self.winfo_y()

    def _drag_move(self, event) -> None:
        self.geometry(f"+{event.x_root - self._dx}+{event.y_root - self._dy}")

    def _drag_end(self, _event) -> None:
        self.app.cfg["settings"]["overlay_pos"] = [self.winfo_x(), self.winfo_y()]
        save_config(self.app.cfg)

    def _wheel_alpha(self, event):
        if self.locked:
            return "break"
        num = getattr(event, "num", None)
        if num == 4:
            step = 0.05
        elif num == 5:
            step = -0.05
        elif getattr(event, "delta", 0):
            step = 0.05 if event.delta > 0 else -0.05
        else:
            return "break"

        current = float(self.app.cfg["settings"].get("overlay_alpha", 0.92))
        new_value = round(max(0.35, min(1.0, current + step)), 2)
        self.app.cfg["settings"]["overlay_alpha"] = new_value
        save_config(self.app.cfg)
        try:
            self.attributes("-alpha", new_value)
        except Exception:
            pass
        slider = getattr(self.app, "alpha_slider", None)
        if slider is not None:
            try:
                slider.set(new_value)
            except Exception:
                pass
        return "break"

    # ---------------- данные и закрытие ----------------


    def set_locked(self, locked: bool) -> None:
        """Сквозные клики вкл/выкл — без потери отрисовки окна.

        WS_EX_LAYERED нельзя «просто добавить»: пока для HWND не вызван
        SetLayeredWindowAttributes, система не композитит содержимое и
        показывает сплошной чёрный прямоугольник. Поэтому после каждой
        правки стиля заново выставляем alpha — через WinAPI и через Tk.
        """
        self.locked = bool(locked)

        # ---- текущая прозрачность (у overrideredirect cget может дать строку) ----
        alpha = 0.92
        if self.app is not None:
            try:
                alpha = float(self.app.cfg["settings"].get("overlay_alpha", 0.92))
            except (TypeError, ValueError):
                alpha = 0.92
        try:
            alpha = float(self.cget("-alpha"))
        except Exception:
            pass
        alpha = round(max(0.35, min(1.0, alpha)), 2)

        applied = False
        if IS_WINDOWS:
            # ---- собираем HWND: рамка toplevel, сам виджет и его родитель ----
            handles: list[int] = []
            candidates: list[int] = []
            try:
                # wm_frame() — настоящий HWND окна (для overrideredirect тоже)
                candidates.append(int(self.wm_frame(), 16))
            except Exception:
                pass
            try:
                own = int(self.winfo_id())
                candidates.append(own)
                parent = int(_user32.GetParent(ctypes.c_void_p(own)) or 0)
                if parent:
                    candidates.append(parent)
            except Exception:
                pass
            for hwnd in candidates:
                if (hwnd and hwnd not in handles
                        and _user32.IsWindow(ctypes.c_void_p(hwnd))):
                    handles.append(hwnd)

            for hwnd in handles:
                try:
                    style = int(_get_style(ctypes.c_void_p(hwnd), GWL_EXSTYLE) or 0)
                    new_style = style | WS_EX_LAYERED          # нужен для alpha
                    if self.locked:
                        new_style |= WS_EX_TRANSPARENT | WS_EX_NOACTIVATE
                    else:
                        new_style &= ~(WS_EX_TRANSPARENT | WS_EX_NOACTIVATE)

                    if new_style != style:
                        _set_style(ctypes.c_void_p(hwnd), GWL_EXSTYLE, new_style)

                    # ← ключевая строка: возвращаем окну нормальную отрисовку
                    _user32.SetLayeredWindowAttributes(
                        ctypes.c_void_p(hwnd),
                        0,
                        int(round(alpha * 255)),
                        LWA_ALPHA,
                    )
                    _user32.SetWindowPos(
                        ctypes.c_void_p(hwnd), None, 0, 0, 0, 0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER
                        | SWP_NOACTIVATE | SWP_FRAMECHANGED,
                    )
                    applied = True
                except Exception:
                    continue

        # дублируем через Tk: он сам выставит LWA_ALPHA для своего HWND
        try:
            self.attributes("-alpha", alpha)
        except Exception:
            pass

        self.click_through_ok = applied or not self.locked
        try:
            self.lbl_lock.configure(text="🔒" if self.locked else "")
        except Exception:
            pass

    def _on_right_click(self, _event) -> None:
        if self.locked:                 # при блокировке закрыть можно только из окна
            return
        self.close()
    def update_stats(self, games: int, wins: int, losses: int,
                     rank: str, rr: int) -> None:
        try:
            self.lbl_games.configure(text=str(games))
            self.lbl_w.configure(text=f"{wins}W")
            self.lbl_l.configure(text=f"{losses}L")
            self.lbl_rank.configure(text=f"{rank} · {rr} RR")
        except Exception:
            pass

    def close(self) -> None:
        app = self.app
        self.app = None
        try:
            self.destroy()
        except Exception:
            pass
        if app is not None:
            app._overlay_closed()

# ===========================================================================
# Приложение
# ===========================================================================

class GameStatsApp:

    def __init__(self) -> None:
        ctk.set_appearance_mode("dark")
        try:
            ctk.set_default_color_theme("dark-blue")
        except Exception:
            pass

        self.cfg = load_config()
        self.root = ctk.CTk(fg_color=BG)
        self.root.title("game_stats")
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

        self.account: str | None = None
        self.rank_index = 0
        self.rr = 0
        self.start_rank_index = 0
        self.start_rr = 0
        self.wins = 0
        self.losses = 0
        self._history: list[tuple[int, int, int, int]] = []
        self._dialog: RRDialog | None = None
        self._overlay: Overlay | None = None
        self._rank_picker: RankPicker | None = None
        self._events: "queue.Queue[str]" = queue.Queue()
        self._last_hotkey = 0.0

        self.hotkeys_ok = False
        self.hotkey_error = ""
        self._bind_hotkeys()

        self.show_login()
        self._poll_events()

    # ================= горячие клавиши =================

    def _bind_hotkeys(self) -> None:
        if keyboard is None:
            self.hotkey_error = "модуль keyboard не установлен"
            return
        try:
            keyboard.add_hotkey("insert", lambda: self._events.put("win"))
            keyboard.add_hotkey("delete", lambda: self._events.put("loss"))
            keyboard.add_hotkey(LOCK_HOTKEY, lambda: self._events.put("lock"))
            self.hotkeys_ok = True
        except Exception as exc:
            self.hotkey_error = str(exc)

    def _poll_events(self) -> None:
        try:
            while True:
                action = self._events.get_nowait()
                self._handle_hotkey(action)
        except queue.Empty:
            pass
        try:
            self.root.after(80, self._poll_events)
        except Exception:
            pass

    def _handle_hotkey(self, action: str) -> None:
        now = time.monotonic()
        if now - self._last_hotkey < 0.35:      # защита от автоповтора
            return
        self._last_hotkey = now

        if action == "lock":                    # работает и без открытого оверлея
            self._apply_lock(not bool(self.cfg["settings"].get("overlay_locked")))
            return

        if self.account is None:
            return
        self.open_rr_dialog(action == "win")

    # ================= окно входа =================

    def _clear_root(self) -> None:
        self._close_overlay()
        self._dialog = None
        for child in list(self.root.winfo_children()):
            try:
                child.destroy()
            except Exception:
                pass

    def show_login(self) -> None:
        self._clear_root()
        self.account = None
        self.root.title("game_stats · вход")
        self.root.geometry("440x430")
        self.root.resizable(False, False)

        wrap = ctk.CTkFrame(self.root, fg_color="transparent")
        wrap.pack(fill="both", expand=True, padx=28, pady=26)

        ctk.CTkLabel(wrap, text="game_stats",
                     font=ctk.CTkFont(family=FONT, size=28, weight="bold"),
                     text_color=TEXT).pack(anchor="w")
        ctk.CTkLabel(wrap, text="трекер RR · Valorant",
                     font=ctk.CTkFont(family=FONT, size=12),
                     text_color=MUTED).pack(anchor="w", pady=(0, 22))

        # ---------------- выбор аккаунта ----------------
        ctk.CTkLabel(wrap, text="Аккаунт",
                     font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
                     text_color=MUTED).pack(anchor="w")

        names = list(self.cfg["accounts"]) or ["Основа"]
        self.login_account = tk.StringVar(value=self.cfg["last_account"])
        self.login_menu = ctk.CTkOptionMenu(
            wrap, values=names, variable=self.login_account,
            command=lambda _v: self._refresh_login_info(),
            fg_color=CARD, button_color=CARD_HOVER, button_hover_color=BORDER_CLR,
            dropdown_fg_color=CARD, dropdown_hover_color=CARD_HOVER,
            text_color=TEXT, dropdown_text_color=TEXT,
            font=ctk.CTkFont(family=FONT, size=13), height=38,
        )
        self.login_menu.pack(fill="x", pady=(6, 6))

        self.login_info = ctk.CTkLabel(wrap, text="", text_color=MUTED,
                                       font=ctk.CTkFont(family=FONT, size=11))
        self.login_info.pack(anchor="w", pady=(0, 14))

        row = ctk.CTkFrame(wrap, fg_color="transparent")
        row.pack(fill="x")
        for col in range(3):
            row.columnconfigure(col, weight=1, uniform="acc")

        small = ctk.CTkFont(family=FONT, size=11)
        ctk.CTkButton(row, text="Изменить", command=self.edit_account,
                      fg_color=CARD, hover_color=CARD_HOVER, text_color=TEXT,
                      height=32, font=small
                      ).grid(row=0, column=0, sticky="ew", padx=(0, 4))
        ctk.CTkButton(row, text="Удалить", command=self.delete_account,
                      fg_color="#2a1a1c", hover_color="#3a2224", text_color=RED,
                      height=32, font=small
                      ).grid(row=0, column=2, sticky="ew", padx=(4, 0))


        # ---------------- вход ----------------
        ctk.CTkButton(wrap, text="Войти", command=self.login, height=44,
                      fg_color=ACCENT, hover_color="#3b74d8", text_color="#08111f",
                      font=ctk.CTkFont(family=FONT, size=15, weight="bold")
                      ).pack(fill="x", pady=(20, 0))

        hint = ("Глобальные хоткеи: Insert — победа, Delete — поражение, "
                f"{LOCK_HOTKEY.upper()} — блокировка оверлея"
                if self.hotkeys_ok else
                f"Хоткеи недоступны: {self.hotkey_error or 'нет прав'}")
        ctk.CTkLabel(wrap, text=hint, text_color=MUTED if self.hotkeys_ok else RED,
                     font=ctk.CTkFont(family=FONT, size=10),
                     wraplength=380, justify="left").pack(anchor="w", pady=(14, 0))

        self._refresh_login_info()
        self.root.bind("<Return>", lambda _e: self.login())

    # ================= управление аккаунтами =================

    def _current_login_account(self):
        name = (self.login_account.get() or "").strip()
        return name if name in self.cfg["accounts"] else None

    def _refresh_login_info(self) -> None:
        label = getattr(self, "login_info", None)
        if label is None:
            return
        name = self._current_login_account()
        if name is None:
            label.configure(text="Аккаунт не выбран")
            return
        data = self.cfg["accounts"][name]
        index, rr = normalize_rank_rr(_to_int(data.get("rank_index")),
                                      _to_int(data.get("rr")))
        label.configure(text=f"{rank_name(index)} · {rr} RR")

    def _sync_login_menu(self) -> None:
        names = list(self.cfg["accounts"]) or ["Основа"]
        try:
            self.login_menu.configure(values=names)
        except Exception:
            return
        if self.login_account.get() not in names:
            self.login_account.set(names[0])
        self._refresh_login_info()

    def add_account(self) -> None:
        """Создаёт аккаунт: имя, стартовый ранг и RR спрашиваются одним окном."""
        dialog = AccountDialog(self.root, mode="create",
                               taken=tuple(self.cfg["accounts"]))
        data = dialog.result
        if not data:
            return

        name = data["name"]
        if name in self.cfg["accounts"]:
            messagebox.showwarning("Имя занято", f"Аккаунт «{name}» уже существует.")
            return

        self.cfg["accounts"][name] = {
            "rank_index": int(data["rank_index"]),
            "rr": int(data["rr"]),
        }
        save_config(self.cfg)
        self.login_account.set(name)
        self._sync_login_menu()

    def edit_account(self) -> None:
        """Меняет название, текущий ранг и RR уже существующего аккаунта."""
        old = self._current_login_account()
        if old is None:
            return

        stored = self.cfg["accounts"].get(old, {})
        index, points = normalize_rank_rr(_to_int(stored.get("rank_index")),
                                          _to_int(stored.get("rr")))
        others = tuple(n for n in self.cfg["accounts"] if n != old)

        dialog = AccountDialog(self.root, mode="edit", name=old,
                               rank_index=index, rr=points, taken=others)
        data = dialog.result
        if not data:
            return

        new = data["name"]
        if new != old and new in self.cfg["accounts"]:
            messagebox.showwarning("Имя занято", f"Аккаунт «{new}» уже существует.")
            return

        if new != old:
            self.cfg["accounts"][new] = self.cfg["accounts"].pop(old)
            rename_account_sheet(old, new)      # лист Excel переименуется, если он есть
            if self.cfg["last_account"] == old:
                self.cfg["last_account"] = new

        self.cfg["accounts"][new] = {
            "rank_index": int(data["rank_index"]),
            "rr": int(data["rr"]),
        }
        save_config(self.cfg)
        self.login_account.set(new)
        self._sync_login_menu()
    def delete_account(self) -> None:
        name = self._current_login_account()
        if name is None:
            return
        if len(self.cfg["accounts"]) <= 1:
            messagebox.showwarning("Нельзя удалить",
                                   "Должен остаться хотя бы один аккаунт.")
            return
        if not messagebox.askyesno("Удалить аккаунт",
                                   f"Удалить аккаунт «{name}»?\n"
                                   "Лист в stats.xlsx останется без изменений."):
            return
        self.cfg["accounts"].pop(name, None)
        if self.cfg["last_account"] == name:
            self.cfg["last_account"] = next(iter(self.cfg["accounts"]))
        save_config(self.cfg)
        self.login_account.set(self.cfg["last_account"])
        self._sync_login_menu()

    def login(self) -> None:
        name = self._current_login_account()
        if name is None:
            return
        self.enter_account(name)

    # ================= главное окно =================

    def enter_account(self, name: str) -> None:
        data = self.cfg["accounts"].get(name)
        if not isinstance(data, dict):
            return
        self.account = name
        self.cfg["last_account"] = name
        self.rank_index, self.rr = normalize_rank_rr(
            _to_int(data.get("rank_index")), _to_int(data.get("rr"))
        )
        self.start_rank_index = self.rank_index
        self.start_rr = self.rr
        self.wins = 0
        self.losses = 0
        self._history.clear()
        save_config(self.cfg)
        self.show_main()

    def show_main(self) -> None:
        self._clear_root()
        try:
            self.root.unbind("<Return>")
        except Exception:
            pass

        self.root.title(f"game_stats · {self.account}")
        self.root.geometry("470x860")
        self.root.resizable(False, False)

        wrap = ctk.CTkFrame(self.root, fg_color="transparent")
        wrap.pack(fill="both", expand=True, padx=18, pady=16)

        # ---------------- шапка ----------------
        head = ctk.CTkFrame(wrap, fg_color="transparent")
        head.pack(fill="x")
        ctk.CTkLabel(head, text=str(self.account), text_color=TEXT,
                     font=ctk.CTkFont(family=FONT, size=20, weight="bold")
                     ).pack(side="left")
        ctk.CTkButton(head, text="Сменить аккаунт", command=self.show_login,
                      width=132, height=28, fg_color=CARD,
                      hover_color=CARD_HOVER, text_color=MUTED,
                      font=ctk.CTkFont(family=FONT, size=11)
                      ).pack(side="right")

        # ---------------- ранг и RR ----------------
        rank_card = ctk.CTkFrame(wrap, fg_color=CARD, corner_radius=14)
        rank_card.pack(fill="x", pady=(14, 0))
        inner = ctk.CTkFrame(rank_card, fg_color="transparent")
        inner.pack(fill="x", padx=14, pady=14)

        left = ctk.CTkFrame(inner, fg_color="transparent")
        left.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(left, text="Ранг", text_color=MUTED,
                     font=ctk.CTkFont(family=FONT, size=10)
                     ).pack(anchor="w")

        self.rank_btn = ctk.CTkButton(
            left, text="", width=ICON_SIZE, height=ICON_SIZE, corner_radius=10,
            fg_color=CARD_HOVER, hover_color=BORDER_CLR,
            command=self.open_rank_picker,
        )
        self.rank_btn.pack(anchor="w", pady=(6, 0))

        self.rank_name_lbl = ctk.CTkLabel(left, text="", text_color=MUTED,
                                          font=ctk.CTkFont(family=FONT, size=10))
        self.rank_name_lbl.pack(anchor="w", pady=(4, 0))

        self._apply_rank_button()

        right = ctk.CTkFrame(inner, fg_color="transparent")
        right.pack(side="right")
        self.lbl_rr_big = ctk.CTkLabel(
            right, text=str(self.rr), text_color=ACCENT,
            font=ctk.CTkFont(family=FONT, size=32, weight="bold"))
        self.lbl_rr_big.pack(anchor="e")
        ctk.CTkLabel(right, text="RR", text_color=MUTED,
                     font=ctk.CTkFont(family=FONT, size=10)
                     ).pack(anchor="e")

        # ---------------- карточки статистики ----------------
        grid = ctk.CTkFrame(wrap, fg_color="transparent")
        grid.pack(fill="x", pady=(12, 0))
        for col in range(3):
            grid.columnconfigure(col, weight=1, uniform="stat")

        self.lbl_games = self._card(grid, 0, 0, "Игр")
        self.lbl_wins = self._card(grid, 0, 1, "Побед")
        self.lbl_losses = self._card(grid, 0, 2, "Поражений")
        self.lbl_winrate = self._card(grid, 1, 0, "Винрейт")
        self.lbl_delta = self._card(grid, 1, 1, "Δ RR")
        self.lbl_start = self._card(grid, 1, 2, "Старт")

        # ---------------- кнопки игр ----------------
        actions = ctk.CTkFrame(wrap, fg_color="transparent")
        actions.pack(fill="x", pady=(12, 0))
        actions.columnconfigure(0, weight=1, uniform="act")
        actions.columnconfigure(1, weight=1, uniform="act")

        ctk.CTkButton(actions, text="Победа  ·  Insert",
                      command=lambda: self.open_rr_dialog(True),
                      fg_color=GREEN, hover_color=GREEN_HOVER, text_color="#08110c",
                      height=48, font=ctk.CTkFont(family=FONT, size=14, weight="bold")
                      ).grid(row=0, column=0, sticky="ew", padx=(0, 5))
        ctk.CTkButton(actions, text="Поражение  ·  Delete",
                      command=lambda: self.open_rr_dialog(False),
                      fg_color=RED, hover_color=RED_HOVER, text_color="#16090a",
                      height=48, font=ctk.CTkFont(family=FONT, size=14, weight="bold")
                      ).grid(row=0, column=1, sticky="ew", padx=(5, 0))
        ctk.CTkButton(actions, text="Отменить последнюю игру",
                      command=self.undo_last, height=30,
                      fg_color=CARD, hover_color=CARD_HOVER, text_color=MUTED,
                      font=ctk.CTkFont(family=FONT, size=11)
                      ).grid(row=1, column=0, columnspan=2, sticky="ew", pady=(8, 0))

        # ---------------- оверлей ----------------
        ov = ctk.CTkFrame(wrap, fg_color=CARD, corner_radius=14)
        ov.pack(fill="x", pady=(12, 0))

        ov_top = ctk.CTkFrame(ov, fg_color="transparent")
        ov_top.pack(fill="x", padx=14, pady=(12, 0))
        ctk.CTkLabel(ov_top, text="Компактный оверлей", text_color=TEXT,
                     font=ctk.CTkFont(family=FONT, size=12, weight="bold")
                     ).pack(side="left")
        self.overlay_var = tk.BooleanVar(value=False)
        ctk.CTkSwitch(ov_top, text="", variable=self.overlay_var,
                      command=self.toggle_overlay, width=46,
                      progress_color=ACCENT, button_color=TEXT,
                      button_hover_color="#ffffff"
                      ).pack(side="right")

        ov_alpha = ctk.CTkFrame(ov, fg_color="transparent")
        ov_alpha.pack(fill="x", padx=14, pady=(8, 4))
        ctk.CTkLabel(ov_alpha, text="Прозрачность", text_color=MUTED,
                     font=ctk.CTkFont(family=FONT, size=10)
                     ).pack(side="left")
        self.alpha_slider = ctk.CTkSlider(
            ov_alpha, from_=0.35, to=1.0, command=self._on_alpha_change,
            progress_color=ACCENT, button_color=ACCENT, height=16,
        )
        self.alpha_slider.set(float(self.cfg["settings"].get("overlay_alpha", 0.92)))
        self.alpha_slider.pack(side="right", fill="x", expand=True, padx=(10, 0))
        ov_lock = ctk.CTkFrame(ov, fg_color="transparent")
        ov_lock.pack(fill="x", padx=14, pady=(0, 12))
        self.lock_var = tk.BooleanVar(
            value=bool(self.cfg["settings"].get("overlay_locked", False)))
        self.lock_check = ctk.CTkCheckBox(
            ov_lock, text="Заблокировать оверлей (клики сквозь окно)",
            variable=self.lock_var, command=self.toggle_lock,
            font=ctk.CTkFont(family=FONT, size=11), text_color=TEXT,
            fg_color=ACCENT, hover_color="#3b74d8", checkmark_color="#08111f",
            border_color=BORDER_CLR, checkbox_width=18, checkbox_height=18,
            corner_radius=4,
        )
        self.lock_check.pack(anchor="w")
        ctk.CTkLabel(ov_lock, text=f"{LOCK_HOTKEY.upper()} — включить/выключить "
                                   "блокировку прямо в матче",
                     text_color=MUTED,
                     font=ctk.CTkFont(family=FONT, size=10)
                     ).pack(anchor="w", pady=(2, 0))

        # ---------------- сохранение ----------------
        ctk.CTkButton(wrap, text="Завершить день / Сохранить в Excel",
                      command=self.save_day, height=44,
                      fg_color=ACCENT, hover_color="#3b74d8", text_color="#08111f",
                      font=ctk.CTkFont(family=FONT, size=13, weight="bold")
                      ).pack(fill="x", pady=(14, 0))

        self.status_label = ctk.CTkLabel(wrap, text="", text_color=MUTED,
                                         font=ctk.CTkFont(family=FONT, size=10),
                                         wraplength=420, justify="left")
        self.status_label.pack(anchor="w", pady=(10, 0))

        self.status(
            f"Файл: {STATS_FILE.name} · лист «{sheet_name_for(self.account)}»"
        )
        self._refresh()

    def _card(self, parent, row: int, col: int, caption: str):
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=12)
        card.grid(row=row, column=col, sticky="nsew", padx=3, pady=3)
        value = ctk.CTkLabel(card, text="0", text_color=TEXT,
                             font=ctk.CTkFont(family=FONT, size=20, weight="bold"))
        value.pack(anchor="w", padx=10, pady=(8, 0))
        ctk.CTkLabel(card, text=caption, text_color=MUTED,
                     font=ctk.CTkFont(family=FONT, size=10)
                     ).pack(anchor="w", padx=10, pady=(0, 8))
        return value

    # ================= ранги и RR =================

    def _apply_rank_button(self) -> None:
        """Иконка текущего ранга; если файла нет — текстовое название."""
        btn = getattr(self, "rank_btn", None)
        if btn is None:
            return
        name = rank_name(self.rank_index)
        icon = rank_icon(self.rank_index, ICON_SIZE)
        try:
            if icon is not None:
                btn.configure(image=icon, text="",
                              width=ICON_SIZE, height=ICON_SIZE)
            else:
                btn.configure(image=None, text=name, width=170, height=36,
                              font=ctk.CTkFont(family=FONT, size=13, weight="bold"))
        except Exception:
            pass
        self._set(getattr(self, "rank_name_lbl", None), name)

    def open_rank_picker(self) -> None:
        if self.account is None:
            return
        picker = getattr(self, "_rank_picker", None)
        if picker is not None:
            try:
                if picker.winfo_exists():
                    picker.lift()
                    picker.focus_force()
                    return
            except Exception:
                pass
        self._rank_picker = RankPicker(
            self.root, self.rank_index, self._pick_rank,
            anchor=getattr(self, "rank_btn", None),
        )

    def _pick_rank(self, index: int) -> None:
        self._rank_picker = None
        if self.account is None:
            return
        self.rank_index, self.rr = normalize_rank_rr(index, self.rr)
        self._persist_account()
        self._refresh()
        self.status(f"Ранг изменён вручную: {rank_name(self.rank_index)} · {self.rr} RR")

    def open_rr_dialog(self, win: bool) -> None:
        if self.account is None:
            return
        if self._dialog is not None:
            try:
                self._dialog.lift()
                self._dialog.focus_force()
            except Exception:
                pass
            return

        self._dialog = RRDialog(self, win)

    def apply_game(self, win: bool, delta: int) -> None:
        if self.account is None:
            return
        self._history.append((self.rank_index, self.rr, self.wins, self.losses))
        before_index, before = self.rank_index, rank_name(self.rank_index)
        self.rank_index, self.rr = apply_rr_change(self.rank_index, self.rr, delta)
        if win:
            self.wins += 1
        else:
            self.losses += 1

        self._persist_account()
        self._refresh()

        after = rank_name(self.rank_index)
        if self.rank_index > before_index:
            head = "⬆ Повышение ранга"
        elif self.rank_index < before_index:
            head = "⬇ Понижение ранга"
        else:
            head = "Победа" if win else "Поражение"
        text = f"{head} {delta:+d} RR · {after} {self.rr} RR"
        if before != after:
            text += f"  ({before} → {after})"
        self.status(text)

    def undo_last(self) -> None:
        if not self._history:
            self.status("Отменять нечего — в сессии ещё нет игр.")
            return
        self.rank_index, self.rr, self.wins, self.losses = self._history.pop()
        self._persist_account()
        self._refresh()
        self.status("Последняя игра отменена.")

    def _persist_account(self) -> None:
        if self.account is None:
            return
        self.cfg["accounts"][self.account] = {
            "rank_index": int(self.rank_index),
            "rr": int(self.rr),
        }
        self.cfg["last_account"] = self.account
        save_config(self.cfg)

    # ================= обновление интерфейса =================

    @staticmethod
    def _set(label, text: str) -> None:
        if label is None:
            return
        try:
            label.configure(text=text)
        except Exception:
            pass

    def status(self, text: str) -> None:
        self._set(getattr(self, "status_label", None), text)

    def _refresh(self) -> None:
        if self.account is None:
            return

        games = self.wins + self.losses
        winrate = f"{self.wins / games * 100:.0f}%" if games else "—"
        delta = net_rr(self.start_rank_index, self.start_rr,
                       self.rank_index, self.rr)
        rank = rank_name(self.rank_index)

        self._set(getattr(self, "lbl_games", None), str(games))
        self._set(getattr(self, "lbl_wins", None), str(self.wins))
        self._set(getattr(self, "lbl_losses", None), str(self.losses))
        self._set(getattr(self, "lbl_winrate", None), winrate)
        self._set(getattr(self, "lbl_delta", None), f"{delta:+d}" if delta else "0")
        start_name = rank_name(self.start_rank_index)
        lbl_start = getattr(self, "lbl_start", None)
        if lbl_start is not None:
            try:      # длинные названия («Бессмертный 2») уменьшаем, чтобы влезли
                lbl_start.configure(font=ctk.CTkFont(
                    family=FONT, size=20 if len(start_name) <= 9 else 14,
                    weight="bold"))
            except Exception:
                pass
            self._set(lbl_start, start_name)
        self._set(getattr(self, "lbl_rr_big", None), str(self.rr))

        self._apply_rank_button()

        if self._overlay is not None:
            self._overlay.update_stats(games, self.wins, self.losses, rank, self.rr)

    # ================= оверлей =================

    def toggle_overlay(self) -> None:
        if self.overlay_var.get():
            self._open_overlay()
        else:
            self._close_overlay()

    def _open_overlay(self) -> None:
        if self.account is None:
            return
        if self._overlay is not None:
            try:
                self._overlay.lift()
            except Exception:
                pass
            return
        self._overlay = Overlay(self)
        self._refresh()

    def _close_overlay(self) -> None:
        overlay, self._overlay = self._overlay, None
        if overlay is not None:
            overlay.app = None
            try:
                overlay.destroy()
            except Exception:
                pass
        var = getattr(self, "overlay_var", None)
        if var is not None:
            try:
                var.set(False)
            except Exception:
                pass

    def _overlay_closed(self) -> None:
        self._overlay = None
        var = getattr(self, "overlay_var", None)
        if var is not None:
            try:
                var.set(False)
            except Exception:
                pass

    def _on_alpha_change(self, value) -> None:
        alpha = round(max(0.35, min(1.0, float(value))), 2)
        self.cfg["settings"]["overlay_alpha"] = alpha
        save_config(self.cfg)
        if self._overlay is not None:
            try:
                self._overlay.attributes("-alpha", alpha)
            except Exception:
                pass
            self._overlay.set_locked(self._overlay.locked)   # вернуть WS_EX_TRANSPARENT
    def toggle_lock(self) -> None:
        """Чекбокс: переключает блокировку оверлея."""
        self._apply_lock(not bool(self.cfg["settings"].get("overlay_locked")))

    def _apply_lock(self, locked: bool) -> None:
        """Сохраняет состояние в config.json и применяет его к оверлею."""
        locked = bool(locked)
        self.cfg["settings"]["overlay_locked"] = locked
        save_config(self.cfg)

        var = getattr(self, "lock_var", None)
        if var is not None:
            try:
                var.set(locked)
            except Exception:
                pass

        if self._overlay is not None:
            self._overlay.set_locked(locked)

        if locked and not IS_WINDOWS:
            self.status("Сквозные клики работают только в Windows.")
        elif locked:
            self.status("Оверлей заблокирован: клики и перетаскивание уходят в игру. "
                        f"Снять — {LOCK_HOTKEY.upper()}.")
        else:
            self.status("Оверлей разблокирован: его можно перетаскивать мышью.")
    

    # ================= сохранение в Excel =================

    def save_day(self, *, silent: bool = False) -> bool:
        if self.account is None:
            return False

        games = self.wins + self.losses
        if games == 0:
            if not silent:
                messagebox.showinfo(
                    "Пустая сессия",
                    "За текущую сессию не сыграно ни одной игры — сохранять нечего.",
                )
            return False

        delta = net_rr(self.start_rank_index, self.start_rr,
                       self.rank_index, self.rr)
        try:
            sheet, row = save_session_to_excel(
                account=self.account,
                start_rank=rank_name(self.start_rank_index),
                end_rank=rank_name(self.rank_index),
                start_rr=self.start_rr,
                end_rr=self.rr,
                net=delta,
                games=games,
                wins=self.wins,
                losses=self.losses,
            )
        except PermissionError:
            messagebox.showerror(
                "Файл занят",
                f"Не удалось записать {STATS_FILE.name}.\n"
                "Скорее всего файл открыт в Excel — закройте его и повторите.",
            )
            return False
        except Exception as exc:
            messagebox.showerror("Ошибка сохранения",
                                 f"Не удалось записать статистику:\n{exc}")
            return False

        saved_games, saved_wins, saved_losses = games, self.wins, self.losses

        # сброс только дневной сессии: ранг и RR остаются
        self.start_rank_index = self.rank_index
        self.start_rr = self.rr
        self.wins = 0
        self.losses = 0
        self._history.clear()
        self._persist_account()
        self._refresh()

        self.status(
            f"Сохранено {datetime.now():%d.%m.%Y %H:%M} → «{sheet}», строка {row}: "
            f"{saved_games} игр ({saved_wins}W/{saved_losses}L), {delta:+d} RR"
        )
        if not silent:
            messagebox.showinfo(
                "Готово",
                f"Статистика записана на лист «{sheet}» файла {STATS_FILE.name}.\n"
                f"Счётчики сессии сброшены, {rank_name(self.rank_index)} · {self.rr} RR сохранены.",
            )
        return True

    # ================= служебное =================

    def _clear_root(self) -> None:
        self._close_overlay()
        self._close_rank_picker()
        self._dialog = None
        for name in ("rank_btn", "rank_name_lbl", "status_label", "lbl_rr_big",
                     "lbl_games", "lbl_wins", "lbl_losses", "lbl_winrate",
                     "lbl_delta", "lbl_start", "alpha_slider", "login_menu",
                     "login_info", "lock_var", "lock_check"):
            setattr(self, name, None)
        for child in list(self.root.winfo_children()):
            try:
                child.destroy()
            except Exception:
                pass

    def _close_rank_picker(self) -> None:
        picker = getattr(self, "_rank_picker", None)
        self._rank_picker = None
        if picker is not None:
            try:
                picker.destroy()
            except Exception:
                pass

    def on_close(self) -> None:
        if self.account is not None:
            self._persist_account()
            if self.wins + self.losses > 0:
                answer = messagebox.askyesnocancel(
                    "Выход",
                    "Сохранить статистику за сессию в Excel перед закрытием?",
                )
                if answer is None:
                    return
                if answer and not self.save_day(silent=True):
                    if not messagebox.askyesno(
                        "Не сохранено",
                        "Excel записать не удалось. Закрыть без сохранения?",
                    ):
                        return

        self._close_overlay()
        try:
            if keyboard is not None:
                keyboard.unhook_all_hotkeys()
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass


# ===========================================================================
# Модальное окно ввода строки
# ===========================================================================

class TextPrompt(tk.Toplevel):
    """Тёмное модальное окно ввода строки. Результат — в .result."""

    def __init__(self, master, title: str, prompt: str, initial: str = ""):
        super().__init__(master)
        self.result: str | None = None

        self.title(title)
        self.configure(bg=BG)
        self.resizable(False, False)
        self.transient(master)
        self.attributes("-topmost", True)

        body = tk.Frame(self, bg=BG)
        body.pack(fill="both", expand=True, padx=18, pady=16)

        tk.Label(body, text=prompt, bg=BG, fg=MUTED,
                 font=(FONT, 10)).pack(anchor="w")
        self.entry = tk.Entry(
            body, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat",
            font=(FONT, 13), width=28, highlightthickness=1,
            highlightbackground=BORDER_CLR, highlightcolor=ACCENT,
        )
        self.entry.pack(fill="x", pady=(8, 14), ipady=6)
        self.entry.insert(0, initial)
        self.entry.select_range(0, "end")

        row = tk.Frame(body, bg=BG)
        row.pack(fill="x")
        tk.Button(row, text="OK", bg=ACCENT, fg="#0b0d11",
                  activebackground=ACCENT, activeforeground="#0b0d11",
                  relief="flat", bd=0, font=(FONT, 10, "bold"),
                  command=self._ok
                  ).pack(side="left", expand=True, fill="x", padx=(0, 4), ipady=5)
        tk.Button(row, text="Отмена", bg=CARD, fg=MUTED,
                  activebackground=CARD_HOVER, activeforeground=TEXT,
                  relief="flat", bd=0, font=(FONT, 10),
                  command=self._cancel
                  ).pack(side="left", padx=(4, 0), ipady=5)

        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<KP_Enter>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self._cancel())
        self.protocol("WM_DELETE_WINDOW", self._cancel)

        self.update_idletasks()
        width = max(self.winfo_reqwidth(), 330)
        height = self.winfo_reqheight()
        x = master.winfo_rootx() + max(0, (master.winfo_width() - width) // 2)
        y = master.winfo_rooty() + 120
        self.geometry(f"{width}x{height}+{x}+{y}")
        self.grab_set()
        self.entry.focus_set()
        self.wait_window(self)

    def _ok(self) -> None:
        self.result = self.entry.get()
        self.destroy()

    def _cancel(self) -> None:
        self.result = None
        self.destroy()
# ===========================================================================
# Диалог аккаунта: название + ранг + RR
# ===========================================================================

class AccountDialog(ctk.CTkToplevel):
    """Модальное окно создания/редактирования аккаунта.

    После закрытия self.result = {"name": str, "rank_index": int, "rr": int}
    либо None, если ввод отменён.
    """

    def __init__(self, master, *, mode: str = "create", name: str = "",
                 rank_index: int = 0, rr: int = 0, taken=()):
        super().__init__(master)
        self.result: dict | None = None
        self._taken = {str(n).strip().lower() for n in taken}

        title = "Новый аккаунт" if mode == "create" else "Изменить аккаунт"
        index = max(0, min(int(rank_index), MAX_RANK_INDEX))
        points = max(0, min(int(rr), 9999))

        self.title(title)
        self.configure(fg_color=BG)
        self.resizable(False, False)
        self.transient(master)

        wrap = ctk.CTkFrame(self, fg_color="transparent")
        wrap.pack(fill="both", expand=True, padx=20, pady=18)
        caption = ctk.CTkFont(family=FONT, size=10)

        ctk.CTkLabel(wrap, text=title, text_color=TEXT,
                     font=ctk.CTkFont(family=FONT, size=16, weight="bold")
                     ).pack(anchor="w")
        ctk.CTkLabel(wrap, text="Все три поля сразу сохранятся в config.json",
                     text_color=MUTED, font=caption
                     ).pack(anchor="w", pady=(2, 14))

        # ---------------- название ----------------
        ctk.CTkLabel(wrap, text="Название аккаунта", text_color=MUTED,
                     font=caption).pack(anchor="w")
        self.name_var = tk.StringVar(value=name)
        self.name_entry = ctk.CTkEntry(
            wrap, textvariable=self.name_var, height=36,
            fg_color=CARD, border_color=BORDER_CLR, text_color=TEXT,
            font=ctk.CTkFont(family=FONT, size=13),
        )
        self.name_entry.pack(fill="x", pady=(6, 12))

        # ---------------- ранг ----------------
        ctk.CTkLabel(wrap, text="Текущий ранг", text_color=MUTED,
                     font=caption).pack(anchor="w")
        self.rank_var = tk.StringVar(value=rank_name(index))
        self.rank_menu = ctk.CTkOptionMenu(
            wrap, values=RANKS, variable=self.rank_var,
            command=lambda _v: self._update_hint(),
            fg_color=CARD, button_color=CARD_HOVER, button_hover_color=BORDER_CLR,
            dropdown_fg_color=CARD, dropdown_hover_color=CARD_HOVER,
            text_color=TEXT, dropdown_text_color=TEXT,
            font=ctk.CTkFont(family=FONT, size=12), height=36,
        )
        self.rank_menu.pack(fill="x", pady=(6, 12))

        # ---------------- RR ----------------
        ctk.CTkLabel(wrap, text="Текущий RR", text_color=MUTED,
                     font=caption).pack(anchor="w")
        self.rr_var = tk.StringVar(value=str(points))
        self.rr_entry = ctk.CTkEntry(
            wrap, textvariable=self.rr_var, height=36, justify="center",
            fg_color=CARD, border_color=BORDER_CLR, text_color=ACCENT,
            font=ctk.CTkFont(family=FONT, size=15, weight="bold"),
        )
        self.rr_entry.pack(fill="x", pady=(6, 4))
        self.rr_hint = ctk.CTkLabel(wrap, text="", text_color=MUTED,
                                    font=caption, wraplength=320, justify="left")
        self.rr_hint.pack(anchor="w", pady=(0, 14))

        # ---------------- кнопки ----------------
        row = ctk.CTkFrame(wrap, fg_color="transparent")
        row.pack(fill="x")
        row.columnconfigure(0, weight=1, uniform="dlg")
        row.columnconfigure(1, weight=1, uniform="dlg")
        ctk.CTkButton(row, text="Сохранить", command=self._save, height=38,
                      fg_color=ACCENT, hover_color="#3b74d8", text_color="#08111f",
                      font=ctk.CTkFont(family=FONT, size=13, weight="bold")
                      ).grid(row=0, column=0, sticky="ew", padx=(0, 5))
        ctk.CTkButton(row, text="Отмена", command=self._cancel, height=38,
                      fg_color=CARD, hover_color=CARD_HOVER, text_color=MUTED,
                      font=ctk.CTkFont(family=FONT, size=12)
                      ).grid(row=0, column=1, sticky="ew", padx=(5, 0))

        # ---------------- позиция и модальность ----------------
        self.update_idletasks()
        width = max(self.winfo_reqwidth(), 360)
        height = self.winfo_reqheight()
        x = master.winfo_rootx() + max(0, (master.winfo_width() - width) // 2)
        y = master.winfo_rooty() + 80
        self.geometry(f"{width}x{height}+{x}+{y}")

        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.bind("<Return>", lambda _e: self._save())
        self.bind("<KP_Enter>", lambda _e: self._save())
        self.bind("<Escape>", lambda _e: self._cancel())

        self._update_hint()
        self.after(80, self._focus_name)
        try:
            self.grab_set()
        except Exception:
            pass
        self.wait_window(self)

    # ---------------- разбор и подсказки ----------------

    @staticmethod
    def _parse_rr(text) -> int | None:
        cleaned = str(text or "").strip().replace("−", "-").replace("–", "-")
        if not cleaned:
            return 0
        if not re.fullmatch(r"\+?\d{1,4}", cleaned):
            return None
        return int(cleaned.lstrip("+"))

    @staticmethod
    def _clamp_rr(index: int, points: int) -> int:
        if index < IMMORTAL_INDEX:
            return max(0, min(RR_THRESHOLD - 1, points))
        return max(0, min(1000, points))

    def _update_hint(self) -> None:
        index = rank_to_index(self.rank_var.get(), 0)
        text = ("0…99: при 100 ранг поднимется автоматически"
                if index < IMMORTAL_INDEX
                else "RR не сбрасывается — ранг меняется вручную")
        try:
            self.rr_hint.configure(text=text)
        except Exception:
            pass

    # ---------------- обработчики ----------------

    def _focus_name(self) -> None:
        try:
            self.name_entry.focus_set()
            self.name_entry.select_range(0, "end")
        except Exception:
            pass

    def _mark(self, widget, error: bool) -> None:
        try:
            widget.configure(border_color=RED if error else BORDER_CLR)
        except Exception:
            pass

    def _save(self) -> None:
        name = (self.name_var.get() or "").strip()[:31]
        if not name:
            self._mark(self.name_entry, True)
            self._focus_name()
            return
        if name.lower() in self._taken:
            messagebox.showwarning("Имя занято",
                                   f"Аккаунт «{name}» уже существует.", parent=self)
            self._focus_name()
            return
        self._mark(self.name_entry, False)

        index = rank_to_index(self.rank_var.get(), 0)
        points = self._parse_rr(self.rr_var.get())
        if points is None:
            self._mark(self.rr_entry, True)
            self.rr_entry.focus_set()
            return
        self._mark(self.rr_entry, False)

        # 100 RR и больше — это уже следующая ступень, отдаём на откуп normalize
        index, points = normalize_rank_rr(index, min(points, 9999))
        self.result = {"name": name, "rank_index": index, "rr": points}
        self._close()

    def _cancel(self) -> None:
        self.result = None
        self._close()

    def _close(self) -> None:
        try:
            self.grab_release()
        except Exception:
            pass
        try:
            self.destroy()
        except Exception:
            pass

# ===========================================================================
# Точка входа
# ===========================================================================

def main() -> None:
    app = GameStatsApp()
    try:
        app.root.mainloop()
    finally:
        try:
            if keyboard is not None:
                keyboard.unhook_all_hotkeys()
        except Exception:
            pass


if __name__ == "__main__":
    main()
