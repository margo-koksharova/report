#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
pointsStatsIntervalForDump_ru_formatted.py

ОТЧЁТ ДЛЯ БОЛЬШИХ ДАМПОВ (миллионы строк):
Формирует один XLSX с 2 листами:
- "Статистика по БВ"
- "Интервалы ухудшения GNSS"

Не пишет "Исходные данные" / "Анализ точек", чтобы не упираться в лимиты Excel по строкам.

Форматирование:
- автофильтр
- закрепление первой строки
- расширенные ширины колонок
- цветная шапка (#00BFFF) + белый шрифт
- подсветка проблемных строк по порогам
- проценты через number_format (0%)
- длительность проблем через number_format ([h]" ч "mm" мин")

Запуск:
  python pointsStatsIntervalForDump_ru_formatted.py report.xlsx *.tsv
"""

from __future__ import annotations

import json
import math
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Optional, Tuple, List

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.formatting.rule import FormulaRule


# ===== Пороги (логика НЕ меняется) =====
MAX_V_KMH = 120.0
SAT_MIN = 4
BAD_HDOP = 5.0
DSHIFT_M = 400.0
GAP_SEC = 120.0

MIN_INTERVAL_POINTS = 6
MIN_INTERVAL_SEC = 60

# РФ (грубо; только диагностика)
RF_LAT_MIN = 41.0
RF_LAT_MAX = 82.5
RF_LON_MIN_E = 19.0
RF_LON_MAX_E = 180.0
RF_LON_MIN_W = -180.0
RF_LON_MAX_W = -160.0

# ===== Подсветка проблемных строк (можно менять) =====
# Если доля ПЛОХИХ точек >= 30% или ПРИБИТЫХ >= 30% — подсветим строку
ALERT_BAD_GNSS_PCT = 0.30
ALERT_PINNED_PCT = 0.30
ALERT_NO_FIX_IDLE_PCT = 0.50


# ===== Helpers =====
def none_if_pg_null(x: str) -> Optional[str]:
    return None if x == r"\N" else x


def safe_int(x: Any) -> Optional[int]:
    try:
        if x is None:
            return None
        s = str(x).strip()
        if not s:
            return None
        return int(s)
    except Exception:
        return None


def safe_float(x: Any) -> Optional[float]:
    try:
        if x is None:
            return None
        s = str(x).strip().replace(",", ".")
        if not s:
            return None
        return float(s)
    except Exception:
        return None


def safe_bool_pg(x: Optional[str]) -> Optional[bool]:
    if x is None:
        return None
    s = x.strip().lower()
    if s == "t":
        return True
    if s == "f":
        return False
    return None


def parse_ts(s: Optional[str]) -> Optional[datetime]:
    if not s:
        return None
    s = s.strip()
    try:
        return datetime.fromisoformat(s)
    except Exception:
        return None


def haversine_m(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    R = 6371000.0
    p1 = math.radians(lat1)
    p2 = math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return R * 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))


def in_russia(lat: float, lon: float) -> bool:
    if not (RF_LAT_MIN <= lat <= RF_LAT_MAX):
        return False
    if RF_LON_MIN_E <= lon <= RF_LON_MAX_E:
        return True
    if RF_LON_MIN_W <= lon <= RF_LON_MAX_W:
        return True
    return False


def get_nested(d: Dict[str, Any], path: str) -> Any:
    cur: Any = d
    for key in path.split("."):
        if not isinstance(cur, dict):
            return None
        cur = cur.get(key)
    return cur


def parse_copy_raw20(line: str) -> Optional[List[str]]:
    line = line.rstrip("\r\n")
    if not line or line.startswith("COPY ") or line == r"\.":
        return None
    cols = line.split("\t")
    if len(cols) < 20:
        return None
    return cols[:20]


def excel_time_from_seconds(total_seconds: int) -> float:
    """
    Excel хранит время как долю суток.
    1 день = 86400 секунд.
    """
    if total_seconds <= 0:
        return 0.0
    return total_seconds / 86400.0


# ===== Интервалы ухудшения GNSS (по obj_id) =====
class JamTracker:
    def __init__(self) -> None:
        self.active = False
        self.start: Optional[datetime] = None
        self.end: Optional[datetime] = None
        self.points = 0

        # счетчики причин внутри интервала
        self.c_sat_lt_4 = 0
        self.c_gps_invalid = 0
        self.c_hdop_bad = 0
        self.c_outside = 0
        self.c_pinned = 0
        self.c_over = 0
        self.c_shift = 0

    def add(self, ts: datetime,
            sat_lt_4: int, gps_invalid: int, hdop_bad: int,
            outside: int, pinned: int, over: int, shift: int) -> None:

        if not self.active:
            self.active = True
            self.start = ts
            self.end = ts
            self.points = 1
        else:
            self.end = ts
            self.points += 1

        self.c_sat_lt_4 += sat_lt_4
        self.c_gps_invalid += gps_invalid
        self.c_hdop_bad += hdop_bad
        self.c_outside += outside
        self.c_pinned += pinned
        self.c_over += over
        self.c_shift += shift

    def close(self) -> Optional[Dict[str, Any]]:
        """
        Закрывает интервал и возвращает строку интервала, если он проходит пороги.
        Иначе None.
        """
        if not self.active or self.start is None or self.end is None:
            self._reset()
            return None

        dur = int((self.end - self.start).total_seconds())
        pts = self.points

        row = None
        if pts >= MIN_INTERVAL_POINTS and dur >= MIN_INTERVAL_SEC:
            row = {
                "Начало интервала": self.start,
                "Конец интервала": self.end,
                "Длительность, сек": dur,
                "Количество точек": pts,
                "Мало спутников (<4)": self.c_sat_lt_4,
                "gps_valid ≠ 1": self.c_gps_invalid,
                "Плохой HDOP (>=5)": self.c_hdop_bad,
                "Вне РФ": self.c_outside,
                "Прибитые координаты": self.c_pinned,
                "Превышение скорости": self.c_over,
                "Скачки >400м": self.c_shift,
            }

        self._reset()
        return row

    def _reset(self) -> None:
        self.active = False
        self.start = None
        self.end = None
        self.points = 0
        self.c_sat_lt_4 = 0
        self.c_gps_invalid = 0
        self.c_hdop_bad = 0
        self.c_outside = 0
        self.c_pinned = 0
        self.c_over = 0
        self.c_shift = 0


# ===== Форматирование листов =====
def style_header_row(ws, header_fill_hex: str = "00BFFF") -> None:
    fill = PatternFill("solid", fgColor=header_fill_hex)
    font = Font(color="FFFFFF", bold=True)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for cell in ws[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = align

    ws.freeze_panes = "A2"


def set_autofilter(ws, last_row: int, last_col: int) -> None:
    if last_row < 1 or last_col < 1:
        return
    ws.auto_filter.ref = f"A1:{get_column_letter(last_col)}{last_row}"


def set_column_widths(ws, widths: Dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def add_stats_conditional_formatting(ws) -> None:
    """
    Подсветка проблемных строк:
    - если % BAD_GNSS >= ALERT_BAD_GNSS_PCT
    - или % PINNED >= ALERT_PINNED_PCT
    - или % NO_FIX_IDLE >= ALERT_NO_FIX_IDLE_PCT
    """
    # ВАЖНО: ниже — индексы колонок в листе "Статистика по БВ" (см. заголовок)
    # A: ID БВ
    # B: Госномер
    # C: Количество точек
    # D: % Реальные
    # E: % Прибитые
    # F: % Плохой GNSS
    # G: % 0,0 без движения
    # H: % UNKNOWN
    # I: Доля 0,0
    # J: Доля CAN подозр.
    # K: Интервалы
    # L: Длительность

    alert_fill = PatternFill("solid", fgColor="FFF2CC")  # светло-жёлтый

    # Формула применится ко всей строке диапазона.
    # Привязываем по столбцам E/F/G (pinned/bad/no_fix_idle).
    # $E2 >= ...
    formula = (
        f"OR($F2>={ALERT_BAD_GNSS_PCT},"
        f"$E2>={ALERT_PINNED_PCT},"
        f"$G2>={ALERT_NO_FIX_IDLE_PCT})"
    )

    max_row = ws.max_row
    if max_row < 2:
        return

    rng = f"A2:L{max_row}"
    rule = FormulaRule(formula=[formula], fill=alert_fill)
    ws.conditional_formatting.add(rng, rule)

    # Дополнительно выделим сами «плохие» процентные колонки лёгким цветом
    col_bad = PatternFill("solid", fgColor="FCE4EC")     # лёгкий розовый
    col_pinned = PatternFill("solid", fgColor="E3F2FD")  # лёгкий голубой
    col_idle = PatternFill("solid", fgColor="E8F5E9")    # лёгкий зелёный

    for r in range(2, max_row + 1):
        ws[f"F{r}"].fill = col_bad
        ws[f"E{r}"].fill = col_pinned
        ws[f"G{r}"].fill = col_idle


def add_intervals_conditional_formatting(ws) -> None:
    """
    Ненавязчивая подсветка интервалов, где доминирует pinned.
    """
    max_row = ws.max_row
    if max_row < 2:
        return

    # Колонки (см. заголовок интервалов):
    # A ID БВ
    # B Начало
    # C Конец
    # D Длительность (время)
    # E Количество точек
    # F Мало спутников
    # G gps_valid ≠ 1
    # H Плохой HDOP
    # I Вне РФ
    # J Прибитые координаты
    # K Превышение скорости
    # L Скачки >400м

    # Если pinned >= 80% точек интервала -> подсветим строку
    fill = PatternFill("solid", fgColor="E3F2FD")  # мягкий голубой
    formula = "AND($E2>0,$J2/$E2>=0.8)"
    rng = f"A2:L{max_row}"
    rule = FormulaRule(formula=[formula], fill=fill)
    ws.conditional_formatting.add(rng, rule)


def apply_number_formats(ws_stats, ws_int) -> None:
    """
    Форматы чисел:
    - проценты: 0%
    - длительность: [h]" ч "mm" мин"
    """
    # Статистика: D..J проценты (D,E,F,G,H,I,J)
    pct_cols = ["D", "E", "F", "G", "H", "I", "J"]
    for col in pct_cols:
        for r in range(2, ws_stats.max_row + 1):
            ws_stats[f"{col}{r}"].number_format = "0%"

    # Длительность проблем: L
    for r in range(2, ws_stats.max_row + 1):
        ws_stats[f"L{r}"].number_format = '[h]" ч "mm" мин"'

    # Интервалы: длительность в D
    for r in range(2, ws_int.max_row + 1):
        ws_int[f"D{r}"].number_format = '[h]" ч "mm" мин"'


def main() -> int:
    if len(sys.argv) < 3:
        print("Использование: python pointsStatsIntervalForDump_ru_formatted.py report.xlsx *.tsv", file=sys.stderr)
        return 2

    out_xlsx = Path(sys.argv[1])

    # Windows-safe glob (PowerShell не разворачивает *.tsv)
    files: List[Path] = []
    for arg in sys.argv[2:]:
        if any(ch in arg for ch in ["*", "?", "["]):
            files.extend(sorted(Path(".").glob(arg)))
        else:
            files.append(Path(arg))
    files = [p for p in files if p.exists()]

    if not files:
        print("Нет входных файлов", file=sys.stderr)
        return 2

    # ===== per obj stats =====
    stats: Dict[int, Dict[str, int]] = {}
    prev: Dict[int, Tuple[datetime, float, float]] = {}
    trackers: Dict[int, JamTracker] = {}
    intervals_rows: List[Tuple[int, Dict[str, Any]]] = []

    # Если у тебя есть маппинг obj_id -> госномер, вставь сюда (или читай из файла отдельно).
    # Сейчас оставляем пустым, чтобы логика расчёта не менялась.
    obj_to_reg: Dict[int, str] = {}

    def st(obj: int) -> Dict[str, int]:
        if obj not in stats:
            stats[obj] = {
                "rows": 0,
                "REAL": 0,
                "PINNED": 0,
                "BAD_GNSS": 0,
                "NO_FIX_IDLE": 0,
                "UNKNOWN": 0,
                "zero_coords_rows": 0,
                "can_suspect_rows": 0,
                "jam_intervals": 0,
                "jam_duration_sec": 0,
            }
        return stats[obj]

    # ===== streaming read =====
    for file_path in files:
        with file_path.open("r", encoding="utf-8", errors="replace", newline="") as fin:
            for line in fin:
                cols = parse_copy_raw20(line)
                if cols is None:
                    continue

                obj_id = safe_int(none_if_pg_null(cols[4]))
                if obj_id is None:
                    continue

                s = st(obj_id)
                s["rows"] += 1

                ts = parse_ts(none_if_pg_null(cols[6]))

                # db_valid используем как "истину" для REAL (как вы уже перешли на эту логику)
                db_valid = safe_bool_pg(none_if_pg_null(cols[12]))

                # CAN (для диагностики «подозрение на CAN» — логика как у тебя сейчас)
                speedcan = safe_float(none_if_pg_null(cols[14]))

                # parse JSON
                block_raw = cols[1]
                j: Dict[str, Any] = {}
                if block_raw and block_raw != r"\N":
                    try:
                        j = json.loads(block_raw)
                    except Exception:
                        j = {}

                lat = safe_float(get_nested(j, "geoposition.latitude"))
                lon = safe_float(get_nested(j, "geoposition.longitude"))
                gps_sat = safe_int(get_nested(j, "geoposition.satelliteCount"))
                gps_hdop = safe_float(get_nested(j, "geoposition.hdop"))
                gps_valid = safe_int(get_nested(j, "geoposition.valid"))

                # UNKNOWN: нет времени или координат
                if ts is None or lat is None or lon is None:
                    s["UNKNOWN"] += 1
                    tr = trackers.setdefault(obj_id, JamTracker())
                    row = tr.close()
                    if row:
                        intervals_rows.append((obj_id, row))
                        s["jam_intervals"] += 1
                        s["jam_duration_sec"] += row["Длительность, сек"]
                    continue

                # Нулевые координаты (0,0) — учитываем отдельно
                is_zero_coords = (lat == 0.0 and lon == 0.0)
                if is_zero_coords:
                    s["zero_coords_rows"] += 1

                # Диагностика GNSS (причины, но НЕ "истина" для REAL)
                flag_outside = 0 if in_russia(lat, lon) else 1
                flag_low_sat = 1 if (gps_sat is not None and gps_sat < SAT_MIN) else 0
                flag_bad_hdop = 1 if (gps_hdop is not None and gps_hdop >= BAD_HDOP) else 0
                flag_gps_invalid = 1 if (gps_valid is None or gps_valid != 1) else 0

                # движение по координатам
                flag_over = 0
                flag_shift = 0
                flag_pinned = 0

                # NO_FIX_IDLE: (0,0) и при этом "нет движения"
                # Ваша логика "нет движения" сейчас косвенно определяется по координатам (dist < 1) и отсутствию признаков движения.
                # Здесь оставляем безопасно: 0,0 + (нет предыдущей валидной точки или не можем оценить движение) -> НЕ считаем NO_FIX_IDLE, уйдёт в BAD/UNKNOWN по остальным правилам.
                # Если предыдущая точка есть и dist < 1м + нет нормальных GNSS признаков — считаем как "нет фиксации/простоя".
                no_fix_idle = 0

                if obj_id in prev:
                    p_ts, p_lat, p_lon = prev[obj_id]
                    dt = (ts - p_ts).total_seconds()
                    if dt and dt > 0:
                        dist = haversine_m(p_lat, p_lon, lat, lon)
                        speed = dist / dt * 3.6
                        if speed > MAX_V_KMH:
                            flag_over = 1
                        if dist > DSHIFT_M:
                            flag_shift = 1
                        if dist < 1 and (flag_low_sat or flag_bad_hdop or flag_gps_invalid):
                            flag_pinned = 1

                        # 0,0 + "не двигается" -> NO_FIX_IDLE
                        if is_zero_coords and dist < 1:
                            no_fix_idle = 1

                # Подозрение на CAN (как метрика-диагностика):
                # если speedcan отсутствует/0 при том, что по координатам явно движение/скачки (dist/shift/over)
                # (Логику НЕ усложняем, чтобы не менять смысл отчёта)
                can_suspect = 0
                if speedcan is None:
                    # нет данных CAN — уже повод для подозрения, но только если при этом есть признаки движения/аномалий по координатам
                    if flag_shift or flag_over:
                        can_suspect = 1
                else:
                    if speedcan == 0 and (flag_shift or flag_over):
                        can_suspect = 1
                if can_suspect:
                    s["can_suspect_rows"] += 1

                # BAD_GNSS (диагностика качества)
                flag_bad_gnss = 1 if (flag_low_sat or flag_bad_hdop or flag_gps_invalid or flag_outside) else 0

                # ===== Класс точки (логика на уровне отчёта) =====
                # 1) NO_FIX_IDLE — отдельный класс (0,0 и нет движения)
                # 2) PINNED — прибивание
                # 3) REAL — по db_valid (истина)
                # 4) BAD_GNSS — иначе, если есть проблемы GNSS
                # 5) UNKNOWN — мусорка (сюда попадали выше случаи без времени/координат)
                if no_fix_idle:
                    cls = "NO_FIX_IDLE"
                elif flag_pinned:
                    cls = "PINNED"
                elif db_valid is True:
                    cls = "REAL"
                elif flag_bad_gnss:
                    cls = "BAD_GNSS"
                else:
                    # если db_valid=False, но при этом GNSS не ругается — это спорный случай,
                    # оставляем как BAD_GNSS (чтобы не рисовать «реальность» без серверной валидности)
                    cls = "BAD_GNSS"

                s[cls] += 1

                # ===== Интервалы ухудшения GNSS =====
                # Интервал строим по "проблемности" (BAD_GNSS / PINNED / NO_FIX_IDLE)
                is_problem_point = 1 if (cls in ("BAD_GNSS", "PINNED", "NO_FIX_IDLE")) else 0

                tr = trackers.setdefault(obj_id, JamTracker())
                if is_problem_point:
                    tr.add(
                        ts,
                        sat_lt_4=flag_low_sat,
                        gps_invalid=flag_gps_invalid,
                        hdop_bad=flag_bad_hdop,
                        outside=flag_outside,
                        pinned=flag_pinned,
                        over=flag_over,
                        shift=flag_shift,
                    )
                else:
                    row = tr.close()
                    if row:
                        intervals_rows.append((obj_id, row))
                        s["jam_intervals"] += 1
                        s["jam_duration_sec"] += row["Длительность, сек"]

                prev[obj_id] = (ts, lat, lon)

    # закрыть оставшиеся интервалы
    for obj_id, tr in trackers.items():
        row = tr.close()
        if row:
            intervals_rows.append((obj_id, row))
            s = st(obj_id)
            s["jam_intervals"] += 1
            s["jam_duration_sec"] += row["Длительность, сек"]

    # ===== write XLSX (2 sheets) =====
    wb = Workbook()
    # удалим дефолтный лист
    if "Sheet" in wb.sheetnames:
        wb.remove(wb["Sheet"])

    ws_stats = wb.create_sheet("Статистика по БВ")
    ws_int = wb.create_sheet("Интервалы ухудшения GNSS")

    # Цвет вкладок (разные оттенки)
    ws_stats.sheet_properties.tabColor = "00BFFF"
    ws_int.sheet_properties.tabColor = "87CEFA"

    # ---- Заголовки (по-русски) ----
    ws_stats.append([
        "ID БВ",
        "Госномер БВ",
        "Количество точек",
        "% Реальные (по db_valid)",
        "% Прибитые (PINNED)",
        "% Плохой GNSS",
        "% Нет фиксации / простой (0,0 без движения)",
        "% UNKNOWN",
        "Доля точек с нулевыми координатами (0,0)",
        "Доля точек с подозрением на CAN",
        "Интервалы проблем",
        "Длительность проблем",
    ])

    # Пишем значения:
    # проценты — дробями (0..1) и форматируем как %
    # длительность — excel time (доля суток) и форматируем как "ч/мин"
    for obj_id in sorted(stats.keys()):
        s = stats[obj_id]
        denom = (s["REAL"] + s["PINNED"] + s["BAD_GNSS"] + s["NO_FIX_IDLE"] + s["UNKNOWN"]) or 1
        total_rows = s["rows"] or 1
        reg = obj_to_reg.get(obj_id, "")

        ws_stats.append([
            obj_id,
            reg,
            s["rows"],
            s["REAL"] / denom,
            s["PINNED"] / denom,
            s["BAD_GNSS"] / denom,
            s["NO_FIX_IDLE"] / denom,
            s["UNKNOWN"] / denom,
            s["zero_coords_rows"] / total_rows,
            s["can_suspect_rows"] / total_rows,
            s["jam_intervals"],
            excel_time_from_seconds(s["jam_duration_sec"]),
        ])

    ws_int.append([
        "ID БВ",
        "Начало интервала",
        "Конец интервала",
        "Длительность",
        "Количество точек",
        "Мало спутников (<4)",
        "gps_valid ≠ 1",
        "Плохой HDOP (>=5)",
        "Вне РФ",
        "Прибитые координаты",
        "Превышение скорости",
        "Скачки >400м",
    ])

    # интервалы по obj_id и времени
    intervals_rows.sort(key=lambda x: (x[0], x[1]["Начало интервала"]))

    for obj_id, row in intervals_rows:
        ws_int.append([
            obj_id,
            row["Начало интервала"],
            row["Конец интервала"],
            excel_time_from_seconds(int(row["Длительность, сек"])),
            row["Количество точек"],
            row["Мало спутников (<4)"],
            row["gps_valid ≠ 1"],
            row["Плохой HDOP (>=5)"],
            row["Вне РФ"],
            row["Прибитые координаты"],
            row["Превышение скорости"],
            row["Скачки >400м"],
        ])

    # ===== Оформление =====
    style_header_row(ws_stats, header_fill_hex="00BFFF")
    style_header_row(ws_int, header_fill_hex="00BFFF")

    # Форматы чисел (проценты + длительность)
    apply_number_formats(ws_stats, ws_int)

    # Автофильтры
    set_autofilter(ws_stats, ws_stats.max_row, ws_stats.max_column)
    set_autofilter(ws_int, ws_int.max_row, ws_int.max_column)

    # Колонки пошире (ручные, чтобы выглядело аккуратно)
    set_column_widths(ws_stats, {
        1: 10,   # ID БВ
        2: 16,   # Госномер
        3: 16,   # Кол-во точек
        4: 20,   # % Реальные
        5: 18,   # % Прибитые
        6: 14,   # % Плохой GNSS
        7: 28,   # % Нет фиксации
        8: 12,   # % UNKNOWN
        9: 26,   # Доля 0,0
        10: 22,  # Доля CAN
        11: 18,  # Интервалы
        12: 18,  # Длительность
    })
    set_column_widths(ws_int, {
        1: 10,
        2: 20,
        3: 20,
        4: 14,
        5: 16,
        6: 18,
        7: 14,
        8: 18,
        9: 10,
        10: 20,
        11: 18,
        12: 14,
    })

    # Выравнивание по вертикали/перенос в данных
    for ws in (ws_stats, ws_int):
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
            for cell in row:
                cell.alignment = Alignment(vertical="center")

    # Подсветка проблемных строк
    add_stats_conditional_formatting(ws_stats)
    add_intervals_conditional_formatting(ws_int)

    wb.save(out_xlsx)

    print(f"ГОТОВО: {out_xlsx}")
    print(f"Файлов обработано: {len(files)} | БВ: {len(stats)} | Интервалов: {len(intervals_rows)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
