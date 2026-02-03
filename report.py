#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
points_report_stats_intervals_ru_styled.py

ОТЧЁТ ДЛЯ БОЛЬШИХ TSV-ДАМПОВ (миллионы строк, 2+ ГБ):
Формирует XLSX с 2 листами:
- "Статистика по БВ"
- "Интервалы ухудшения GNSS"

ВАЖНО:
- Дамп может быть "вперемешку" по obj_id и времени → используется внешняя сортировка
  по ключу (obj_id, timestamp) через чанки + merge.
- Логика классов "приближена к C++": db_valid (valid из БД) используется как "истина"
  для REAL/BAD_GNSS, а gps_sat/hdop/gps_valid остаются как диагностика причин и для PINNED.
- Excel-форматы: проценты как %, длительность как "часы/минуты" (не секунды).

Запуск:
  python points_report_stats_intervals_ru_styled.py report.xlsx *.tsv

Опционально госномера:
  python points_report_stats_intervals_ru_styled.py report.xlsx *.tsv --objects objects.txt

Формат входных TSV:
это строки COPY ... FROM stdin с 20 колонками:
(point_id, block_data, calculated, coordinate, obj_id, time_write_server, "timestamp",
 speed, direction, semitrailer_id, altitude, flight_id, valid, after_evaluate,
 speedcan, engturncan, runcan, first_geozone_id, satellitecount, fuelcan)
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
import tempfile
from dataclasses import dataclass
from datetime import datetime
from heapq import heappush, heappop
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter


# =========================
# Пороги (как в методике)
# =========================
MAX_V_KMH = 120.0          # физически невозможная скорость
SAT_MIN = 4                # мало спутников
BAD_HDOP = 5.0             # плохой HDOP
DSHIFT_M = 400.0           # скачок координат
GAP_SEC = 120.0            # разрыв по времени

MIN_INTERVAL_POINTS = 6    # минимум точек в интервале
MIN_INTERVAL_SEC = 60      # минимум длительность интервала

# РФ (очень грубо; для диагностики)
RF_LAT_MIN = 41.0
RF_LAT_MAX = 82.5
RF_LON_MIN_E = 19.0
RF_LON_MAX_E = 180.0
RF_LON_MIN_W = -180.0
RF_LON_MAX_W = -160.0

# "подозрение на CAN": если по координатам есть движение, а CAN скорости нет
CAN_SUSPECT_SPEED_KMH = 5.0


# =========================
# Helpers parsing
# =========================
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
    a = (math.sin(dp / 2) ** 2 +
         math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2)
    return R * 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))

def in_russia(lat: float, lon: float) -> bool:
    if not (RF_LAT_MIN <= lat <= RF_LAT_MAX):
        return False
    if RF_LON_MIN_E <= lon <= RF_LON_MAX_E:
        return True
    if RF_LON_MIN_W <= lon <= RF_LON_MAX_W:
        return True
    return False

def parse_copy_raw20(line: str) -> Optional[List[str]]:
    line = line.rstrip("\r\n")
    if not line or line.startswith("COPY ") or line == r"\.":
        return None
    cols = line.split("\t")
    if len(cols) < 20:
        return None
    return cols[:20]


def json_load_safe(s: str) -> Dict[str, Any]:
    if not s or s == r"\N":
        return {}
    try:
        return json.loads(s)
    except Exception:
        return {}


def extract_geo(block: Dict[str, Any]) -> Tuple[Optional[float], Optional[float], Optional[int], Optional[float], Optional[int]]:
    """
    Возвращает (lat, lon, sat, hdop, gps_valid) из block_data.geoposition
    """
    geop = block.get("geoposition", {}) if isinstance(block, dict) else {}
    if not isinstance(geop, dict):
        geop = {}
    lat = safe_float(geop.get("latitude"))
    lon = safe_float(geop.get("longitude"))
    sat = safe_int(geop.get("satelliteCount"))
    hdop = safe_float(geop.get("hdop"))
    gps_valid = safe_int(geop.get("valid"))
    return lat, lon, sat, hdop, gps_valid


# =========================
# External sort (chunk + merge)
# =========================
@dataclass(order=True)
class MergeItem:
    obj_id: int
    ts_key: str
    line: str
    fidx: int

def make_sort_key(obj_id: int, ts_str: str) -> str:
    """
    Ключ времени для сортировки как строка ISO.
    Если ts плохой/пустой — ставим заведомо "минимальный" ключ.
    """
    if not ts_str:
        return "0000-00-00 00:00:00"
    return ts_str

def write_sorted_chunk(rows: List[Tuple[int, str, str]], tmp_dir: Path, chunk_idx: int) -> Path:
    """
    rows: (obj_id, ts_key, raw_line)
    """
    rows.sort(key=lambda x: (x[0], x[1]))
    out = tmp_dir / f"chunk_{chunk_idx:05d}.tsv"
    with out.open("w", encoding="utf-8", newline="") as w:
        for obj_id, ts_key, raw_line in rows:
            # obj_id \t ts_key \t raw_line
            w.write(f"{obj_id}\t{ts_key}\t{raw_line}")
            if not raw_line.endswith("\n"):
                w.write("\n")
    return out

def iter_sorted_lines(files: List[Path], chunk_lines: int = 300_000) -> Iterable[str]:
    """
    Генератор строк, отсортированных по (obj_id, timestamp) с внешней сортировкой.
    Возвращает исходную raw_line (строку из дампа, как была).
    """
    with tempfile.TemporaryDirectory(prefix="points_sort_") as td:
        tmp_dir = Path(td)
        chunk_paths: List[Path] = []
        chunk: List[Tuple[int, str, str]] = []
        chunk_idx = 0

        # 1) read → chunks
        for fp in files:
            with fp.open("r", encoding="utf-8", errors="replace", newline="") as fin:
                for line in fin:
                    cols = parse_copy_raw20(line)
                    if cols is None:
                        continue
                    obj_id = safe_int(none_if_pg_null(cols[4]))
                    if obj_id is None:
                        continue
                    ts_str = none_if_pg_null(cols[6]) or ""
                    ts_key = make_sort_key(obj_id, ts_str)
                    chunk.append((obj_id, ts_key, line))
                    if len(chunk) >= chunk_lines:
                        p = write_sorted_chunk(chunk, tmp_dir, chunk_idx)
                        chunk_paths.append(p)
                        chunk_idx += 1
                        chunk = []

        if chunk:
            p = write_sorted_chunk(chunk, tmp_dir, chunk_idx)
            chunk_paths.append(p)

        if not chunk_paths:
            return  # nothing

        # 2) merge chunks
        fps = [p.open("r", encoding="utf-8", errors="replace", newline="") for p in chunk_paths]
        heap: List[MergeItem] = []

        def push_line(fidx: int):
            s = fps[fidx].readline()
            if not s:
                return
            # obj_id \t ts_key \t raw_line
            # raw_line может содержать табы, но мы добавили его третьим полем → split максимум на 2
            parts = s.split("\t", 2)
            if len(parts) < 3:
                return
            obj_id = safe_int(parts[0])
            ts_key = parts[1]
            raw_line = parts[2]
            heappush(heap, MergeItem(obj_id=obj_id or 0, ts_key=ts_key, line=raw_line, fidx=fidx))

        for i in range(len(fps)):
            push_line(i)

        try:
            while heap:
                item = heappop(heap)
                yield item.line
                push_line(item.fidx)
        finally:
            for f in fps:
                try:
                    f.close()
                except Exception:
                    pass


# =========================
# Jam intervals tracker
# =========================
class JamTracker:
    """
    Накопление интервала "проблемных" точек по одному obj_id.
    Интервал = подряд идущие точки, которые мы считаем проблемными (BAD или PINNED),
    с порогом по длительности и количеству точек.
    """
    def __init__(self) -> None:
        self.active = False
        self.start: Optional[datetime] = None
        self.end: Optional[datetime] = None
        self.points = 0

        self.c_sat_lt_4 = 0
        self.c_gps_invalid = 0
        self.c_hdop_bad = 0
        self.c_outside = 0
        self.c_pinned = 0
        self.c_over = 0
        self.c_shift = 0
        self.c_db_valid_false = 0

    def add(self, ts: datetime,
            sat_lt_4: int, gps_invalid: int, hdop_bad: int,
            outside: int, pinned: int, over: int, shift: int,
            db_valid_false: int) -> None:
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
        self.c_db_valid_false += db_valid_false

    def close(self) -> Optional[Dict[str, Any]]:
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
                "db_valid = false": self.c_db_valid_false,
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
        self.c_db_valid_false = 0


# =========================
# Optional: objects mapping (obj_id -> госномер)
# =========================
def load_objects_mapping(path: Path) -> Dict[int, str]:
    """
    Пытаемся вытащить маппинг obj_id -> госномер из произвольного текстового файла.
    Поддержим типовые форматы:
    - TSV/CSV с колонками: id, state_number
    - SQL COPY objects (...)
    - просто строки вида: 356\tО515УЕ154

    Если не распознали — вернем пустой словарь (скрипт продолжит).
    """
    if not path.exists():
        return {}

    text = path.read_text(encoding="utf-8", errors="replace")
    m: Dict[int, str] = {}

    # 1) быстрый путь: строки "id<tab>reg"
    for line in text.splitlines():
        parts = re.split(r"[;\t,]", line.strip())
        if len(parts) >= 2:
            a = safe_int(parts[0])
            b = parts[1].strip()
            if a is not None and b and re.search(r"[А-ЯA-Z]\d{3}", b, re.IGNORECASE):
                m[a] = b

    if m:
        return m

    # 2) ищем "id" и "state_number" по словам
    # (очень эвристически, но лучше чем ничего)
    # Попробуем найти паттерны "id=356 ... state_number=О515УЕ154" в одной строке
    for line in text.splitlines():
        if "state" in line.lower() and "id" in line.lower():
            id_match = re.search(r"\bid\b[^0-9]{0,3}(\d+)", line, re.IGNORECASE)
            reg_match = re.search(r"(?:state_number|госномер|reg)[^А-ЯA-Z0-9]{0,5}([А-ЯA-Z0-9]{6,10})", line, re.IGNORECASE)
            if id_match and reg_match:
                oid = safe_int(id_match.group(1))
                reg = reg_match.group(1)
                if oid is not None and reg:
                    m[oid] = reg

    return m


# =========================
# Excel styling
# =========================
HEADER_FILL = PatternFill("solid", fgColor="00BFFF")  # DeepSkyBlue
HEADER_FONT = Font(color="FFFFFF", bold=True)
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

def style_header(ws, header_row: int = 1):
    max_col = ws.max_column
    for c in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGN
    ws.row_dimensions[header_row].height = 28

def set_autofilter_and_freeze(ws, header_row: int = 1):
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = ws["A2"]

def set_widths(ws, widths: Dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w

def apply_conditional_formatting_stats(ws, col_real: int, col_pinned: int, col_bad: int):
    """
    Подсветим "красным", если % Плохой GNSS >= 30%
    и "синим", если % Прибитые >= 30%.
    """
    red_fill = PatternFill("solid", fgColor="FFD9D9")
    blue_fill = PatternFill("solid", fgColor="D9ECFF")

    # проценты храним как доли (0..1)
    ws.conditional_formatting.add(
        f"{get_column_letter(col_bad)}2:{get_column_letter(col_bad)}{ws.max_row}",
        CellIsRule(operator="greaterThanOrEqual", formula=["0.30"], fill=red_fill),
    )
    ws.conditional_formatting.add(
        f"{get_column_letter(col_pinned)}2:{get_column_letter(col_pinned)}{ws.max_row}",
        CellIsRule(operator="greaterThanOrEqual", formula=["0.30"], fill=blue_fill),
    )


# =========================
# Main logic (2 sheets)
# =========================
def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("output", help="Путь к отчету .xlsx")
    ap.add_argument("inputs", nargs="+", help="TSV файлы или шаблоны (*.tsv)")
    ap.add_argument("--objects", default=None, help="Файл для маппинга obj_id -> госномер")
    ap.add_argument("--chunk-lines", type=int, default=300_000, help="Размер чанка для внешней сортировки")
    args = ap.parse_args()

    out_xlsx = Path(args.output)

    # expand globs (PowerShell-safe)
    files: List[Path] = []
    for a in args.inputs:
        if any(ch in a for ch in ["*", "?", "["]):
            files.extend(sorted(Path(".").glob(a)))
        else:
            files.append(Path(a))
    files = [p for p in files if p.exists()]

    if not files:
        print("Нет входных файлов", file=sys.stderr)
        return 2

    obj_to_reg: Dict[int, str] = {}
    if args.objects:
        obj_to_reg = load_objects_mapping(Path(args.objects))

    # stats per obj
    stats: Dict[int, Dict[str, int]] = {}
    # previous point per obj (ts, lat, lon)
    prev: Dict[int, Tuple[datetime, float, float]] = {}
    # trackers per obj
    trackers: Dict[int, JamTracker] = {}
    # intervals rows
    intervals_rows: List[Tuple[int, Dict[str, Any]]] = []

    def st(obj: int) -> Dict[str, int]:
        if obj not in stats:
            stats[obj] = {
                "Всего точек": 0,
                "REAL": 0,          # по db_valid = True
                "PINNED": 0,        # прибитые координаты (по диагностике)
                "BAD_GNSS": 0,      # db_valid = False (и не pinned/idle)
                "NO_FIX_IDLE": 0,   # (0,0) и нет движения по датчикам
                "UNKNOWN": 0,       # мусор/нет времени/нет координат
                "Нулевые координаты": 0,   # lat=0 & lon=0
                "CAN_suspect": 0,          # подозрение на CAN
                "Интервалы проблем": 0,
                "Длительность проблем, сек": 0,
            }
        return stats[obj]

    # ===== stream sorted lines =====
    for raw_line in iter_sorted_lines(files, chunk_lines=args.chunk_lines):
        cols = parse_copy_raw20(raw_line)
        if cols is None:
            continue

        obj_id = safe_int(none_if_pg_null(cols[4]))
        if obj_id is None:
            continue

        s = st(obj_id)
        s["Всего точек"] += 1

        ts_str = none_if_pg_null(cols[6])
        ts = parse_ts(ts_str)

        # db_valid = колонка valid из БД
        db_valid = safe_bool_pg(none_if_pg_null(cols[12]))
        db_speed = safe_float(none_if_pg_null(cols[7]))

        # CAN speed (speedcan в дампе — это cols[14])
        speedcan = safe_float(none_if_pg_null(cols[14]))

        # parse JSON geoposition
        block = json_load_safe(cols[1])
        lat, lon, gps_sat, gps_hdop, gps_valid = extract_geo(block)

        # нет времени или координаты не распарсились → UNKNOWN
        if ts is None or lat is None or lon is None:
            s["UNKNOWN"] += 1
            # закрываем интервал, если он был
            tr = trackers.setdefault(obj_id, JamTracker())
            row = tr.close()
            if row:
                intervals_rows.append((obj_id, row))
                s["Интервалы проблем"] += 1
                s["Длительность проблем, сек"] += row["Длительность, сек"]
            continue

        # нулевые координаты
        is_zero = (abs(lat) < 1e-12 and abs(lon) < 1e-12)
        if is_zero:
            s["Нулевые координаты"] += 1

        # диагностические флаги (для причин/пиннинга/интервалов)
        flag_outside = 0 if (not is_zero and in_russia(lat, lon)) else (0 if is_zero else 1)
        flag_low_sat = 1 if (gps_sat is not None and gps_sat < SAT_MIN) else 0
        flag_bad_hdop = 1 if (gps_hdop is not None and gps_hdop >= BAD_HDOP) else 0
        flag_gps_invalid = 1 if (gps_valid is None or gps_valid != 1) else 0

        # движения/скачки относительно предыдущей точки obj_id
        flag_over = 0
        flag_shift = 0
        flag_pinned = 0
        speed_calc = None

        if obj_id in prev:
            p_ts, p_lat, p_lon = prev[obj_id]
            dt = (ts - p_ts).total_seconds()
            if dt and dt > 0:
                dist = haversine_m(p_lat, p_lon, lat, lon)
                speed_calc = dist / dt * 3.6
                if speed_calc > MAX_V_KMH:
                    flag_over = 1
                if dist > DSHIFT_M:
                    flag_shift = 1
                # PINNED: координата стоит (dist<1м) и есть признаки плохого GNSS (диагностика)
                if dist < 1.0 and (flag_low_sat or flag_bad_hdop or flag_gps_invalid):
                    flag_pinned = 1

        # NO_FIX_IDLE: (0,0) и "похоже что стоял"
        # (важно: мы НЕ отправляем 0,0 автоматически в BAD_GNSS)
        # критерий "нет движения": нет скорости по CAN и нет скорости по БД
        is_no_movement = ((speedcan is None or speedcan <= 0.0) and (db_speed is None or db_speed <= 0.0))
        if is_zero and is_no_movement:
            cls = "NO_FIX_IDLE"
        else:
            # ЛОГИКА (db_valid как истина):
            # 1) PINNED (если рассчитали)
            # 2) REAL если db_valid=True
            # 3) BAD_GNSS если db_valid=False или None (если None → в UNKNOWN ниже)
            if flag_pinned:
                cls = "PINNED"
            else:
                if db_valid is True:
                    cls = "REAL"
                elif db_valid is False:
                    cls = "BAD_GNSS"
                else:
                    cls = "UNKNOWN"

        s[cls] += 1

        # CAN suspect:
        # если координаты показывают движение (speed_calc >= 5 км/ч),
        # а CAN скорость отсутствует/0 → подозрение на CAN.
        if speed_calc is not None and speed_calc >= CAN_SUSPECT_SPEED_KMH:
            if speedcan is None or speedcan <= 0.0:
                s["CAN_suspect"] += 1

        # интервалы проблем:
        # включаем в интервалы только проблемные точки: BAD_GNSS и PINNED
        # (NO_FIX_IDLE не считаем "интервалом глушения", это отдельный класс простоя без фиксации)
        tr = trackers.setdefault(obj_id, JamTracker())
        is_problem_for_interval = (cls in ("BAD_GNSS", "PINNED"))
        if is_problem_for_interval:
            tr.add(
                ts,
                sat_lt_4=flag_low_sat,
                gps_invalid=flag_gps_invalid,
                hdop_bad=flag_bad_hdop,
                outside=flag_outside,
                pinned=1 if cls == "PINNED" else 0,
                over=flag_over,
                shift=flag_shift,
                db_valid_false=1 if db_valid is False else 0,
            )
        else:
            row = tr.close()
            if row:
                intervals_rows.append((obj_id, row))
                s["Интервалы проблем"] += 1
                s["Длительность проблем, сек"] += row["Длительность, сек"]

        # prev update
        prev[obj_id] = (ts, lat, lon)

    # закрыть интервалы в конце
    for obj_id, tr in trackers.items():
        row = tr.close()
        if row:
            intervals_rows.append((obj_id, row))
            s = st(obj_id)
            s["Интервалы проблем"] += 1
            s["Длительность проблем, сек"] += row["Длительность, сек"]

    # ===== Excel write (not write_only to allow styles) =====
    wb = Workbook()
    # удалим дефолтный лист
    wb.remove(wb.active)

    ws_stats = wb.create_sheet("Статистика по БВ")
    ws_int = wb.create_sheet("Интервалы ухудшения GNSS")

    # headers stats
    headers_stats = [
        "ID БВ",
        "Госномер БВ",
        "Количество точек",
        "% Реальные (по db_valid)",
        "% Прибитые (PINNED)",
        "% Плохой GNSS (db_valid=false)",
        "% Нет фиксации / простой (0,0 без движения)",
        "% UNKNOWN (мусор)",
        "Доля точек с нулевыми координатами (0,0)",
        "Доля точек с подозрением на CAN",
        "Интервалы проблем",
        "Длительность проблем",
    ]
    ws_stats.append(headers_stats)

    # number formats
    fmt_percent = '0%'
    # Excel duration (hours can exceed 24): store as fraction of day, format with [h]
    fmt_duration = '[h]" ч "mm" мин"'

    def pct(n: int, d: int) -> float:
        return (n / d) if d else 0.0

    # write stats rows
    for obj_id in sorted(stats.keys()):
        s = stats[obj_id]
        denom = (s["REAL"] + s["PINNED"] + s["BAD_GNSS"] + s["NO_FIX_IDLE"] + s["UNKNOWN"]) or 1

        reg = obj_to_reg.get(obj_id, "")

        real_p = pct(s["REAL"], denom)
        pinned_p = pct(s["PINNED"], denom)
        bad_p = pct(s["BAD_GNSS"], denom)
        idle_p = pct(s["NO_FIX_IDLE"], denom)
        unk_p = pct(s["UNKNOWN"], denom)

        zero_p = pct(s["Нулевые координаты"], s["Всего точек"] or 1)
        can_p = pct(s["CAN_suspect"], s["Всего точек"] or 1)

        # длительность: секунды → доли суток
        dur_days = (s["Длительность проблем, сек"] / 86400.0) if s["Длительность проблем, сек"] else 0.0

        ws_stats.append([
            obj_id,
            reg,
            s["Всего точек"],
            real_p,
            pinned_p,
            bad_p,
            idle_p,
            unk_p,
            zero_p,
            can_p,
            s["Интервалы проблем"],
            dur_days,
        ])

    # format columns stats
    # find column indexes
    # 1 ID, 2 reg, 3 count, 4..10 percents, 11 intervals, 12 duration
    for row in ws_stats.iter_rows(min_row=2, min_col=4, max_col=10):
        for cell in row:
            cell.number_format = fmt_percent
    for cell in ws_stats["L"][1:]:  # duration col (L)
        cell.number_format = fmt_duration

    # headers intervals
    headers_int = [
        "ID БВ",
        "Госномер БВ",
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
        "db_valid = false",
    ]
    ws_int.append(headers_int)

    # sort intervals by obj_id then start
    intervals_rows.sort(key=lambda x: (x[0], x[1]["Начало интервала"]))

    for obj_id, row in intervals_rows:
        reg = obj_to_reg.get(obj_id, "")
        dur_days = (row["Длительность, сек"] / 86400.0) if row["Длительность, сек"] else 0.0
        ws_int.append([
            obj_id,
            reg,
            row["Начало интервала"],
            row["Конец интервала"],
            dur_days,
            row["Количество точек"],
            row["Мало спутников (<4)"],
            row["gps_valid ≠ 1"],
            row["Плохой HDOP (>=5)"],
            row["Вне РФ"],
            row["Прибитые координаты"],
            row["Превышение скорости"],
            row["Скачки >400м"],
            row["db_valid = false"],
        ])

    # format duration col in intervals (E)
    for cell in ws_int["E"][1:]:
        cell.number_format = fmt_duration

    # ===== styling =====
    style_header(ws_stats, 1)
    style_header(ws_int, 1)

    set_autofilter_and_freeze(ws_stats, 1)
    set_autofilter_and_freeze(ws_int, 1)

    # widths stats
    set_widths(ws_stats, {
        1: 10, 2: 14, 3: 16,
        4: 18, 5: 18, 6: 20, 7: 28, 8: 14,
        9: 28, 10: 24, 11: 18, 12: 18
    })

    # widths intervals
    set_widths(ws_int, {
        1: 10, 2: 14,
        3: 22, 4: 22, 5: 16, 6: 16,
        7: 18, 8: 14, 9: 18, 10: 10,
        11: 18, 12: 18, 13: 14, 14: 16
    })

    # conditional formatting on stats:
    # % Прибитые (col 5), % Плохой GNSS (col 6)
    apply_conditional_formatting_stats(ws_stats, col_real=4, col_pinned=5, col_bad=6)

    # align some columns
    for ws in (ws_stats, ws_int):
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(vertical="center")

    # save
    wb.save(out_xlsx)

    print(f"ГОТОВО: {out_xlsx}")
    print(f"Файлов обработано: {len(files)} | БВ: {len(stats)} | Интервалов: {len(intervals_rows)}")
    if args.objects:
        print(f"objects mapping: {'OK' if obj_to_reg else 'НЕ ЗАГРУЗИЛСЯ (проверь формат файла)'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
