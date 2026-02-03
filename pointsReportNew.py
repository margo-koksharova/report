#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
points_stats_intervals_external_sort_dbvalid_ru_styled.py

ОТЧЁТ ДЛЯ БОЛЬШИХ ДАМПОВ (2+ млн строк, перемешанный порядок):
Формирует XLSX с 2 листами:
- "Статистика по БВ"
- "Интервалы ухудшения GNSS"

КЛЮЧЕВАЯ ЛОГИКА (ближе к СД/C++):
- db_valid = "истина" для REAL vs плохие точки
- PINNED = подтип плохих: db_valid=false и координаты фактически "прибиты" (dist < 1м)
- BAD_GNSS = db_valid=false и не PINNED и не NO_FIX_IDLE
- NO_FIX_IDLE = (0,0) + нет движения (не считаем как BAD_GNSS)
- UNKNOWN = мусор (нет timestamp или нет координат или db_valid пустой)

GNSS-поля (sat/hdop/gps_valid) — только для "причин" интервалов (диагностики).

Запуск:
  python points_stats_intervals_external_sort_dbvalid_ru_styled.py report.xlsx *.tsv

Опционально (подтянуть госномер по obj_id из дампа objects.txt):
  python points_stats_intervals_external_sort_dbvalid_ru_styled.py report.xlsx *.tsv --objects objects.txt
"""

from __future__ import annotations

import json
import math
import os
import sys
import heapq
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Optional, Tuple, List, Iterator

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter


# =========================
# Пороги (можно менять)
# =========================
MAX_V_KMH = 120.0
SAT_MIN = 4
BAD_HDOP = 5.0
DSHIFT_M = 400.0
GAP_SEC = 120.0

MIN_INTERVAL_POINTS = 6
MIN_INTERVAL_SEC = 60

# Для PINNED: "прибитые" координаты
PINNED_DIST_M = 1.0

# Для детекта движения (NO_FIX_IDLE / CAN suspect)
MOVE_SPEED_KMH_DB = 1.0       # по speed из БД
MOVE_SPEED_KMH_GPS = 1.0      # по geoposition.speed
MOVE_SPEED_KMH_CALC = 5.0     # по dist/dt (чтобы отсечь шум)

# РФ (грубо; диагностика)
RF_LAT_MIN = 41.0
RF_LAT_MAX = 82.5
RF_LON_MIN_E = 19.0
RF_LON_MAX_E = 180.0
RF_LON_MIN_W = -180.0
RF_LON_MAX_W = -160.0

# Размер чанка для внешней сортировки
CHUNK_LINES = 250_000


# =========================
# Helpers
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
    """Postgres COPY boolean: t/f or NULL"""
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
    """
    Ожидаем COPY с 20 колонками:
    (point_id, block_data, calculated, coordinate, obj_id, time_write_server, timestamp, speed, direction,
     semitrailer_id, altitude, flight_id, valid, after_evaluate, speedcan, engturncan, runcan,
     first_geozone_id, satellitecount, fuelcan)
    """
    line = line.rstrip("\r\n")
    if not line or line.startswith("COPY ") or line == r"\.":
        return None
    cols = line.split("\t")
    if len(cols) < 20:
        return None
    return cols[:20]


def excel_duration_from_seconds(sec: int) -> float:
    """Excel duration is fraction of a day."""
    if sec <= 0:
        return 0.0
    return sec / 86400.0


def autoset_widths(ws, min_w=10, max_w=55):
    """Ширины по заголовкам (аккуратно, без прохода по всем строкам)."""
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header is None:
            w = min_w
        else:
            w = max(min_w, min(max_w, len(str(header)) + 2))
        ws.column_dimensions[get_column_letter(col)].width = w


# =========================
# Objects mapping (obj_id -> госномер)
# =========================
def load_objects_reg_numbers(objects_path: Path) -> Dict[int, str]:
    """
    Парсим дамп objects.txt (Postgres COPY public.objects (..., reg_number, ..., id, ...)).
    Берем:
      id (целевой obj_id) -> reg_number (если пусто, fallback на name)
    """
    mapping: Dict[int, str] = {}
    if not objects_path.exists():
        return mapping

    in_copy = False
    with objects_path.open("r", encoding="utf-8", errors="replace") as f:
        for line in f:
            line = line.rstrip("\n")
            if not in_copy:
                if line.startswith("COPY public.objects"):
                    in_copy = True
                continue
            if line == r"\.":
                break
            if not line:
                continue

            cols = line.split("\t")
            # Индексы по COPY-списку:
            # 0 imei
            # 1 name
            # ...
            # 10 reg_number
            # 18 id
            if len(cols) < 19:
                continue

            reg = cols[10].strip() if cols[10] != r"\N" else ""
            name = cols[1].strip() if cols[1] != r"\N" else ""
            obj_id = safe_int(cols[18])

            if obj_id is None:
                continue
            value = reg or name
            if value:
                mapping[obj_id] = value
    return mapping


# =========================
# Интервалы ухудшения GNSS
# =========================
class JamTracker:
    """
    Интервал = подряд идущие "плохие" точки (PINNED или BAD_GNSS),
    с порогом MIN_INTERVAL_POINTS и MIN_INTERVAL_SEC.
    """

    def __init__(self) -> None:
        self.active = False
        self.start: Optional[datetime] = None
        self.end: Optional[datetime] = None
        self.points = 0

        # причины (диагностика)
        self.c_sat_lt_4 = 0
        self.c_hdop_bad = 0
        self.c_outside = 0
        self.c_pinned = 0
        self.c_over = 0
        self.c_shift = 0

    def add(self, ts: datetime,
            sat_lt_4: int, hdop_bad: int, outside: int,
            pinned: int, over: int, shift: int) -> None:

        if not self.active:
            self.active = True
            self.start = ts
            self.end = ts
            self.points = 1
        else:
            self.end = ts
            self.points += 1

        self.c_sat_lt_4 += sat_lt_4
        self.c_hdop_bad += hdop_bad
        self.c_outside += outside
        self.c_pinned += pinned
        self.c_over += over
        self.c_shift += shift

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
                "Точек с <4 спутниками": self.c_sat_lt_4,
                "Точек с плохим HDOP": self.c_hdop_bad,
                "Точек вне РФ": self.c_outside,
                "Прибитые координаты": self.c_pinned,
                "Превышение скорости": self.c_over,
                "Скачки координат >400м": self.c_shift,
            }

        self._reset()
        return row

    def _reset(self) -> None:
        self.active = False
        self.start = None
        self.end = None
        self.points = 0
        self.c_sat_lt_4 = 0
        self.c_hdop_bad = 0
        self.c_outside = 0
        self.c_pinned = 0
        self.c_over = 0
        self.c_shift = 0


# =========================
# External sort: (obj_id, timestamp) for mixed dumps
# =========================
def _sort_key(obj_id: int, ts: Optional[datetime], seq: int) -> Tuple[int, int, int, int, int, int, int]:
    """
    Делаем ключ сортировки, который безопасно сериализуется в текст:
    obj_id, (ts parts or 0), seq
    ts=None => ставим в самый конец по времени (9999...), чтобы "UNKNOWN" не ломал prev.
    """
    if ts is None:
        # очень "поздно"
        return (obj_id, 9999, 12, 31, 23, 59, 59, seq)
    return (obj_id, ts.year, ts.month, ts.day, ts.hour, ts.minute, ts.second, seq)


def external_sort_tsv(files: List[Path]) -> Iterator[str]:
    """
    Возвращает итератор строк исходного COPY (20 колонок), но отсортированных по (obj_id, timestamp).
    Реализация:
      - режем на чанки
      - сортируем в памяти
      - пишем временные файлы
      - потом k-way merge через heapq
    """
    temp_dir = Path(tempfile.mkdtemp(prefix="points_sort_"))
    chunk_paths: List[Path] = []
    seq = 0

    try:
        # 1) chunking
        buf: List[Tuple[Tuple[int, int, int, int, int, int, int, int], str]] = []
        for fp in files:
            with fp.open("r", encoding="utf-8", errors="replace", newline="") as fin:
                for line in fin:
                    cols = parse_copy_raw20(line)
                    if cols is None:
                        continue

                    obj_id = safe_int(none_if_pg_null(cols[4]))
                    ts = parse_ts(none_if_pg_null(cols[6]))
                    if obj_id is None:
                        continue

                    key = _sort_key(obj_id, ts, seq)
                    seq += 1
                    # сохраняем оригинальную строку (tab-separated 20 cols)
                    buf.append((key, "\t".join(cols)))

                    if len(buf) >= CHUNK_LINES:
                        buf.sort(key=lambda x: x[0])
                        chunk_path = temp_dir / f"chunk_{len(chunk_paths):04d}.txt"
                        with chunk_path.open("w", encoding="utf-8", newline="\n") as w:
                            for k, row in buf:
                                # пишем ключ + row
                                w.write(",".join(map(str, k)) + "\t" + row + "\n")
                        chunk_paths.append(chunk_path)
                        buf.clear()

        if buf:
            buf.sort(key=lambda x: x[0])
            chunk_path = temp_dir / f"chunk_{len(chunk_paths):04d}.txt"
            with chunk_path.open("w", encoding="utf-8", newline="\n") as w:
                for k, row in buf:
                    w.write(",".join(map(str, k)) + "\t" + row + "\n")
            chunk_paths.append(chunk_path)
            buf.clear()

        # 2) merge
        def read_chunk(path: Path):
            f = path.open("r", encoding="utf-8", errors="replace")
            return f

        files_open = [read_chunk(p) for p in chunk_paths]
        heap: List[Tuple[Tuple[int, ...], int, str]] = []

        def parse_chunk_line(s: str) -> Tuple[Tuple[int, ...], str]:
            s = s.rstrip("\n")
            k_str, row = s.split("\t", 1)
            key = tuple(int(x) for x in k_str.split(","))
            return key, row

        for i, f in enumerate(files_open):
            first = f.readline()
            if first:
                k, row = parse_chunk_line(first)
                heap.append((k, i, row))
        heapq.heapify(heap)

        while heap:
            k, i, row = heapq.heappop(heap)
            yield row  # это уже "20 колонок, табами"
            nxt = files_open[i].readline()
            if nxt:
                nk, nrow = parse_chunk_line(nxt)
                heapq.heappush(heap, (nk, i, nrow))

        for f in files_open:
            f.close()

    finally:
        # чистим временные файлы
        try:
            for p in chunk_paths:
                p.unlink(missing_ok=True)
            # удаляем папку
            for p in temp_dir.iterdir():
                p.unlink(missing_ok=True)
            temp_dir.rmdir()
        except Exception:
            pass


# =========================
# MAIN
# =========================
def main() -> int:
    if len(sys.argv) < 3:
        print("Использование: python script.py report.xlsx *.tsv [--objects objects.txt]", file=sys.stderr)
        return 2

    out_xlsx = Path(sys.argv[1])

    # args
    args = sys.argv[2:]
    objects_path: Optional[Path] = None
    if "--objects" in args:
        idx = args.index("--objects")
        if idx + 1 < len(args):
            objects_path = Path(args[idx + 1])
            # удалим из списка
            del args[idx:idx + 2]

    # Windows-safe glob
    tsv_files: List[Path] = []
    for a in args:
        if any(ch in a for ch in ["*", "?", "["]):
            tsv_files.extend(sorted(Path(".").glob(a)))
        else:
            tsv_files.append(Path(a))
    tsv_files = [p for p in tsv_files if p.exists()]

    if not tsv_files:
        print("Нет входных файлов TSV", file=sys.stderr)
        return 2

    # mapping id->госномер
    reg_map: Dict[int, str] = {}
    if objects_path:
        reg_map = load_objects_reg_numbers(objects_path)

    # stats per obj
    stats: Dict[int, Dict[str, int]] = {}
    # prev per obj (для pinned/скорости/скачков)
    prev: Dict[int, Tuple[datetime, float, float]] = {}
    # jam tracker per obj
    trackers: Dict[int, JamTracker] = {}

    # intervals rows (может быть много, но обычно меньше, чем "точки")
    intervals_rows: List[Tuple[int, Dict[str, Any]]] = []

    def st(obj: int) -> Dict[str, int]:
        if obj not in stats:
            stats[obj] = {
                "Всего точек": 0,
                "REAL": 0,
                "PINNED": 0,
                "BAD_GNSS": 0,
                "NO_FIX_IDLE": 0,
                "UNKNOWN": 0,
                "Нулевые (0,0)": 0,
                "CAN_SUSPECT": 0,
                "Интервалы проблем": 0,
                "Длительность проблем, сек": 0,
            }
        return stats[obj]

    # ===== STREAM THROUGH SORTED ROWS =====
    for row20 in external_sort_tsv(tsv_files):
        cols = row20.split("\t")
        if len(cols) < 20:
            continue

        obj_id = safe_int(none_if_pg_null(cols[4]))
        if obj_id is None:
            continue
        s = st(obj_id)
        s["Всего точек"] += 1

        ts = parse_ts(none_if_pg_null(cols[6]))
        db_speed = safe_float(none_if_pg_null(cols[7]))
        db_valid = safe_bool_pg(none_if_pg_null(cols[12]))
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
        gps_speed = safe_float(get_nested(j, "geoposition.speed"))

        # UNKNOWN: нет времени или координат или db_valid пустой
        if ts is None or lat is None or lon is None or db_valid is None:
            s["UNKNOWN"] += 1
            # закрываем интервал, если был
            tr = trackers.setdefault(obj_id, JamTracker())
            closed = tr.close()
            if closed:
                intervals_rows.append((obj_id, closed))
                s["Интервалы проблем"] += 1
                s["Длительность проблем, сек"] += closed["Длительность, сек"]
            continue

        # 0,0
        is_zero = (abs(lat) < 1e-12 and abs(lon) < 1e-12)
        if is_zero:
            s["Нулевые (0,0)"] += 1

        # считаем dt/dist/speed_calc для диагностики движения/скачков/over и pinned
        dt_sec: Optional[float] = None
        dist_m: Optional[float] = None
        speed_calc: Optional[float] = None
        flag_shift = 0
        flag_over = 0
        flag_pinned = 0

        if obj_id in prev:
            p_ts, p_lat, p_lon = prev[obj_id]
            dt = (ts - p_ts).total_seconds()
            if dt and dt > 0:
                dt_sec = dt
                dist_m = haversine_m(p_lat, p_lon, lat, lon)
                speed_calc = (dist_m / dt) * 3.6
                if dist_m > DSHIFT_M:
                    flag_shift = 1
                if (speed_calc and speed_calc > MAX_V_KMH) or (db_speed and db_speed > MAX_V_KMH):
                    flag_over = 1

                # PINNED (по СД-логике ближе): db_valid=false + почти нет изменения координат
                if (db_valid is False) and (not is_zero) and (dist_m < PINNED_DIST_M):
                    flag_pinned = 1

        # движение есть?
        moved = False
        if (db_speed is not None and db_speed > MOVE_SPEED_KMH_DB):
            moved = True
        if (gps_speed is not None and gps_speed > MOVE_SPEED_KMH_GPS):
            moved = True
        if (speed_calc is not None and speed_calc > MOVE_SPEED_KMH_CALC):
            moved = True

        # NO_FIX_IDLE: (0,0) и при этом "не движется" по любым доступным признакам
        if is_zero and (not moved):
            cls = "NO_FIX_IDLE"
        else:
            # базовая истина по СД:
            # db_valid=true -> REAL
            # db_valid=false -> плохие (PINNED или BAD_GNSS)
            if db_valid is True:
                cls = "REAL"
            else:
                if flag_pinned:
                    cls = "PINNED"
                else:
                    cls = "BAD_GNSS"

        s[cls] += 1

        # CAN_SUSPECT: есть движение (по БД/GPS/расчёту), но CAN скорости нет/нулевая
        if moved and (speedcan is None or speedcan <= 0.0):
            s["CAN_SUSPECT"] += 1

        # причины интервалов (диагностика)
        flag_low_sat = 1 if (gps_sat is not None and gps_sat < SAT_MIN) else 0
        flag_bad_hdop = 1 if (gps_hdop is not None and gps_hdop >= BAD_HDOP) else 0
        flag_outside = 0 if in_russia(lat, lon) else 1

        # интервалы: только реальные "проблемные" классы СД
        is_problem = (cls == "PINNED" or cls == "BAD_GNSS")

        tr = trackers.setdefault(obj_id, JamTracker())
        if is_problem:
            tr.add(
                ts,
                sat_lt_4=flag_low_sat,
                hdop_bad=flag_bad_hdop,
                outside=flag_outside,
                pinned=1 if cls == "PINNED" else 0,
                over=flag_over,
                shift=flag_shift,
            )
        else:
            closed = tr.close()
            if closed:
                intervals_rows.append((obj_id, closed))
                s["Интервалы проблем"] += 1
                s["Длительность проблем, сек"] += closed["Длительность, сек"]

        # обновляем prev (важно: и для плохих тоже — в дампе СД координаты могут быть "подменные")
        prev[obj_id] = (ts, lat, lon)

    # закрыть оставшиеся интервалы
    for obj_id, tr in trackers.items():
        closed = tr.close()
        if closed:
            intervals_rows.append((obj_id, closed))
            s = st(obj_id)
            s["Интервалы проблем"] += 1
            s["Длительность проблем, сек"] += closed["Длительность, сек"]

    # =========================
    # WRITE XLSX (styled)
    # =========================
    wb = Workbook()
    ws_stats = wb.active
    ws_stats.title = "Статистика по БВ"
    ws_int = wb.create_sheet("Интервалы ухудшения GNSS")

    # styles
    header_fill = PatternFill("solid", fgColor="C0C0C0") # заголовки
    header_font = Font(color="000000", bold=True)
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    warn_fill = PatternFill("solid", fgColor="FFD6D6")  # если % REAL < 70

    # ---------- STATS HEADER ----------
    stats_headers = [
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
    ws_stats.append(stats_headers)

    # style header row
    for c in range(1, len(stats_headers) + 1):
        cell = ws_stats.cell(row=1, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align

    ws_stats.freeze_panes = "A2"
    ws_stats.auto_filter.ref = f"A1:{get_column_letter(len(stats_headers))}1"

    # number formats
    percent_fmt = "0%"
    duration_fmt = '[h] "ч" mm "мин"'

    # ---------- STATS ROWS ----------
    for obj_id in sorted(stats.keys()):
        s = stats[obj_id]
        denom = (s["REAL"] + s["PINNED"] + s["BAD_GNSS"] + s["NO_FIX_IDLE"] + s["UNKNOWN"]) or 1

        p_real = s["REAL"] / denom
        p_pinned = s["PINNED"] / denom
        p_bad = s["BAD_GNSS"] / denom
        p_nofix = s["NO_FIX_IDLE"] / denom
        p_unknown = s["UNKNOWN"] / denom
        p_zero = s["Нулевые (0,0)"] / denom
        p_can = s["CAN_SUSPECT"] / denom

        reg = reg_map.get(obj_id, "")

        ws_stats.append([
            obj_id,
            reg,
            s["Всего точек"],
            p_real,
            p_pinned,
            p_bad,
            p_nofix,
            p_unknown,
            p_zero,
            p_can,
            s["Интервалы проблем"],
            excel_duration_from_seconds(s["Длительность проблем, сек"]),
        ])

        r = ws_stats.max_row
        # формат процентов
        for col in [4, 5, 6, 7, 8, 9, 10]:
            ws_stats.cell(row=r, column=col).number_format = percent_fmt
        # длительность
        ws_stats.cell(row=r, column=12).number_format = duration_fmt

        # подсветка строки если % реальных < 70%
        if p_real < 0.70:
            for col in range(1, len(stats_headers) + 1):
                ws_stats.cell(row=r, column=col).fill = warn_fill

    autoset_widths(ws_stats, min_w=12, max_w=60)

    # ---------- INTERVALS HEADER ----------
    int_headers = [
        "ID БВ",
        "Госномер БВ",
        "Начало интервала",
        "Конец интервала",
        "Длительность",
        "Количество точек",
        "Точек с <4 спутниками",
        "Точек с плохим HDOP",
        "Точек вне РФ",
        "Прибитые координаты",
        "Превышение скорости",
        "Скачки координат >400м",
    ]
    ws_int.append(int_headers)

    for c in range(1, len(int_headers) + 1):
        cell = ws_int.cell(row=1, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align

    ws_int.freeze_panes = "A2"
    ws_int.auto_filter.ref = f"A1:{get_column_letter(len(int_headers))}1"

    # интервалы сортируем: сначала obj_id, потом start
    intervals_rows.sort(key=lambda x: (x[0], x[1]["Начало интервала"]))

    for obj_id, row in intervals_rows:
        reg = reg_map.get(obj_id, "")
        ws_int.append([
            obj_id,
            reg,
            row["Начало интервала"],
            row["Конец интервала"],
            excel_duration_from_seconds(row["Длительность, сек"]),
            row["Количество точек"],
            row["Точек с <4 спутниками"],
            row["Точек с плохим HDOP"],
            row["Точек вне РФ"],
            row["Прибитые координаты"],
            row["Превышение скорости"],
            row["Скачки координат >400м"],
        ])
        rr = ws_int.max_row
        ws_int.cell(row=rr, column=5).number_format = duration_fmt

    autoset_widths(ws_int, min_w=12, max_w=60)

    wb.save(out_xlsx)
    print(f"ГОТОВО: {out_xlsx}")
    print(f"Файлов: {len(tsv_files)} | БВ: {len(stats)} | Интервалов: {len(intervals_rows)}")
    if objects_path:
        print(f"Госномера: загружено {len(reg_map)} записей из {objects_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
