#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
points_stats_intervals_with_flights_dbvalid_ru.py

Большой отчёт (миллионы строк, данные могут быть вперемешку) -> XLSX с 2 листами:
- "Статистика по БВ"
- "Интервалы ухудшения GNSS"

Поддерживает несколько TSV входов.

ЛОГИКА КЛАССОВ НЕ МЕНЯЕТСЯ (как в твоём текущем отчёте):
- REAL        если db_valid = true
- BAD_GNSS    если db_valid = false и не PINNED/NO_FIX_IDLE
- PINNED      если db_valid = false, ΔS<1м и (sat<4 или hdop>=5 или gps_valid!=1)
- NO_FIX_IDLE если (0,0) и нет движения (скорость по лучшему источнику <= 3 км/ч)
- UNKNOWN     если нет времени или координат

Добавление рейсов (опционально):
- принимает xlsx из смежной системы (например "Рейсы 14_01.xlsx")
- связывает рейсы с БВ по госномеру тягача (колонка "Тягач", обычно "#А123ВС77")
- в отчёт добавляет метрики "в рейсе/вне рейса" и пометки интервалов "В рейсе"

Требования:
  pip install openpyxl

Запуск:
  python points_stats_intervals_with_flights_dbvalid_ru.py report.xlsx *.tsv
  python points_stats_intervals_with_flights_dbvalid_ru.py report.xlsx *.tsv --objects objects.txt
  python points_stats_intervals_with_flights_dbvalid_ru.py report.xlsx *.tsv --flights "Рейсы 14_01.xlsx"
  python points_stats_intervals_with_flights_dbvalid_ru.py report.xlsx *.tsv --objects objects.txt --flights "Рейсы 14_01.xlsx" --shift-hours 12
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import sqlite3
import sys
import tempfile
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, Optional, Tuple, List

from openpyxl import Workbook, load_workbook


# =========================
# Пороги (как в текущей логике)
# =========================
MAX_V_KMH = 120.0
SAT_MIN = 4
BAD_HDOP = 5.0
DSHIFT_M = 400.0

MIN_INTERVAL_POINTS = 6
MIN_INTERVAL_SEC = 60

MOVE_SPEED_KMH = 3.0  # "движется", если лучшая скорость > 3 км/ч

# РФ (грубо; только для диагностики)
RF_LAT_MIN = 41.0
RF_LAT_MAX = 82.5
RF_LON_MIN_E = 19.0
RF_LON_MAX_E = 180.0
RF_LON_MIN_W = -180.0
RF_LON_MAX_W = -160.0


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


def safe_bool_pg_to_int(x: Optional[str]) -> Optional[int]:
    """'t'->1, 'f'->0, None->None"""
    if x is None:
        return None
    s = x.strip().lower()
    if s == "t":
        return 1
    if s == "f":
        return 0
    return None


def parse_ts_to_epoch(s: Optional[str]) -> Optional[float]:
    if not s:
        return None
    s = s.strip()
    try:
        dt = datetime.fromisoformat(s)
        return dt.timestamp()
    except Exception:
        return None


def parse_dt_mixed(v: Any) -> Optional[datetime]:
    """
    Парсит дату/время из xlsx (может прийти как datetime или как строка "14.01.2026 4:00:00")
    """
    if v is None:
        return None
    if isinstance(v, datetime):
        return v
    s = str(v).strip()
    if not s:
        return None

    # Частый формат: "14.01.2026 4:00:00"
    for fmt in ("%d.%m.%Y %H:%M:%S", "%d.%m.%Y %H:%M", "%d.%m.%Y"):
        try:
            return datetime.strptime(s, fmt)
        except Exception:
            pass

    # ISO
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


def choose_best_speed_kmh(speedcan: Optional[float],
                          db_speed: Optional[float],
                          gps_speed: Optional[float],
                          speed_calc: Optional[float]) -> Tuple[Optional[float], str]:
    if speedcan is not None:
        return speedcan, "CAN"
    if db_speed is not None:
        return db_speed, "DB"
    if gps_speed is not None:
        return gps_speed, "GPS"
    if speed_calc is not None:
        return speed_calc, "CALC"
    return None, "NONE"


def parse_copy_raw20(line: str) -> Optional[list[str]]:
    line = line.rstrip("\r\n")
    if not line or line.startswith("COPY ") or line == r"\.":
        return None

    cols = line.split("\t")
    if len(cols) >= 20:
        return cols[:20]

    cols2 = line.split(maxsplit=19)
    if len(cols2) >= 20:
        return cols2[:20]

    return None


def expand_inputs(args: List[str]) -> List[Path]:
    files: List[Path] = []
    for a in args:
        if any(ch in a for ch in ["*", "?", "["]):
            files.extend(sorted(Path(".").glob(a)))
        else:
            files.append(Path(a))
    return [p for p in files if p.exists()]


def epoch_to_dt_str(epoch: float) -> str:
    return datetime.fromtimestamp(epoch).strftime("%Y-%m-%d %H:%M:%S")


def normalize_reg(s: Any) -> str:
    """
    Приводим госномер к сопоставимому виду:
    "#Х912ВО154" -> "Х912ВО154"
    """
    if s is None:
        return ""
    t = str(s).strip()
    if not t:
        return ""
    if t.startswith("#"):
        t = t[1:]
    return t.strip()


# =========================
# objects.txt -> obj_id -> reg_number (опционально)
# =========================
def load_objid_to_regnum(objects_path: Path) -> Dict[int, str]:
    """
    Парсим objects.txt (pg_dump), ищем COPY public.objects (... reg_number ... id ...) FROM stdin;
    Индексы в вашем файле обычно: reg_number=10, id=18
    """
    mapping: Dict[int, str] = {}
    in_copy = False
    REG_IDX = 10
    ID_IDX = 18

    with objects_path.open("r", encoding="utf-8", errors="replace") as f:
        for line in f:
            line = line.rstrip("\n")

            if not in_copy:
                if line.startswith("COPY public.objects") and "reg_number" in line and " id" in line:
                    in_copy = True
                continue

            if line == r"\.":
                break
            if not line or line.startswith("--"):
                continue

            cols = line.split("\t")
            if len(cols) <= max(REG_IDX, ID_IDX):
                continue

            reg = normalize_reg(cols[REG_IDX])
            obj_id = safe_int(cols[ID_IDX])
            if obj_id is None:
                continue
            mapping[obj_id] = reg

    return mapping


# =========================
# Flights xlsx -> reg -> list[(start_epoch,end_epoch,region,number,status)]
# =========================
def load_flights_xlsx(flights_path: Path, shift_hours: float) -> Dict[str, List[Tuple[float, float, str, str, str]]]:
    """
    Читает "Рейсы 14_01.xlsx" (как у тебя), где заголовки на 4-й строке:
      ПометкаУдаления, Номер, Дата, Проведен, Статус, Тягач, Прицеп, Водитель, Регион, ДатаНачалаСмены

    В файле нет явного конца рейса, поэтому:
      start = ДатаНачалаСмены (если есть) иначе Дата
      end = start + shift_hours
    """
    flights: Dict[str, List[Tuple[float, float, str, str, str]]] = {}

    wb = load_workbook(flights_path, read_only=False, data_only=True)
    ws = wb.active

    # заголовок обычно на 4-й строке
    header_row = None
    header = None
    for r in range(1, 30):
        row = [c.value for c in next(ws.iter_rows(min_row=r, max_row=r))]
        if row and any(v == "Тягач" for v in row):
            header_row = r
            header = row
            break

    if header_row is None or header is None:
        raise RuntimeError("Не нашёл строку заголовков (где есть колонка 'Тягач')")

    idx = {str(name).strip(): i for i, name in enumerate(header) if name is not None}

    need_cols = ["Тягач", "ДатаНачалаСмены", "Дата", "Номер", "Статус", "Проведен", "ПометкаУдаления", "Регион"]
    for col in ["Тягач", "Дата"]:
        if col not in idx:
            raise RuntimeError(f"В файле рейсов нет колонки '{col}'")

    shift_delta = timedelta(hours=float(shift_hours))

    # читаем строки
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if not row or all(v is None for v in row):
            continue

        # фильтр удалённых/непроведённых (мягкий)
        mark_del = str(row[idx.get("ПометкаУдаления", -1)]).strip() if idx.get("ПометкаУдаления", -1) >= 0 else ""
        proveden = str(row[idx.get("Проведен", -1)]).strip() if idx.get("Проведен", -1) >= 0 else ""

        if mark_del.lower() in ("да", "истина", "true"):
            continue
        if proveden and proveden.lower() not in ("да", "истина", "true"):
            # если поле есть и явно не "Да" — пропускаем
            continue

        truck = normalize_reg(row[idx["Тягач"]])
        if not truck:
            continue

        start_dt = None
        if "ДатаНачалаСмены" in idx:
            start_dt = parse_dt_mixed(row[idx["ДатаНачалаСмены"]])
        if start_dt is None:
            start_dt = parse_dt_mixed(row[idx["Дата"]])

        if start_dt is None:
            continue

        end_dt = start_dt + shift_delta

        number = str(row[idx.get("Номер", -1)]).strip() if idx.get("Номер", -1) >= 0 and row[idx.get("Номер", -1)] is not None else ""
        status = str(row[idx.get("Статус", -1)]).strip() if idx.get("Статус", -1) >= 0 and row[idx.get("Статус", -1)] is not None else ""
        region = str(row[idx.get("Регион", -1)]).strip() if idx.get("Регион", -1) >= 0 and row[idx.get("Регион", -1)] is not None else ""

        flights.setdefault(truck, []).append((start_dt.timestamp(), end_dt.timestamp(), region, number, status))

    # сортируем интервалы по времени
    for k in flights:
        flights[k].sort(key=lambda x: x[0])

    return flights


def in_any_flight(ts_epoch: float, flight_list: List[Tuple[float, float, str, str, str]], ptr: int) -> Tuple[bool, int]:
    """
    Быстрая проверка "ts попадает в любой рейс" при отсортированном flight_list.
    Возвращает (in_flight, new_ptr), где ptr — текущий указатель по списку рейсов.
    """
    n = len(flight_list)
    i = ptr
    while i < n and flight_list[i][1] < ts_epoch:
        i += 1
    if i < n:
        s, e, *_ = flight_list[i]
        if s <= ts_epoch <= e:
            return True, i
    return False, i


def interval_overlaps_flight(a_start: float, a_end: float, flight_list: List[Tuple[float, float, str, str, str]]) -> Tuple[bool, str, str]:
    """
    Проверка пересечения интервала с любым рейсом. Возвращает:
    (True/False, region, flight_number) — берём первый пересёкшийся рейс.
    """
    for s, e, region, number, _status in flight_list:
        if a_end < s:
            return False, "", ""
        if a_start <= e and a_end >= s:
            return True, region, number
    return False, "", ""


# =========================
# Интервалы (jamming)
# =========================
class JamTracker:
    def __init__(self) -> None:
        self.active = False
        self.start_epoch: Optional[float] = None
        self.end_epoch: Optional[float] = None
        self.points = 0

        self.c_sat_lt_4 = 0
        self.c_gps_invalid = 0
        self.c_hdop_bad = 0
        self.c_outside = 0
        self.c_zero = 0
        self.c_can_suspect = 0
        self.c_pinned = 0
        self.c_over = 0
        self.c_shift = 0

    def add(self, ts_epoch: float,
            sat_lt_4: int, gps_invalid: int, hdop_bad: int,
            outside: int, zero_coords: int, can_suspect: int,
            pinned: int, over: int, shift: int) -> None:

        if not self.active:
            self.active = True
            self.start_epoch = ts_epoch
            self.end_epoch = ts_epoch
            self.points = 1
        else:
            self.end_epoch = ts_epoch
            self.points += 1

        self.c_sat_lt_4 += sat_lt_4
        self.c_gps_invalid += gps_invalid
        self.c_hdop_bad += hdop_bad
        self.c_outside += outside
        self.c_zero += zero_coords
        self.c_can_suspect += can_suspect
        self.c_pinned += pinned
        self.c_over += over
        self.c_shift += shift

    def close(self) -> Optional[dict]:
        if not self.active or self.start_epoch is None or self.end_epoch is None:
            self._reset()
            return None

        dur = int(self.end_epoch - self.start_epoch)
        pts = self.points

        row = None
        if pts >= MIN_INTERVAL_POINTS and dur >= MIN_INTERVAL_SEC:
            row = {
                "start_epoch": self.start_epoch,
                "end_epoch": self.end_epoch,
                "duration_sec": dur,
                "points": pts,
                "sat_lt_4": self.c_sat_lt_4,
                "gps_invalid": self.c_gps_invalid,
                "hdop_bad": self.c_hdop_bad,
                "outside": self.c_outside,
                "zero": self.c_zero,
                "can_suspect": self.c_can_suspect,
                "pinned": self.c_pinned,
                "over": self.c_over,
                "shift": self.c_shift,
            }

        self._reset()
        return row

    def _reset(self) -> None:
        self.active = False
        self.start_epoch = None
        self.end_epoch = None
        self.points = 0

        self.c_sat_lt_4 = 0
        self.c_gps_invalid = 0
        self.c_hdop_bad = 0
        self.c_outside = 0
        self.c_zero = 0
        self.c_can_suspect = 0
        self.c_pinned = 0
        self.c_over = 0
        self.c_shift = 0


# =========================
# MAIN
# =========================
def main() -> int:
    parser = argparse.ArgumentParser(description="Отчёт GNSS (2 листа) + рейсы (опционально)")
    parser.add_argument("output_xlsx", type=str, help="Путь к выходному XLSX")
    parser.add_argument("inputs", nargs="+", help="TSV/дампы (можно *.tsv)")
    parser.add_argument("--objects", type=str, default="objects.txt", help="objects.txt для госномеров (опц.)")
    parser.add_argument("--flights", type=str, default="", help="xlsx с рейсами (опц.)")
    parser.add_argument("--shift-hours", type=float, default=12.0, help="Длительность смены/рейса в часах (если в рейсах нет конца)")
    args = parser.parse_args()

    out_xlsx = Path(args.output_xlsx)
    input_files = expand_inputs(args.inputs)
    if not input_files:
        print("Нет входных файлов", file=sys.stderr)
        return 2

    # obj_id -> reg
    obj_to_reg: Dict[int, str] = {}
    objects_path = Path(args.objects)
    if objects_path.exists():
        try:
            obj_to_reg = load_objid_to_regnum(objects_path)
            print(f"objects loaded: {len(obj_to_reg)}")
        except Exception as e:
            print(f"WARNING: objects.txt не прочитан: {e}", file=sys.stderr)

    # reg -> рейсы
    flights_by_reg: Dict[str, List[Tuple[float, float, str, str, str]]] = {}
    if args.flights:
        flights_path = Path(args.flights)
        if not flights_path.exists():
            print(f"WARNING: flights file not found: {flights_path}", file=sys.stderr)
        else:
            flights_by_reg = load_flights_xlsx(flights_path, shift_hours=args.shift_hours)
            print(f"flights loaded: {sum(len(v) for v in flights_by_reg.values())} рейсов | уникальных тягачей: {len(flights_by_reg)}")

    # temp
    temp_dir = Path(tempfile.mkdtemp(prefix="gps_report_"))
    sqlite_path = temp_dir / "points_tmp.sqlite"
    intervals_tsv_path = temp_dir / "intervals_tmp.tsv"
    print(f"Temp dir: {temp_dir}")

    # ---------- 1) Load into SQLite ----------
    con = sqlite3.connect(str(sqlite_path))
    con.execute("PRAGMA journal_mode=WAL;")
    con.execute("PRAGMA synchronous=OFF;")
    con.execute("PRAGMA temp_store=FILE;")
    con.execute("PRAGMA cache_size=-200000;")

    con.execute("""
        CREATE TABLE points_min (
            obj_id INTEGER,
            ts_epoch REAL,
            lat REAL,
            lon REAL,
            gps_sat INTEGER,
            gps_hdop REAL,
            gps_valid INTEGER,
            gps_speed REAL,
            db_valid INTEGER,
            db_speed REAL,
            speedcan REAL
        );
    """)
    con.commit()

    insert_sql = """
        INSERT INTO points_min
        (obj_id, ts_epoch, lat, lon, gps_sat, gps_hdop, gps_valid, gps_speed, db_valid, db_speed, speedcan)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """

    batch = []
    BATCH_SIZE = 5000
    loaded_rows = 0

    print("Loading TSV into SQLite (streaming)...")
    for dump_path in input_files:
        print(f"  reading: {dump_path}")
        with dump_path.open("r", encoding="utf-8", errors="replace", newline="") as fin:
            for line in fin:
                cols = parse_copy_raw20(line)
                if cols is None:
                    continue

                obj_id = safe_int(none_if_pg_null(cols[4]))
                if obj_id is None:
                    continue

                ts_epoch = parse_ts_to_epoch(none_if_pg_null(cols[6]))  # timestamp
                db_speed = safe_float(none_if_pg_null(cols[7]))
                db_valid = safe_bool_pg_to_int(none_if_pg_null(cols[12]))
                speedcan = safe_float(none_if_pg_null(cols[14]))

                block_raw = cols[1]
                lat = lon = None
                gps_sat = gps_hdop = gps_valid = gps_speed = None

                if block_raw and block_raw != r"\N":
                    try:
                        j = json.loads(block_raw)
                        geop = j.get("geoposition", {}) if isinstance(j, dict) else {}
                        lat = safe_float(geop.get("latitude"))
                        lon = safe_float(geop.get("longitude"))
                        gps_sat = safe_int(geop.get("satelliteCount"))
                        gps_hdop = safe_float(geop.get("hdop"))
                        gps_valid = safe_int(geop.get("valid"))
                        gps_speed = safe_float(geop.get("speed"))
                    except Exception:
                        pass

                batch.append((obj_id, ts_epoch, lat, lon, gps_sat, gps_hdop, gps_valid, gps_speed, db_valid, db_speed, speedcan))
                loaded_rows += 1

                if len(batch) >= BATCH_SIZE:
                    con.executemany(insert_sql, batch)
                    con.commit()
                    batch.clear()

                    if loaded_rows % 200000 == 0:
                        print(f"  loaded rows: {loaded_rows:,}")

    if batch:
        con.executemany(insert_sql, batch)
        con.commit()
        batch.clear()

    print(f"Loaded rows total: {loaded_rows:,}")
    print("Creating index for ordered scan...")
    con.execute("CREATE INDEX idx_points_min_obj_ts ON points_min(obj_id, ts_epoch);")
    con.commit()

    # ---------- 2) Process ordered stream ----------
    stats: Dict[int, Dict[str, Any]] = {}

    def st(obj: int) -> Dict[str, Any]:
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

                # рейсы/контекст
                "rows_in_flight": 0,
                "REAL_in_flight": 0,
                "PINNED_in_flight": 0,
                "BAD_GNSS_in_flight": 0,
                "NO_FIX_IDLE_in_flight": 0,
                "UNKNOWN_in_flight": 0,
            }
        return stats[obj]

    print("Processing ordered stream (obj_id, timestamp)...")

    with intervals_tsv_path.open("w", encoding="utf-8", newline="") as fcsv:
        w = csv.writer(fcsv, delimiter="\t")
        w.writerow([
            "obj_id",
            "start_epoch", "end_epoch", "duration_sec", "points",
            "sat_lt_4", "gps_invalid", "hdop_bad", "outside", "zero", "can_suspect",
            "pinned", "over", "shift",
            "in_flight", "flight_region", "flight_number"
        ])

        cur_obj: Optional[int] = None
        prev_ts: Optional[float] = None
        prev_lat: Optional[float] = None
        prev_lon: Optional[float] = None
        tr = JamTracker()

        # для ускорения проверки рейсов (на объект)
        cur_flights: List[Tuple[float, float, str, str, str]] = []
        flight_ptr = 0

        def get_flights_for_obj(obj_id: int) -> List[Tuple[float, float, str, str, str]]:
            reg = obj_to_reg.get(obj_id, "")
            return flights_by_reg.get(reg, []) if reg else []

        def flush_interval(obj_id_for_flush: int, iv: dict):
            # определяем, пересекается ли интервал с рейсом
            fl = get_flights_for_obj(obj_id_for_flush)
            in_f = False
            reg = ""
            num = ""
            if fl:
                in_f, reg, num = interval_overlaps_flight(iv["start_epoch"], iv["end_epoch"], fl)

            w.writerow([
                obj_id_for_flush,
                iv["start_epoch"], iv["end_epoch"], iv["duration_sec"], iv["points"],
                iv["sat_lt_4"], iv["gps_invalid"], iv["hdop_bad"], iv["outside"], iv["zero"], iv["can_suspect"],
                iv["pinned"], iv["over"], iv["shift"],
                "Да" if in_f else "Нет",
                reg,
                num
            ])

            s0 = st(obj_id_for_flush)
            s0["jam_intervals"] += 1
            s0["jam_duration_sec"] += iv["duration_sec"]

        cur = con.cursor()
        cur.execute("""
            SELECT obj_id, ts_epoch, lat, lon, gps_sat, gps_hdop, gps_valid, gps_speed, db_valid, db_speed, speedcan
            FROM points_min
            ORDER BY obj_id ASC, ts_epoch ASC
        """)

        processed = 0
        for (obj_id, ts_epoch, lat, lon, gps_sat, gps_hdop, gps_valid, gps_speed, db_valid, db_speed, speedcan) in cur:
            processed += 1
            s = st(obj_id)
            s["rows"] += 1

            # смена объекта
            if cur_obj is None:
                cur_obj = obj_id
                cur_flights = get_flights_for_obj(obj_id)
                flight_ptr = 0
            elif obj_id != cur_obj:
                iv = tr.close()
                if iv:
                    flush_interval(cur_obj, iv)

                cur_obj = obj_id
                prev_ts = prev_lat = prev_lon = None
                cur_flights = get_flights_for_obj(obj_id)
                flight_ptr = 0

            # UNKNOWN
            if ts_epoch is None or lat is None or lon is None:
                s["UNKNOWN"] += 1

                # контекст рейса
                if cur_flights and ts_epoch is not None:
                    in_f, flight_ptr = in_any_flight(ts_epoch, cur_flights, flight_ptr)
                    if in_f:
                        s["rows_in_flight"] += 1
                        s["UNKNOWN_in_flight"] += 1

                iv = tr.close()
                if iv:
                    flush_interval(obj_id, iv)
                continue

            # признак рейса для текущей точки
            in_flight = False
            if cur_flights:
                in_flight, flight_ptr = in_any_flight(ts_epoch, cur_flights, flight_ptr)
                if in_flight:
                    s["rows_in_flight"] += 1

            flag_zero = 1 if (lat == 0.0 and lon == 0.0) else 0
            if flag_zero:
                s["zero_coords_rows"] += 1

            dist = None
            speed_calc = None
            flag_over = 0
            flag_shift = 0

            if prev_ts is not None and prev_lat is not None and prev_lon is not None:
                dt = ts_epoch - prev_ts
                if dt and dt > 0:
                    dist = haversine_m(prev_lat, prev_lon, lat, lon)
                    speed_calc = (dist / dt) * 3.6
                    if speed_calc > MAX_V_KMH:
                        flag_over = 1
                    if dist > DSHIFT_M:
                        flag_shift = 1

            flag_low_sat = 1 if (gps_sat is not None and gps_sat < SAT_MIN) else 0
            flag_bad_hdop = 1 if (gps_hdop is not None and gps_hdop >= BAD_HDOP) else 0
            flag_gps_invalid = 1 if (gps_valid is None or gps_valid != 1) else 0

            outside = 0 if in_russia(lat, lon) else 1
            flag_outside_eff = 1 if (outside and not flag_zero) else 0

            best_speed, _ = choose_best_speed_kmh(speedcan, db_speed, gps_speed, speed_calc)
            moving = 1 if (best_speed is not None and best_speed > MOVE_SPEED_KMH) else 0

            can_missing_or_zero = (speedcan is None) or (speedcan <= 0.0)
            other_speed, _ = choose_best_speed_kmh(None, db_speed, gps_speed, speed_calc)
            other_moving = 1 if (other_speed is not None and other_speed > MOVE_SPEED_KMH) else 0
            can_suspect = 1 if (can_missing_or_zero and other_moving) else 0
            if can_suspect:
                s["can_suspect_rows"] += 1

            pinned_sign = 0
            if dist is not None and dist < 1.0 and (flag_low_sat or flag_bad_hdop or flag_gps_invalid):
                pinned_sign = 1

            # CLASS (логика как раньше)
            if flag_zero and not moving:
                cls = "NO_FIX_IDLE"
            else:
                if db_valid == 1:
                    cls = "REAL"
                else:
                    cls = "PINNED" if pinned_sign else "BAD_GNSS"

            s[cls] += 1
            if in_flight:
                s[f"{cls}_in_flight"] += 1

            # интервалы: только BAD_GNSS / PINNED
            if cls in ("BAD_GNSS", "PINNED"):
                tr.add(
                    ts_epoch,
                    sat_lt_4=flag_low_sat,
                    gps_invalid=flag_gps_invalid,
                    hdop_bad=flag_bad_hdop,
                    outside=flag_outside_eff,
                    zero_coords=flag_zero,
                    can_suspect=can_suspect,
                    pinned=pinned_sign,
                    over=flag_over,
                    shift=flag_shift,
                )
            else:
                iv = tr.close()
                if iv:
                    flush_interval(obj_id, iv)

            prev_ts, prev_lat, prev_lon = ts_epoch, lat, lon

            if processed % 300000 == 0:
                print(f"  processed rows: {processed:,}")

        if cur_obj is not None:
            iv = tr.close()
            if iv:
                flush_interval(cur_obj, iv)

        cur.close()

    con.close()

    # ---------- 3) Write XLSX (2 sheets) ----------
    print("Writing XLSX (2 sheets)...")
    wb = Workbook(write_only=True)
    ws_stats = wb.create_sheet("Статистика по БВ")
    ws_int = wb.create_sheet("Интервалы ухудшения GNSS")

    ws_stats.append([
        "ID БВ",
        "Госномер БВ",
        "Количество точек",
        "% REAL (по db_valid)",
        "% PINNED",
        "% BAD_GNSS",
        "% NO_FIX_IDLE (0,0 без движения)",
        "% UNKNOWN",
        "Доля точек с нулевыми координатами (0,0), %",
        "Доля точек с подозрением на CAN, %",
        "Интервалы проблем",
        "Длительность проблем, сек",

        # контекст рейсов
        "Точек в рейсе, шт",
        "% REAL в рейсе",
        "% PINNED в рейсе",
        "% BAD_GNSS в рейсе",
        "% NO_FIX_IDLE в рейсе",
        "% UNKNOWN в рейсе",
    ])

    for obj_id in sorted(stats.keys()):
        s = stats[obj_id]
        reg = obj_to_reg.get(obj_id, "")

        denom_all = (s["REAL"] + s["PINNED"] + s["BAD_GNSS"] + s["NO_FIX_IDLE"] + s["UNKNOWN"]) or 1
        total_rows = s["rows"] or 1

        p_real = s["REAL"] / denom_all * 100
        p_pinned = s["PINNED"] / denom_all * 100
        p_bad = s["BAD_GNSS"] / denom_all * 100
        p_idle = s["NO_FIX_IDLE"] / denom_all * 100
        p_unk = s["UNKNOWN"] / denom_all * 100

        p_zero = s["zero_coords_rows"] / total_rows * 100
        p_can = s["can_suspect_rows"] / total_rows * 100

        # в рейсе
        in_rows = s["rows_in_flight"]
        denom_f = in_rows or 1
        p_real_f = s["REAL_in_flight"] / denom_f * 100
        p_pinned_f = s["PINNED_in_flight"] / denom_f * 100
        p_bad_f = s["BAD_GNSS_in_flight"] / denom_f * 100
        p_idle_f = s["NO_FIX_IDLE_in_flight"] / denom_f * 100
        p_unk_f = s["UNKNOWN_in_flight"] / denom_f * 100

        ws_stats.append([
            obj_id,
            reg,
            s["rows"],
            round(p_real, 3),
            round(p_pinned, 3),
            round(p_bad, 3),
            round(p_idle, 3),
            round(p_unk, 3),
            round(p_zero, 3),
            round(p_can, 3),
            s["jam_intervals"],
            s["jam_duration_sec"],

            in_rows,
            round(p_real_f, 3),
            round(p_pinned_f, 3),
            round(p_bad_f, 3),
            round(p_idle_f, 3),
            round(p_unk_f, 3),
        ])

    ws_int.append([
        "ID БВ",
        "Госномер БВ",
        "Начало интервала",
        "Конец интервала",
        "Длительность, сек",
        "Количество точек",
        "Мало спутников (sat<4)",
        "gps_valid ≠ 1",
        "Плохой HDOP (>=5)",
        "Вне РФ",
        "Нулевые координаты (0,0)",
        "Подозрение на CAN",
        "Прибитые координаты (PINNED признак)",
        "Превышение скорости (>120)",
        "Скачки >400м",
        "В рейсе",
        "Регион (из рейса)",
        "Номер рейса",
    ])

    # интервалы
    with intervals_tsv_path.open("r", encoding="utf-8", newline="") as fcsv:
        r = csv.DictReader(fcsv, delimiter="\t")
        for row in r:
            obj_id = int(row["obj_id"])
            reg = obj_to_reg.get(obj_id, "")
            ws_int.append([
                obj_id,
                reg,
                epoch_to_dt_str(float(row["start_epoch"])),
                epoch_to_dt_str(float(row["end_epoch"])),
                int(float(row["duration_sec"])),
                int(float(row["points"])),
                int(float(row["sat_lt_4"])),
                int(float(row["gps_invalid"])),
                int(float(row["hdop_bad"])),
                int(float(row["outside"])),
                int(float(row["zero"])),
                int(float(row["can_suspect"])),
                int(float(row["pinned"])),
                int(float(row["over"])),
                int(float(row["shift"])),
                row["in_flight"],
                row["flight_region"],
                row["flight_number"],
            ])

    wb.save(out_xlsx)
    print(f"ГОТОВО: {out_xlsx} | БВ: {len(stats)} | Temp: {temp_dir}")

    # cleanup temp
    try:
        for p in temp_dir.iterdir():
            try:
                p.unlink()
            except Exception:
                pass
        temp_dir.rmdir()
    except Exception:
        pass

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
