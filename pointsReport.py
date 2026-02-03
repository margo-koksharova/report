#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
points_stats_intervals_big_dump_dbvalid_ru_pretty.py

Большие дампы (миллионы строк, данные могут быть "вперемешку") -> XLSX с 2 листами:
- "Статистика по БВ"
- "Интервалы ухудшения GNSS"

ЛОГИКА КЛАССОВ НЕ МЕНЯЕТСЯ (как в твоём текущем отчёте):
- REAL        если db_valid = true
- BAD_GNSS    если db_valid = false и не PINNED/NO_FIX_IDLE
- PINNED      если db_valid = false, ΔS<1м и (sat<4 или hdop>=5 или gps_valid!=1)
- NO_FIX_IDLE если (0,0) и нет движения (скорость по лучшему источнику <= 3 км/ч)
- UNKNOWN     если нет времени или координат

Дополнения:
- Индекс проблемности = 2*%PINNED + 1*%BAD_GNSS + 0.5*%0,0 + 0.0001*Длительность_проблем_сек
- Доля времени в проблеме (%) = Длительность_проблем_сек / (max_ts - min_ts) * 100
- Макс интервал проблем: начало/конец/длительность
- Тип интервала (рус.): "подозрение: железо/антенна", "подозрение: среда/помехи", "подозрение: скачки", "смешанный"

Требуется:
  pip install openpyxl

Запуск:
  python points_stats_intervals_big_dump_dbvalid_ru_pretty.py report.xlsx *.tsv
  python points_stats_intervals_big_dump_dbvalid_ru_pretty.py report.xlsx dump1.tsv dump2.tsv
  python points_stats_intervals_big_dump_dbvalid_ru_pretty.py report.xlsx --objects objects.txt *.tsv
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import sqlite3
import sys
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Optional, Tuple, List

from openpyxl import Workbook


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
# Форматирование для отчёта
# =========================
def fmt_percent(pct: float) -> str:
    """
    pct уже в диапазоне 0..100.
    Выводим как "79%" (без десятых).
    """
    try:
        return f"{int(round(pct))}%"
    except Exception:
        return ""


def fmt_duration_ru(seconds: int) -> str:
    """
    24822 -> "6 ч 53 мин"
    59 -> "0 мин"
    3600 -> "1 ч 0 мин"
    Можно расширить до дней, если нужно.
    """
    if seconds is None:
        return ""
    try:
        s = int(seconds)
    except Exception:
        return ""

    if s < 60:
        return "0 мин"

    minutes = s // 60
    hours = minutes // 60
    minutes = minutes % 60

    if hours > 0:
        return f"{hours} ч {minutes} мин"
    return f"{minutes} мин"


INTERVAL_TYPE_RU = {
    "HARDWARE_SUSPECT": "подозрение: железо/антенна",
    "ENVIRONMENT_SUSPECT": "подозрение: среда/помехи",
    "JUMP_SUSPECT": "подозрение: скачки",
    "MIXED": "смешанный",
}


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


# =========================
# objects.txt -> obj_id -> reg_number (опционально)
# =========================
def load_objid_to_regnum(objects_path: Path) -> Dict[int, str]:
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

            reg = cols[REG_IDX]
            obj_id = safe_int(cols[ID_IDX])
            if obj_id is None:
                continue
            if reg == r"\N" or reg is None:
                reg = ""
            mapping[obj_id] = reg

    return mapping


# =========================
# Интервалы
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


def classify_interval(points: int, pinned: int, sat_lt_4: int, hdop_bad: int, gps_invalid: int, over: int, shift: int) -> str:
    if points <= 0:
        return "MIXED"

    p_pinned = pinned / points
    p_jump = (over + shift) / (2 * points)

    if p_pinned >= 0.60 and (sat_lt_4 / points) >= 0.50:
        return "HARDWARE_SUSPECT"
    if p_jump >= 0.40:
        return "JUMP_SUSPECT"
    if p_pinned <= 0.20 and (sat_lt_4 / points >= 0.40 or hdop_bad / points >= 0.40 or gps_invalid / points >= 0.50):
        return "ENVIRONMENT_SUSPECT"
    return "MIXED"


def main() -> int:
    parser = argparse.ArgumentParser(description="Большой отчёт (2 листа): Статистика + Интервалы + скоринг (красивый вывод)")
    parser.add_argument("output_xlsx", type=str, help="Путь к выходному XLSX")
    parser.add_argument("inputs", nargs="+", help="Один или несколько TSV/дампов (можно *.tsv)")
    parser.add_argument("--objects", type=str, default="objects.txt", help="objects.txt для госномеров (опц.)")
    args = parser.parse_args()

    out_xlsx = Path(args.output_xlsx)
    input_files = expand_inputs(args.inputs)
    if not input_files:
        print("Нет входных файлов", file=sys.stderr)
        return 2

    objects_path = Path(args.objects)
    obj_to_reg: Dict[int, str] = {}
    if objects_path.exists():
        try:
            obj_to_reg = load_objid_to_regnum(objects_path)
            print(f"objects loaded: {len(obj_to_reg)} объектов из {objects_path}")
        except Exception as e:
            print(f"WARNING: не смог прочитать objects.txt: {e}", file=sys.stderr)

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

    print("Loading dumps into SQLite (streaming)...")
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
                "min_ts": None,
                "max_ts": None,
                "max_interval_sec": 0,
                "max_interval_start": None,
                "max_interval_end": None,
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
            "interval_type"
        ])

        cur_obj: Optional[int] = None
        prev_ts: Optional[float] = None
        prev_lat: Optional[float] = None
        prev_lon: Optional[float] = None
        tr = JamTracker()

        cur = con.cursor()
        cur.execute("""
            SELECT obj_id, ts_epoch, lat, lon, gps_sat, gps_hdop, gps_valid, gps_speed, db_valid, db_speed, speedcan
            FROM points_min
            ORDER BY obj_id ASC, ts_epoch ASC
        """)

        processed = 0

        def flush_interval(obj_id_for_flush: int, iv: dict):
            s0 = st(obj_id_for_flush)
            s0["jam_intervals"] += 1
            s0["jam_duration_sec"] += iv["duration_sec"]

            if iv["duration_sec"] > s0["max_interval_sec"]:
                s0["max_interval_sec"] = iv["duration_sec"]
                s0["max_interval_start"] = iv["start_epoch"]
                s0["max_interval_end"] = iv["end_epoch"]

            itype = classify_interval(
                points=iv["points"],
                pinned=iv["pinned"],
                sat_lt_4=iv["sat_lt_4"],
                hdop_bad=iv["hdop_bad"],
                gps_invalid=iv["gps_invalid"],
                over=iv["over"],
                shift=iv["shift"],
            )

            w.writerow([
                obj_id_for_flush,
                iv["start_epoch"], iv["end_epoch"], iv["duration_sec"], iv["points"],
                iv["sat_lt_4"], iv["gps_invalid"], iv["hdop_bad"], iv["outside"], iv["zero"], iv["can_suspect"],
                iv["pinned"], iv["over"], iv["shift"],
                itype
            ])

        for (obj_id, ts_epoch, lat, lon, gps_sat, gps_hdop, gps_valid, gps_speed, db_valid, db_speed, speedcan) in cur:
            processed += 1
            s = st(obj_id)
            s["rows"] += 1

            if ts_epoch is not None:
                if s["min_ts"] is None:
                    s["min_ts"] = ts_epoch
                s["max_ts"] = ts_epoch

            if cur_obj is None:
                cur_obj = obj_id
            elif obj_id != cur_obj:
                iv = tr.close()
                if iv:
                    flush_interval(cur_obj, iv)
                cur_obj = obj_id
                prev_ts = prev_lat = prev_lon = None

            if ts_epoch is None or lat is None or lon is None:
                s["UNKNOWN"] += 1
                iv = tr.close()
                if iv:
                    flush_interval(obj_id, iv)
                continue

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

            if flag_zero and not moving:
                cls = "NO_FIX_IDLE"
            else:
                if db_valid == 1:
                    cls = "REAL"
                else:
                    cls = "PINNED" if pinned_sign else "BAD_GNSS"

            s[cls] += 1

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

    # --- Заголовки: полностью по-русски + проценты с %
    ws_stats.append([
        "ID БВ",
        "Госномер БВ",
        "Количество точек",

        "% REAL (валидно по серверу)",
        "% PINNED (подозрение на удержание координат)",
        "% BAD_GNSS (невалидно по серверу)",
        "% NO_FIX_IDLE (0,0 без движения)",
        "% UNKNOWN (битые/неполные строки)",

        "Доля точек с координатами 0,0 (%)",
        "Доля точек с подозрением на CAN (%)",

        "Интервалы проблем (шт)",
        "Суммарная длительность проблем",
        "Доля времени в проблеме (%)",

        "Макс. интервал проблем",
        "Макс. интервал: начало",
        "Макс. интервал: конец",

        "Индекс проблемности",
    ])

    for obj_id in sorted(stats.keys()):
        s = stats[obj_id]
        denom = (s["REAL"] + s["PINNED"] + s["BAD_GNSS"] + s["NO_FIX_IDLE"] + s["UNKNOWN"]) or 1
        total_rows = s["rows"] or 1
        reg = obj_to_reg.get(obj_id, "")

        p_real = s["REAL"] / denom * 100
        p_pinned = s["PINNED"] / denom * 100
        p_bad = s["BAD_GNSS"] / denom * 100
        p_no_fix = s["NO_FIX_IDLE"] / denom * 100
        p_unk = s["UNKNOWN"] / denom * 100
        p_zero = s["zero_coords_rows"] / total_rows * 100
        p_can = s["can_suspect_rows"] / total_rows * 100

        span_sec = None
        if s["min_ts"] is not None and s["max_ts"] is not None and s["max_ts"] > s["min_ts"]:
            span_sec = s["max_ts"] - s["min_ts"]
        share_problem = (s["jam_duration_sec"] / span_sec * 100) if span_sec else 0.0

        max_start = epoch_to_dt_str(s["max_interval_start"]) if s["max_interval_start"] else ""
        max_end = epoch_to_dt_str(s["max_interval_end"]) if s["max_interval_end"] else ""

        # RiskScore оставляем числом (для сортировки); проценты уже "весами" в формуле
        risk = 2 * p_pinned + 1 * p_bad + 0.5 * p_zero + 0.0001 * s["jam_duration_sec"]

        ws_stats.append([
            obj_id,
            reg,
            s["rows"],

            fmt_percent(p_real),
            fmt_percent(p_pinned),
            fmt_percent(p_bad),
            fmt_percent(p_no_fix),
            fmt_percent(p_unk),

            fmt_percent(p_zero),
            fmt_percent(p_can),

            s["jam_intervals"],
            fmt_duration_ru(s["jam_duration_sec"]),
            fmt_percent(share_problem),

            fmt_duration_ru(s["max_interval_sec"]),
            max_start,
            max_end,

            round(risk, 3),
        ])

    # --- Интервалы: всё по-русски + длительность человекочитаемо + тип интервала по-русски
    ws_int.append([
        "ID БВ",
        "Госномер БВ",
        "Начало интервала",
        "Конец интервала",
        "Длительность",
        "Количество точек в интервале",

        "Мало спутников (sat<4), шт",
        "gps_valid ≠ 1, шт",
        "Плохой HDOP (>=5), шт",
        "Вне РФ, шт",
        "Нулевые координаты (0,0), шт",
        "Подозрение на CAN, шт",
        "PINNED-признак (удержание), шт",
        "Невозможная скорость (>120), шт",
        "Скачки >400м, шт",

        "Тип интервала (интерпретация)",
    ])

    with intervals_tsv_path.open("r", encoding="utf-8", newline="") as fcsv:
        r = csv.DictReader(fcsv, delimiter="\t")
        for row in r:
            obj_id = int(row["obj_id"])
            reg = obj_to_reg.get(obj_id, "")

            interval_type_raw = row.get("interval_type", "MIXED")
            interval_type_ru = INTERVAL_TYPE_RU.get(interval_type_raw, interval_type_raw)

            ws_int.append([
                obj_id,
                reg,
                epoch_to_dt_str(float(row["start_epoch"])),
                epoch_to_dt_str(float(row["end_epoch"])),
                fmt_duration_ru(int(float(row["duration_sec"]))),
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

                interval_type_ru,
            ])

    wb.save(out_xlsx)
    print(f"ГОТОВО: {out_xlsx} | БВ: {len(stats)} | Temp: {temp_dir}")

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
