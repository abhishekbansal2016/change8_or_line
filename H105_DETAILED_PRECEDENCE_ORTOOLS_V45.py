
import io
import math
import re
from dataclasses import dataclass, field
from typing import Dict, List, Tuple, Optional

import pandas as pd
import streamlit as st
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from ortools.sat.python import cp_model


# ============================================================
# CONFIG
# ============================================================
DEFAULT_BASE_SETTING = 720
DEFAULT_BASE_MANPOWER = 50
DEFAULT_SHIFT_HOURS = 8.0
MAX_PHYSICAL_STATIONS = 35
SIDES = ["RH", "LH"]
TIME_SCALE = 100  # seconds -> integer centiseconds for CP-SAT


# ============================================================
# DATA CLASSES
# ============================================================
@dataclass
class RawActivity:
    station: int
    side: str
    sr_no: str
    activity: str
    cls: str
    raw_time: float
    row_no: int


@dataclass
class StationSideBlock:
    station: int
    side: str
    total_sec: float = 0.0
    util_from_sheet: float = 0.0
    activities: List[RawActivity] = field(default_factory=list)
    is_eol: bool = False
    eol_name: str = ""


@dataclass
class Task:
    task_id: str
    parent: str
    sub_order: int
    description: str
    side: str
    time_sec: float
    original_station: int
    source_row: int
    cls: str
    is_eol: bool = False
    is_visual_check: bool = False
    is_pick: bool = False


# ============================================================
# BASIC TEXT HELPERS
# ============================================================
def clean(v) -> str:
    if v is None:
        return ""
    return str(v).replace("\n", " ").strip()


def norm(v) -> str:
    return re.sub(r"\s+", " ", clean(v).lower())


def safe_name(v: str) -> str:
    return re.sub(r"[^a-zA-Z0-9_]+", "_", clean(v))[:60]


def is_number(v) -> bool:
    try:
        return v is not None and clean(v) != "" and float(v) >= 0
    except Exception:
        return False


def is_non_activity_label(text: str) -> bool:
    t = norm(text)
    return t in {
        "",
        "activity",
        "total time in secs",
        "utilization",
        "utilisation",
        "line setting per shift",
        "pitch time (sec)",
        "manpower on main conveyor",
        "manpower",
        "rh side",
        "lh side",
        "station",
    }


def is_pick_like(text: str) -> bool:
    t = norm(text)
    return (
        t.startswith("pick ")
        or t.startswith("take ")
        or t.startswith("walk ")
        or " pick " in t
        or " take " in t
        or "from bin" in t
        or "from trolley" in t
        or "from kit" in t
        or "kit bin" in t
        or "kitbin" in t
    )


def is_visual_check_text(text: str) -> bool:
    t = norm(text)
    return (
        "inspection" in t
        or "inspect" in t
        or "checks whether" in t
        or t.startswith("check ")
        or t.startswith("checks ")
        or "ensure no" in t
        or "ensure the" in t
        or "pdi" in t
    )


def detect_eol(text: str, station: int, side: str) -> Tuple[bool, str]:
    t = norm(text)
    if "eol 1" in t or "eol1" in t or "eol-1" in t or ("eol time" in t and station in [25, 26]):
        return True, "EOL 1"
    if "eol 2" in t or "eol2" in t or "eol-2" in t or ("test time" in t and station in [27, 28]):
        return True, "EOL 2"
    if "eol" in t or "end of line" in t:
        return True, "EOL"
    return False, ""


# ============================================================
# FAMILY / PARENT ACTIVITY INFERENCE
# ============================================================
def infer_parent_activity(activity_text: str) -> str:
    t = norm(activity_text)

    if "transmission harness" in t or "harness wire" in t or "polythene" in t:
        return "Transmission harness"

    if "horn" in t:
        return "Horn"

    if "front shield lower" in t or "lower shield" in t:
        return "Front shield lower"

    if "steering column lock" in t or "steering colum lock" in t:
        return "Steering column lock"
    if "steering column" in t or "steering" in t:
        return "Steering column"

    if "handle bar" in t or "handlebar" in t:
        return "Handlebar"

    if "front shield upper" in t or "upper shield" in t:
        return "Front shield upper"
    if "front shield" in t or "beading" in t:
        return "Front shield"

    if "rear brake" in t or "brake cable" in t or "brake wire" in t:
        return "Rear brake cable"

    if "floorboard" in t or "floor board" in t:
        return "Floorboard"

    if "battery" in t or "bms" in t:
        return "Battery"

    if "vcu" in t or "bcu" in t or "tcu" in t or "mcu" in t or "controller" in t:
        return "Controller"

    if "charger" in t or "charging" in t:
        return "Charger"

    if "rear wheel" in t or "wheel" in t:
        return "Rear wheel"

    if "side panel" in t:
        return "Side panel"
    if "side rail" in t:
        return "Side rail"

    if "grab handle" in t:
        return "Grab handle"

    if "helmet box" in t:
        return "Helmet box"
    if "glove box" in t:
        return "Glove box"

    if "mat" in t or "cap" in t or "cover" in t or "number plate" in t or "decal" in t:
        return "Covers / caps / mats"

    if "eol" in t:
        return "EOL"

    if is_visual_check_text(t):
        return "Visual inspection"

    return "General"


def default_parent_rank(parent: str) -> int:
    """
    Broad logical process order. Used only when a user does not upload a precedence file.
    """
    p = norm(parent)
    order = [
        ("Chassis / frame", 1),
        ("Transmission harness", 2),
        ("Horn", 2),
        ("Front shield lower", 3),
        ("Steering column lock", 4),
        ("Steering column", 4),
        ("Handlebar", 5),
        ("Front shield upper", 6),
        ("Front shield", 6),
        ("Rear brake cable", 7),
        ("Floorboard", 7),
        ("Battery", 8),
        ("Controller", 8),
        ("Charger", 8),
        ("Rear wheel", 8),
        ("Side panel", 9),
        ("Side rail", 9),
        ("Grab handle", 10),
        ("Helmet box", 11),
        ("Glove box", 11),
        ("Covers / caps / mats", 12),
        ("Visual inspection", 90),
        ("EOL", 100),
    ]
    for name, rank in order:
        if norm(name) == p:
            return rank
    return 50


def default_allowed_gap(parent: str) -> int:
    """
    Maximum spread in station index for tasks inside a parent family.
    """
    p = norm(parent)
    if p in {
        "transmission harness",
        "horn",
        "steering column lock",
        "rear brake cable",
    }:
        return 1

    if p in {
        "front shield lower",
        "front shield upper",
        "handlebar",
        "floorboard",
        "battery",
        "side panel",
        "grab handle",
        "helmet box",
        "glove box",
    }:
        return 2

    if p in {"visual inspection"}:
        return 4

    # General and broad families should not be tightly forced.
    return 99


# ============================================================
# EXCEL PARSER
# ============================================================
def choose_default_sheet(wb) -> str:
    for name in wb.sheetnames:
        if name.strip().lower() == "main line proposed 720":
            return name
    for name in wb.sheetnames:
        low = name.lower()
        if "main line" in low and "rebalanced" not in low:
            return name
    return wb.sheetnames[0]


def find_station_rows(ws) -> List[Tuple[int, int]]:
    out = []
    for r in range(1, ws.max_row + 1):
        label = clean(ws.cell(r, 2).value)
        m = re.match(r"^Station\s+(\d+)$", label, flags=re.I)
        if m:
            out.append((r, int(m.group(1))))
    return out


def parse_line_excel(file_bytes: bytes, sheet_name: str) -> Tuple[List[StationSideBlock], Dict[str, float], str]:
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    if sheet_name not in wb.sheetnames:
        sheet_name = choose_default_sheet(wb)
    ws = wb[sheet_name]

    detected_setting = DEFAULT_BASE_SETTING
    detected_takt = 28800 / DEFAULT_BASE_SETTING
    detected_mp = DEFAULT_BASE_MANPOWER

    for r in range(1, min(ws.max_row, 30) + 1):
        vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column, 24) + 1)]
        for i, val in enumerate(vals):
            low = norm(val)
            if "line setting" in low:
                for nxt in vals[i+1:]:
                    if is_number(nxt):
                        detected_setting = int(float(nxt))
                        break
            elif "pitch time" in low or "takt" in low:
                for nxt in vals[i+1:]:
                    if is_number(nxt):
                        detected_takt = float(nxt)
                        break
            elif "manpower on main conveyor" in low or low == "manpower":
                for nxt in vals[i+1:]:
                    if is_number(nxt):
                        detected_mp = int(round(float(nxt)))
                        break

    station_rows = find_station_rows(ws)
    if not station_rows:
        raise ValueError("No station blocks found. Select the main-line sheet containing 'Station 1', 'Station 2', etc. in column B.")

    blocks: List[StationSideBlock] = []
    station_rows_end = station_rows + [(ws.max_row + 1, 999999)]

    for idx, (start, station) in enumerate(station_rows):
        end = station_rows_end[idx + 1][0]
        side_blocks = {
            "RH": StationSideBlock(station=station, side="RH"),
            "LH": StationSideBlock(station=station, side="LH"),
        }

        for r in range(start + 1, end):
            # RH: D sr, E activity, G class, H time
            rh_act = clean(ws.cell(r, 5).value)
            rh_time = ws.cell(r, 8).value
            rh_sr = clean(ws.cell(r, 4).value)
            rh_cls = clean(ws.cell(r, 7).value)

            if norm(rh_act) == "total time in secs" and is_number(rh_time):
                side_blocks["RH"].total_sec = float(rh_time)
            elif norm(rh_act) in {"utilization", "utilisation"} and is_number(rh_time):
                side_blocks["RH"].util_from_sheet = float(rh_time)
            elif rh_act and not is_non_activity_label(rh_act):
                side_blocks["RH"].activities.append(
                    RawActivity(
                        station=station,
                        side="RH",
                        sr_no=rh_sr,
                        activity=rh_act,
                        cls=rh_cls,
                        raw_time=float(rh_time) if is_number(rh_time) else 0.0,
                        row_no=r,
                    )
                )

            # LH: K sr, L activity, N class, O time
            lh_act = clean(ws.cell(r, 12).value)
            lh_time = ws.cell(r, 15).value
            lh_sr = clean(ws.cell(r, 11).value)
            lh_cls = clean(ws.cell(r, 14).value)

            if norm(lh_act) == "total time in secs" and is_number(lh_time):
                side_blocks["LH"].total_sec = float(lh_time)
            elif norm(lh_act) in {"utilization", "utilisation"} and is_number(lh_time):
                side_blocks["LH"].util_from_sheet = float(lh_time)
            elif lh_act and not is_non_activity_label(lh_act):
                side_blocks["LH"].activities.append(
                    RawActivity(
                        station=station,
                        side="LH",
                        sr_no=lh_sr,
                        activity=lh_act,
                        cls=lh_cls,
                        raw_time=float(lh_time) if is_number(lh_time) else 0.0,
                        row_no=r,
                    )
                )

        for side in SIDES:
            b = side_blocks[side]
            if b.total_sec == 0 and b.activities:
                b.total_sec = sum(a.raw_time for a in b.activities)

            joined = " | ".join(a.activity for a in b.activities)
            b.is_eol, b.eol_name = detect_eol(joined, b.station, b.side)
            blocks.append(b)

    meta = {
        "detected_line_setting": detected_setting,
        "detected_takt": detected_takt,
        "detected_manpower": detected_mp,
    }
    return blocks, meta, sheet_name


def build_tasks(blocks: List[StationSideBlock]) -> Tuple[List[Task], pd.DataFrame]:
    """
    Converts station-side blocks into actual subactivity tasks.

    The station total row is treated as source-of-truth for load.
    Individual row times are scaled so that activity rows sum exactly to station total.
    """
    tasks: List[Task] = []
    audit_rows = []
    parent_count: Dict[str, int] = {}

    for b in blocks:
        if b.total_sec <= 0 and not b.activities:
            continue

        raw_sum = sum(a.raw_time for a in b.activities)
        scale = 1.0
        if b.total_sec > 0 and raw_sum > 0:
            scale = b.total_sec / raw_sum

        audit_rows.append({
            "Station": b.station,
            "Side": b.side,
            "Total_Row_sec": round(b.total_sec, 2),
            "Raw_Activity_Sum_sec": round(raw_sum, 2),
            "Scale_Applied": round(scale, 4),
            "EOL": b.is_eol,
            "EOL_Name": b.eol_name,
            "Preview": " | ".join(a.activity for a in b.activities[:3]),
        })

        # If EOL block: keep the rows as tasks, but fixed to EOL station.
        for a in b.activities:
            parent = "EOL" if b.is_eol else infer_parent_activity(a.activity)
            parent_count[parent] = parent_count.get(parent, 0) + 1
            task_id = f"{safe_name(parent)}_{parent_count[parent]:03d}_{b.side}_S{b.station:02d}"

            tasks.append(
                Task(
                    task_id=task_id,
                    parent=parent,
                    sub_order=parent_count[parent],
                    description=a.activity,
                    side=b.side,
                    time_sec=round(a.raw_time * scale, 4),
                    original_station=b.station,
                    source_row=a.row_no,
                    cls=a.cls,
                    is_eol=b.is_eol,
                    is_visual_check=is_visual_check_text(a.activity),
                    is_pick=is_pick_like(a.activity),
                )
            )

    return tasks, pd.DataFrame(audit_rows)


# ============================================================
# PRECEDENCE INPUT
# ============================================================
def parse_precedence_excel(file_bytes: bytes) -> List[Tuple[str, str]]:
    """
    Expected columns may be:
    predecessor_activity | successor_activity
    or simply first two columns.
    """
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    df = pd.read_excel(xls, sheet_name=xls.sheet_names[0])
    if df.empty or df.shape[1] < 2:
        return []

    columns_norm = {norm(c): c for c in df.columns}
    pred_col = None
    succ_col = None

    for key, col in columns_norm.items():
        if "pred" in key or "before" in key or "from" in key:
            pred_col = col
        if "succ" in key or "after" in key or "to" in key:
            succ_col = col

    if pred_col is None or succ_col is None:
        pred_col, succ_col = df.columns[0], df.columns[1]

    edges = []
    for _, row in df.iterrows():
        pred = clean(row.get(pred_col, ""))
        succ = clean(row.get(succ_col, ""))
        if pred and succ:
            edges.append((pred, succ))
    return edges


def map_parent_name(name: str, available_parents: List[str]) -> Optional[str]:
    """
    Maps precedence names to inferred parent names using normalised matching.
    """
    n = norm(name)
    for p in available_parents:
        if norm(p) == n:
            return p
    for p in available_parents:
        if n in norm(p) or norm(p) in n:
            return p

    # Try inference from text.
    inferred = infer_parent_activity(name)
    for p in available_parents:
        if norm(p) == norm(inferred):
            return p

    return None


def build_parent_edges(tasks: List[Task], uploaded_edges: List[Tuple[str, str]], use_default_flow: bool) -> Tuple[List[Tuple[str, str]], pd.DataFrame]:
    parents = sorted(set(t.parent for t in tasks))
    mapped_edges: List[Tuple[str, str]] = []
    audit = []

    if uploaded_edges:
        for pred, succ in uploaded_edges:
            p = map_parent_name(pred, parents)
            s = map_parent_name(succ, parents)
            audit.append({
                "Input predecessor": pred,
                "Input successor": succ,
                "Mapped predecessor": p or "",
                "Mapped successor": s or "",
                "Used": bool(p and s and p != s),
            })
            if p and s and p != s:
                mapped_edges.append((p, s))

    elif use_default_flow:
        ranked = [(p, default_parent_rank(p)) for p in parents]
        ranked = sorted([x for x in ranked if x[1] not in [50]], key=lambda x: x[1])
        for (p1, r1), (p2, r2) in zip(ranked, ranked[1:]):
            if r1 < r2:
                mapped_edges.append((p1, p2))
                audit.append({
                    "Input predecessor": "default flow",
                    "Input successor": "default flow",
                    "Mapped predecessor": p1,
                    "Mapped successor": p2,
                    "Used": True,
                })

    return list(dict.fromkeys(mapped_edges)), pd.DataFrame(audit)


# ============================================================
# CP-SAT BALANCER
# ============================================================
def scaled_manpower(line_setting: int, base_setting: int, base_manpower: int) -> int:
    return max(1, int(round(base_manpower * float(line_setting) / float(base_setting))))



def split_long_tasks_for_takt(tasks: List[Task], cycle_time: float) -> Tuple[List[Task], pd.DataFrame]:
    """
    If a normal non-EOL task is longer than takt, no station can contain it.
    Instead of forcing overutilisation or falling back, split it into sequential parts.

    This is especially useful for long visual checks / combined worksheet rows.
    The output marks split rows clearly with (part x/y).
    """
    new_tasks: List[Task] = []
    rows = []

    for t in tasks:
        if t.is_eol or t.time_sec <= cycle_time + 1e-9:
            new_tasks.append(t)
            continue

        # Split so each part is comfortably under takt.
        parts = int(math.ceil(t.time_sec / max(0.90 * cycle_time, 1e-9)))
        part_time = t.time_sec / parts

        rows.append({
            "Original Task": t.task_id,
            "Description": t.description,
            "Original Time": round(t.time_sec, 2),
            "Takt": round(cycle_time, 2),
            "Parts": parts,
            "Part Time": round(part_time, 2),
        })

        for k in range(1, parts + 1):
            new_tasks.append(
                Task(
                    task_id=f"{t.task_id}_PART{k}",
                    parent=t.parent,
                    sub_order=t.sub_order * 100 + k,
                    description=f"{t.description} (part {k}/{parts})",
                    side=t.side,
                    time_sec=part_time,
                    original_station=t.original_station,
                    source_row=t.source_row,
                    cls=t.cls,
                    is_eol=False,
                    is_visual_check=t.is_visual_check,
                    is_pick=False,
                )
            )

    return new_tasks, pd.DataFrame(rows)


def solve_with_cpsat(
    tasks: List[Task],
    parent_edges: List[Tuple[str, str]],
    line_setting: int,
    base_setting: int,
    base_manpower: int,
    shift_hours: float,
    enforce_family_closeness: bool,
    target_efficiency: float,
    min_station_loading: float,
    time_limit_sec: float,
):
    shift_seconds = shift_hours * 3600.0
    cycle_time = shift_seconds / float(line_setting)

    tasks, split_audit_df = split_long_tasks_for_takt(tasks, cycle_time)

    C = int(round(cycle_time * TIME_SCALE))
    target_mp = scaled_manpower(line_setting, base_setting, base_manpower)
    stations = list(range(1, MAX_PHYSICAL_STATIONS + 1))
    slots = [(side, st) for side in SIDES for st in stations]

    # Try exact target first, then near targets. Prefer fewer extra workers, because
    # an extra worker with one small task creates low utilisation.
    candidate_mps = [target_mp, target_mp - 1, target_mp + 1, target_mp - 2, target_mp + 2, target_mp - 3, target_mp + 3]
    candidate_mps = [m for m in candidate_mps if m > 0]

    # Hard lower-load levels for open normal station-sides.
    # Start with user's target, then relax only if exact packing is infeasible.
    load_levels = []
    for val in [min_station_loading, 0.85, 0.80, 0.75, 0.60, 0.01]:
        val = max(0.0, min(0.99, float(val)))
        if val not in load_levels:
            load_levels.append(val)

    closeness_options = [bool(enforce_family_closeness)]
    if bool(enforce_family_closeness):
        closeness_options.append(False)

    # Find EOL slots. Only those get 2-worker capacity/weight.
    eol_slots = {(t.side, t.original_station) for t in tasks if t.is_eol}
    task_time = {t.task_id: max(0, int(round(t.time_sec * TIME_SCALE))) for t in tasks}

    # Task lookup
    task_by_id = {t.task_id: t for t in tasks}
    tasks_by_parent: Dict[str, List[Task]] = {}
    for t in tasks:
        tasks_by_parent.setdefault(t.parent, []).append(t)

    for candidate_mp in candidate_mps:
        for current_min_loading in load_levels:
            for current_enforce_closeness in closeness_options:
                model = cp_model.CpModel()

                x = {}
                y = {}
                station_var = {}

                for slot in slots:
                    y[slot] = model.NewBoolVar(f"y_{slot[0]}_{slot[1]}")

                # Assignment variables
                for t in tasks:
                    if t.is_eol:
                        allowed = [(t.side, t.original_station)]
                    else:
                        # Do not allow normal work in fixed EOL slot of same side.
                        allowed = [(t.side, st) for st in stations if (t.side, st) not in eol_slots]

                    for slot in allowed:
                        x[(t.task_id, slot)] = model.NewBoolVar(f"x_{safe_name(t.task_id)}_{slot[0]}_{slot[1]}")

                    model.Add(sum(x[(t.task_id, slot)] for slot in allowed) == 1)

                    station_var[t.task_id] = model.NewIntVar(1, MAX_PHYSICAL_STATIONS, f"station_{safe_name(t.task_id)}")
                    model.Add(station_var[t.task_id] == sum(slot[1] * x[(t.task_id, slot)] for slot in allowed))

                # Link x to y
                for (tid, slot), var in x.items():
                    model.Add(var <= y[slot])

                # Capacity constraints
                for slot in slots:
                    side, st = slot
                    load_terms = []
                    for t in tasks:
                        key = (t.task_id, slot)
                        if key in x:
                            load_terms.append(task_time[t.task_id] * x[key])

                    load_expr = sum(load_terms) if load_terms else 0

                    if slot in eol_slots:
                        # EOL fixed split: 2 workers. If fixed EOL time is slightly more than 2C,
                        # allow it as fixed exception but report it later.
                        fixed_load = sum(task_time[t.task_id] for t in tasks if t.is_eol and t.side == side and t.original_station == st)
                        cap = max(2 * C, fixed_load)
                        model.Add(load_expr <= cap * y[slot])
                        model.Add(y[slot] == 1)
                    else:
                        model.Add(load_expr <= C * y[slot])
                # If a normal station-side is open, it must carry meaningful load.
                # This prevents cases like 6 sec / 8 sec / 17% utilisation workers.
                min_load = max(1, int(round(current_min_loading * C)))
                model.Add(load_expr >= min_load * y[slot])

                # Manpower count: normal slot = 1, EOL slot = 2
                mp_terms = []
                for slot in slots:
                    weight = 2 if slot in eol_slots else 1
                    mp_terms.append(weight * y[slot])
                model.Add(sum(mp_terms) == candidate_mp)

                # Source/internal subactivity precedence within parent and side
                for parent, parent_tasks in tasks_by_parent.items():
                    for side in SIDES:
                        seq = sorted([t for t in parent_tasks if t.side == side], key=lambda a: (a.original_station, a.source_row, a.sub_order))
                        for a, b in zip(seq, seq[1:]):
                            model.Add(station_var[a.task_id] <= station_var[b.task_id])

                # Pick + immediate next action: force same station when consecutive in same parent/side/source order.
                for parent, parent_tasks in tasks_by_parent.items():
                    for side in SIDES:
                        seq = sorted([t for t in parent_tasks if t.side == side], key=lambda a: (a.original_station, a.source_row, a.sub_order))
                        for a, b in zip(seq, seq[1:]):
                            if a.is_pick:
                                model.Add(station_var[a.task_id] == station_var[b.task_id])

                # Parent precedence: max(pred parent) <= min(successor parent)
                parent_min = {}
                parent_max = {}
                for parent, p_tasks in tasks_by_parent.items():
                    if not p_tasks:
                        continue
                    parent_min[parent] = model.NewIntVar(1, MAX_PHYSICAL_STATIONS, f"min_{safe_name(parent)}")
                    parent_max[parent] = model.NewIntVar(1, MAX_PHYSICAL_STATIONS, f"max_{safe_name(parent)}")
                    model.AddMinEquality(parent_min[parent], [station_var[t.task_id] for t in p_tasks])
                    model.AddMaxEquality(parent_max[parent], [station_var[t.task_id] for t in p_tasks])

                for pred, succ in parent_edges:
                    if pred in parent_max and succ in parent_min:
                        model.Add(parent_max[pred] <= parent_min[succ])

                        # Family closeness: same parent activity should stay nearby.
                if current_enforce_closeness:
                    for parent, p_tasks in tasks_by_parent.items():
                        if parent not in parent_min or parent not in parent_max:
                            continue
                        gap = default_allowed_gap(parent)
                        if gap < 99:
                            model.Add(parent_max[parent] - parent_min[parent] <= gap)

                # Objective: close to target utilisation per slot + minimise movement + family spread
                objective = []
                target_load_normal = int(round(target_efficiency * C))

                for slot in slots:
                    load_terms = []
                    for t in tasks:
                        key = (t.task_id, slot)
                        if key in x:
                            load_terms.append(task_time[t.task_id] * x[key])
                    load_expr = sum(load_terms) if load_terms else 0

                    weight = 2 if slot in eol_slots else 1
                    target_load = target_load_normal * weight

                    dev = model.NewIntVar(0, max(10 * C, 1), f"dev_{slot[0]}_{slot[1]}")
                    model.Add(dev >= load_expr - target_load * y[slot])
                    model.Add(dev >= target_load * y[slot] - load_expr)
                    objective.append(8 * dev)

                # Movement penalty
                for t in tasks:
                    if t.is_eol:
                        continue
                    for st in stations:
                        slot = (t.side, st)
                        key = (t.task_id, slot)
                        if key in x:
                            objective.append(abs(st - t.original_station) * 10 * x[key])

                # Parent spread soft penalty
                for parent in parent_min:
                    span = model.NewIntVar(0, MAX_PHYSICAL_STATIONS, f"span_{safe_name(parent)}")
                    model.Add(span == parent_max[parent] - parent_min[parent])
                    objective.append(15 * span)

                model.Minimize(sum(objective))

                solver = cp_model.CpSolver()
                solver.parameters.max_time_in_seconds = float(time_limit_sec)
                solver.parameters.num_search_workers = 8
                solver.parameters.random_seed = 17

                status = solver.Solve(model)
                if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                    continue

                result = extract_solution(
                    solver=solver,
                    status=status,
                    x=x,
                    y=y,
                    tasks=tasks,
                    slots=slots,
                    eol_slots=eol_slots,
                    line_setting=line_setting,
                    base_setting=base_setting,
                    base_manpower=base_manpower,
                    shift_seconds=shift_seconds,
                    cycle_time=cycle_time,
                    target_mp=target_mp,
                    candidate_mp=candidate_mp,
                )
                summary, task_df, load_df, validation_df = result
                summary["min_station_loading_used"] = current_min_loading
                summary["family_closeness_used"] = current_enforce_closeness
                if not split_audit_df.empty:
                    summary["warnings"].append(f"Split {len(split_audit_df)} long non-EOL task(s) because each was longer than takt.")
                return summary, task_df, load_df, validation_df
    # Last resort fallback: preserve source order, open as many positions as needed.
    return source_order_fallback(tasks, line_setting, base_setting, base_manpower, shift_hours, target_mp)


def extract_solution(solver, status, x, y, tasks, slots, eol_slots, line_setting, base_setting, base_manpower, shift_seconds, cycle_time, target_mp, candidate_mp):
    assignment = {}
    for t in tasks:
        for slot in slots:
            key = (t.task_id, slot)
            if key in x and solver.Value(x[key]) == 1:
                assignment[t.task_id] = slot[1]
                break

    task_rows = []
    for t in tasks:
        new_station = assignment.get(t.task_id, t.original_station)
        task_rows.append({
            "Task_ID": t.task_id,
            "Parent_Activity": t.parent,
            "Sub_Order": t.sub_order,
            "Original_Station": t.original_station,
            "New_Station": new_station,
            "Side": t.side,
            "Description": t.description,
            "Time_sec": round(t.time_sec, 2),
            "VA_NVA_SVA": t.cls,
            "Shifted": new_station != t.original_station,
            "EOL_Fixed": t.is_eol,
            "Visual_Check": t.is_visual_check,
            "Source_Row": t.source_row,
        })
    task_df = pd.DataFrame(task_rows).sort_values(["New_Station", "Side", "Parent_Activity", "Sub_Order"], kind="stable")

    load_rows = []
    for slot in slots:
        side, st = slot
        if solver.Value(y[slot]) == 0:
            continue

        assigned_tasks = [t for t in tasks if assignment.get(t.task_id) == st and t.side == side]
        load = sum(t.time_sec for t in assigned_tasks)
        eol = slot in eol_slots
        mp = 2 if eol else 1
        cap = mp * cycle_time
        over = max(0.0, load - cap)
        util = load / cap * 100 if cap else 0.0

        if eol:
            status_txt = "EOL fixed split" if over <= 0.01 else "EOL fixed exception"
        else:
            status_txt = "Over takt" if over > 0.01 else ("OK" if load > 0 else "Spare")

        load_rows.append({
            "Station": st,
            "Side": side,
            "Load_sec": round(load, 2),
            "Cycle_Time_sec": round(cycle_time, 2),
            "Manpower": mp,
            "Utilisation_pct": round(util, 2),
            "Idle_sec": round(max(0.0, cap - load), 2),
            "Over_Takt_sec": round(over, 2),
            "Status": status_txt,
            "EOL": eol,
        })

    load_df = pd.DataFrame(load_rows).sort_values(["Station", "Side"], kind="stable")

    actual_mp = int(load_df["Manpower"].sum()) if not load_df.empty else 0
    total_work = float(task_df["Time_sec"].sum()) if not task_df.empty else 0.0
    rh_work = float(task_df.loc[task_df["Side"] == "RH", "Time_sec"].sum()) if not task_df.empty else 0.0
    lh_work = float(task_df.loc[task_df["Side"] == "LH", "Time_sec"].sum()) if not task_df.empty else 0.0
    rh_mp = int(load_df.loc[load_df["Side"] == "RH", "Manpower"].sum()) if not load_df.empty else 0
    lh_mp = int(load_df.loc[load_df["Side"] == "LH", "Manpower"].sum()) if not load_df.empty else 0

    validation_df = validate_precedence(task_df)
    normal_over = load_df[(load_df["EOL"] == False) & (load_df["Status"] == "Over takt")]
    eol_over = load_df[(load_df["EOL"] == True) & (load_df["Over_Takt_sec"] > 0.01)]

    summary = {
        "line_setting": int(line_setting),
        "shift_seconds": shift_seconds,
        "cycle_time": cycle_time,
        "base_setting": int(base_setting),
        "base_manpower": int(base_manpower),
        "scaled_manpower_target": int(target_mp),
        "candidate_mp_used": int(candidate_mp),
        "actual_manpower_used": actual_mp,
        "rh_mp": rh_mp,
        "lh_mp": lh_mp,
        "total_work_sec": total_work,
        "rh_work_sec": rh_work,
        "lh_work_sec": lh_work,
        "overall_efficiency_pct": total_work / (actual_mp * cycle_time) * 100 if actual_mp else 0.0,
        "rh_efficiency_pct": rh_work / (rh_mp * cycle_time) * 100 if rh_mp else 0.0,
        "lh_efficiency_pct": lh_work / (lh_mp * cycle_time) * 100 if lh_mp else 0.0,
        "stations_used": int(load_df.loc[load_df["Load_sec"] > 0, "Station"].nunique()) if not load_df.empty else 0,
        "normal_over_count": int(len(normal_over)),
        "eol_over_count": int(len(eol_over)),
        "precedence_ok": validation_df.empty,
        "solver_status": "OPTIMAL" if status == cp_model.OPTIMAL else "FEASIBLE",
        "warnings": [],
    }
    return summary, task_df, load_df, validation_df


def source_order_fallback(tasks, line_setting, base_setting, base_manpower, shift_hours, target_mp):
    shift_seconds = shift_hours * 3600.0
    cycle_time = shift_seconds / float(line_setting)
    current_station = {side: 1 for side in SIDES}
    current_load = {side: 0.0 for side in SIDES}
    rows = []

    ordered = sorted(tasks, key=lambda t: (t.side, t.original_station, t.source_row, t.sub_order))
    for t in ordered:
        if t.is_eol:
            new_station = t.original_station
        else:
            if current_load[t.side] + t.time_sec > cycle_time + 1e-9:
                current_station[t.side] += 1
                current_load[t.side] = 0.0
            new_station = current_station[t.side]
            current_load[t.side] += t.time_sec

        rows.append({
            "Task_ID": t.task_id,
            "Parent_Activity": t.parent,
            "Sub_Order": t.sub_order,
            "Original_Station": t.original_station,
            "New_Station": new_station,
            "Side": t.side,
            "Description": t.description,
            "Time_sec": round(t.time_sec, 2),
            "VA_NVA_SVA": t.cls,
            "Shifted": new_station != t.original_station,
            "EOL_Fixed": t.is_eol,
            "Visual_Check": t.is_visual_check,
            "Source_Row": t.source_row,
        })

    task_df = pd.DataFrame(rows)

    load_rows = []
    for side in SIDES:
        for st in range(1, MAX_PHYSICAL_STATIONS + 1):
            subset = task_df[(task_df["Side"] == side) & (task_df["New_Station"] == st)]
            if subset.empty:
                continue
            load = float(subset["Time_sec"].sum())
            eol = bool(subset["EOL_Fixed"].any())
            mp = 2 if eol else 1
            cap = mp * cycle_time
            over = max(0.0, load - cap)
            load_rows.append({
                "Station": st,
                "Side": side,
                "Load_sec": round(load, 2),
                "Cycle_Time_sec": round(cycle_time, 2),
                "Manpower": mp,
                "Utilisation_pct": round(load / cap * 100, 2) if cap else 0.0,
                "Idle_sec": round(max(0.0, cap - load), 2),
                "Over_Takt_sec": round(over, 2),
                "Status": "Over takt" if over > 0.01 and not eol else ("EOL fixed split" if eol else "OK"),
                "EOL": eol,
            })
    load_df = pd.DataFrame(load_rows)
    validation_df = validate_precedence(task_df)

    actual_mp = int(load_df["Manpower"].sum()) if not load_df.empty else 0
    total_work = float(task_df["Time_sec"].sum()) if not task_df.empty else 0.0
    rh_mp = int(load_df.loc[load_df["Side"] == "RH", "Manpower"].sum()) if not load_df.empty else 0
    lh_mp = int(load_df.loc[load_df["Side"] == "LH", "Manpower"].sum()) if not load_df.empty else 0
    rh_work = float(task_df.loc[task_df["Side"] == "RH", "Time_sec"].sum()) if not task_df.empty else 0.0
    lh_work = float(task_df.loc[task_df["Side"] == "LH", "Time_sec"].sum()) if not task_df.empty else 0.0
    normal_over = load_df[(load_df["EOL"] == False) & (load_df["Status"] == "Over takt")] if not load_df.empty else pd.DataFrame()

    summary = {
        "line_setting": int(line_setting),
        "shift_seconds": shift_seconds,
        "cycle_time": cycle_time,
        "base_setting": int(base_setting),
        "base_manpower": int(base_manpower),
        "scaled_manpower_target": int(target_mp),
        "candidate_mp_used": actual_mp,
        "actual_manpower_used": actual_mp,
        "rh_mp": rh_mp,
        "lh_mp": lh_mp,
        "total_work_sec": total_work,
        "rh_work_sec": rh_work,
        "lh_work_sec": lh_work,
        "overall_efficiency_pct": total_work / (actual_mp * cycle_time) * 100 if actual_mp else 0.0,
        "rh_efficiency_pct": rh_work / (rh_mp * cycle_time) * 100 if rh_mp else 0.0,
        "lh_efficiency_pct": lh_work / (lh_mp * cycle_time) * 100 if lh_mp else 0.0,
        "stations_used": int(load_df.loc[load_df["Load_sec"] > 0, "Station"].nunique()) if not load_df.empty else 0,
        "normal_over_count": int(len(normal_over)),
        "eol_over_count": 0,
        "precedence_ok": validation_df.empty,
        "solver_status": "FALLBACK",
        "warnings": ["CP-SAT did not find a solution in the time limit; source-order fallback is shown for review."],
    }
    return summary, task_df, load_df, validation_df


# ============================================================
# VALIDATION
# ============================================================
def validate_precedence(task_df: pd.DataFrame) -> pd.DataFrame:
    rows = []

    # Internal order by parent + side + suborder
    for (parent, side), group in task_df.groupby(["Parent_Activity", "Side"]):
        group = group.sort_values(["Sub_Order", "Source_Row"], kind="stable")
        prev_station = -1
        prev_task = ""
        for _, row in group.iterrows():
            ns = int(row["New_Station"])
            if ns < prev_station:
                rows.append({
                    "Type": "Internal subactivity order",
                    "Parent": parent,
                    "Side": side,
                    "Previous task": prev_task,
                    "Previous station": prev_station,
                    "Current task": row["Task_ID"],
                    "Current station": ns,
                    "Issue": "Subactivity appears before earlier subactivity",
                })
            prev_station = max(prev_station, ns)
            prev_task = row["Task_ID"]

    # Visual checks should not be early if related normal work of same parent comes later.
    visual_df = task_df[task_df["Visual_Check"] == True]
    for _, chk in visual_df.iterrows():
        parent = chk["Parent_Activity"]
        same_parent = task_df[(task_df["Parent_Activity"] == parent) & (task_df["Visual_Check"] == False)]
        if not same_parent.empty and int(chk["New_Station"]) < int(same_parent["New_Station"].max()):
            rows.append({
                "Type": "Inspection timing",
                "Parent": parent,
                "Side": chk["Side"],
                "Previous task": "",
                "Previous station": "",
                "Current task": chk["Task_ID"],
                "Current station": int(chk["New_Station"]),
                "Issue": "Visual/check task placed before all same-family build tasks finish",
            })

    return pd.DataFrame(rows)


# ============================================================
# UI + EXPORT HELPERS
# ============================================================
def util_colour(status: str, util: float) -> str:
    if "over" in norm(status):
        return "🔴"
    if util > 93:
        return "🟡"
    return "🟢"


def utilisation_html(load_df: pd.DataFrame) -> str:
    if load_df.empty:
        return "<p>No station data.</p>"
    parts = ['<div style="border:1px solid #ddd;border-radius:12px;padding:16px;margin-top:10px;">']
    parts.append("<h3>Station-side utilisation bars</h3>")
    for _, r in load_df.sort_values(["Station", "Side"]).iterrows():
        pct = float(r["Utilisation_pct"])
        status = str(r["Status"])
        if "over" in status.lower():
            color = "#dc2626"
        elif pct > 93:
            color = "#f59e0b"
        else:
            color = "#16a34a"
        width = min(100, max(0, pct))
        label = f"S{int(r['Station']):02d}-{r['Side']}"
        parts.append(
            f'<div style="display:flex;align-items:center;gap:8px;margin:4px 0;">'
            f'<div style="width:72px;font-size:12px;">{label}</div>'
            f'<div style="flex:1;background:#edf2f7;border-radius:5px;height:15px;">'
            f'<div style="width:{width:.1f}%;background:{color};height:15px;border-radius:5px;"></div>'
            f'</div>'
            f'<div style="width:80px;text-align:right;font-size:12px;">{pct:.1f}%</div>'
            f'<div style="width:165px;font-size:12px;color:#555;">{status}</div>'
            f'</div>'
        )
    parts.append("</div>")
    return "".join(parts)


def export_excel(summary: Dict[str, object], task_df: pd.DataFrame, load_df: pd.DataFrame, validation_df: pd.DataFrame, audit_df: pd.DataFrame, parent_audit_df: pd.DataFrame) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"

    header_fill = PatternFill("solid", fgColor="1F4E78")
    sub_fill = PatternFill("solid", fgColor="9DC3E6")
    shifted_fill = PatternFill("solid", fgColor="FFF2CC")
    over_fill = PatternFill("solid", fgColor="F8CBAD")
    eol_fill = PatternFill("solid", fgColor="DDEBF7")
    ok_fill = PatternFill("solid", fgColor="E2F0D9")
    white_bold = Font(bold=True, color="FFFFFF")
    bold = Font(bold=True)
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    rows = [
        ["Metric", "Value"],
        ["Solver status", summary["solver_status"]],
        ["Line setting", summary["line_setting"]],
        ["Cycle time / takt sec", summary["cycle_time"]],
        ["Base line setting", summary["base_setting"]],
        ["Base manpower", summary["base_manpower"]],
        ["Scaled MP target", summary["scaled_manpower_target"]],
        ["Candidate MP used", summary["candidate_mp_used"]],
        ["Actual manpower used", summary["actual_manpower_used"]],
        ["RH + LH MP", f"{summary['rh_mp']} + {summary['lh_mp']}"],
        ["Total work sec", summary["total_work_sec"]],
        ["Overall efficiency", summary["overall_efficiency_pct"] / 100],
        ["RH efficiency", summary["rh_efficiency_pct"] / 100],
        ["LH efficiency", summary["lh_efficiency_pct"] / 100],
        ["Stations used", summary["stations_used"]],
        ["Normal overutilised station-sides", summary["normal_over_count"]],
        ["EOL over count", summary["eol_over_count"]],
        ["Precedence validation", "PASS" if summary["precedence_ok"] else "REVIEW"],
        ["Min station loading used", summary.get("min_station_loading_used", "")],
        ["Family closeness used", summary.get("family_closeness_used", "")],
    ]
    for row in rows:
        ws.append(row)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = white_bold
    for cell in ["B12", "B13", "B14"]:
        ws[cell].number_format = "0.00%"

    # Source-style balanced sheet
    line_ws = wb.create_sheet("Balanced Main Line")
    line_ws["E1"] = "H105 Balanced Activity & Time Study"
    line_ws["E1"].font = Font(bold=True, size=14)
    line_ws["E2"] = "Line Setting per shift"
    line_ws["H2"] = summary["line_setting"]
    line_ws["E3"] = "Pitch Time (sec)"
    line_ws["H3"] = round(summary["cycle_time"], 2)
    line_ws["E4"] = "Manpower on main conveyor"
    line_ws["H4"] = summary["actual_manpower_used"]

    row = 5
    max_station = max(MAX_PHYSICAL_STATIONS, int(load_df["Station"].max()) if not load_df.empty else 0)

    for station in range(1, max_station + 1):
        line_ws.cell(row, 2, f"Station {station}")
        line_ws.cell(row, 3, "RH side")
        line_ws.cell(row, 4, "Sr no")
        line_ws.cell(row, 5, "Activity")
        line_ws.cell(row, 6, "frequency")
        line_ws.cell(row, 7, "VA/NVA/SVA")
        line_ws.cell(row, 8, "Time\n(Sec)")
        line_ws.cell(row, 10, "LH side")
        line_ws.cell(row, 11, "Sr no")
        line_ws.cell(row, 12, "Activity")
        line_ws.cell(row, 13, "frequency")
        line_ws.cell(row, 14, "VA/NVA/SVA")
        line_ws.cell(row, 15, "Time\n(Sec)")

        for col in [2,3,4,5,6,7,8,10,11,12,13,14,15]:
            line_ws.cell(row, col).fill = sub_fill
            line_ws.cell(row, col).font = bold

        rh = task_df[(task_df["New_Station"] == station) & (task_df["Side"] == "RH")].sort_values(["Parent_Activity", "Sub_Order", "Source_Row"], kind="stable")
        lh = task_df[(task_df["New_Station"] == station) & (task_df["Side"] == "LH")].sort_values(["Parent_Activity", "Sub_Order", "Source_Row"], kind="stable")

        n = max(len(rh), len(lh), 1)
        for i in range(n):
            rr = row + 1 + i
            if i < len(rh):
                item = rh.iloc[i]
                line_ws.cell(rr, 4, i + 1)
                line_ws.cell(rr, 5, item["Description"])
                line_ws.cell(rr, 7, item["VA_NVA_SVA"])
                line_ws.cell(rr, 8, float(item["Time_sec"]))
                if bool(item["Shifted"]):
                    for col in [4,5,7,8]:
                        line_ws.cell(rr, col).fill = shifted_fill
            if i < len(lh):
                item = lh.iloc[i]
                line_ws.cell(rr, 11, i + 1)
                line_ws.cell(rr, 12, item["Description"])
                line_ws.cell(rr, 14, item["VA_NVA_SVA"])
                line_ws.cell(rr, 15, float(item["Time_sec"]))
                if bool(item["Shifted"]):
                    for col in [11,12,14,15]:
                        line_ws.cell(rr, col).fill = shifted_fill

        total_row = row + 1 + n

        rh_load = load_df[(load_df["Station"] == station) & (load_df["Side"] == "RH")]
        lh_load = load_df[(load_df["Station"] == station) & (load_df["Side"] == "LH")]

        line_ws.cell(total_row, 5, "Total time in secs")
        line_ws.cell(total_row, 8, float(rh_load["Load_sec"].sum()) if not rh_load.empty else 0)
        line_ws.cell(total_row + 1, 5, "Utilization")
        line_ws.cell(total_row + 1, 8, (float(rh_load["Utilisation_pct"].max()) / 100) if not rh_load.empty else 0)
        line_ws.cell(total_row + 1, 8).number_format = "0%"

        line_ws.cell(total_row, 12, "Total time in secs")
        line_ws.cell(total_row, 15, float(lh_load["Load_sec"].sum()) if not lh_load.empty else 0)
        line_ws.cell(total_row + 1, 12, "Utilization")
        line_ws.cell(total_row + 1, 15, (float(lh_load["Utilisation_pct"].max()) / 100) if not lh_load.empty else 0)
        line_ws.cell(total_row + 1, 15).number_format = "0%"

        for side_load, col_time in [(rh_load, 8), (lh_load, 15)]:
            if not side_load.empty:
                status = str(side_load.iloc[0]["Status"])
                if "over" in status.lower():
                    fill = over_fill
                elif "eol" in status.lower():
                    fill = eol_fill
                else:
                    fill = ok_fill
                line_ws.cell(total_row, col_time).fill = fill
                line_ws.cell(total_row + 1, col_time).fill = fill

        row = total_row + 3

    def add_df(name: str, df: pd.DataFrame):
        sh = wb.create_sheet(name)
        if df is None or df.empty:
            sh.append(["No data"])
        else:
            for r in dataframe_to_rows(df, index=False, header=True):
                sh.append(r)
            for c in range(1, sh.max_column + 1):
                sh.cell(1, c).fill = header_fill
                sh.cell(1, c).font = white_bold
        return sh

    add_df("Station Utilisation", load_df)
    add_df("Assigned Subactivities", task_df)
    add_df("Precedence Validation", validation_df)
    add_df("Parsing Audit", audit_df)
    add_df("Parent Precedence Audit", parent_audit_df)

    # Style worksheets
    for sh in wb.worksheets:
        for row_cells in sh.iter_rows():
            for cell in row_cells:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                cell.border = border
        for col in range(1, sh.max_column + 1):
            sh.column_dimensions[get_column_letter(col)].width = 18

    line_ws.column_dimensions["E"].width = 58
    line_ws.column_dimensions["L"].width = 58
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 45

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ============================================================
# MAIN STREAMLIT APP
# ============================================================
def main():
    st.set_page_config(page_title="H105 Detailed Precedence OR-Tools Balancer", layout="wide")
    st.title("H105 Detailed Precedence OR-Tools Balancer V45")
    st.caption("Subactivity-level precedence + parent activity precedence + family closeness + RH/LH separation.")

    line_file = st.file_uploader("Upload main-line Excel with subactivities", type=["xlsx"], key="line")
    precedence_file = st.file_uploader("Optional: upload parent activity precedence Excel", type=["xlsx"], key="precedence")

    if not line_file:
        st.info("Upload the current line balancing Excel to begin.")
        return

    line_bytes = line_file.getvalue()
    try:
        wb = load_workbook(io.BytesIO(line_bytes), read_only=True, data_only=True)
        default_sheet = choose_default_sheet(wb)
    except Exception as e:
        st.error(f"Could not read Excel: {e}")
        return

    with st.sidebar:
        st.header("Configuration")
        sheet_name = st.selectbox("Main-line sheet", wb.sheetnames, index=wb.sheetnames.index(default_sheet))
        line_setting = st.number_input("Line setting / shift", min_value=1, value=720, step=1)
        base_setting = st.number_input("Base line setting", min_value=1, value=720, step=1)
        base_manpower = st.number_input("Base manpower", min_value=1, value=50, step=1)
        shift_hours = st.number_input("Shift duration hours", min_value=1.0, value=8.0, step=0.5)
        target_efficiency = st.slider("Target station loading", min_value=0.80, max_value=0.99, value=0.93, step=0.01)
        min_station_loading = st.slider("Minimum open station loading", min_value=0.50, max_value=0.95, value=0.85, step=0.05)
        enforce_family_closeness = st.checkbox("Enforce family closeness", value=True)
        use_default_flow = st.checkbox("Use default parent flow if no precedence file", value=True)
        time_limit_sec = st.number_input("Solver time limit sec", min_value=5.0, value=25.0, step=5.0)
        run = st.button("Balance Line", type="primary")

    try:
        blocks, meta, selected_sheet = parse_line_excel(line_bytes, sheet_name)
        tasks, audit_df = build_tasks(blocks)
    except Exception as e:
        st.error(f"Could not parse main-line Excel: {e}")
        return

    uploaded_edges = []
    if precedence_file:
        try:
            uploaded_edges = parse_precedence_excel(precedence_file.getvalue())
        except Exception as e:
            st.warning(f"Could not parse precedence Excel. Default flow will be used. Error: {e}")

    parent_edges, parent_audit_df = build_parent_edges(tasks, uploaded_edges, use_default_flow)

    st.subheader("Input check")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Detected setting", int(meta["detected_line_setting"]))
    c2.metric("Detected takt", f"{meta['detected_takt']:.2f}s")
    c3.metric("Detected MP", int(meta["detected_manpower"]))
    c4.metric("Subactivities", len(tasks))

    with st.expander("Parsed subactivities"):
        preview = pd.DataFrame([{
            "Task_ID": t.task_id,
            "Parent": t.parent,
            "Order": t.sub_order,
            "Side": t.side,
            "Original_Station": t.original_station,
            "Time_sec": t.time_sec,
            "Description": t.description,
        } for t in tasks])
        st.dataframe(preview, hide_index=True, use_container_width=True)

    with st.expander("Parent precedence mapping"):
        if parent_audit_df.empty:
            st.info("No parent precedence mapping available.")
        else:
            st.dataframe(parent_audit_df, hide_index=True, use_container_width=True)

    if not run:
        st.info("Click **Balance Line** after checking configuration.")
        return

    with st.spinner("Solving with OR-Tools CP-SAT..."):
        summary, task_df, load_df, validation_df = solve_with_cpsat(
            tasks=tasks,
            parent_edges=parent_edges,
            line_setting=int(line_setting),
            base_setting=int(base_setting),
            base_manpower=int(base_manpower),
            shift_hours=float(shift_hours),
            enforce_family_closeness=bool(enforce_family_closeness),
            target_efficiency=float(target_efficiency),
            min_station_loading=float(min_station_loading),
            time_limit_sec=float(time_limit_sec),
        )

    st.subheader("Balanced result")
    m1, m2, m3, m4, m5, m6 = st.columns(6)
    m1.metric("Line setting", summary["line_setting"])
    m2.metric("Takt", f"{summary['cycle_time']:.2f}s")
    m3.metric("Scaled MP target", summary["scaled_manpower_target"])
    m4.metric("MP used", summary["actual_manpower_used"])
    m5.metric("Solver", summary["solver_status"])
    m6.metric("Normal over", summary["normal_over_count"])

    e1, e2, e3 = st.columns(3)
    e1.metric("Overall efficiency", f"{summary['overall_efficiency_pct']:.2f}%")
    e2.metric("RH efficiency", f"{summary['rh_efficiency_pct']:.2f}%")
    e3.metric("LH efficiency", f"{summary['lh_efficiency_pct']:.2f}%")

    if summary["normal_over_count"] > 0:
        st.error("Normal station-side overutilisation exists. Review required.")
    else:
        st.success("No normal station-side is over takt. EOL fixed split is handled separately.")

    if summary["precedence_ok"]:
        st.success("Precedence validation passed.")
    else:
        st.warning("Precedence validation needs review. See details below.")

    low_loaded = load_df[(load_df["EOL"] == False) & (load_df["Load_sec"] > 0) & (load_df["Utilisation_pct"] < 75)]
    if not low_loaded.empty:
        st.warning(f"{len(low_loaded)} normal station-side(s) are below 75% loading. These should be reviewed or merged if precedence permits.")

    if summary.get("warnings"):
        with st.expander("Solver notes / warnings", expanded=True):
            for w in summary["warnings"]:
                st.write("- " + w)

    st.markdown(utilisation_html(load_df), unsafe_allow_html=True)

    with st.expander("Station utilisation table", expanded=True):
        st.dataframe(load_df, hide_index=True, use_container_width=True)

    with st.expander("Assigned subactivities"):
        st.dataframe(task_df, hide_index=True, use_container_width=True)

    with st.expander("Precedence validation details"):
        if validation_df.empty:
            st.info("No validation issues found.")
        else:
            st.dataframe(validation_df, hide_index=True, use_container_width=True)

    output = export_excel(summary, task_df, load_df, validation_df, audit_df, parent_audit_df)
    st.download_button(
        "Download balanced Excel",
        data=output,
        file_name=f"H105_detailed_precedence_balanced_{summary['line_setting']}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    main()
